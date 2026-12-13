"""Kurumsal çok sekmeli, çapraz formüllü ve auto-fit genişlikli Excel rapor üreticisi."""

from __future__ import annotations

import re
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.worksheet import Worksheet

from mizan_analiz.financials import FinancialReport, classify_gt_section
from mizan_analiz.reader import MizanData
from mizan_analiz.ymm import AuditFinding

NAVY_FILL = PatternFill("solid", fgColor="0F2A4A")
SUB_FILL = PatternFill("solid", fgColor="DBEAFE")
SLATE_FILL = PatternFill("solid", fgColor="E2E8F0")
GREEN_FILL = PatternFill("solid", fgColor="DCFCE7")
RED_FILL = PatternFill("solid", fgColor="FEE2E2")
ZEBRA_FILL = PatternFill("solid", fgColor="F8FAFC")

WHITE_BOLD = Font(name="Calibri", bold=True, color="FFFFFF", size=10)
TITLE_FONT = Font(name="Calibri", bold=True, color="0F2A4A", size=13)
BOLD_FONT = Font(name="Calibri", bold=True, color="0F2A4A", size=10)
BODY_FONT = Font(name="Calibri", size=10)
GREEN_FONT = Font(name="Calibri", bold=True, color="047857", size=10)
RED_FONT = Font(name="Calibri", bold=True, color="991B1B", size=10)

THIN = Side(style="thin", color="CBD5E1")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
MONEY_FMT = '#,##0.00;(#,##0.00);"-"'
PCT_FMT = "0.0%"
RATIO_FMT = "0.00"


def _autofit(ws: Worksheet, min_width: int = 12, max_width: int = 58) -> None:
    for col in ws.columns:
        max_len = 0
        for cell in col:
            val = cell.value
            if val is None:
                continue
            if isinstance(val, str) and val.startswith("="):
                quoted = re.findall(r'"([^"]*)"', val)
                length = max([16, *(len(s) for s in quoted)])
            elif isinstance(val, float):
                length = len(f"{val:,.2f}")
            else:
                length = max((len(line) for line in str(val).splitlines()), default=0)
            if length > max_len:
                max_len = length
        ws.column_dimensions[col[0].column_letter].width = min(
            max(max_len + 4, min_width), max_width
        )


def _style_header_row(ws: Worksheet, row_idx: int) -> None:
    for cell in ws[row_idx]:
        cell.fill = NAVY_FILL
        cell.font = WHITE_BOLD
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = BORDER
    ws.row_dimensions[row_idx].height = 24


def _build_gelir_tablosu(
    wb: Workbook, fin: FinancialReport, title_prefix: str
) -> tuple[dict[str, str], dict[str, str]]:
    """A-J hiyerarşik Gelir Tablosu üretir; 6xx ve açık 7xx hücre adreslerini döner."""
    ws = wb.create_sheet("GELİR TABLOSU")
    suffix = " (Yansıtılmamış 7'li Dahil)" if fin.proforma_gt_accounts else ""
    ws["A1"] = f"{title_prefix} — GELİR TABLOSU{suffix}"
    ws["A1"].font = TITLE_FONT
    ws.append([])
    ws.append(
        ["Kod", "Gelir Tablosu Kalemi", "Hesap Tutarı (TL)", "Ana Grup / Toplam (TL)", "Pay (%)"]
    )
    _style_header_row(ws, 3)

    by_sec: dict[str, list[tuple[str, str, float]]] = {
        k: [] for k in ("A", "B", "D", "E", "F", "G", "H", "I", "J")
    }
    for acc in fin.gt_accounts:
        by_sec[classify_gt_section(acc.kod)].append((acc.kod, acc.ad, float(acc.gt_net)))
    for p in fin.proforma_gt_accounts:
        by_sec[p.section].append((p.kod, p.ad, float(p.gt_net)))

    cell_map: dict[str, str] = {}
    summary_cells: dict[str, str] = {}

    def _add_section(sec_code: str, sec_title: str) -> int:
        hdr_row = ws.max_row + 1
        ws.append([sec_code, sec_title, None, None, None])
        start_row = hdr_row + 1
        for kod, ad, tutar in by_sec[sec_code]:
            r = ws.max_row + 1
            ws.append([kod, ad, tutar, None, None])
            cell_map[kod] = f"'GELİR TABLOSU'!C{r}"
        end_row = ws.max_row
        ws.cell(hdr_row, 4).value = (
            f"=SUM(C{start_row}:C{end_row})" if end_row >= start_row else 0.0
        )
        for c in range(1, 6):
            ws.cell(hdr_row, c).fill = SLATE_FILL
            ws.cell(hdr_row, c).font = BOLD_FONT
        return hdr_row

    r_a = _add_section("A", "BRÜT SATIŞLAR")
    r_b = _add_section("B", "SATIŞ İNDİRİMLERİ (-)")
    r_net = ws.max_row + 1
    ws.append(["C", "NET SATIŞLAR", None, f"=D{r_a}+D{r_b}", "=1"])
    summary_cells["net_satislar"] = f"'GELİR TABLOSU'!D{r_net}"

    r_d = _add_section("D", "SATIŞLARIN MALİYETİ (-)")
    r_brut = ws.max_row + 1
    ws.append(["—", "BRÜT SATIŞ KÂRI VEYA ZARARI", None, f"=D{r_net}+D{r_d}", None])
    summary_cells["brut_kar"] = f"'GELİR TABLOSU'!D{r_brut}"

    r_e = _add_section("E", "FAALİYET GİDERLERİ (-)")
    r_faal = ws.max_row + 1
    ws.append(["—", "FAALİYET KÂRI VEYA ZARARI", None, f"=D{r_brut}+D{r_e}", None])
    summary_cells["faaliyet_kari"] = f"'GELİR TABLOSU'!D{r_faal}"

    r_f = _add_section("F", "DİĞER FAALİYETLERDEN OLAĞAN GELİR VE KÂRLAR")
    r_g = _add_section("G", "DİĞER FAALİYETLERDEN OLAĞAN GİDER VE ZARARLAR (-)")
    r_h = _add_section("H", "FİNANSMAN GİDERLERİ (-)")
    r_olagan = ws.max_row + 1
    ws.append(["—", "OLAĞAN KÂR VEYA ZARAR", None, f"=D{r_faal}+D{r_f}+D{r_g}+D{r_h}", None])

    r_i = _add_section("I", "OLAĞANDIŞI GELİR VE KÂRLAR")
    r_j = _add_section("J", "OLAĞANDIŞI GİDER VE ZARARLAR (-)")
    r_donem = ws.max_row + 1
    ws.append(["690", "DÖNEM NET KÂRI VEYA ZARARI", None, f"=D{r_olagan}+D{r_i}+D{r_j}", None])
    summary_cells["donem_net"] = f"'GELİR TABLOSU'!D{r_donem}"

    for r in range(4, ws.max_row + 1):
        val_col = "D" if ws.cell(r, 4).value is not None else "C"
        if r != r_net:
            ws.cell(r, 5).value = f"=IF($D${r_net}=0,0,{val_col}{r}/$D${r_net})"
        for c in range(1, 6):
            cell = ws.cell(r, c)
            cell.border = BORDER
            if cell.font == Font():
                cell.font = BODY_FONT
            if c in (3, 4):
                cell.number_format = MONEY_FMT
                cell.alignment = Alignment(horizontal="right")
            elif c == 5:
                cell.number_format = PCT_FMT
                cell.alignment = Alignment(horizontal="right")

    for r_sub in (r_net, r_brut, r_faal, r_olagan):
        for c in range(1, 6):
            ws.cell(r_sub, c).fill = SUB_FILL
            ws.cell(r_sub, c).font = BOLD_FONT
    for c in range(1, 6):
        ws.cell(r_donem, c).fill = NAVY_FILL
        ws.cell(r_donem, c).font = WHITE_BOLD

    ws.freeze_panes = "A4"
    _autofit(ws)
    return cell_map, summary_cells


def _build_bilanco(
    wb: Workbook,
    fin: FinancialReport,
    gt_net_cell: str,
    title_prefix: str,
    *,
    mizan: MizanData | None = None,
) -> dict[str, str]:
    """Çift taraflı (Aktif / Pasif) dinamik Bilanço üretir; grup toplam hücrelerini döner."""
    ws = wb.create_sheet("BİLANÇO")
    if mizan is not None and mizan.is_period_movement:
        rng = f" ({mizan.tarih_araligi} — Devir Hariç)" if mizan.tarih_araligi else " (Devir Hariç)"
        ws["A1"] = f"{title_prefix} — DÖNEM HAREKETLERİ BİLANÇOSU{rng}"
    else:
        ws["A1"] = f"{title_prefix} — AYRINTILI BİLANÇO"
    ws["A1"].font = TITLE_FONT
    ws.append([])
    ws.append(
        [
            "Kod",
            "AKTİF (VARLIKLAR)",
            "Alt Kalem (TL)",
            "Grup Toplam (TL)",
            "",
            "Kod",
            "PASİF (KAYNAKLAR)",
            "Alt Kalem (TL)",
            "Grup Toplam (TL)",
        ]
    )
    _style_header_row(ws, 3)

    left_rows: list[tuple[str, str, float | str | None, float | str | None, str]] = []
    right_rows: list[tuple[str, str, float | str | None, float | str | None, str]] = []

    donen_accs = [a for k, a in fin.accounts_3.items() if k.startswith("1")]
    duran_accs = [a for k, a in fin.accounts_3.items() if k.startswith("2")]
    kvyk_accs = [a for k, a in fin.accounts_3.items() if k.startswith("3")]
    uvyk_accs = [a for k, a in fin.accounts_3.items() if k.startswith("4")]
    ozk_accs = [a for k, a in fin.accounts_3.items() if k.startswith("5")]

    # Sol (Aktif)
    left_rows.append(("I", "DÖNEN VARLIKLAR", None, None, "hdr"))
    donen_start = 4 + len(left_rows)
    for a in donen_accs:
        left_rows.append((a.kod, a.ad, float(a.net_bakiye), None, "item"))
    donen_end = 4 + len(left_rows) - 1
    donen_tot_r = 4 + len(left_rows)
    donen_sum = f"=SUM(C{donen_start}:C{donen_end})" if donen_accs else 0.0
    left_rows.append(("I", "DÖNEN VARLIKLAR TOPLAMI", None, donen_sum, "sub"))

    left_rows.append(("II", "DURAN VARLIKLAR", None, None, "hdr"))
    duran_start = 4 + len(left_rows)
    for a in duran_accs:
        left_rows.append((a.kod, a.ad, float(a.net_bakiye), None, "item"))
    duran_end = 4 + len(left_rows) - 1
    duran_tot_r = 4 + len(left_rows)
    duran_sum = f"=SUM(C{duran_start}:C{duran_end})" if duran_accs else 0.0
    left_rows.append(("II", "DURAN VARLIKLAR TOPLAMI", None, duran_sum, "sub"))

    # Sağ (Pasif)
    right_rows.append(("III", "KISA VADELİ YABANCI KAYNAKLAR", None, None, "hdr"))
    kvyk_start = 4 + len(right_rows)
    for a in kvyk_accs:
        right_rows.append((a.kod, a.ad, float(-a.net_bakiye), None, "item"))
    kvyk_end = 4 + len(right_rows) - 1
    kvyk_tot_r = 4 + len(right_rows)
    kvyk_sum = f"=SUM(H{kvyk_start}:H{kvyk_end})" if kvyk_accs else 0.0
    right_rows.append(("III", "KVYK TOPLAMI", None, kvyk_sum, "sub"))

    right_rows.append(("IV", "UZUN VADELİ YABANCI KAYNAKLAR", None, None, "hdr"))
    uvyk_start = 4 + len(right_rows)
    for a in uvyk_accs:
        right_rows.append((a.kod, a.ad, float(-a.net_bakiye), None, "item"))
    uvyk_end = 4 + len(right_rows) - 1
    uvyk_tot_r = 4 + len(right_rows)
    uvyk_sum = f"=SUM(H{uvyk_start}:H{uvyk_end})" if uvyk_accs else 0.0
    right_rows.append(("IV", "UVYK TOPLAMI", None, uvyk_sum, "sub"))

    right_rows.append(("V", "ÖZKAYNAKLAR", None, None, "hdr"))
    ozk_start = 4 + len(right_rows)
    for a in ozk_accs:
        right_rows.append((a.kod, a.ad, float(-a.net_bakiye), None, "item"))
    ozk_ham_end = 4 + len(right_rows) - 1
    kar_row = 4 + len(right_rows)
    kar_val: str | float = f"={gt_net_cell}" if fin.bilanco_ek_kar != 0 else 0.0
    right_rows.append(("690", "Dönem Net Kârı / Zararı", kar_val, None, "item"))
    ozk_tot_r = 4 + len(right_rows)
    ozk_sum = f"=SUM(H{ozk_start}:H{kar_row})"
    right_rows.append(("V", "NET ÖZKAYNAKLAR TOPLAMI", None, ozk_sum, "sub"))

    max_rows = max(len(left_rows), len(right_rows))
    for i in range(max_rows):
        r = 4 + i
        if i < len(left_rows):
            lk, la, lc, ld, lstyle = left_rows[i]
            ws.cell(r, 1, lk)
            ws.cell(r, 2, la)
            ws.cell(r, 3, lc)
            ws.cell(r, 4, ld)
            _apply_bs_side_style(ws, r, (1, 2, 3, 4), lstyle)
        if i < len(right_rows):
            rk, ra, rc, rd, rstyle = right_rows[i]
            ws.cell(r, 6, rk)
            ws.cell(r, 7, ra)
            ws.cell(r, 8, rc)
            ws.cell(r, 9, rd)
            _apply_bs_side_style(ws, r, (6, 7, 8, 9), rstyle)

    tot_r = 4 + max_rows
    ws.cell(tot_r, 1, "AKTİF")
    ws.cell(tot_r, 2, "TOPLAM AKTİF (VARLIKLAR)")
    ws.cell(tot_r, 4, f"=D{donen_tot_r}+D{duran_tot_r}")
    ws.cell(tot_r, 6, "PASİF")
    ws.cell(tot_r, 7, "TOPLAM PASİF (KAYNAKLAR)")
    ws.cell(tot_r, 9, f"=I{kvyk_tot_r}+I{uvyk_tot_r}+I{ozk_tot_r}")
    for c in (1, 2, 3, 4, 6, 7, 8, 9):
        cell = ws.cell(tot_r, c)
        cell.fill = NAVY_FILL
        cell.font = WHITE_BOLD
        cell.border = BORDER
        if c in (4, 9):
            cell.number_format = MONEY_FMT
            cell.alignment = Alignment(horizontal="right")

    chk_r = tot_r + 1
    ws.cell(chk_r, 2, "BİLANÇO DENGE KONTROLÜ (AKTİF - PASİF)").font = BOLD_FONT
    ws.cell(chk_r, 4, f"=ROUND(D{tot_r}-I{tot_r},2)").number_format = MONEY_FMT
    chk_cell = ws.cell(
        chk_r,
        7,
        f'=IF(ROUND(D{tot_r}-I{tot_r},2)=0,"0,00 TL — AKTİF = PASİF TAM MUTABIK","FARK VAR")',
    )
    chk_cell.font = GREEN_FONT if abs(fin.bilanco_fark) < Decimal("0.01") else RED_FONT

    ws.freeze_panes = "A4"
    _autofit(ws)

    ozk_ham_formula = f"SUM('BİLANÇO'!H{ozk_start}:H{ozk_ham_end})" if ozk_accs else "0"
    return {
        "donen": f"'BİLANÇO'!D{donen_tot_r}",
        "duran": f"'BİLANÇO'!D{duran_tot_r}",
        "aktif": f"'BİLANÇO'!D{tot_r}",
        "kvyk": f"'BİLANÇO'!I{kvyk_tot_r}",
        "uvyk": f"'BİLANÇO'!I{uvyk_tot_r}",
        "ozk_ham": ozk_ham_formula,
        "kar": f"'BİLANÇO'!H{kar_row}",
        "ozk_net": f"'BİLANÇO'!I{ozk_tot_r}",
        "pasif": f"'BİLANÇO'!I{tot_r}",
    }


def _apply_bs_side_style(ws: Worksheet, r: int, cols: tuple[int, ...], kind: str) -> None:
    for idx, c in enumerate(cols):
        cell = ws.cell(r, c)
        cell.border = BORDER
        if kind == "hdr":
            cell.fill = SLATE_FILL
            cell.font = BOLD_FONT
        elif kind == "sub":
            cell.fill = SUB_FILL
            cell.font = BOLD_FONT
        else:
            cell.font = BODY_FONT
        if idx in (2, 3):
            cell.number_format = MONEY_FMT
            cell.alignment = Alignment(horizontal="right")


def _build_sik_mizan(wb: Workbook, mizan: MizanData, title_prefix: str) -> None:
    ws = wb.create_sheet("ŞIK MİZAN")
    ws["A1"] = f"{title_prefix} — MODERN HİYERARŞİK MİZAN"
    ws["A1"].font = TITLE_FONT
    ws.append([])
    ws.append(
        [
            "Uzunluk",
            "Hesap Kodu",
            "Hesap Adı",
            "Borç (TL)",
            "Alacak (TL)",
            "Borç Bakiyesi (TL)",
            "Alacak Bakiyesi (TL)",
        ]
    )
    _style_header_row(ws, 3)

    for row in mizan.rows:
        r = ws.max_row + 1
        ws.append(
            [
                f"=LEN(B{r})",
                row.kod,
                row.ad,
                float(row.borc),
                float(row.alacak),
                float(row.borc_bakiye),
                float(row.alacak_bakiye),
            ]
        )
        is_top = len(row.kod) <= 3
        for c in range(1, 8):
            cell = ws.cell(r, c)
            cell.border = BORDER
            cell.font = BOLD_FONT if is_top else BODY_FONT
            if is_top:
                cell.fill = SUB_FILL
            elif r % 2 == 0:
                cell.fill = ZEBRA_FILL
            if c >= 4:
                cell.number_format = MONEY_FMT
                cell.alignment = Alignment(horizontal="right")

    ws.freeze_panes = "A4"
    ws.auto_filter.ref = f"A3:G{ws.max_row}"
    _autofit(ws)


def _build_gt_mutabakat(
    wb: Workbook,
    fin: FinancialReport,
    gt_cell_map: dict[str, str],
    gt_net_cell: str,
    title_prefix: str,
) -> None:
    """Hem kümülatif hem aylık modda 6'lı hesaplar + 7'li açık bakiye mutabakatı."""
    ws = wb.create_sheet("MİZAN - GT MUTABAKAT")
    ws["A1"] = f"{title_prefix} — GELİR TABLOSU & 7'Lİ MALİYET MUTABAKATI"
    ws["A1"].font = TITLE_FONT
    ws.append([])
    ws.append(
        [
            "Hesap Kodu",
            "Hesap Adı",
            "Mizan Borç Bakiye (TL)",
            "Mizan Alacak Bakiye (TL)",
            "Mizan Net (Alacak - Borç)",
            "Gelir Tablosu (TL)",
            "Mutabakat Farkı (TL)",
            "Denetim Durumu",
        ]
    )
    _style_header_row(ws, 3)

    start_r = 4
    gt_rows = list(fin.gt_accounts) + list(fin.proforma_gt_accounts)
    for acc in gt_rows:
        r = ws.max_row + 1
        gt_ref = gt_cell_map[acc.kod]
        ws.append(
            [
                acc.kod,
                acc.ad,
                float(acc.borc_bakiye),
                float(acc.alacak_bakiye),
                f"=D{r}-C{r}",
                f"={gt_ref}",
                f"=ROUND(E{r}-F{r},2)",
                f'=IF(G{r}=0,"0,00 TL (TAM MUTABIK)","FARK VAR")',
            ]
        )
        for c in range(1, 9):
            cell = ws.cell(r, c)
            cell.border = BORDER
            cell.font = BODY_FONT
            if c in (3, 4, 5, 6, 7):
                cell.number_format = MONEY_FMT
                cell.alignment = Alignment(horizontal="right")

    end_r = ws.max_row
    tot_r = end_r + 1
    tot_kod = "6+7*" if fin.proforma_gt_accounts else "6"
    tot_ad = (
        "GELİR TABLOSU HESAPLARI TOPLAMI (Yansıtılmamış 7'li Dahil)"
        if fin.proforma_gt_accounts
        else "6 NO'LU GELİR TABLOSU HESAPLARI TOPLAMI"
    )
    ws.append(
        [
            tot_kod,
            tot_ad,
            f"=SUM(C{start_r}:C{end_r})" if end_r >= start_r else 0.0,
            f"=SUM(D{start_r}:D{end_r})" if end_r >= start_r else 0.0,
            f"=D{tot_r}-C{tot_r}",
            f"={gt_net_cell}",
            f"=ROUND(E{tot_r}-F{tot_r},2)",
            f'=IF(G{tot_r}=0,"0,00 TL (TAM MUTABIK)","FARK VAR")',
        ]
    )
    for c in range(1, 9):
        cell = ws.cell(tot_r, c)
        cell.fill = SUB_FILL
        cell.font = BOLD_FONT
        cell.border = BORDER
        if c in (3, 4, 5, 6, 7):
            cell.number_format = MONEY_FMT
            cell.alignment = Alignment(horizontal="right")

    # 7'li Maliyet & Yansıtma Açık Bakiye Kontrolü
    if fin.cost_accounts_7:
        ws.append([])
        hdr7 = ws.max_row + 1
        ws.append(["7'Lİ MALİYET VE YANSITMA HESAPLARI AÇIK BAKİYE KONTROLÜ"])
        ws.cell(hdr7, 1).font = BOLD_FONT
        for acc in fin.cost_accounts_7:
            r = ws.max_row + 1
            ws.append(
                [
                    acc.kod,
                    acc.ad,
                    float(acc.borc_bakiye),
                    float(acc.alacak_bakiye),
                    f"=C{r}-D{r}",
                    0.0,
                    f"=ROUND(E{r}-F{r},2)",
                    f'=IF(G{r}=0,"0,00 TL (AÇIK BAKİYE YOK)","AÇIK BAKİYE VAR")',
                ]
            )
            for c in range(1, 9):
                cell = ws.cell(r, c)
                cell.border = BORDER
                cell.font = BODY_FONT
                if c in (3, 4, 5, 6, 7):
                    cell.number_format = MONEY_FMT
                    cell.alignment = Alignment(horizontal="right")

    ws.freeze_panes = "A4"
    _autofit(ws)


def _build_bilanco_mutabakat(
    wb: Workbook, fin: FinancialReport, bs_cells: dict[str, str], title_prefix: str
) -> None:
    ws = wb.create_sheet("BİLANÇO MUTABAKAT")
    ws["A1"] = f"{title_prefix} — BİLANÇO DENETÇİ MUTABAKAT TABLOSU"
    ws["A1"].font = TITLE_FONT
    ws.append([])
    ws.append(
        [
            "Hesap Grubu",
            "Bilanço / Mizan Kalemi",
            "Mizan Net Bakiye (TL)",
            "Bilanço Tutarı (TL)",
            "Mutabakat Farkı (TL)",
            "Denetim Durumu",
        ]
    )
    _style_header_row(ws, 3)

    rows = [
        ("1", "Dönen Varlıklar (Aktif)", float(fin.donen_varliklar), f"={bs_cells['donen']}"),
        ("2", "Duran Varlıklar (Aktif)", float(fin.duran_varliklar), f"={bs_cells['duran']}"),
        ("1+2", "TOPLAM AKTİF", "=C4+C5", f"={bs_cells['aktif']}"),
        ("3", "Kısa Vadeli Yabancı Kaynaklar (KVYK)", float(fin.kvyk), f"={bs_cells['kvyk']}"),
        ("4", "Uzun Vadeli Yabancı Kaynaklar (UVYK)", float(fin.uvyk), f"={bs_cells['uvyk']}"),
        ("5", "Özkaynaklar (500–580 Ham)", float(fin.ozkaynaklar_ham), f"={bs_cells['ozk_ham']}"),
        ("690/6", "Dönem Net Kârı / Zararı", float(fin.bilanco_ek_kar), f"={bs_cells['kar']}"),
        ("5+690", "NET ÖZKAYNAKLAR TOPLAMI", "=C9+C10", f"={bs_cells['ozk_net']}"),
        ("3+4+5+690", "TOPLAM PASİF", "=C7+C8+C11", f"={bs_cells['pasif']}"),
        ("AKTİF-PASİF", "GENEL DENGE FARKI (AKTİF - PASİF)", "=C6-C12", "=D6-D12"),
    ]

    for idx, (grp, name, mizan_v, bs_v) in enumerate(rows, start=4):
        ws.append(
            [
                grp,
                name,
                mizan_v,
                bs_v,
                f"=ROUND(C{idx}-D{idx},2)",
                f'=IF(E{idx}=0,"0,00 TL (TAM MUTABIK)","FARK VAR")',
            ]
        )
        is_total = grp in ("1+2", "5+690", "3+4+5+690", "AKTİF-PASİF")
        for c in range(1, 7):
            cell = ws.cell(idx, c)
            cell.border = BORDER
            cell.font = BOLD_FONT if is_total else BODY_FONT
            if is_total:
                cell.fill = SUB_FILL
            if c in (3, 4, 5):
                cell.number_format = MONEY_FMT
                cell.alignment = Alignment(horizontal="right")

    ws.freeze_panes = "A4"
    _autofit(ws)


def _build_executive_summary(
    wb: Workbook,
    fin: FinancialReport,
    gt_cells: dict[str, str],
    bs_cells: dict[str, str] | None,
    title_prefix: str,
    *,
    mizan: MizanData | None = None,
) -> None:
    ws = wb.create_sheet("YÖNETİCİ ÖZETİ & RASYOLAR", 0)
    ws["A1"] = f"{title_prefix} — YÖNETİCİ ÖZETİ, TTK 376 & RASYOLAR"
    ws["A1"].font = TITLE_FONT
    ws.append([])
    ws.append(["Gösterge", "Tutar / Oran", "Referans / Hedef", "Durum / Not"])
    _style_header_row(ws, 3)

    summary_rows: list[tuple[str, str | float, str, str, str]] = [
        (
            "Net Satışlar",
            f"={gt_cells['net_satislar']}",
            "Gelir Tablosu",
            "Kümülatif / Dönem",
            MONEY_FMT,
        ),
        (
            "Brüt Satış Kârı / Zararı",
            f"={gt_cells['brut_kar']}",
            "Gelir Tablosu",
            "Brüt Performans",
            MONEY_FMT,
        ),
        (
            "Faaliyet Kârı / Zararı",
            f"={gt_cells['faaliyet_kari']}",
            "Gelir Tablosu",
            "EBIT",
            MONEY_FMT,
        ),
        (
            "Dönem Net Kârı / Zararı",
            f"={gt_cells['donem_net']}",
            "Gelir Tablosu",
            "Net Sonuç",
            MONEY_FMT,
        ),
        (
            "Brüt Kâr Marjı",
            f"=IF({gt_cells['net_satislar']}=0,0,{gt_cells['brut_kar']}/{gt_cells['net_satislar']})",
            "Kârlılık",
            "Brüt Kâr / Net Satışlar",
            PCT_FMT,
        ),
        (
            "Faaliyet Kâr Marjı",
            f"=IF({gt_cells['net_satislar']}=0,0,{gt_cells['faaliyet_kari']}/{gt_cells['net_satislar']})",
            "Kârlılık",
            "Faaliyet Kârı / Net Satışlar",
            PCT_FMT,
        ),
        (
            "Net Kâr Marjı",
            f"=IF({gt_cells['net_satislar']}=0,0,{gt_cells['donem_net']}/{gt_cells['net_satislar']})",
            "Kârlılık",
            "Net Kâr / Net Satışlar",
            PCT_FMT,
        ),
    ]
    if bs_cells is not None:
        summary_rows.insert(
            0, ("Toplam Aktif", f"={bs_cells['aktif']}", "Bilanço", "Varlık Toplamı", MONEY_FMT)
        )
        summary_rows.append(
            (
                "Net Çalışma Sermayesi (NÇS)",
                f"={bs_cells['donen']}-{bs_cells['kvyk']}",
                "> 0,00 TL",
                "Pozitif" if fin.ratios.net_calisma_sermayesi >= 0 else "Negatif NÇS",
                MONEY_FMT,
            )
        )
        summary_rows.append(
            (
                "Cari Oran",
                f"=IF({bs_cells['kvyk']}=0,0,{bs_cells['donen']}/{bs_cells['kvyk']})",
                "1,50 - 2,00",
                "Likidite",
                RATIO_FMT,
            )
        )
        summary_rows.append(
            (
                "Finansal Kaldıraç Oranı",
                f"=IF({bs_cells['aktif']}=0,0,({bs_cells['kvyk']}+{bs_cells['uvyk']})/{bs_cells['aktif']})",
                "< %65,0",
                "Borç / Aktif",
                PCT_FMT,
            )
        )
        summary_rows.append(
            (
                "Özkaynak / Aktif Oranı",
                f"=IF({bs_cells['aktif']}=0,0,{bs_cells['ozk_net']}/{bs_cells['aktif']})",
                "> %30,0",
                "Sermaye Yeterliliği",
                PCT_FMT,
            )
        )
    if fin.proforma_gt_accounts:
        summary_rows.append(
            (
                "Yansıtılmamış 7'li Maliyet/Gider",
                float(fin.unreflected_7_net),
                "Proforma GT Düzeltmesi",
                "Açık 7'li hesaplar Gelir Tablosuna yansıtıldı",
                MONEY_FMT,
            )
        )
    if bs_cells is None or (mizan is not None and mizan.is_period_movement):
        aralik = mizan.tarih_araligi if (mizan is not None and mizan.tarih_araligi) else "Aylık 6-8"
        summary_rows.append(
            (
                "Analiz Kapsamı",
                aralik,
                "Aylık Gelir Tablosu (6–8)",
                "Yalnızca 6–8 hesapları incelendi (Bilanço/TTK 376 hariç)",
                "@",
            )
        )
    if fin.ttk376 is not None:
        summary_rows.extend(
            [
                (
                    "TTK 376 Taban (500 + 540)",
                    float(fin.ttk376.taban_deger),
                    "Baz Değer",
                    "Yasal Taban",
                    MONEY_FMT,
                ),
                (
                    "TTK 376 Net Özkaynak",
                    float(fin.ttk376.net_ozkaynak),
                    "> 0,00 TL",
                    fin.ttk376.durum,
                    MONEY_FMT,
                ),
                (
                    "TTK 376 Sermaye Kayıp Oranı",
                    float(fin.ttk376.kayip_orani_yuzde) / 100.0,
                    "<= %50,0",
                    fin.ttk376.durum,
                    PCT_FMT,
                ),
            ]
        )

    for lbl, val, ref, note, num_fmt in summary_rows:
        r = ws.max_row + 1
        ws.append([lbl, val, ref, note])
        for c in range(1, 5):
            cell = ws.cell(r, c)
            cell.border = BORDER
            cell.font = BOLD_FONT if c == 1 else BODY_FONT
            if c == 2:
                cell.number_format = num_fmt
                cell.alignment = Alignment(horizontal="right")

    ws.freeze_panes = "A4"
    _autofit(ws)


def write_analysis_excel(
    findings: list[AuditFinding],
    fin: FinancialReport,
    modes: set[str],
    output_path: Path,
    *,
    mizan: MizanData | None = None,
    title_prefix: str = "Mizan Analiz",
) -> None:
    wb = Workbook()
    default_ws = wb.active
    assert default_ws is not None
    wb.remove(default_ws)

    gt_cell_map: dict[str, str] = {}
    gt_summary: dict[str, str] = {}
    bs_cells: dict[str, str] | None = None

    if "kumulatif" in modes or "aylik" in modes:
        gt_cell_map, gt_summary = _build_gelir_tablosu(wb, fin, title_prefix)

    if "kumulatif" in modes:
        bs_cells = _build_bilanco(wb, fin, gt_summary["donem_net"], title_prefix, mizan=mizan)

    if mizan is not None and ("kumulatif" in modes or "aylik" in modes):
        _build_sik_mizan(wb, mizan, title_prefix)

    if "kumulatif" in modes or "aylik" in modes:
        _build_gt_mutabakat(wb, fin, gt_cell_map, gt_summary["donem_net"], title_prefix)

    if "kumulatif" in modes and bs_cells is not None:
        _build_bilanco_mutabakat(wb, fin, bs_cells, title_prefix)

    if "kumulatif" in modes or "aylik" in modes:
        _build_executive_summary(wb, fin, gt_summary, bs_cells, title_prefix, mizan=mizan)

    if "ymm" in modes:
        ws = wb.create_sheet("YMM Bulgular")
        ws.append(["Seviye", "Kategori", "Hesap Kodu", "Açıklama", "Tutar"])
        _style_header_row(ws, 1)
        for f in findings:
            r = ws.max_row + 1
            ws.append([f.seviye, f.kategori, f.hesap_kodu, f.aciklama, float(f.tutar)])
            line_count = max(len(f.hesap_kodu.splitlines()), len(f.aciklama.splitlines()), 1)
            if line_count > 1:
                ws.row_dimensions[r].height = line_count * 15
            for c in range(1, 6):
                cell = ws.cell(r, c)
                cell.border = BORDER
                cell.font = BODY_FONT
                if c in (3, 4):
                    cell.alignment = Alignment(wrap_text=True, vertical="top")
                elif c == 5:
                    cell.number_format = MONEY_FMT
                    cell.alignment = Alignment(horizontal="right", vertical="top")
                else:
                    cell.alignment = Alignment(vertical="top")
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        _autofit(ws)

    if "aylik" in modes and fin.maliyet_dagilimi:
        ws_m = wb.create_sheet("7li Maliyet Dağılımı")
        ws_m.append(["Maliyet Grubu", "Hesap Adı", "Net Tutar (TL)"])
        _style_header_row(ws_m, 1)
        for grp, tutar in fin.maliyet_dagilimi:
            r = ws_m.max_row + 1
            ad = fin.accounts_3[grp].ad if grp in fin.accounts_3 else f"Hesap {grp}"
            ws_m.append([grp, ad, float(tutar)])
            for c in range(1, 4):
                cell = ws_m.cell(r, c)
                cell.border = BORDER
                cell.font = BODY_FONT
            ws_m.cell(r, 3).number_format = MONEY_FMT
            ws_m.cell(r, 3).alignment = Alignment(horizontal="right")
        tot_m = ws_m.max_row + 1
        ws_m.append(["TOPLAM", "7'li Maliyet Hesapları Toplamı", f"=SUM(C2:C{tot_m - 1})"])
        for c in range(1, 4):
            cell = ws_m.cell(tot_m, c)
            cell.fill = SUB_FILL
            cell.font = BOLD_FONT
            cell.border = BORDER
        ws_m.cell(tot_m, 3).number_format = MONEY_FMT
        ws_m.cell(tot_m, 3).alignment = Alignment(horizontal="right")
        ws_m.freeze_panes = "A2"
        _autofit(ws_m)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
