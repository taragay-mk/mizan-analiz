"""Çok sekmeli, auto-fit genişlikli Excel rapor üreticisi."""

from __future__ import annotations

from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.worksheet import Worksheet

from mizan_analiz.financials import FinancialReport
from mizan_analiz.ymm import AuditFinding


def _style(ws: Worksheet, money_cols: set[int]) -> None:
    header_fill = PatternFill("solid", fgColor="1F4E79")
    header_font = Font(name="Arial", bold=True, color="FFFFFF", size=10)
    body_font = Font(name="Arial", size=10)
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border
    ws.row_dimensions[1].height = 24

    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, max_col=ws.max_column):
        for cell in row:
            cell.font = body_font
            cell.border = border
            if cell.column in money_cols:
                cell.number_format = "#,##0.00"
                cell.alignment = Alignment(horizontal="right")

    for col in ws.columns:
        max_len = max(
            len(f"{c.value:,.2f}" if isinstance(c.value, float) else str(c.value or ""))
            for c in col
        )
        ws.column_dimensions[col[0].column_letter].width = max(max_len + 4, 14)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def write_analysis_excel(
    findings: list[AuditFinding],
    fin: FinancialReport,
    modes: set[str],
    output_path: Path,
) -> None:
    wb = Workbook()
    first = True

    if "ymm" in modes:
        ws = wb.active
        assert ws is not None
        first = False
        ws.title = "YMM Bulgular"
        ws.append(["Seviye", "Kategori", "Hesap Kodu", "Açıklama", "Tutar"])
        for f in findings:
            ws.append([f.seviye, f.kategori, f.hesap_kodu, f.aciklama, float(f.tutar)])
        _style(ws, money_cols={5})

    if "kumulatif" in modes:
        ws_b = wb.active if first else wb.create_sheet("Bilanço & TTK376")
        assert ws_b is not None
        ws_b.title = "Bilanço & TTK376"
        first = False
        ws_b.append(["Kalem", "Tutar (TL)"])
        ws_b.append(["Dönen Varlıklar (1)", float(fin.donen_varliklar)])
        ws_b.append(["Duran Varlıklar (2)", float(fin.duran_varliklar)])
        ws_b.append(["AKTİF TOPLAMI", float(fin.aktif_toplam)])
        ws_b.append(["Kısa Vadeli Yabancı Kaynaklar (3)", float(fin.kvyk)])
        ws_b.append(["Uzun Vadeli Yabancı Kaynaklar (4)", float(fin.uvyk)])
        ws_b.append(["Özkaynaklar (5 - Ham)", float(fin.ozkaynaklar_ham)])
        ws_b.append(["Dönem Net Kârı / Zararı (6)", float(fin.donem_net_kari)])
        ws_b.append(["PASİF TOPLAMI", float(fin.pasif_toplam)])
        ws_b.append(["Aktif - Pasif Farkı", float(fin.bilanco_fark)])
        if fin.ttk376 is not None:
            ws_b.append(["TTK 376 Taban (500+540)", float(fin.ttk376.taban_deger)])
            ws_b.append(["TTK 376 Net Özkaynak", float(fin.ttk376.net_ozkaynak)])
            ws_b.append(["TTK 376 Kayıp Oranı (%)", float(fin.ttk376.kayip_orani_yuzde)])
            ws_b.append(["TTK 376 Durum", fin.ttk376.durum])
        _style(ws_b, money_cols={2})

    if "kumulatif" in modes or "aylik" in modes:
        ws_g = wb.active if first else wb.create_sheet("Gelir Tablosu")
        assert ws_g is not None
        ws_g.title = "Gelir Tablosu"
        first = False
        ws_g.append(["Gelir Tablosu Kalemi", "Tutar (TL)"])
        ws_g.append(["Brüt Satışlar (600-602)", float(fin.brut_satislar)])
        ws_g.append(["Satış İndirimleri (-)", float(fin.satis_indirimleri)])
        ws_g.append(["Net Satışlar", float(fin.net_satislar)])
        ws_g.append(["Satışların Maliyeti (-)", float(fin.satislarin_maliyeti)])
        ws_g.append(["Faaliyet Giderleri (-)", float(fin.faaliyet_giderleri)])
        ws_g.append(["Diğer Gelirler", float(fin.diger_gelirler)])
        ws_g.append(["Diğer Giderler (-)", float(fin.diger_giderler)])
        ws_g.append(["Finansman Giderleri (-)", float(fin.finansman_giderleri)])
        ws_g.append(["DÖNEM NET KÂRI / ZARARI", float(fin.donem_net_kari)])
        ws_g.append(["KKEG (689 Bilgi)", float(fin.kkeg_689)])
        _style(ws_g, money_cols={2})

    if "aylik" in modes and fin.maliyet_dagilimi:
        ws_m = wb.create_sheet("7li Maliyet Dağılımı")
        ws_m.append(["Maliyet Grubu", "Net Tutar (TL)"])
        for grp, tutar in fin.maliyet_dagilimi:
            ws_m.append([grp, float(tutar)])
        _style(ws_m, money_cols={2})

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
