"""Mizan okuyucu, YMM kusur tespiti, Bilanço/GT/Mutabakat ve aylık iç kontrol testleri."""

from __future__ import annotations

from decimal import Decimal
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook

from mizan_analiz.cli import main
from mizan_analiz.financials import compute_financials
from mizan_analiz.reader import read_mizan
from mizan_analiz.ymm import run_ymm_checks


def _write_dicts_xlsx(path: Path, rows: list[dict[str, object]]) -> None:
    wb = Workbook()
    ws = wb.active
    assert ws is not None
    if rows:
        headers = list(rows[0].keys())
        ws.append(headers)
        for row in rows:
            ws.append([row.get(h) for h in headers])
    wb.save(path)


def _write_rows_xlsx(path: Path, rows: list[list[object]]) -> None:
    wb = Workbook()
    ws = wb.active
    assert ws is not None
    for row in rows:
        ws.append(row)
    wb.save(path)


def _write_sample_mizan(path: Path) -> None:
    rows = [
        {"Hesap Kodu": "100.01", "Hesap Adı": "MERKEZ KASA", "Borç": 60000, "Alacak": 0},
        {"Hesap Kodu": "120.01.001", "Hesap Adı": "ALFA LOJİSTİK A.Ş.", "Borç": 20000, "Alacak": 0},
        {"Hesap Kodu": "320.01.001", "Hesap Adı": "ALFA LOJİSTİK A.Ş.", "Borç": 0, "Alacak": 10000},
        {"Hesap Kodu": "500.01", "Hesap Adı": "SERMAYE", "Borç": 0, "Alacak": 50000},
        {"Hesap Kodu": "600.01", "Hesap Adı": "YURTİÇİ SATIŞLAR", "Borç": 0, "Alacak": 30000},
        {"Hesap Kodu": "632.01", "Hesap Adı": "GENEL YÖNETİM GİDERİ", "Borç": 10000, "Alacak": 0},
        {"Hesap Kodu": "770.01", "Hesap Adı": "GYG PERSONEL", "Borç": 10000, "Alacak": 0},
        {"Hesap Kodu": "771.01", "Hesap Adı": "GYG YANSITMA", "Borç": 0, "Alacak": 10000},
    ]
    _write_dicts_xlsx(path, rows)


def test_ymm_and_financials(tmp_path: Path) -> None:
    xlsx = tmp_path / "mizan.xlsx"
    _write_sample_mizan(xlsx)

    mizan = read_mizan(xlsx)
    assert mizan.has_balance_sheet is True

    findings = run_ymm_checks(mizan, kasa_esik=Decimal("50000.00"))
    categories = {f.kategori for f in findings}
    assert "Karşılıklı Mahsup Adayı" in categories
    assert "Kasa Adat Riski" in categories

    fin = compute_financials(mizan)
    assert fin.donem_net_kari == Decimal("20000.00")
    assert fin.gt_hesaplanan_kar == Decimal("20000.00")
    assert fin.bilanco_fark == Decimal("0.00")
    assert fin.ttk376 is not None
    assert "SAĞLIKLI" in fin.ttk376.durum


def test_cli_generates_full_corporate_excel_and_reconciliation(tmp_path: Path) -> None:
    xlsx = tmp_path / "mizan.xlsx"
    out = tmp_path / "rapor.xlsx"
    _write_sample_mizan(xlsx)

    rc = main([str(xlsx), "--output", str(out)])
    assert rc == 0
    assert out.is_file()
    brief = tmp_path / "YBB_mizan_LLM_YMM_Ozet.md"
    assert brief.is_file()

    wb = load_workbook(out)
    for expected in (
        "YÖNETİCİ ÖZETİ & RASYOLAR",
        "GELİR TABLOSU",
        "BİLANÇO",
        "ŞIK MİZAN",
        "MİZAN - GT MUTABAKAT",
        "BİLANÇO MUTABAKAT",
        "YMM Bulgular",
    ):
        assert expected in wb.sheetnames


def test_monthly_mode_includes_gt_and_cost_reconciliation(tmp_path: Path) -> None:
    xlsx = tmp_path / "aylik.xlsx"
    out = tmp_path / "aylik_rapor.xlsx"
    rows = [
        {"Hesap Kodu": "600.01", "Hesap Adı": "SATIŞLAR", "Borç": 0, "Alacak": 50000},
        {"Hesap Kodu": "622.01", "Hesap Adı": "HİZMET MALİYETİ", "Borç": 30000, "Alacak": 0},
        {"Hesap Kodu": "740.01", "Hesap Adı": "HİZMET ÜRETİM", "Borç": 30000, "Alacak": 30000},
        {"Hesap Kodu": "741.01", "Hesap Adı": "HİZMET YANSITMA", "Borç": 30000, "Alacak": 30000},
    ]
    _write_dicts_xlsx(xlsx, rows)

    rc = main([str(xlsx), "--mode", "aylik", "--output", str(out), "--no-brief"])
    assert rc == 0
    wb = load_workbook(out)
    assert "GELİR TABLOSU" in wb.sheetnames
    assert "MİZAN - GT MUTABAKAT" in wb.sheetnames
    assert "YÖNETİCİ ÖZETİ & RASYOLAR" in wb.sheetnames


def test_alphanumeric_subcodes_luca_headers_and_turkish_entity_norm(tmp_path: Path) -> None:
    xlsx = tmp_path / "luca_alnum.xlsx"
    rows = [
        ["MİZAN", None, None, None, None, None, None],
        ["ÖRNEK A.Ş.", None, None, None, None, None, None],
        ["Dönem :", "01/01/2026-31/12/2026", None, None, None, None, None],
        ["Tarih Aralığı :", "01/01/2026-31/10/2026", None, None, None, None, None],
        [None, None, None, None, None, None, None],
        ["HESAP KODU", "HESAP ADI", " ", "BORÇ", "ALACAK", "BORÇ BAKİYESİ", "ALACAK BAKİYESİ"],
        ["120", "ALICILAR", None, 25000, 5000, 20000, None],
        ["120.01", "YURTİÇİ", None, 5000, 0, 5000, None],
        [
            "120.01.0001",
            "ALFA LOJİSTİK SANAYİ VE TİCARET LİMİTED ŞİRKETİ",
            "TL",
            5000,
            0,
            5000,
            None,
        ],
        ["120.01BETAUSD", "BETA DIŞ TİCARET USD", "USD", 10000, 5000, 5000, None],
        ["120.1111111111", "GAMA TARIM", None, 10000, 0, 10000, None],
        ["120.1111111111.TRY", "Gama TRY", "TL", 4000, 0, 4000, None],
        ["120.1111111111.USD", "Gama USD", "USD", 6000, 0, 6000, None],
        ["320", "SATICILAR", None, 0, 2000, None, 2000],
        ["320.01.0001", "ALFA LOJİSTİK SAN. TİC. LTD. ŞTİ.", "TL", 0, 2000, None, 2000],
        ["500", "SERMAYE", None, 0, 18000, None, 18000],
        ["500.01", "SERMAYE", "TL", 0, 18000, None, 18000],
    ]
    _write_rows_xlsx(xlsx, rows)

    mizan = read_mizan(xlsx)
    assert mizan.is_period_movement is False
    leaf_codes = {r.kod for r in mizan.leaf_rows}
    assert "120.01BETAUSD" in leaf_codes
    assert "120.1111111111.TRY" in leaf_codes
    assert "120.1111111111.USD" in leaf_codes
    assert "120.1111111111" not in leaf_codes
    assert "120.01" not in leaf_codes

    fin = compute_financials(mizan)
    assert fin.donen_varliklar == Decimal("20000.00")
    assert fin.bilanco_fark == Decimal("0.00")
    assert fin.ttk376 is not None

    findings = run_ymm_checks(mizan)
    assert not any(f.kategori in ("Mizan Dengesi", "Bakiye Dengesi") for f in findings)
    mahsup = [f for f in findings if f.kategori == "Karşılıklı Mahsup Adayı"]
    assert len(mahsup) == 1
    assert "ALFA LOJİSTİK" in mahsup[0].aciklama


def test_period_movement_mizan_with_unclosed_7xx_balances(tmp_path: Path) -> None:
    xlsx = tmp_path / "aylik_hareket.xlsx"
    out_auto = tmp_path / "aylik_auto.xlsx"
    out_explicit = tmp_path / "aylik_explicit.xlsx"
    rows = [
        ["AYLIK MİZAN", None, None, None, None, None, None],
        ["ÖRNEK LOJİSTİK A.Ş.", None, None, None, None, None, None],
        ["Dönem :", "01/01/2026-31/12/2026", None, None, None, None, None],
        ["Tarih Aralığı :", "01/11/2026-30/11/2026", None, None, None, None, None],
        [None, None, None, None, None, None, None],
        ["HESAP KODU", "HESAP ADI", " ", "BORÇ", "ALACAK", "BORÇ BAKİYESİ", "ALACAK BAKİYESİ"],
        ["102.01", "Banka TL", "TL", 1000, 3000, None, 2000],
        ["120.01", "Alıcı", "TL", 10000, 0, 10000, None],
        ["320.01", "Satıcı", "TL", 0, 2000, None, 2000],
        ["600.01", "Yurtiçi Satışlar", "TL", 0, 15000, None, 15000],
        ["740.01", "Hizmet Üretim Maliyeti", "TL", 8000, 0, 8000, None],
        ["770.01", "Genel Yönetim Gideri", "TL", 1000, 0, 1000, None],
        ["800.01", "Yönetim İzleme", "TL", 500, 500, None, None],
    ]
    _write_rows_xlsx(xlsx, rows)

    mizan = read_mizan(xlsx)
    assert mizan.is_period_movement is True
    assert mizan.tarih_araligi == "01/11/2026-30/11/2026"

    # Otomatik mod aylık başlığı görünce Bilanço/TTK 376 üretmez, yalnızca 6-8 inceler
    assert main([str(xlsx), "--output", str(out_auto), "--no-brief"]) == 0
    # --mode aylik da 1-8 tam mizanda aynı 6-8 analizini yapar
    assert main([str(xlsx), "--mode", "aylik", "--output", str(out_explicit), "--no-brief"]) == 0

    for out_path in (out_auto, out_explicit):
        wb = load_workbook(out_path)
        assert "GELİR TABLOSU" in wb.sheetnames
        assert "MİZAN - GT MUTABAKAT" in wb.sheetnames
        assert "7li Maliyet Dağılımı" in wb.sheetnames
        assert "YMM Bulgular" in wb.sheetnames
        assert "BİLANÇO" not in wb.sheetnames
        assert "BİLANÇO MUTABAKAT" not in wb.sheetnames

        sik_codes = [
            wb["ŞIK MİZAN"].cell(r, 2).value for r in range(4, wb["ŞIK MİZAN"].max_row + 1)
        ]
        assert sik_codes == ["600.01", "740.01", "770.01", "800.01"]

        ymm_codes = [
            wb["YMM Bulgular"].cell(r, 3).value for r in range(2, wb["YMM Bulgular"].max_row + 1)
        ]
        assert "102.01" not in ymm_codes
        assert "740/741" in ymm_codes
        assert "770/771" in ymm_codes


def test_explicit_aylik_mode_on_cumulative_1_to_8_mizan(tmp_path: Path) -> None:
    xlsx = tmp_path / "kumulatif_1_8.xlsx"
    out = tmp_path / "kumulatif_aylik.xlsx"
    _write_sample_mizan(xlsx)

    assert main([str(xlsx), "--mode", "aylik", "--output", str(out), "--no-brief"]) == 0
    wb = load_workbook(out)
    assert "BİLANÇO" not in wb.sheetnames
    assert "BİLANÇO MUTABAKAT" not in wb.sheetnames
    sik_codes = [wb["ŞIK MİZAN"].cell(r, 2).value for r in range(4, wb["ŞIK MİZAN"].max_row + 1)]
    assert all(str(c).startswith(("6", "7", "8")) for c in sik_codes)
    ymm_cats = [
        wb["YMM Bulgular"].cell(r, 2).value for r in range(2, wb["YMM Bulgular"].max_row + 1)
    ]
    assert "Kasa Adat Riski" not in ymm_cats
    assert "Karşılıklı Mahsup Adayı" not in ymm_cats


def test_default_output_prefixes_for_monthly_and_ytd(tmp_path: Path) -> None:
    aylik_xlsx = tmp_path / "rastgele_dosya_1.xlsx"
    ytd_xlsx = tmp_path / "rastgele_dosya_2.xlsx"

    aylik_rows = [
        ["MİZAN", " ", " ", " ", " ", " ", " "],
        ["ÖRNEK LOJİSTİK A.Ş.", " ", " ", " ", " ", " ", " "],
        ["Dönem :", "01/01/2026-31/12/2026", " ", " ", " ", " ", " "],
        ["Tarih Aralığı :", "01/11/2026-30/11/2026", " ", " ", " ", " ", " "],
        [None, None, None, None, None, None, None],
        ["HESAP KODU", "HESAP ADI", " ", "BORÇ", "ALACAK", "BORÇ BAKİYESİ", "ALACAK BAKİYESİ"],
        ["600.01", "Satışlar", "TL", 0, 10000, None, 10000],
        ["740.01", "Maliyet", "TL", 4000, 0, 4000, None],
    ]
    ytd_rows = [
        ["MİZAN", None, None, None, None, None, None],
        ["DENEME TAŞIMACILIK LTD. ŞTİ.", None, None, None, None, None, None],
        ["Dönem :", "01/01/2026-31/12/2026", None, None, None, None, None],
        ["Tarih Aralığı :", "01/01/2026-31/10/2026", None, None, None, None, None],
        [None, None, None, None, None, None, None],
        ["HESAP KODU", "HESAP ADI", " ", "BORÇ", "ALACAK", "BORÇ BAKİYESİ", "ALACAK BAKİYESİ"],
        ["100.01", "Kasa", "TL", 6000, 0, 6000, None],
        ["500.01", "Sermaye", "TL", 0, 6000, None, 6000],
    ]
    _write_rows_xlsx(aylik_xlsx, aylik_rows)
    _write_rows_xlsx(ytd_xlsx, ytd_rows)

    assert main([str(aylik_xlsx)]) == 0
    assert (tmp_path / "ABB_202611_ORNEK_LOJISTIK_A_S_Analiz.xlsx").is_file()
    assert (tmp_path / "ABB_202611_ORNEK_LOJISTIK_A_S_LLM_YMM_Ozet.md").is_file()

    assert main([str(ytd_xlsx)]) == 0
    assert (tmp_path / "YBB_202610_DENEME_TASIMACILIK_LTD_STI_Analiz.xlsx").is_file()
    assert (tmp_path / "YBB_202610_DENEME_TASIMACILIK_LTD_STI_LLM_YMM_Ozet.md").is_file()


def test_currency_aware_virman_and_mahsup_detection(tmp_path: Path) -> None:
    xlsx = tmp_path / "doviz_cari.xlsx"
    rows = [
        ["MİZAN", " ", " ", " ", " ", " ", " "],
        ["TEST A.Ş.", " ", " ", " ", " ", " ", " "],
        ["Dönem :", "01/01/2026-31/12/2026", " ", " ", " ", " ", " "],
        ["Tarih Aralığı :", "01/01/2026-31/10/2026", " ", " ", " ", " ", " "],
        [None, None, None, None, None, None, None],
        ["HESAP KODU", "HESAP ADI", " ", "BORÇ", "ALACAK", "BORÇ BAKİYESİ", "ALACAK BAKİYESİ"],
        # ALFA: 1 TL + 1 USD -> virman uyarısı olmamalı
        ["120.01.0001", "ALFA LOJİSTİK A.Ş.", "TL", 1000, 0, 1000, None],
        ["120.02.0001", "ALFA LOJİSTİK A.Ş.", "USD", 2000, 0, 2000, None],
        # ZETA: col3 ikisinde de 'TL' tanımlı -> sistem kur tanımı esas olduğu için uyarı vermeli
        ["120.4444444444.TRY", "Zeta Tarım TRY", "TL", 12000, 0, 12000, None],
        ["120.4444444444.USD", "Zeta Tarım USD", "TL", 5500, 0, 5500, None],
        # BETA: 2 USD hesap -> aynı döviz olduğu için uyarı vermeli
        ["120.01.0002", "BETA NAKLİYAT LTD. ŞTİ.", "USD", 3000, 0, 3000, None],
        ["120.02.0002", "BETA NAKLİYAT LTD. ŞTİ.", "USD", 4000, 0, 4000, None],
        # GAMA: 2 TRY hesap (120 + 320) -> aynı döviz olduğu için mahsup uyarısı vermeli
        ["120.01.0003", "GAMA LOJİSTİK A.Ş.", "TL", 500, 0, 500, None],
        ["320.01.0003", "GAMA LOJİSTİK A.Ş.", "TRY", 0, 700, None, 700],
        ["500.01", "SERMAYE", "TL", 0, 27300, None, 27300],
    ]
    _write_rows_xlsx(xlsx, rows)

    mizan = read_mizan(xlsx)
    findings = run_ymm_checks(mizan)
    multi = [
        f for f in findings if f.kategori in ("Çoklu Hesap Virman Adayı", "Karşılıklı Mahsup Adayı")
    ]
    descs = " | ".join(f.aciklama for f in multi)
    assert "ALFA" not in descs
    assert any("Zeta" in f.aciklama and "[TRY]" in f.aciklama for f in multi)
    assert any("BETA" in f.aciklama and "[USD]" in f.aciklama for f in multi)
    assert any("GAMA" in f.aciklama and "[TRY]" in f.aciklama for f in multi)


def test_entity_matching_136_vkn_case_insensitive_and_per_account_balances(tmp_path: Path) -> None:
    xlsx = tmp_path / "cari_detay.xlsx"
    rows = [
        ["MİZAN", " ", " ", " ", " ", " ", " "],
        ["TEST A.Ş.", " ", " ", " ", " ", " ", " "],
        ["Dönem :", "01/01/2026-31/12/2026", " ", " ", " ", " ", " "],
        ["Tarih Aralığı :", "01/01/2026-31/10/2026", " ", " ", " ", " ", " "],
        [None, None, None, None, None, None, None],
        ["HESAP KODU", "HESAP ADI", " ", "BORÇ", "ALACAK", "BORÇ BAKİYESİ", "ALACAK BAKİYESİ"],
        # 120 sıfır bakiyeli, 320 açık -> 120 uyarıya girmemeli
        ["120.2222222222", "DELTA LOJİSTİK ANONİM ŞİRKETİ", "TL", 1000, 1000, None, None],
        ["320.2222222222", "DELTA LOJİSTİK ANONİM ŞİRKETİ", "TL", 0, 382000, None, 382000],
        # Delta Lojistik A.Ş. (136 açık + 320 açık -> case-insensitive + 136 eşleşmeli)
        ["136.90.0001", "Delta Lojistik A.Ş.", "TL", 50000, 0, 50000, None],
        # VKN eşleşmesi: NAKLİYE vs NAK. kısaltma farkına rağmen eşleşmeli
        ["120.3333333333", "EPSİLON LİMAN HİZMETLERİ NAKLİYE LTD. ŞTİ.", "TL", 700, 0, 700, None],
        ["320.3333333333", "EPSİLON LİMAN HİZMETLERİ NAK. LTD. ŞTİ.", "TL", 0, 200, None, 200],
        ["500.01", "SERMAYE", "TL", 331500, 0, 331500, None],
    ]
    _write_rows_xlsx(xlsx, rows)

    mizan = read_mizan(xlsx)
    findings = run_ymm_checks(mizan)
    multi = [
        f for f in findings if f.kategori in ("Çoklu Hesap Virman Adayı", "Karşılıklı Mahsup Adayı")
    ]

    delta = [f for f in multi if "Delta" in f.aciklama or "DELTA" in f.aciklama]
    assert len(delta) == 1
    assert "120.2222222222" not in delta[0].hesap_kodu
    assert "136.90.0001: 50,000.00 (B)" in delta[0].aciklama
    assert "320.2222222222: 382,000.00 (A)" in delta[0].aciklama
    assert delta[0].tutar == Decimal("-332000.00")

    eps = [f for f in multi if "EPSİLON" in f.aciklama]
    assert len(eps) == 1
    assert "120.3333333333: 700.00 (B)" in eps[0].aciklama
    assert "320.3333333333: 200.00 (A)" in eps[0].aciklama
    assert eps[0].tutar == Decimal("500.00")


def test_ortaklar_cari_offset_kvk12_fuzzy_and_kasa_500k(tmp_path: Path, monkeypatch) -> None:
    xlsx = tmp_path / "kvk12_fuzzy.xlsx"
    rows = [
        ["MİZAN", " ", " ", " ", " ", " ", " "],
        ["TEST HOLDİNG A.Ş.", " ", " ", " ", " ", " ", " "],
        ["Dönem :", "01/01/2026-31/12/2026", " ", " ", " ", " ", " "],
        ["Tarih Aralığı :", "01/01/2026-31/10/2026", " ", " ", " ", " ", " "],
        [None, None, None, None, None, None, None],
        ["HESAP KODU", "HESAP ADI", " ", "BORÇ", "ALACAK", "BORÇ BAKİYESİ", "ALACAK BAKİYESİ"],
        # Kasa 450k -> yeni 500k varsayılan eşiğin altında (uyarı vermemeli)
        ["100.01", "MERKEZ KASA", "TL", 450000, 0, 450000, None],
        ["102.01", "BANKALAR", "TL", 2000000, 0, 2000000, None],
        # Benzer Cari (>=90%): Yılmaz Nakliyat vs Yilmaz Nakliyat A.S. (yazım farkı)
        ["120.01.001", "YILMAZ NAKLİYAT LOJİSTİK A.Ş.", "TL", 150000, 0, 150000, None],
        ["320.01.099", "YILMAZ NAKLİYAT LOJISTK A.Ş.", "TL", 0, 80000, None, 80000],
        # Sadece soyad ortak (Meriç Çiçek vs Ömer Çiçek) -> eşleşmemeli
        ["196.01.001", "Meriç Çiçek", "TL", 0, 5000, None, 5000],
        ["320.01.088", "ÖMER ÇİÇEK", "TL", 0, 20000, None, 20000],
        # Ortaklar Cari: 131+231 = 500k, 331+431 = 2.0M -> mahsup sonrası 1.5M > 3x(300k)=900k
        ["131.01.001", "ORTAK AHMET BEY", "TL", 300000, 0, 300000, None],
        ["231.01.001", "ORTAK AHMET BEY UZUN VADE", "TL", 200000, 0, 200000, None],
        ["331.01.001", "ORTAK AHMET BEY", "TL", 0, 1100000, None, 1100000],
        ["431.01.001", "ORTAKLARA BORÇLAR UZUN VADE", "TL", 0, 900000, None, 900000],
        ["500.01", "SERMAYE", "TL", 0, 300000, None, 300000],
        ["600.01", "SATIŞLAR", "TL", 0, 1500000, None, 1500000],
        ["622.01", "MALİYET", "TL", 805000, 0, 805000, None],
    ]
    _write_rows_xlsx(xlsx, rows)

    mizan = read_mizan(xlsx)
    fin = compute_financials(mizan)
    assert fin.ttk376 is not None
    assert fin.ttk376.kayip_orani_yuzde == Decimal("0.00")

    findings = run_ymm_checks(mizan)
    cats = {f.kategori for f in findings}
    assert "Kasa Adat Riski" not in cats
    assert "Ortaklar Cari Mahsup" in cats
    assert "Örtülü Sermaye Riski (KVK m.12)" in cats

    kvk = [f for f in findings if f.kategori == "Örtülü Sermaye Riski (KVK m.12)"][0]
    assert kvk.seviye == "KRITIK"
    assert kvk.tutar == Decimal("600000.00")  # 1.5M net - 900k (3x 300k)

    fuzzy = [f for f in findings if f.kategori == "Olası Cari Eşleşme (Onay Gerekli)"]
    assert len(fuzzy) == 1
    assert "YILMAZ NAKLİYAT" in fuzzy[0].aciklama
    assert "Kullanıcı Onayı Gerekli" in fuzzy[0].aciklama
    assert "Meriç" not in fuzzy[0].aciklama

    # --yorum CLI testi (sahte Ollama yanıtıyla)
    monkeypatch.setattr(
        "mizan_analiz.cli.generate_llm_yorum",
        lambda *_a, **_k: "1) KVK m.12 riski var.\n2) Yılmaz Nakliyat onayı gerekli.",
    )
    out_xlsx = tmp_path / "out_yorum.xlsx"
    assert main([str(xlsx), "-o", str(out_xlsx), "--yorum"]) == 0
    brief_md = (tmp_path / "YBB_202610_TEST_HOLDING_A_S_LLM_YMM_Ozet.md").read_text(
        encoding="utf-8"
    )
    assert "Yerel LLM YMM Risk Yorumu (gemma4:e4b)" in brief_md
    assert "KVK m.12 riski var" in brief_md


def test_read_mizan_csv_cp1254_and_rejects_xls(tmp_path: Path) -> None:
    csv_path = tmp_path / "mizan_cp1254.csv"
    csv_path.write_bytes(
        (
            "Hesap Kodu;Hesap Adı;Borç;Alacak\n"
            "100.01;MERKEZ KASA;1000,00;0,00\n"
            "500.01;SERMAYE;0,00;1000,00\n"
        ).encode("cp1254")
    )
    mizan = read_mizan(csv_path)
    assert len(mizan.leaf_rows) == 2
    assert mizan.leaf_rows[0].borc == Decimal("1000.00")

    xls_path = tmp_path / "eski.xls"
    xls_path.write_bytes(b"dummy")
    with pytest.raises(ValueError, match=r"\.xls.*\.xlsx"):
        read_mizan(xls_path)
