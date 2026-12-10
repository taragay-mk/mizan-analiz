"""Mizan okuyucu, YMM kusur tespiti, Bilanço/GT/Mutabakat ve aylık iç kontrol testleri."""

from __future__ import annotations

from decimal import Decimal
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook

from mizan_analiz.cli import main
from mizan_analiz.financials import compute_financials
from mizan_analiz.reader import read_mizan
from mizan_analiz.ymm import run_ymm_checks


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
    pd.DataFrame(rows).to_excel(path, index=False)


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
    brief = tmp_path / "mizan_LLM_YMM_Ozet.md"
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
    pd.DataFrame(rows).to_excel(xlsx, index=False)

    rc = main([str(xlsx), "--mode", "aylik", "--output", str(out), "--no-brief"])
    assert rc == 0
    wb = load_workbook(out)
    assert "GELİR TABLOSU" in wb.sheetnames
    assert "MİZAN - GT MUTABAKAT" in wb.sheetnames
    assert "YÖNETİCİ ÖZETİ & RASYOLAR" in wb.sheetnames
