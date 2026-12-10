"""Mizan okuyucu, YMM kusur tespiti, Bilanço/TTK376 ve LLM brifing testleri."""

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
        {
            "Hesap Kodu": "632.01",
            "Hesap Adı": "GENEL YÖNETİM GİDERLERİ",
            "Borç": 10000,
            "Alacak": 0,
        },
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
    assert fin.bilanco_fark == Decimal("0.00")
    assert fin.ttk376 is not None
    assert "SAĞLIKLI" in fin.ttk376.durum


def test_cli_generates_excel_and_llm_brief(tmp_path: Path) -> None:
    xlsx = tmp_path / "mizan.xlsx"
    out = tmp_path / "rapor.xlsx"
    _write_sample_mizan(xlsx)

    rc = main([str(xlsx), "--output", str(out)])
    assert rc == 0
    assert out.is_file()
    brief = tmp_path / "mizan_LLM_YMM_Ozet.md"
    assert brief.is_file()
    assert "YMM Analitik Özet Brifingi" in brief.read_text(encoding="utf-8")

    wb = load_workbook(out)
    assert "YMM Bulgular" in wb.sheetnames
    assert "Bilanço & TTK376" in wb.sheetnames
    assert "Gelir Tablosu" in wb.sheetnames
