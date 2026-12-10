# mizan-analiz

Luca MMP veya standart TDHP mizan dosyalarını (`.xlsx`, `.xls`, `.csv`) tamamen **çevrimdışı** ve `Decimal` hassasiyetiyle analiz eden CLI aracı.

### 3 Aşamalı Analiz Mimarisi
1. **YMM Analitik Kusur Tespiti (`ymm`):** Yorum yapmaz; yalnızca deterministik kusurları yakalar:
   - Mizan borç/alacak ve bakiye denkliği
   - Ters bakiye kontrolleri (düzenleyici `-` hesaplar dikkate alınarak)
   - Aynı kişi/kuruluşun birden fazla hesapta açık bakiye vermesi (`120/159/196/320/335/336/340` mahsup/virman adayları)
   - Kasa (`100`) ve Ortaklar Cari (`131/331`) adat/risk uyarıları
   - 7/A yansıtma mutabakatı (`740-741-622`, `770-771-632`, `780-781-660/661`)
2. **Kümülatif Mali Tablolar (`kumulatif`):** Resmi Bilanço (ara dönem 6'lı net kâr/zararı dahil Aktif=Pasif), Gelir Tablosu ve **TTK 376** sermaye kaybı / borca batıklık analizi.
3. **Aylık 6-7 Analizi (`aylik`):** Sadece 6 ve 7 no'lu hesapları içeren aylık mizanlarda Gelir Tablosu, maliyet merkezi dağılımı ve KKEG (`689/950`) özeti.
4. **Token-Dostu LLM YMM Özeti (`*_LLM_YMM_Ozet.md`):** Ham mizanı LLM'e yüklemek yerine yalnızca KPI'ları, TTK 376 durumunu ve tespit edilen analitik kusurları içeren kısa bir Markdown brifingi üretir; böylece LLM sadece YMM yorumu için çok düşük token maliyetiyle kullanılır.

---

## Kurulum

### Linux (CachyOS / Arch)
```bash
sudo pacman -S git uv
uv tool install git+https://github.com/taragay-mk/mizan-analiz.git
```

### Windows 11 (PowerShell)
```powershell
winget install --id=Git.Git -e
winget install --id=astral-sh.uv -e
uv tool install git+https://github.com/taragay-mk/mizan-analiz.git
```

---

## Kullanım

```bash
# Otomatik mod (tam mizan ise: YMM -> Kümülatif -> Aylık; sadece 6-7 ise: YMM -> Aylık)
mizan-analiz mizan_2026Q3.xlsx

# Sadece YMM analitik kusur taraması + LLM brifingi
mizan-analiz mizan_2026Q3.xlsx --mode ymm

# Sadece Kümülatif (Bilanço + Gelir Tablosu + TTK 376)
mizan-analiz mizan_2026Q3.xlsx --mode kumulatif

# Sadece Aylık 6-7 Analizi
mizan-analiz aylik_6_7_mizan.xlsx --mode aylik

# Özel kasa adat uyarı eşiği ve çıktı yolu
mizan-analiz mizan.xlsx --kasa-esik 100000 --output ./Rapor_2026Q3.xlsx
```

---

## Geliştirme & Yerel Kontroller

```bash
uv sync --dev
uv run ruff format src tests
uv run ruff check src tests
uv run ruff format --check src tests
uv run pytest -v
```

## Lisans

MIT
