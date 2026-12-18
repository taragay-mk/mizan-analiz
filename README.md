# mizan-analiz

Luca MMP veya standart TDHP mizan dosyalarını (`.xlsx`, `.xls`, `.csv`) tamamen **çevrimdışı** ve `Decimal` hassasiyetiyle analiz eden CLI aracı.

### 3 Aşamalı Analiz Mimarisi
1. **YMM Analitik Kusur Tespiti (`ymm`):** Yorum yapmaz; yalnızca deterministik kusurları yakalar:
   - Mizan borç/alacak ve bakiye denkliği
   - Ters bakiye kontrolleri (düzenleyici `-` hesaplar dikkate alınarak)
   - Aynı kişi/kuruluşun birden fazla hesapta açık bakiye vermesi (`120/131/136/159/196/231/236/320/331/335/336/340/431/436` mahsup/virman adayları; `>=%90` benzerlikteki olası eşleşmeler kullanıcı onayı için `UYARI` olarak listelenir)
   - Kasa (`100`, varsayılan eşik `500.000 TL`) ve Ortaklar Cari (`131+231` / `331+431` mahsup + kümülatif mizanda **KVK m.12** `3x` özkaynak örtülü sermaye riski)
   - 7/A yansıtma mutabakatı (`740-741-622`, `770-771-632`, `780-781-660/661`)
2. **Kümülatif Mali Tablolar (`kumulatif`):** Resmi Bilanço (ara dönem 6'lı net kâr/zararı dahil Aktif=Pasif), Gelir Tablosu ve **TTK 376** sermaye kaybı / borca batıklık analizi.
3. **Aylık 6–8 Analizi (`aylik`):** `--mode aylik` ile veya mizan başlığından aylık olduğu otomatik algılandığında (mizan `1–8` olsa dahi) yalnızca `6–8` arası hesapları inceler; Gelir Tablosu, GT mutabakatı, 7'li maliyet dağılımı ve Gelir Tablosu odaklı YMM bulgularını üretir (Bilanço/TTK 376 çalıştırılmaz).
4. **Çıktı Adlandırma & LLM YMM Özeti:** `-o` verilmediğinde çıktı dosya adları kaynak dosya adı yerine mizan başlığından alınan Türkçe karaktersiz dönem ve şirket adıyla oluşturulur (aylık/MTD: `ABB_YYYYMM_Sirket_Adi_Analiz.xlsx`, kümülatif/YTD: `YBB_YYYYMM_Sirket_Adi_Analiz.xlsx`). Ayrıca ham mizanı LLM'e yüklemek yerine yalnızca KPI'ları, TTK 376 durumunu ve analitik bulguları içeren kısa bir Markdown brifingi (`*_LLM_YMM_Ozet.md`) üretir.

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
# Otomatik mod (kümülatif tam mizanda: hepsi; aylık başlıkta veya 6-8 mizanda: aylık)
mizan-analiz mizan_2026Q3.xlsx

# Sadece YMM analitik kusur taraması + LLM brifingi
mizan-analiz mizan_2026Q3.xlsx --mode ymm

# Sadece Kümülatif (Bilanço + Gelir Tablosu + TTK 376)
mizan-analiz mizan_2026Q3.xlsx --mode kumulatif

# Aylık 6-8 (Gelir Tablosu) Analizi (1-8 tam mizan verilse bile yalnızca 6-8 incelenir)
mizan-analiz aylik_mizan.xlsx --mode aylik

# Özel kasa adat uyarı eşiği ve çıktı yolu
mizan-analiz mizan.xlsx --kasa-esik 500000 --output ./Rapor_2026Q3.xlsx

# Yerel Ollama (gemma4:e4b) ile YMM risk yorumunu Markdown brifingine ekleme
mizan-analiz mizan.xlsx --yorum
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
