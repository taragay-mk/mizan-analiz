"""Deterministik YMM analitik kusur tarama motoru (yorum yapmaz, bulgu üretir)."""

from __future__ import annotations

import re
from collections import defaultdict
from dataclasses import dataclass
from decimal import Decimal

from mizan_analiz.reader import ZERO, MizanData, MizanRow

# Düzenleyici (-) hesaplar: normal karakterleri ana sınıfın tersidir.
AKTIF_DUZENLEYICI = {
    "103",
    "119",
    "122",
    "124",
    "129",
    "137",
    "139",
    "158",
    "199",
    "222",
    "224",
    "229",
    "237",
    "239",
    "241",
    "244",
    "247",
    "249",
    "257",
    "268",
    "278",
    "298",
    "299",
}
PASIF_DUZENLEYICI = {
    "302",
    "308",
    "322",
    "337",
    "371",
    "402",
    "408",
    "422",
    "437",
    "501",
    "503",
    "580",
    "591",
}
GELIR_GIDER_BORC = {
    "610",
    "611",
    "612",
    "620",
    "621",
    "622",
    "623",
    "630",
    "631",
    "632",
    "653",
    "654",
    "655",
    "656",
    "657",
    "658",
    "659",
    "660",
    "661",
    "680",
    "681",
    "689",
    "691",
}
GELIR_ALACAK = {
    "600",
    "601",
    "602",
    "640",
    "641",
    "642",
    "643",
    "644",
    "645",
    "646",
    "647",
    "649",
    "671",
    "679",
}
CARI_GRUPLAR = {"120", "159", "196", "320", "335", "336", "340"}

COMPANY_NOISE_RE = re.compile(
    r"\b(a\.?s\.?|a\.?ş\.?|ltd\.?|şti\.?|sti\.?|san\.?|tic\.?|ve|inş\.?|ins\.?|loj\.?|tur\.?|hiz\.?)\b",
    re.IGNORECASE,
)


@dataclass(frozen=True, slots=True)
class AuditFinding:
    seviye: str  # KRITIK | UYARI | BILGI
    kategori: str
    hesap_kodu: str
    aciklama: str
    tutar: Decimal


def _norm_entity(name: str) -> str:
    cleaned = COMPANY_NOISE_RE.sub(" ", name.lower())
    cleaned = re.sub(r"[^a-zçğıöşü0-9 ]+", " ", cleaned)
    return re.sub(r"\s+", " ", cleaned).strip()


def run_ymm_checks(
    mizan: MizanData, kasa_esik: Decimal = Decimal("50000.00")
) -> list[AuditFinding]:
    """Mizan üzerinde tüm deterministik YMM analitik kontrollerini çalıştırır."""
    findings: list[AuditFinding] = []
    leaves = mizan.leaf_rows

    # 1. Mizan Denge Kontrolü
    top_borc = sum((r.borc for r in leaves), ZERO)
    top_alacak = sum((r.alacak for r in leaves), ZERO)
    if abs(top_borc - top_alacak) > Decimal("0.01"):
        findings.append(
            AuditFinding(
                "KRITIK",
                "Mizan Dengesi",
                "GENEL",
                f"Borç ({top_borc:,.2f}) != Alacak ({top_alacak:,.2f})",
                abs(top_borc - top_alacak),
            )
        )

    top_bb = sum((r.borc_bakiye for r in leaves), ZERO)
    top_ab = sum((r.alacak_bakiye for r in leaves), ZERO)
    if abs(top_bb - top_ab) > Decimal("0.01"):
        findings.append(
            AuditFinding(
                "KRITIK",
                "Bakiye Dengesi",
                "GENEL",
                f"Borç Bakiye ({top_bb:,.2f}) != Alacak Bakiye ({top_ab:,.2f})",
                abs(top_bb - top_ab),
            )
        )

    # 2. Ters Bakiye Kontrolü
    for r in leaves:
        if r.borc_bakiye == ZERO and r.alacak_bakiye == ZERO:
            continue
        ana = r.ana_hesap
        if r.sinif in ("1", "2"):
            if ana in AKTIF_DUZENLEYICI and r.borc_bakiye > ZERO:
                findings.append(
                    AuditFinding(
                        "UYARI",
                        "Ters Bakiye",
                        r.kod,
                        f"{r.ad} (Düzenleyici aktif borç bakiyeli)",
                        r.borc_bakiye,
                    )
                )
            elif ana not in AKTIF_DUZENLEYICI and r.alacak_bakiye > ZERO:
                findings.append(
                    AuditFinding(
                        "KRITIK" if ana in ("100", "102") else "UYARI",
                        "Ters Bakiye",
                        r.kod,
                        f"{r.ad} (Aktif hesap alacak bakiyeli)",
                        r.alacak_bakiye,
                    )
                )
        elif r.sinif in ("3", "4", "5"):
            if ana in PASIF_DUZENLEYICI and r.alacak_bakiye > ZERO:
                findings.append(
                    AuditFinding(
                        "UYARI",
                        "Ters Bakiye",
                        r.kod,
                        f"{r.ad} (Düzenleyici pasif alacak bakiyeli)",
                        r.alacak_bakiye,
                    )
                )
            elif ana not in PASIF_DUZENLEYICI and r.borc_bakiye > ZERO:
                findings.append(
                    AuditFinding(
                        "UYARI",
                        "Ters Bakiye",
                        r.kod,
                        f"{r.ad} (Pasif hesap borç bakiyeli)",
                        r.borc_bakiye,
                    )
                )
        elif ana in GELIR_ALACAK and r.borc_bakiye > ZERO:
            findings.append(
                AuditFinding(
                    "UYARI",
                    "Ters Bakiye",
                    r.kod,
                    f"{r.ad} (Gelir hesabı borç bakiyeli)",
                    r.borc_bakiye,
                )
            )
        elif ana in GELIR_GIDER_BORC and r.alacak_bakiye > ZERO:
            findings.append(
                AuditFinding(
                    "UYARI",
                    "Ters Bakiye",
                    r.kod,
                    f"{r.ad} (Gider/Maliyet hesabı alacak bakiyeli)",
                    r.alacak_bakiye,
                )
            )

    # 3. Aynı Kişi/Kuruluş Çoklu Bakiye / Mahsup Tespiti
    by_entity: dict[str, list[MizanRow]] = defaultdict(list)
    for r in leaves:
        if r.ana_hesap in CARI_GRUPLAR and (r.borc_bakiye > ZERO or r.alacak_bakiye > ZERO):
            key = _norm_entity(r.ad)
            if len(key) >= 4:
                by_entity[key].append(r)

    for entity_key, rows in sorted(by_entity.items()):
        if len(rows) < 2:
            continue
        has_borc = any(r.borc_bakiye > ZERO for r in rows)
        has_alacak = any(r.alacak_bakiye > ZERO for r in rows)
        kodlar = ", ".join(r.kod for r in rows)
        toplam = sum((r.borc_bakiye + r.alacak_bakiye for r in rows), ZERO)
        tur = "Karşılıklı Mahsup Adayı" if (has_borc and has_alacak) else "Çoklu Hesap Virman Adayı"
        findings.append(
            AuditFinding("UYARI", tur, kodlar, f"Aynı kişi/kuruluş ({entity_key.upper()})", toplam)
        )

    # 4. Kasa ve Ortaklar Cari Riski
    kasa_bakiye = sum((r.borc_bakiye for r in leaves if r.ana_hesap == "100"), ZERO)
    if kasa_bakiye >= kasa_esik:
        findings.append(
            AuditFinding(
                "UYARI",
                "Kasa Adat Riski",
                "100",
                f"Kasa bakiyesi eşik ({kasa_esik:,.2f}) üzerinde",
                kasa_bakiye,
            )
        )
    for ortak_kod, acik in (
        ("131", "Ortaklardan Alacaklar adat riski"),
        ("331", "Ortaklara Borçlar örtülü sermaye kontrolü"),
    ):
        tutar = sum(
            (r.borc_bakiye + r.alacak_bakiye for r in leaves if r.ana_hesap == ortak_kod), ZERO
        )
        if tutar > ZERO:
            findings.append(AuditFinding("BILGI", "Ortaklar Cari", ortak_kod, acik, tutar))

    # 5. 7/A Yansıtma Mutabakatı
    for gider, yans, gt in (("740", "741", "622"), ("770", "771", "632"), ("780", "781", "660")):
        g_top = sum((r.borc_bakiye - r.alacak_bakiye for r in leaves if r.ana_hesap == gider), ZERO)
        y_top = sum((r.alacak_bakiye - r.borc_bakiye for r in leaves if r.ana_hesap == yans), ZERO)
        fark = abs(g_top - y_top)
        if fark > Decimal("0.01"):
            findings.append(
                AuditFinding(
                    "UYARI",
                    "Yansıtma Farkı",
                    f"{gider}/{yans}",
                    f"{gider} ({g_top:,.2f}) ile {yans} ({y_top:,.2f}) yansıtması denk değil (GT: {gt})",
                    fark,
                )
            )

    return findings
