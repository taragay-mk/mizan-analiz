"""Deterministik YMM analitik kusur tarama motoru (yorum yapmaz, bulgu üretir)."""

from __future__ import annotations

import re
from collections import defaultdict
from dataclasses import dataclass
from decimal import Decimal

from mizan_analiz.reader import ZERO, MizanData, MizanRow, tr_lower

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
CARI_GRUPLAR = {
    "120",
    "131",
    "136",
    "159",
    "196",
    "231",
    "236",
    "320",
    "331",
    "335",
    "336",
    "340",
    "431",
    "436",
}
VKN_IN_CODE_RE = re.compile(r"(?:^|[.\-/A-Za-z])(\d{10,11})(?:$|[.\-/A-Za-z])")

COMPANY_NOISE_TOKENS = {
    "a",
    "s",
    "as",
    "tas",
    "ltd",
    "sti",
    "ltdsti",
    "san",
    "tic",
    "ve",
    "ins",
    "loj",
    "tur",
    "hiz",
    "limited",
    "sirket",
    "sirketi",
    "anonim",
    "sanayi",
    "ticaret",
    "tl",
    "try",
    "usd",
    "eur",
    "euro",
    "gbp",
    "chf",
}

YANSITMA_PAIRS: tuple[tuple[str, str, str], ...] = (
    ("710", "711", "151/620"),
    ("720", "721", "151/620"),
    ("730", "731", "151/620"),
    ("740", "741", "622"),
    ("750", "751", "630"),
    ("760", "761", "631"),
    ("770", "771", "632"),
    ("780", "781", "660"),
)


@dataclass(frozen=True, slots=True)
class AuditFinding:
    seviye: str  # KRITIK | UYARI | BILGI
    kategori: str
    hesap_kodu: str
    aciklama: str
    tutar: Decimal


def _norm_entity(name: str) -> str:
    folded = (
        tr_lower(name)
        .replace("ç", "c")
        .replace("ğ", "g")
        .replace("ı", "i")
        .replace("ö", "o")
        .replace("ş", "s")
        .replace("ü", "u")
    )
    cleaned = re.sub(r"[^a-z0-9 ]+", " ", folded)
    tokens = [t for t in cleaned.split() if t not in COMPANY_NOISE_TOKENS]
    return " ".join(tokens)


def _extract_vkn(kod: str) -> str:
    m = VKN_IN_CODE_RE.search(kod)
    return m.group(1) if m else ""


def _group_cari_entities(rows: list[MizanRow]) -> list[tuple[str, list[MizanRow]]]:
    """Aynı döviz cinsindeki cari hesapları normalize edilmiş ünvan ve VKN/TCKN ile gruplar."""
    if not rows:
        return []
    parent = list(range(len(rows)))

    def find(x: int) -> int:
        while parent[x] != x:
            parent[x] = parent[parent[x]]
            x = parent[x]
        return x

    def union(a: int, b: int) -> None:
        ra, rb = find(a), find(b)
        if ra != rb:
            parent[rb] = ra

    by_name: dict[tuple[str, str], int] = {}
    by_vkn: dict[tuple[str, str], int] = {}
    for idx, r in enumerate(rows):
        key = _norm_entity(r.ad)
        if len(key) >= 4:
            nk = (key, r.doviz)
            if nk in by_name:
                union(by_name[nk], idx)
            else:
                by_name[nk] = idx
        vkn = _extract_vkn(r.kod)
        if vkn:
            vk = (vkn, r.doviz)
            if vk in by_vkn:
                union(by_vkn[vk], idx)
            else:
                by_vkn[vk] = idx

    groups: dict[int, list[MizanRow]] = defaultdict(list)
    for idx, r in enumerate(rows):
        groups[find(idx)].append(r)

    result: list[tuple[str, list[MizanRow]]] = []
    for grp_rows in groups.values():
        if len(grp_rows) >= 2:
            result.append((grp_rows[0].ad, grp_rows))
    result.sort(key=lambda item: (_norm_entity(item[0]), item[1][0].doviz))
    return result


def _format_row_balance(r: MizanRow) -> str:
    if r.borc_bakiye > ZERO and r.alacak_bakiye > ZERO:
        return f"{r.borc_bakiye:,.2f} (B) / {r.alacak_bakiye:,.2f} (A)"
    if r.borc_bakiye > ZERO:
        return f"{r.borc_bakiye:,.2f} (B)"
    return f"{r.alacak_bakiye:,.2f} (A)"


def run_ymm_checks(
    mizan: MizanData,
    kasa_esik: Decimal = Decimal("50000.00"),
    *,
    income_only: bool = False,
) -> list[AuditFinding]:
    """Mizan üzerinde deterministik YMM analitik kontrollerini çalıştırır."""
    findings: list[AuditFinding] = []
    leaves = mizan.leaf_rows

    if income_only:
        detay = f" ({mizan.tarih_araligi})" if mizan.tarih_araligi else ""
        findings.append(
            AuditFinding(
                "BILGI",
                "Aylık Kapsam",
                "GENEL",
                f"Aylık analiz{detay}: yalnızca 6–8 Gelir Tablosu/maliyet hesapları incelendi",
                ZERO,
            )
        )
    elif mizan.is_period_movement:
        findings.append(
            AuditFinding(
                "BILGI",
                "Dönem Kapsamı",
                "GENEL",
                f"Aylık hareket mizanı ({mizan.tarih_araligi}); devir bakiyeleri hariçtir",
                ZERO,
            )
        )

    if not income_only:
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
        if not income_only and r.sinif in ("1", "2"):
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
                if mizan.is_period_movement and ana in ("100", "102"):
                    seviye = "BILGI"
                    not_ek = "Dönem içi net alacak hareketi — kümülatif bakiye kontrol edilmeli"
                else:
                    seviye = "KRITIK" if ana in ("100", "102") else "UYARI"
                    not_ek = "Aktif hesap alacak bakiyeli"
                findings.append(
                    AuditFinding(
                        seviye,
                        "Ters Bakiye",
                        r.kod,
                        f"{r.ad} ({not_ek})",
                        r.alacak_bakiye,
                    )
                )
        elif not income_only and r.sinif in ("3", "4", "5"):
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

    if not income_only:
        # 3. Aynı Kişi/Kuruluş + Aynı Döviz Cinsi Çoklu Bakiye / Mahsup Tespiti
        cari_rows = [
            r
            for r in leaves
            if r.ana_hesap in CARI_GRUPLAR and (r.borc_bakiye > ZERO or r.alacak_bakiye > ZERO)
        ]
        for entity_name, rows in _group_cari_entities(cari_rows):
            has_borc = any(r.borc_bakiye > ZERO for r in rows)
            has_alacak = any(r.alacak_bakiye > ZERO for r in rows)
            kodlar = "\n".join(r.kod for r in rows)
            toplam = sum((r.borc_bakiye + r.alacak_bakiye for r in rows), ZERO)
            tur = (
                "Karşılıklı Mahsup Adayı"
                if (has_borc and has_alacak)
                else "Çoklu Hesap Virman Adayı"
            )
            doviz = rows[0].doviz
            doviz_not = f" [{doviz}]" if doviz else ""
            detaylar = "\n".join(f"• {r.kod}: {_format_row_balance(r)}" for r in rows)
            findings.append(
                AuditFinding(
                    "UYARI",
                    tur,
                    kodlar,
                    f"{entity_name}{doviz_not}\n{detaylar}",
                    toplam,
                )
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
    for gider, yans, gt in YANSITMA_PAIRS:
        g_top = sum((r.borc_bakiye - r.alacak_bakiye for r in leaves if r.ana_hesap == gider), ZERO)
        y_top = sum((r.alacak_bakiye - r.borc_bakiye for r in leaves if r.ana_hesap == yans), ZERO)
        fark = abs(g_top - y_top)
        if fark > Decimal("0.01"):
            findings.append(
                AuditFinding(
                    "UYARI",
                    "Yansıtma Farkı",
                    f"{gider}/{yans}",
                    f"{gider} ({g_top:,.2f}) != {yans} ({y_top:,.2f}) yansıtma farkı (GT: {gt})",
                    fark,
                )
            )

    return findings
