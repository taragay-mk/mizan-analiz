"""Kümülatif Bilanço, Gelir Tablosu, TTK 376, Rasyolar ve Fail-Fast Mutabakat."""

from __future__ import annotations

from collections import defaultdict
from dataclasses import dataclass
from decimal import Decimal

from mizan_analiz.reader import ZERO, MizanData

TWO_PLACES = Decimal("0.01")

YANSITMA_TO_GT: tuple[tuple[str, str, str, str], ...] = (
    ("710", "711", "620", "Satılan Mamuller Maliyeti (710/711 Yansıtılmamış)"),
    ("720", "721", "620", "Satılan Mamuller Maliyeti (720/721 Yansıtılmamış)"),
    ("730", "731", "620", "Satılan Mamuller Maliyeti (730/731 Yansıtılmamış)"),
    ("740", "741", "622", "Satılan Hizmet Maliyeti (740/741 Yansıtılmamış)"),
    ("750", "751", "630", "Ar-Ge Giderleri (750/751 Yansıtılmamış)"),
    ("760", "761", "631", "Pazarlama Satış ve Dağıtım Giderleri (760/761 Yansıtılmamış)"),
    ("770", "771", "632", "Genel Yönetim Giderleri (770/771 Yansıtılmamış)"),
    ("780", "781", "660", "Finansman Giderleri (780/781 Yansıtılmamış)"),
)
KNOWN_7_ACCOUNTS = {code for gider, yans, _, _ in YANSITMA_TO_GT for code in (gider, yans)}


class ReconciliationError(ValueError):
    """Mizan ile üretilen finansal tablolar arasında kuruş farkı tespit edildiğinde fırlar."""


@dataclass(frozen=True, slots=True)
class Account3Summary:
    kod: str
    ad: str
    borc: Decimal
    alacak: Decimal
    borc_bakiye: Decimal
    alacak_bakiye: Decimal

    @property
    def net_bakiye(self) -> Decimal:
        """Borç bakiye (+), Alacak bakiye (-)."""
        return self.borc_bakiye - self.alacak_bakiye

    @property
    def gt_net(self) -> Decimal:
        """Gelir Tablosu yönü: Alacak bakiye (+), Borç bakiye (-)."""
        return self.alacak_bakiye - self.borc_bakiye


@dataclass(frozen=True, slots=True)
class ProformaGtEntry:
    kod: str
    hedef_kod: str
    ad: str
    section: str
    borc_bakiye: Decimal
    alacak_bakiye: Decimal
    gt_net: Decimal


@dataclass(frozen=True, slots=True)
class Ttk376Result:
    sermaye: Decimal
    yasal_yedekler: Decimal
    taban_deger: Decimal
    net_ozkaynak: Decimal
    kayip_orani_yuzde: Decimal
    durum: str


@dataclass(frozen=True, slots=True)
class FinancialRatios:
    cari_oran: Decimal | None
    asit_test: Decimal | None
    nakit_oran: Decimal | None
    net_calisma_sermayesi: Decimal
    kaldirac_orani: Decimal | None
    ozkaynak_aktif_orani: Decimal | None
    borc_ozkaynak_orani: Decimal | None
    brut_kar_marji: Decimal | None
    faaliyet_kar_marji: Decimal | None
    net_kar_marji: Decimal | None


@dataclass(frozen=True, slots=True)
class FinancialReport:
    donen_varliklar: Decimal
    duran_varliklar: Decimal
    aktif_toplam: Decimal
    kvyk: Decimal
    uvyk: Decimal
    ozkaynaklar_ham: Decimal
    donem_net_kari: Decimal
    bilanco_ek_kar: Decimal
    pasif_toplam: Decimal
    bilanco_fark: Decimal
    brut_satislar: Decimal
    satis_indirimleri: Decimal
    net_satislar: Decimal
    satislarin_maliyeti: Decimal
    brut_kar: Decimal
    faaliyet_giderleri: Decimal
    faaliyet_kari: Decimal
    diger_gelirler: Decimal
    diger_giderler: Decimal
    finansman_giderleri: Decimal
    olagandisi_gelirler: Decimal
    olagandisi_giderler: Decimal
    gt_hesaplanan_kar: Decimal
    kkeg_689: Decimal
    kkeg_950: Decimal
    unreflected_7_net: Decimal
    ttk376: Ttk376Result | None
    ratios: FinancialRatios
    maliyet_dagilimi: list[tuple[str, Decimal]]
    accounts_3: dict[str, Account3Summary]
    gt_accounts: list[Account3Summary]
    proforma_gt_accounts: list[ProformaGtEntry]
    cost_accounts_7: list[Account3Summary]


def _safe_div(num: Decimal, den: Decimal) -> Decimal | None:
    if den == ZERO:
        return None
    return (num / den).quantize(Decimal("0.0001"))


def _aggregate_3digit(mizan: MizanData) -> dict[str, Account3Summary]:
    """Yaprak hesaplardan 3 haneli ana hesap özetlerini deterministik olarak toplar."""
    names_3: dict[str, str] = {}
    for r in mizan.rows:
        if len(r.kod) == 3 and r.ad:
            names_3[r.kod] = r.ad

    buckets: dict[str, list[Decimal]] = defaultdict(lambda: [ZERO, ZERO, ZERO, ZERO])
    first_leaf_name: dict[str, str] = {}
    for r in mizan.leaf_rows:
        k3 = r.ana_hesap
        b = buckets[k3]
        b[0] += r.borc
        b[1] += r.alacak
        b[2] += r.borc_bakiye
        b[3] += r.alacak_bakiye
        if k3 not in first_leaf_name and r.ad:
            first_leaf_name[k3] = r.ad

    result: dict[str, Account3Summary] = {}
    for k3 in sorted(buckets):
        borc, alacak, bb, ab = buckets[k3]
        result[k3] = Account3Summary(
            kod=k3,
            ad=names_3.get(k3) or first_leaf_name.get(k3, f"Hesap {k3}"),
            borc=borc,
            alacak=alacak,
            borc_bakiye=bb,
            alacak_bakiye=ab,
        )
    return result


def classify_gt_section(kod: str) -> str:
    """Herhangi bir 6xx hesabını eksiksiz olarak Gelir Tablosu A-J bölümüne atar."""
    if kod.startswith("60"):
        return "A"
    if kod.startswith("61"):
        return "B"
    if kod.startswith("62"):
        return "D"
    if kod.startswith("63"):
        return "E"
    if kod.startswith("64"):
        return "F"
    if kod.startswith("65"):
        return "G"
    if kod.startswith("66"):
        return "H"
    if kod.startswith("67"):
        return "I"
    return "J"


def _build_proforma_7xx(accounts_3: dict[str, Account3Summary]) -> list[ProformaGtEntry]:
    """Yansıtılmamış açık 7'li maliyet/gider hesaplarını ilgili 6xx GT bölümlerine eşler."""
    entries: list[ProformaGtEntry] = []
    for gider, yans, hedef_gt, ad in YANSITMA_TO_GT:
        g_net = accounts_3[gider].net_bakiye if gider in accounts_3 else ZERO
        y_net = accounts_3[yans].net_bakiye if yans in accounts_3 else ZERO
        pair_net = g_net + y_net
        if pair_net == ZERO:
            continue
        entries.append(
            ProformaGtEntry(
                kod=f"{gider}→{hedef_gt}",
                hedef_kod=hedef_gt,
                ad=ad,
                section=classify_gt_section(hedef_gt),
                borc_bakiye=pair_net if pair_net > ZERO else ZERO,
                alacak_bakiye=abs(pair_net) if pair_net < ZERO else ZERO,
                gt_net=-pair_net,
            )
        )

    other_net = sum(
        (
            a.net_bakiye
            for k, a in accounts_3.items()
            if k.startswith("7") and k not in KNOWN_7_ACCOUNTS
        ),
        ZERO,
    )
    if other_net != ZERO:
        entries.append(
            ProformaGtEntry(
                kod="7xx→632",
                hedef_kod="632",
                ad="Diğer Yansıtılmamış 7'li Hesaplar",
                section="E",
                borc_bakiye=other_net if other_net > ZERO else ZERO,
                alacak_bakiye=abs(other_net) if other_net < ZERO else ZERO,
                gt_net=-other_net,
            )
        )
    return entries


def compute_financials(mizan: MizanData) -> FinancialReport:
    accounts_3 = _aggregate_3digit(mizan)
    gt_accounts = [a for k, a in accounts_3.items() if k.startswith("6") and k != "690"]
    cost_accounts_7 = [a for k, a in accounts_3.items() if k.startswith("7")]
    proforma_gt_accounts = _build_proforma_7xx(accounts_3)

    # Gelir Tablosu (6xx + yansıtılmamış açık 7xx -> sıfır kaçak)
    sec_totals: dict[str, Decimal] = defaultdict(lambda: ZERO)
    for acc in gt_accounts:
        sec_totals[classify_gt_section(acc.kod)] += acc.gt_net
    for p in proforma_gt_accounts:
        sec_totals[p.section] += p.gt_net

    brut_satislar = sec_totals["A"]
    satis_indirimleri = -sec_totals["B"]
    net_satislar = brut_satislar + sec_totals["B"]
    satislarin_maliyeti = -sec_totals["D"]
    brut_kar = net_satislar + sec_totals["D"]
    faaliyet_giderleri = -sec_totals["E"]
    faaliyet_kari = brut_kar + sec_totals["E"]
    diger_gelirler = sec_totals["F"]
    diger_giderler = -sec_totals["G"]
    finansman_giderleri = -sec_totals["H"]
    olagandisi_gelirler = sec_totals["I"]
    olagandisi_giderler = -sec_totals["J"]

    gt_hesaplanan_kar = sum(sec_totals.values(), ZERO)
    kkeg_689 = accounts_3["689"].net_bakiye if "689" in accounts_3 else ZERO
    kkeg_950 = accounts_3["950"].net_bakiye if "950" in accounts_3 else ZERO

    grup6_net = -sum((r.net_bakiye for r in mizan.leaf_rows if r.sinif == "6"), ZERO)
    grup7_net = sum((r.net_bakiye for r in mizan.leaf_rows if r.sinif == "7"), ZERO)
    donem_net_kari = grup6_net - grup7_net

    # Fail-fast GT iç kontrolü (690 hariç 6'lı + açık 7'li toplamı == gt_hesaplanan_kar)
    mizan_6_no_690 = -sum(
        (r.net_bakiye for r in mizan.leaf_rows if r.sinif == "6" and r.ana_hesap != "690"), ZERO
    )
    mizan_gt_expected = mizan_6_no_690 - grup7_net
    if abs(mizan_gt_expected - gt_hesaplanan_kar) >= TWO_PLACES:
        raise ReconciliationError(
            f"Gelir Tablosu iç kontrol hatası: Mizan={mizan_gt_expected} != GT={gt_hesaplanan_kar}"
        )

    # Bilanço (1-5 grubu: dinamik toplam -> sıfır kaçak)
    donen = sum((a.net_bakiye for k, a in accounts_3.items() if k.startswith("1")), ZERO)
    duran = sum((a.net_bakiye for k, a in accounts_3.items() if k.startswith("2")), ZERO)
    aktif = donen + duran

    kvyk = -sum((a.net_bakiye for k, a in accounts_3.items() if k.startswith("3")), ZERO)
    uvyk = -sum((a.net_bakiye for k, a in accounts_3.items() if k.startswith("4")), ZERO)
    ozkaynak_ham = -sum((a.net_bakiye for k, a in accounts_3.items() if k.startswith("5")), ZERO)

    # Fail-fast Bilanço grup iç kontrolü (3 haneli toplamlar == yaprak toplamlar)
    leaf_donen = sum((r.net_bakiye for r in mizan.leaf_rows if r.sinif == "1"), ZERO)
    leaf_duran = sum((r.net_bakiye for r in mizan.leaf_rows if r.sinif == "2"), ZERO)
    leaf_kvyk = -sum((r.net_bakiye for r in mizan.leaf_rows if r.sinif == "3"), ZERO)
    leaf_uvyk = -sum((r.net_bakiye for r in mizan.leaf_rows if r.sinif == "4"), ZERO)
    leaf_ozk = -sum((r.net_bakiye for r in mizan.leaf_rows if r.sinif == "5"), ZERO)
    for lbl, a_val, b_val in (
        ("Dönen Varlıklar", donen, leaf_donen),
        ("Duran Varlıklar", duran, leaf_duran),
        ("KVYK", kvyk, leaf_kvyk),
        ("UVYK", uvyk, leaf_uvyk),
        ("Özkaynaklar", ozkaynak_ham, leaf_ozk),
    ):
        if abs(a_val - b_val) >= TWO_PLACES:
            raise ReconciliationError(f"Bilanço iç kontrol hatası ({lbl}): {a_val} != {b_val}")

    has_590_591 = any(
        r.ana_hesap in ("590", "591") and r.net_bakiye != ZERO for r in mizan.leaf_rows
    )
    ek_kar = ZERO if has_590_591 else donem_net_kari
    net_ozkaynak = ozkaynak_ham + ek_kar
    pasif = kvyk + uvyk + net_ozkaynak
    bilanco_fark = aktif - pasif

    # TTK 376 (yalnızca kümülatif mizanlarda ve 500/540 taban değeri mevcutsa hesaplanır)
    ttk376: Ttk376Result | None = None
    if mizan.has_balance_sheet and not mizan.is_period_movement:
        sermaye = -accounts_3["500"].net_bakiye if "500" in accounts_3 else ZERO
        yasal = -accounts_3["540"].net_bakiye if "540" in accounts_3 else ZERO
        taban = sermaye + yasal
        if taban > ZERO:
            kayip = max(
                ZERO,
                (((taban - net_ozkaynak) / taban) * Decimal("100")).quantize(TWO_PLACES),
            )
            if net_ozkaynak < ZERO:
                durum = "BORCA BATIK (TTK m.376/3)"
            elif kayip > Decimal("66.66"):
                durum = "2/3 SERMAYE KAYBI (TTK m.376/2)"
            elif kayip >= Decimal("50.00"):
                durum = "1/2 SERMAYE KAYBI (TTK m.376/1)"
            else:
                durum = "SAĞLIKLI (TTK 376 riski yok)"

            ttk376 = Ttk376Result(
                sermaye=sermaye,
                yasal_yedekler=yasal,
                taban_deger=taban,
                net_ozkaynak=net_ozkaynak,
                kayip_orani_yuzde=kayip,
                durum=durum,
            )

    # Finansal Rasyolar
    hazir = sum((a.net_bakiye for k, a in accounts_3.items() if k.startswith("10")), ZERO)
    stok_avans = sum((a.net_bakiye for k, a in accounts_3.items() if k.startswith("15")), ZERO)
    toplam_borc = kvyk + uvyk
    ratios = FinancialRatios(
        cari_oran=_safe_div(donen, kvyk),
        asit_test=_safe_div(donen - stok_avans, kvyk),
        nakit_oran=_safe_div(hazir, kvyk),
        net_calisma_sermayesi=donen - kvyk,
        kaldirac_orani=_safe_div(toplam_borc, aktif),
        ozkaynak_aktif_orani=_safe_div(net_ozkaynak, aktif),
        borc_ozkaynak_orani=_safe_div(toplam_borc, net_ozkaynak),
        brut_kar_marji=_safe_div(brut_kar, net_satislar),
        faaliyet_kar_marji=_safe_div(faaliyet_kari, net_satislar),
        net_kar_marji=_safe_div(donem_net_kari, net_satislar),
    )

    # 7'li maliyet dağılımı (Pareto için büyükten küçüğe)
    maliyet_map: dict[str, Decimal] = defaultdict(Decimal)
    for r in mizan.leaf_rows:
        if r.sinif == "7" and not r.ana_hesap.endswith("1"):
            tutar = r.borc_bakiye - r.alacak_bakiye
            if tutar != ZERO:
                maliyet_map[r.ana_hesap] += tutar
    maliyet_dagilimi = sorted(maliyet_map.items(), key=lambda x: x[1], reverse=True)

    return FinancialReport(
        donen_varliklar=donen,
        duran_varliklar=duran,
        aktif_toplam=aktif,
        kvyk=kvyk,
        uvyk=uvyk,
        ozkaynaklar_ham=ozkaynak_ham,
        donem_net_kari=donem_net_kari,
        bilanco_ek_kar=ek_kar,
        pasif_toplam=pasif,
        bilanco_fark=bilanco_fark,
        brut_satislar=brut_satislar,
        satis_indirimleri=satis_indirimleri,
        net_satislar=net_satislar,
        satislarin_maliyeti=satislarin_maliyeti,
        brut_kar=brut_kar,
        faaliyet_giderleri=faaliyet_giderleri,
        faaliyet_kari=faaliyet_kari,
        diger_gelirler=diger_gelirler,
        diger_giderler=diger_giderler,
        finansman_giderleri=finansman_giderleri,
        olagandisi_gelirler=olagandisi_gelirler,
        olagandisi_giderler=olagandisi_giderler,
        gt_hesaplanan_kar=gt_hesaplanan_kar,
        kkeg_689=kkeg_689,
        kkeg_950=kkeg_950,
        unreflected_7_net=grup7_net,
        ttk376=ttk376,
        ratios=ratios,
        maliyet_dagilimi=maliyet_dagilimi,
        accounts_3=accounts_3,
        gt_accounts=gt_accounts,
        proforma_gt_accounts=proforma_gt_accounts,
        cost_accounts_7=cost_accounts_7,
    )
