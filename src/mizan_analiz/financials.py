"""Kümülatif Bilanço, Gelir Tablosu, TTK 376 ve Aylık 6-7 maliyet analizi."""

from __future__ import annotations

from collections import defaultdict
from dataclasses import dataclass
from decimal import Decimal

from mizan_analiz.reader import ZERO, MizanData

TWO_PLACES = Decimal("0.01")


@dataclass(frozen=True, slots=True)
class Ttk376Result:
    sermaye: Decimal
    yasal_yedekler: Decimal
    taban_deger: Decimal
    net_ozkaynak: Decimal
    kayip_orani_yuzde: Decimal
    durum: str


@dataclass(frozen=True, slots=True)
class FinancialReport:
    donen_varliklar: Decimal
    duran_varliklar: Decimal
    aktif_toplam: Decimal
    kvyk: Decimal
    uvyk: Decimal
    ozkaynaklar_ham: Decimal
    donem_net_kari: Decimal
    pasif_toplam: Decimal
    bilanco_fark: Decimal
    brut_satislar: Decimal
    satis_indirimleri: Decimal
    net_satislar: Decimal
    satislarin_maliyeti: Decimal
    faaliyet_giderleri: Decimal
    diger_gelirler: Decimal
    diger_giderler: Decimal
    finansman_giderleri: Decimal
    kkeg_689: Decimal
    ttk376: Ttk376Result | None
    maliyet_dagilimi: list[tuple[str, Decimal]]


def _sum_net(mizan: MizanData, prefixes: tuple[str, ...]) -> Decimal:
    """Seçilen ana hesapların (Borç Bakiye - Alacak Bakiye) toplamı."""
    return sum((r.net_bakiye for r in mizan.leaf_rows if r.ana_hesap.startswith(prefixes)), ZERO)


def compute_financials(mizan: MizanData) -> FinancialReport:
    # Gelir Tablosu (6'lı grup: Alacak bakiye gelir (+), Borç bakiye gider (-))
    brut_satislar = -_sum_net(mizan, ("600", "601", "602"))
    satis_indirimleri = _sum_net(mizan, ("610", "611", "612"))
    net_satislar = brut_satislar - satis_indirimleri
    satislarin_maliyeti = _sum_net(mizan, ("620", "621", "622", "623"))
    faaliyet_giderleri = _sum_net(mizan, ("630", "631", "632"))
    diger_gelirler = -_sum_net(mizan, ("64", "67"))
    diger_giderler = _sum_net(mizan, ("65", "68"))
    finansman_giderleri = _sum_net(mizan, ("660", "661"))
    kkeg_689 = _sum_net(mizan, ("689",))

    # Ara dönemlerde 6'lı grup 690/590'a kapanmamışsa fiili dönem kâr/zararı:
    grup6_net = -sum((r.net_bakiye for r in mizan.leaf_rows if r.sinif == "6"), ZERO)
    donem_net_kari = grup6_net

    # Bilanço (1-5 grubu)
    donen = sum((r.net_bakiye for r in mizan.leaf_rows if r.sinif == "1"), ZERO)
    duran = sum((r.net_bakiye for r in mizan.leaf_rows if r.sinif == "2"), ZERO)
    aktif = donen + duran

    kvyk = -sum((r.net_bakiye for r in mizan.leaf_rows if r.sinif == "3"), ZERO)
    uvyk = -sum((r.net_bakiye for r in mizan.leaf_rows if r.sinif == "4"), ZERO)
    ozkaynak_ham = -sum((r.net_bakiye for r in mizan.leaf_rows if r.sinif == "5"), ZERO)

    has_590_591 = any(
        r.ana_hesap in ("590", "591") and r.net_bakiye != ZERO for r in mizan.leaf_rows
    )
    ek_kar = ZERO if has_590_591 else donem_net_kari
    net_ozkaynak = ozkaynak_ham + ek_kar
    pasif = kvyk + uvyk + net_ozkaynak
    bilanco_fark = aktif - pasif

    # TTK 376
    ttk376: Ttk376Result | None = None
    if mizan.has_balance_sheet:
        sermaye = -_sum_net(mizan, ("500",))
        yasal = -_sum_net(mizan, ("540",))
        taban = sermaye + yasal
        if taban > ZERO:
            kayip = (((taban - net_ozkaynak) / taban) * Decimal("100")).quantize(TWO_PLACES)
        else:
            kayip = ZERO

        if net_ozkaynak < ZERO:
            durum = "BORCA BATIK (TTK m.376/3)"
        elif taban > ZERO and kayip > Decimal("66.66"):
            durum = "2/3 SERMAYE KAYBI (TTK m.376/2)"
        elif taban > ZERO and kayip >= Decimal("50.00"):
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
        pasif_toplam=pasif,
        bilanco_fark=bilanco_fark,
        brut_satislar=brut_satislar,
        satis_indirimleri=satis_indirimleri,
        net_satislar=net_satislar,
        satislarin_maliyeti=satislarin_maliyeti,
        faaliyet_giderleri=faaliyet_giderleri,
        diger_gelirler=diger_gelirler,
        diger_giderler=diger_giderler,
        finansman_giderleri=finansman_giderleri,
        kkeg_689=kkeg_689,
        ttk376=ttk376,
        maliyet_dagilimi=maliyet_dagilimi,
    )
