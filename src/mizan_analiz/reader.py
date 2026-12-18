"""Luca MMP ve standart TDHP mizan Excel/CSV okuyucu."""

from __future__ import annotations

import csv
import math
import re
import unicodedata
from dataclasses import dataclass
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any

from openpyxl import load_workbook

ZERO = Decimal("0.00")
TWO_PLACES = Decimal("0.01")
CODE_RE = re.compile(r"^\d{3}(?:[.\-/][A-Za-z0-9çğıöşüÇĞİÖŞÜ_]+)*$")
DATE_RE = re.compile(r"(\d{2})[./](\d{2})[./](\d{4})")
DATE_RANGE_RE = re.compile(r"(\d{2}[./]\d{2}[./]\d{4})\s*-\s*(\d{2}[./]\d{2}[./]\d{4})")
TR_ASCII_MAP = str.maketrans("çğıöşüÇĞİÖŞÜ", "cgiosuCGIOSU")
METADATA_SKIP_TITLES = {
    "mizan",
    "aylik mizan",
    "aylık mizan",
    "genel mizan",
    "kebir mizan",
    "muavin",
}

COL_ALIASES: dict[str, tuple[str, ...]] = {
    "kod": ("hesap kodu", "hesap no", "kod", "account", "account_code"),
    "ad": ("hesap adı", "hesap adi", "unvan", "açıklama", "aciklama", "account_name"),
    "borc": ("borç", "borc", "borç toplamı", "borc toplami", "debit"),
    "alacak": ("alacak", "alacak toplamı", "alacak toplami", "credit"),
    "borc_bakiye": ("borç bakiye", "borc bakiye", "borç bakiyesi", "borc bakiyesi", "debit_bal"),
    "alacak_bakiye": (
        "alacak bakiye",
        "alacak bakiyesi",
        "credit_bal",
    ),
    "doviz": (
        "döviz",
        "doviz",
        "döviz cinsi",
        "doviz cinsi",
        "para birimi",
        "pb",
        "currency",
        "ccy",
    ),
}


@dataclass(frozen=True, slots=True)
class MizanRow:
    kod: str
    ad: str
    borc: Decimal
    alacak: Decimal
    borc_bakiye: Decimal
    alacak_bakiye: Decimal
    is_leaf: bool = True
    doviz: str = ""

    @property
    def ana_hesap(self) -> str:
        return self.kod[:3]

    @property
    def sinif(self) -> str:
        return self.kod[:1]

    @property
    def net_bakiye(self) -> Decimal:
        """Borç bakiye (+), Alacak bakiye (-)."""
        return self.borc_bakiye - self.alacak_bakiye


@dataclass(frozen=True, slots=True)
class MizanData:
    rows: list[MizanRow]
    leaf_rows: list[MizanRow]
    has_balance_sheet: bool
    detected_mode: str
    donem: str = ""
    tarih_araligi: str = ""
    is_period_movement: bool = False
    period_yyyymm: str = ""
    company_name: str = ""


def tr_lower(val: str) -> str:
    """Türkçe İ/I dönüşümünde birleştirici nokta (\u0307) oluşmasını önler."""
    return val.replace("İ", "i").lower().replace("\u0307", "")


def _norm(val: Any) -> str:
    return re.sub(r"\s+", " ", tr_lower(str(val or "").strip()))


def parse_decimal(value: Any) -> Decimal:
    if value is None or (isinstance(value, float) and math.isnan(value)):
        return ZERO
    if isinstance(value, Decimal):
        return value.quantize(TWO_PLACES)
    if isinstance(value, (int, float)):
        return Decimal(str(value)).quantize(TWO_PLACES)
    text = str(value).strip().replace("TL", "").replace("₺", "").strip()
    if not text or text == "-":
        return ZERO
    if "," in text and "." in text:
        if text.rfind(",") > text.rfind("."):
            text = text.replace(".", "").replace(",", ".")
        else:
            text = text.replace(",", "")
    elif "," in text:
        text = text.replace(",", ".")
    try:
        return Decimal(text).quantize(TWO_PLACES)
    except InvalidOperation:
        return ZERO


def _parse_currency(val: Any) -> str:
    if val is None or (isinstance(val, float) and math.isnan(val)):
        return ""
    text = str(val).strip().upper()
    if not text or text in ("NAN", "-"):
        return ""
    if text in ("TL", "TRY"):
        return "TRY"
    if text.isalpha() and len(text) <= 5:
        return text
    return ""


def _cell(row: list[Any], idx: int) -> Any:
    return row[idx] if idx < len(row) else None


def _detect_cols(columns: list[Any]) -> dict[str, int]:
    found: dict[str, int] = {}
    for idx, col in enumerate(columns):
        norm = _norm(col)
        for canonical, aliases in COL_ALIASES.items():
            if canonical not in found and norm in aliases:
                found[canonical] = idx
    if "doviz" not in found and "ad" in found and "borc" in found:
        ad_idx = found["ad"]
        borc_idx = found["borc"]
        if borc_idx - ad_idx == 2:
            mid_col = columns[ad_idx + 1]
            mid_norm = _norm(mid_col)
            if not mid_norm or mid_norm.startswith("unnamed:"):
                found["doviz"] = ad_idx + 1
    return found


def _read_raw(path: Path) -> list[list[Any]]:
    suffix = path.suffix.lower()
    if suffix == ".xls":
        raise ValueError(
            f"Eski .xls formatı desteklenmiyor: {path}. "
            "Lütfen dosyayı önce .xlsx formatına dönüştürün."
        )
    if suffix == ".csv":
        for enc in ("utf-8-sig", "cp1254", "latin-1"):
            try:
                with path.open("r", encoding=enc, newline="") as fh:
                    sample = fh.read(4096)
                    if not sample:
                        return []
                    fh.seek(0)
                    try:
                        dialect = csv.Sniffer().sniff(sample, delimiters=",;\t|")
                    except csv.Error:
                        dialect = csv.excel
                    return [list(row) for row in csv.reader(fh, dialect)]
            except UnicodeDecodeError:
                continue
        raise ValueError(f"CSV kodlaması okunamadı: {path}")
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb.active
        if ws is None:
            return []
        return [list(row) for row in ws.iter_rows(values_only=True)]
    finally:
        wb.close()


def sanitize_ascii(text: str) -> str:
    """Türkçe karakterleri ASCII'ye çevirir ve dosya adı için güvenli hale getirir."""
    ascii_text = text.translate(TR_ASCII_MAP).replace("\u0307", "")
    normalized = unicodedata.normalize("NFKD", ascii_text).encode("ascii", "ignore").decode("ascii")
    return re.sub(r"[^A-Za-z0-9]+", "_", normalized).strip("_")


def _to_yyyymm(date_str: str) -> str:
    m = DATE_RE.search(date_str)
    return f"{m.group(3)}{m.group(2)}" if m else ""


def _is_company_candidate(text: str) -> bool:
    normed = _norm(text)
    if not normed or normed in METADATA_SKIP_TITLES:
        return False
    if normed.startswith(("dönem", "donem", "tarih", "sayfa", "para birimi", "döviz", "doviz")):
        return False
    if DATE_RANGE_RE.search(text) or DATE_RE.search(text):
        return False
    return not re.fullmatch(r"[\d.,\s]+", text)


def _extract_metadata(
    raw_rows: list[list[Any]], header_idx: int
) -> tuple[str, str, bool, str, str]:
    donem = ""
    tarih_araligi = ""
    fallback_date = ""
    company_name = ""
    title_aylik = False

    candidate_lines: list[str] = []
    for idx in range(header_idx):
        cells = [
            str(v or "").strip()
            for v in raw_rows[idx]
            if v is not None
            and not str(v).startswith("Unnamed:")
            and not re.fullmatch(r"\s*(\.\d+)?", str(v))
        ]
        joined = " ".join(c for c in cells if c and c.lower() != "nan")
        if joined:
            candidate_lines.append(joined)

    for joined in candidate_lines:
        normed = _norm(joined)
        if "aylık" in normed or "aylik" in normed:
            title_aylik = True
        m = DATE_RANGE_RE.search(joined)
        if not m:
            if not fallback_date:
                fallback_date = _to_yyyymm(joined)
            if not company_name and _is_company_candidate(joined):
                company_name = joined
            continue
        rng = f"{m.group(1)}-{m.group(2)}"
        if "dönem" in normed or "donem" in normed:
            donem = rng
        elif "tarih" in normed:
            tarih_araligi = rng
        elif not fallback_date:
            fallback_date = _to_yyyymm(m.group(2))

    is_period_movement = title_aylik
    if donem and tarih_araligi:
        d_start = DATE_RANGE_RE.search(donem)
        t_start = DATE_RANGE_RE.search(tarih_araligi)
        if d_start and t_start and d_start.group(1) != t_start.group(1):
            is_period_movement = True
    elif tarih_araligi:
        t_start = DATE_RANGE_RE.search(tarih_araligi)
        if t_start and not t_start.group(1).startswith(("01/01/", "01.01.")):
            is_period_movement = True

    period_yyyymm = ""
    if tarih_araligi:
        m_end = DATE_RANGE_RE.search(tarih_araligi)
        if m_end:
            period_yyyymm = _to_yyyymm(m_end.group(2))
    elif donem:
        m_end = DATE_RANGE_RE.search(donem)
        if m_end:
            period_yyyymm = _to_yyyymm(m_end.group(2))
    if not period_yyyymm:
        period_yyyymm = fallback_date

    return donem, tarih_araligi, is_period_movement, period_yyyymm, company_name


def _locate_table(
    raw_rows: list[list[Any]],
) -> tuple[list[list[Any]], dict[str, int], str, str, str, bool, str, str]:
    if not raw_rows:
        raise ValueError("Mizan sütunları (Hesap Kodu, Borç, Alacak) bulunamadı. Mevcut: []")

    header_row = raw_rows[0]
    direct = _detect_cols(header_row)
    if {"kod", "borc", "alacak"}.issubset(direct):
        mode = "Standart Luca" if "Hesap Kodu" in header_row else "Esnek Mizan"
        return raw_rows[1:], direct, mode, "", "", False, "", ""

    for idx in range(1, min(16, len(raw_rows))):
        vals = raw_rows[idx]
        found = _detect_cols(vals)
        if {"kod", "borc", "alacak"}.issubset(found):
            donem, tarih_araligi, is_period, yyyymm, company_name = _extract_metadata(raw_rows, idx)
            return (
                raw_rows[idx + 1 :],
                found,
                "Luca Başlık Tespiti",
                donem,
                tarih_araligi,
                is_period,
                yyyymm,
                company_name,
            )

    raise ValueError(f"Mizan sütunları (Hesap Kodu, Borç, Alacak) bulunamadı. Mevcut: {header_row}")


def filter_income_accounts(mizan: MizanData) -> MizanData:
    """Mizanı yalnızca 6-8 arası (Gelir Tablosu, Maliyet, Serbest) hesaplara daraltır."""
    return MizanData(
        rows=[r for r in mizan.rows if r.sinif in ("6", "7", "8")],
        leaf_rows=[r for r in mizan.leaf_rows if r.sinif in ("6", "7", "8")],
        has_balance_sheet=False,
        detected_mode=mizan.detected_mode,
        donem=mizan.donem,
        tarih_araligi=mizan.tarih_araligi,
        is_period_movement=mizan.is_period_movement,
        period_yyyymm=mizan.period_yyyymm,
        company_name=mizan.company_name,
    )


def _mark_leaves(raw_rows: list[MizanRow]) -> list[MizanRow]:
    codes = [r.kod for r in raw_rows]
    result: list[MizanRow] = []
    for r in raw_rows:
        prefixes = (f"{r.kod}.", f"{r.kod}-", f"{r.kod}/", f"{r.kod} ")
        has_child = any(c != r.kod and c.startswith(prefixes) for c in codes)
        result.append(
            MizanRow(
                kod=r.kod,
                ad=r.ad,
                borc=r.borc,
                alacak=r.alacak,
                borc_bakiye=r.borc_bakiye,
                alacak_bakiye=r.alacak_bakiye,
                is_leaf=not has_child,
                doviz=r.doviz,
            )
        )
    return result


def read_mizan(path: Path) -> MizanData:
    raw_rows = _read_raw(path)
    (
        data_rows,
        cols,
        detected_mode,
        donem,
        tarih_araligi,
        is_period_movement,
        period_yyyymm,
        company_name,
    ) = _locate_table(raw_rows)

    parsed: list[MizanRow] = []
    for row in data_rows:
        raw_code = str(_cell(row, cols["kod"]) or "").strip()
        if not raw_code or raw_code.lower() in ("nan", "toplam", "genel toplam"):
            continue
        code = raw_code.split()[0].strip()
        if not CODE_RE.match(code):
            continue

        ad = str(_cell(row, cols["ad"]) or "").strip() if "ad" in cols else ""
        if ad.lower() == "nan":
            ad = ""
        doviz = _parse_currency(_cell(row, cols["doviz"])) if "doviz" in cols else ""
        borc = parse_decimal(_cell(row, cols["borc"]))
        alacak = parse_decimal(_cell(row, cols["alacak"]))

        if "borc_bakiye" in cols and "alacak_bakiye" in cols:
            bb = parse_decimal(_cell(row, cols["borc_bakiye"]))
            ab = parse_decimal(_cell(row, cols["alacak_bakiye"]))
        else:
            diff = borc - alacak
            bb = diff if diff > ZERO else ZERO
            ab = abs(diff) if diff < ZERO else ZERO

        parsed.append(MizanRow(code, ad, borc, alacak, bb, ab, doviz=doviz))

    rows = _mark_leaves(parsed)
    leaves = [r for r in rows if r.is_leaf]
    has_bs = any(r.sinif in ("1", "2", "3", "4", "5") for r in leaves)
    return MizanData(
        rows=rows,
        leaf_rows=leaves,
        has_balance_sheet=has_bs,
        detected_mode=detected_mode,
        donem=donem,
        tarih_araligi=tarih_araligi,
        is_period_movement=is_period_movement,
        period_yyyymm=period_yyyymm,
        company_name=company_name,
    )
