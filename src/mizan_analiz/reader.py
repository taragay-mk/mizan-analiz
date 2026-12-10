"""Luca MMP ve standart TDHP mizan Excel/CSV okuyucu."""

from __future__ import annotations

import re
from dataclasses import dataclass
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any

import pandas as pd

ZERO = Decimal("0.00")
TWO_PLACES = Decimal("0.01")
CODE_RE = re.compile(r"^\d{3}(?:[.\-\s]\d+)*$")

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


def _norm(val: Any) -> str:
    return re.sub(r"\s+", " ", str(val or "").strip().lower())


def parse_decimal(value: Any) -> Decimal:
    if value is None or (isinstance(value, float) and pd.isna(value)):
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


def _detect_cols(columns: list[Any]) -> dict[str, Any]:
    found: dict[str, Any] = {}
    for col in columns:
        norm = _norm(col)
        for canonical, aliases in COL_ALIASES.items():
            if canonical not in found and norm in aliases:
                found[canonical] = col
    return found


def _read_raw(path: Path) -> pd.DataFrame:
    if path.suffix.lower() == ".csv":
        for enc in ("utf-8-sig", "cp1254", "latin-1"):
            try:
                return pd.read_csv(path, sep=None, engine="python", encoding=enc, dtype=str)
            except UnicodeDecodeError:
                continue
        raise ValueError(f"CSV kodlaması okunamadı: {path}")
    return pd.read_excel(path, dtype=object)


def _locate_table(df_raw: pd.DataFrame) -> tuple[pd.DataFrame, dict[str, Any], str]:
    direct = _detect_cols(list(df_raw.columns))
    if {"kod", "borc", "alacak"}.issubset(direct):
        mode = "Standart Luca" if "Hesap Kodu" in df_raw.columns else "Esnek Mizan"
        return df_raw, direct, mode

    for idx in range(min(15, len(df_raw))):
        vals = list(df_raw.iloc[idx].values)
        found = _detect_cols(vals)
        if {"kod", "borc", "alacak"}.issubset(found):
            sub = df_raw.iloc[idx + 1 :].copy()
            sub.columns = vals
            return sub.reset_index(drop=True), found, "Luca Başlık Tespiti"

    raise ValueError(
        f"Mizan sütunları (Hesap Kodu, Borç, Alacak) bulunamadı. Mevcut: {list(df_raw.columns)}"
    )


def _mark_leaves(raw_rows: list[MizanRow]) -> list[MizanRow]:
    codes = [r.kod for r in raw_rows]
    result: list[MizanRow] = []
    for r in raw_rows:
        prefix_dot = f"{r.kod}."
        prefix_dash = f"{r.kod}-"
        prefix_space = f"{r.kod} "
        has_child = any(
            c != r.kod
            and (
                c.startswith(prefix_dot) or c.startswith(prefix_dash) or c.startswith(prefix_space)
            )
            for c in codes
        )
        result.append(
            MizanRow(
                kod=r.kod,
                ad=r.ad,
                borc=r.borc,
                alacak=r.alacak,
                borc_bakiye=r.borc_bakiye,
                alacak_bakiye=r.alacak_bakiye,
                is_leaf=not has_child,
            )
        )
    return result


def read_mizan(path: Path) -> MizanData:
    df_raw = _read_raw(path)
    df, cols, detected_mode = _locate_table(df_raw)

    parsed: list[MizanRow] = []
    for _, row in df.iterrows():
        raw_code = str(row[cols["kod"]] or "").strip()
        if not raw_code or raw_code.lower() in ("nan", "toplam", "genel toplam"):
            continue
        code = raw_code.split()[0].strip()
        if not CODE_RE.match(code):
            continue

        ad = str(row[cols["ad"]] or "").strip() if "ad" in cols else ""
        if ad.lower() == "nan":
            ad = ""
        borc = parse_decimal(row[cols["borc"]])
        alacak = parse_decimal(row[cols["alacak"]])

        if "borc_bakiye" in cols and "alacak_bakiye" in cols:
            bb = parse_decimal(row[cols["borc_bakiye"]])
            ab = parse_decimal(row[cols["alacak_bakiye"]])
        else:
            diff = borc - alacak
            bb = diff if diff > ZERO else ZERO
            ab = abs(diff) if diff < ZERO else ZERO

        parsed.append(MizanRow(code, ad, borc, alacak, bb, ab))

    rows = _mark_leaves(parsed)
    leaves = [r for r in rows if r.is_leaf]
    has_bs = any(r.sinif in ("1", "2", "3", "4", "5") for r in leaves)
    return MizanData(
        rows=rows, leaf_rows=leaves, has_balance_sheet=has_bs, detected_mode=detected_mode
    )
