"""İVD Yeni Nesil ÖKC Excel/CSV bildirim dosyası okuyucu."""

from __future__ import annotations

import re
from dataclasses import dataclass
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any

import pandas as pd

TWO_PLACES = Decimal("0.01")
ZERO = Decimal("0.00")

COL_ALIASES: dict[str, tuple[str, ...]] = {
    "donem": ("dönem", "donem", "ay/yıl", "ay/yil", "period"),
    "kdv_1_dahil": ("%1 kdv'li satışlar", "%1 kdvli satışlar", "%1 kdv'li satislar", "kdv_1"),
    "kdv_10_dahil": ("%10 kdv'li satışlar", "%10 kdvli satışlar", "%10 kdv'li satislar", "kdv_10"),
    "kdv_20_dahil": ("%20 kdv'li satışlar", "%20 kdvli satışlar", "%20 kdv'li satislar", "kdv_20"),
    "toplam_satis": ("toplam satış tutarı", "toplam satis tutari", "toplam satış", "toplam_satis"),
    "toplam_kdv": ("toplam kdv tutarı", "toplam kdv tutari", "toplam kdv", "toplam_kdv"),
    "nakit": ("nakit satışlar", "nakit satislar", "nakit"),
    "pos": (
        "banka/kredi kartı satışları",
        "banka/kredi karti satislari",
        "kredi kartı satışları",
        "pos satışlar",
        "pos",
    ),
}


@dataclass(frozen=True, slots=True)
class OkcDeviceRow:
    cihaz_no: int
    donem: str
    kdv_1_dahil: Decimal
    kdv_10_dahil: Decimal
    kdv_20_dahil: Decimal
    toplam_satis: Decimal
    toplam_kdv: Decimal
    nakit: Decimal
    pos: Decimal

    @property
    def is_passive(self) -> bool:
        return self.toplam_satis == ZERO and self.toplam_kdv == ZERO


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


def _map_columns(columns: list[Any]) -> dict[str, Any]:
    found: dict[str, Any] = {}
    for col in columns:
        norm = _norm(col)
        for canonical, aliases in COL_ALIASES.items():
            if canonical not in found and norm in aliases:
                found[canonical] = col
    return found


def read_ivd_okc(path: Path) -> list[OkcDeviceRow]:
    """İVD ÖKC Excel ('OKC Bildirimleri' sekmesi veya ilk sekme) ya da CSV dosyasını okur."""
    if path.suffix.lower() == ".csv":
        df = pd.read_csv(path, sep=None, engine="python", encoding="utf-8-sig", dtype=str)
    else:
        xl = pd.ExcelFile(path)
        sheet = "OKC Bildirimleri" if "OKC Bildirimleri" in xl.sheet_names else xl.sheet_names[0]
        df = pd.read_excel(xl, sheet_name=sheet, dtype=object)

    col_map = _map_columns(list(df.columns))
    required = {"donem", "toplam_satis", "toplam_kdv", "nakit", "pos"}
    missing = required - set(col_map.keys())
    if missing:
        raise ValueError(
            f"Gerekli İVD ÖKC sütunları bulunamadı: {sorted(missing)}. "
            f"Mevcut sütunlar: {list(df.columns)}"
        )

    rows: list[OkcDeviceRow] = []
    cihaz_idx = 0
    for _, r in df.iterrows():
        donem = str(r[col_map["donem"]] or "").strip()
        if not donem or donem.lower() in ("nan", "toplam", "genel toplam"):
            continue
        cihaz_idx += 1
        rows.append(
            OkcDeviceRow(
                cihaz_no=cihaz_idx,
                donem=donem,
                kdv_1_dahil=(
                    parse_decimal(r[col_map["kdv_1_dahil"]]) if "kdv_1_dahil" in col_map else ZERO
                ),
                kdv_10_dahil=(
                    parse_decimal(r[col_map["kdv_10_dahil"]]) if "kdv_10_dahil" in col_map else ZERO
                ),
                kdv_20_dahil=(
                    parse_decimal(r[col_map["kdv_20_dahil"]]) if "kdv_20_dahil" in col_map else ZERO
                ),
                toplam_satis=parse_decimal(r[col_map["toplam_satis"]]),
                toplam_kdv=parse_decimal(r[col_map["toplam_kdv"]]),
                nakit=parse_decimal(r[col_map["nakit"]]),
                pos=parse_decimal(r[col_map["pos"]]),
            )
        )

    return rows
