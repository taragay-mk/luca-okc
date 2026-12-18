"""İVD Yeni Nesil ÖKC Excel/CSV bildirim dosyası okuyucu."""

from __future__ import annotations

import csv
import math
import re
from dataclasses import dataclass
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any

from openpyxl import load_workbook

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


def _cell(row: list[Any], idx: int) -> Any:
    return row[idx] if idx < len(row) else None


def _map_columns(columns: list[Any]) -> dict[str, int]:
    found: dict[str, int] = {}
    for idx, col in enumerate(columns):
        norm = _norm(col)
        for canonical, aliases in COL_ALIASES.items():
            if canonical not in found and norm in aliases:
                found[canonical] = idx
    return found


def _read_csv_rows(path: Path) -> list[list[Any]]:
    with path.open("r", encoding="utf-8-sig", newline="") as fh:
        sample = fh.read(4096)
        if not sample:
            return []
        fh.seek(0)
        try:
            dialect = csv.Sniffer().sniff(sample, delimiters=",;\t|")
        except csv.Error:
            dialect = csv.excel
        return [list(row) for row in csv.reader(fh, dialect)]


def _read_excel_rows(path: Path) -> list[list[Any]]:
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        if not wb.sheetnames:
            return []
        sheet = "OKC Bildirimleri" if "OKC Bildirimleri" in wb.sheetnames else wb.sheetnames[0]
        ws = wb[sheet]
        return [list(row) for row in ws.iter_rows(values_only=True)]
    finally:
        wb.close()


def read_ivd_okc(path: Path) -> list[OkcDeviceRow]:
    """İVD ÖKC Excel ('OKC Bildirimleri' sekmesi veya ilk sekme) ya da CSV dosyasını okur."""
    suffix = path.suffix.lower()
    if suffix == ".xls":
        raise ValueError(
            f"Eski .xls formatı desteklenmiyor: {path}. "
            "Lütfen dosyayı önce .xlsx formatına dönüştürün."
        )
    raw_rows = _read_csv_rows(path) if suffix == ".csv" else _read_excel_rows(path)
    columns = raw_rows[0] if raw_rows else []
    data_rows = raw_rows[1:] if len(raw_rows) > 1 else []

    col_map = _map_columns(columns)
    required = {"donem", "toplam_satis", "toplam_kdv", "nakit", "pos"}
    missing = required - set(col_map.keys())
    if missing:
        raise ValueError(
            f"Gerekli İVD ÖKC sütunları bulunamadı: {sorted(missing)}. Mevcut sütunlar: {columns}"
        )

    rows: list[OkcDeviceRow] = []
    cihaz_idx = 0
    for r in data_rows:
        donem = str(_cell(r, col_map["donem"]) or "").strip()
        if not donem or donem.lower() in ("nan", "toplam", "genel toplam"):
            continue
        cihaz_idx += 1
        rows.append(
            OkcDeviceRow(
                cihaz_no=cihaz_idx,
                donem=donem,
                kdv_1_dahil=(
                    parse_decimal(_cell(r, col_map["kdv_1_dahil"]))
                    if "kdv_1_dahil" in col_map
                    else ZERO
                ),
                kdv_10_dahil=(
                    parse_decimal(_cell(r, col_map["kdv_10_dahil"]))
                    if "kdv_10_dahil" in col_map
                    else ZERO
                ),
                kdv_20_dahil=(
                    parse_decimal(_cell(r, col_map["kdv_20_dahil"]))
                    if "kdv_20_dahil" in col_map
                    else ZERO
                ),
                toplam_satis=parse_decimal(_cell(r, col_map["toplam_satis"])),
                toplam_kdv=parse_decimal(_cell(r, col_map["toplam_kdv"])),
                nakit=parse_decimal(_cell(r, col_map["nakit"])),
                pos=parse_decimal(_cell(r, col_map["pos"])),
            )
        )

    return rows
