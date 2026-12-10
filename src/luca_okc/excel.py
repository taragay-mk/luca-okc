"""Luca MMP 14 sütunlu ÖKC Fiş Aktarım ve Özet Excel üretici."""

from __future__ import annotations

from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.worksheet import Worksheet

from luca_okc.engine import DeviceBreakdown, Luca14Row

LUCA_14_HEADERS = [
    "Fiş No",
    "Fiş Tarihi",
    "Fiş Açıklama",
    "Hesap Kodu",
    "Evrak No",
    "Evrak Tarihi",
    "Detay Açıklama",
    "Borç",
    "Alacak",
    "Miktar",
    "Belge Türü",
    "Para Birimi",
    "Kur",
    "Döviz Tutar",
]

SUMMARY_HEADERS = [
    "Cihaz No",
    "Bölüm",
    "Durum",
    "POS Hesap",
    "Nakit",
    "POS",
    "%1 Matrah",
    "%1 KDV",
    "%10 Matrah",
    "%10 KDV",
    "%20 Matrah",
    "%20 KDV",
    "Toplam Satış",
    "Toplam KDV",
]


def _style_sheet(ws: Worksheet, money_cols: set[int]) -> None:
    header_fill = PatternFill("solid", fgColor="1F4E79")
    header_font = Font(name="Arial", bold=True, color="FFFFFF", size=10)
    body_font = Font(name="Arial", size=10)
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border

    ws.row_dimensions[1].height = 26

    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, max_col=ws.max_column):
        for cell in row:
            cell.font = body_font
            cell.border = border
            if cell.column in money_cols:
                cell.number_format = "#,##0.00"
                cell.alignment = Alignment(horizontal="right")

    for col in ws.columns:
        max_len = max(
            len(f"{cell.value:,.2f}" if isinstance(cell.value, float) else str(cell.value or ""))
            for cell in col
        )
        col_letter = col[0].column_letter
        ws.column_dimensions[col_letter].width = max(max_len + 3, 12)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def write_okc_excel(
    rows: list[Luca14Row],
    breakdowns: list[DeviceBreakdown],
    donem_label: str,
    output_path: Path,
) -> None:
    wb = Workbook()

    ws_data = wb.active
    assert ws_data is not None
    ws_data.title = "Fiş Aktarım Şablon"
    ws_data.append(LUCA_14_HEADERS)
    for r in rows:
        ws_data.append(r.to_excel_row())
    _style_sheet(ws_data, money_cols={8, 9})

    ws_sum = wb.create_sheet(title=f"{donem_label} ÖKC Özet"[:31])
    ws_sum.append(SUMMARY_HEADERS)
    for b in breakdowns:
        ws_sum.append(
            [
                b.cihaz_no,
                b.bolum,
                "Aktif" if b.aktif else "Pasif",
                b.pos_hesap,
                float(b.nakit),
                float(b.pos),
                float(b.matrah_1),
                float(b.kdv_1),
                float(b.matrah_10),
                float(b.kdv_10),
                float(b.matrah_20),
                float(b.kdv_20),
                float(b.toplam_satis),
                float(b.toplam_kdv),
            ]
        )
    _style_sheet(ws_sum, money_cols=set(range(5, 15)))

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
