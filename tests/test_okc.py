"""İVD ÖKC okuyucu, iç yüzde/kuruş mutabakatı ve Luca 14 sütun Excel testleri."""

from __future__ import annotations

from decimal import Decimal
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook

from luca_okc.cli import main
from luca_okc.config import load_config
from luca_okc.engine import build_okc_voucher
from luca_okc.reader import OkcDeviceRow, read_ivd_okc


def test_passive_device_excluded_and_balanced() -> None:
    devices = [
        # Sadece %20 KDV'li cihaz
        OkcDeviceRow(
            cihaz_no=1,
            donem="10/2026",
            kdv_1_dahil=Decimal("0.00"),
            kdv_10_dahil=Decimal("0.00"),
            kdv_20_dahil=Decimal("1200.00"),
            toplam_satis=Decimal("1200.00"),
            toplam_kdv=Decimal("200.00"),
            nakit=Decimal("200.00"),
            pos=Decimal("1000.00"),
        ),
        # Pasif cihaz
        OkcDeviceRow(
            cihaz_no=2,
            donem="10/2026",
            kdv_1_dahil=Decimal("0.00"),
            kdv_10_dahil=Decimal("0.00"),
            kdv_20_dahil=Decimal("0.00"),
            toplam_satis=Decimal("0.00"),
            toplam_kdv=Decimal("0.00"),
            nakit=Decimal("0.00"),
            pos=Decimal("0.00"),
        ),
    ]
    rows, breakdowns, label = build_okc_voucher(devices, load_config())
    assert label == "Ekim 2026"
    assert len(breakdowns) == 2
    assert breakdowns[1].aktif is False
    assert sum(r.borc for r in rows) == Decimal("1200.00")
    assert sum(r.alacak for r in rows) == Decimal("1200.00")
    assert all(r.evrak_no == "ÖKC-202610" and r.belge_turu == "MF" for r in rows)


def test_cli_end_to_end_ivd_excel(tmp_path: Path) -> None:
    wb_in = Workbook()
    ws_in = wb_in.active
    assert ws_in is not None
    ws_in.title = "OKC Bildirimleri"
    ws_in.append(
        [
            "Dönem",
            "%1 KDV'li Satışlar",
            "%10 KDV'li Satışlar",
            "%20 KDV'li Satışlar",
            "Toplam Satış Tutarı",
            "Toplam KDV Tutarı",
            "Nakit Satışlar",
            "Banka/Kredi Kartı Satışları",
        ]
    )
    ws_in.append(["10/2026", "101,00", "110,00", "0,00", "211,00", "11,00", "100,00", "111,00"])
    in_xlsx = tmp_path / "ivd_okc.xlsx"
    out_xlsx = tmp_path / "luca_okc.xlsx"
    wb_in.save(in_xlsx)

    rc = main([str(in_xlsx), "--output", str(out_xlsx)])
    assert rc == 0
    assert out_xlsx.is_file()

    wb = load_workbook(out_xlsx)
    assert wb.sheetnames == ["Fiş Aktarım Şablon", "Ekim 2026 ÖKC Özet"]
    ws = wb["Fiş Aktarım Şablon"]
    assert ws.max_column == 14
    assert ws.cell(row=2, column=2).value == "31/10/2026"


def test_read_ivd_okc_csv_and_first_sheet_fallback(tmp_path: Path) -> None:
    csv_path = tmp_path / "okc.csv"
    csv_path.write_text(
        "Dönem;%1 KDV'li Satışlar;%10 KDV'li Satışlar;%20 KDV'li Satışlar;"
        "Toplam Satış Tutarı;Toplam KDV Tutarı;Nakit Satışlar;Banka/Kredi Kartı Satışları\n"
        "10/2026;101,00;0,00;0,00;101,00;1,00;50,00;51,00\n",
        encoding="utf-8-sig",
    )
    csv_rows = read_ivd_okc(csv_path)
    assert len(csv_rows) == 1
    assert csv_rows[0].toplam_satis == Decimal("101.00")
    assert csv_rows[0].nakit == Decimal("50.00")

    wb_in = Workbook()
    ws_in = wb_in.active
    assert ws_in is not None
    ws_in.title = "Sayfa1"
    ws_in.append(
        [
            "Dönem",
            "%20 KDV'li Satışlar",
            "Toplam Satış Tutarı",
            "Toplam KDV Tutarı",
            "Nakit Satışlar",
            "Banka/Kredi Kartı Satışları",
        ]
    )
    ws_in.append(["10/2026", 120.0, 120.0, 20.0, 20.0, 100.0])
    xlsx_path = tmp_path / "fallback.xlsx"
    wb_in.save(xlsx_path)

    xl_rows = read_ivd_okc(xlsx_path)
    assert len(xl_rows) == 1
    assert xl_rows[0].kdv_20_dahil == Decimal("120.00")
    assert xl_rows[0].pos == Decimal("100.00")


def test_read_ivd_okc_rejects_xls(tmp_path: Path) -> None:
    xls_path = tmp_path / "eski.xls"
    xls_path.write_bytes(b"dummy")
    with pytest.raises(ValueError, match=r"\.xls.*\.xlsx"):
        read_ivd_okc(xls_path)
