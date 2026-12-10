"""İVD ÖKC okuyucu, iç yüzde/kuruş mutabakatı ve Luca 14 sütun Excel testleri."""

from __future__ import annotations

from decimal import Decimal
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook

from luca_okc.cli import main
from luca_okc.config import load_config
from luca_okc.engine import build_okc_voucher
from luca_okc.reader import OkcDeviceRow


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
    df = pd.DataFrame(
        [
            {
                "Dönem": "10/2026",
                "%1 KDV'li Satışlar": "101,00",
                "%10 KDV'li Satışlar": "110,00",
                "%20 KDV'li Satışlar": "0,00",
                "Toplam Satış Tutarı": "211,00",
                "Toplam KDV Tutarı": "11,00",
                "Nakit Satışlar": "100,00",
                "Banka/Kredi Kartı Satışları": "111,00",
            }
        ]
    )
    in_xlsx = tmp_path / "ivd_okc.xlsx"
    out_xlsx = tmp_path / "luca_okc.xlsx"
    with pd.ExcelWriter(in_xlsx, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="OKC Bildirimleri", index=False)

    rc = main([str(in_xlsx), "--output", str(out_xlsx)])
    assert rc == 0
    assert out_xlsx.is_file()

    wb = load_workbook(out_xlsx)
    assert wb.sheetnames == ["Fiş Aktarım Şablon", "Ekim 2026 ÖKC Özet"]
    ws = wb["Fiş Aktarım Şablon"]
    assert ws.max_column == 14
    assert ws.cell(row=2, column=2).value == "31/10/2026"
