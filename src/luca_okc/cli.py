"""CLI giriş noktası."""

from __future__ import annotations

import argparse
from decimal import Decimal
from pathlib import Path

from rich import box
from rich.console import Console
from rich.table import Table

from luca_okc import __version__
from luca_okc.config import load_config
from luca_okc.engine import build_okc_voucher
from luca_okc.excel import write_okc_excel
from luca_okc.reader import read_ivd_okc


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="luca-okc",
        description=(
            "İVD Yeni Nesil ÖKC aylık satış bildirim Excel/CSV dosyasından "
            "Luca MMP 14 sütunlu mahsup fişi Excel (.xlsx) dosyası üretir."
        ),
    )
    parser.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    parser.add_argument(
        "input_file",
        type=Path,
        help="İVD ÖKC aylık satış bildirim dosyası (.xlsx veya .csv).",
    )
    parser.add_argument(
        "-o",
        "--output",
        type=Path,
        default=None,
        help="Çıktı Excel dosya yolu (varsayılan: <input_stem>_Luca_OKC.xlsx).",
    )
    parser.add_argument(
        "--config",
        type=Path,
        default=None,
        help="Opsiyonel firma hesap planı JSON dosyası.",
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    args = _build_parser().parse_args(argv)
    console = Console()

    input_path = args.input_file.resolve()
    if not input_path.is_file():
        console.print(f"[red]Dosya bulunamadı: {input_path}[/red]")
        return 1

    config = load_config(args.config)
    devices = read_ivd_okc(input_path)
    luca_rows, breakdowns, donem_label = build_okc_voucher(devices, config)

    output_path = (
        args.output.resolve()
        if args.output is not None
        else input_path.with_name(f"{input_path.stem}_Luca_OKC.xlsx")
    )
    write_okc_excel(luca_rows, breakdowns, donem_label, output_path)

    tbl = Table(title=f"{donem_label} ÖKC Cihaz Özeti", box=box.SIMPLE_HEAVY)
    tbl.add_column("Cihaz", justify="right")
    tbl.add_column("Bölüm")
    tbl.add_column("Durum", justify="center")
    tbl.add_column("Nakit", justify="right")
    tbl.add_column("POS", justify="right")
    tbl.add_column("Toplam Satış", justify="right")
    tbl.add_column("Toplam KDV", justify="right")

    for b in breakdowns:
        durum_str = "[green]Aktif[/green]" if b.aktif else "[dim]Pasif[/dim]"
        tbl.add_row(
            str(b.cihaz_no),
            b.bolum,
            durum_str,
            f"{b.nakit:,.2f}",
            f"{b.pos:,.2f}",
            f"{b.toplam_satis:,.2f}",
            f"{b.toplam_kdv:,.2f}",
        )

    borc_top = sum((r.borc for r in luca_rows), Decimal("0.00"))
    alacak_top = sum((r.alacak for r in luca_rows), Decimal("0.00"))
    console.print(tbl)
    console.print(
        f"[bold green]✓ Denge:[/bold green] Borç {borc_top:,.2f} TL = Alacak {alacak_top:,.2f} TL"
    )
    console.print(f"[bold green]✓ Çıktı:[/bold green] {output_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
