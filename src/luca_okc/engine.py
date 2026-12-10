"""ÖKC iç yüzde ayrıştırma, kuruş mutabakatı ve Luca 14 sütun mahsup fişi motoru."""

from __future__ import annotations

import calendar
import re
from dataclasses import dataclass
from datetime import date
from decimal import ROUND_HALF_UP, Decimal

from luca_okc.config import OkcAccountConfig
from luca_okc.reader import OkcDeviceRow

ZERO = Decimal("0.00")
TWO_PLACES = Decimal("0.01")

AY_ADLARI = {
    1: "Ocak",
    2: "Şubat",
    3: "Mart",
    4: "Nisan",
    5: "Mayıs",
    6: "Haziran",
    7: "Temmuz",
    8: "Ağustos",
    9: "Eylül",
    10: "Ekim",
    11: "Kasım",
    12: "Aralık",
}


@dataclass(frozen=True, slots=True)
class Luca14Row:
    fis_no: int
    fis_tarihi: str
    fis_aciklama: str
    hesap_kodu: str
    evrak_no: str
    evrak_tarihi: str
    detay_aciklama: str
    borc: Decimal
    alacak: Decimal
    miktar: str = ""
    belge_turu: str = "MF"
    para_birimi: str = "TL"
    kur: str = ""
    doviz_tutar: str = ""

    def to_excel_row(self) -> list[object]:
        return [
            self.fis_no,
            self.fis_tarihi,
            self.fis_aciklama,
            self.hesap_kodu,
            self.evrak_no,
            self.evrak_tarihi,
            self.detay_aciklama,
            float(self.borc),
            float(self.alacak),
            self.miktar,
            self.belge_turu,
            self.para_birimi,
            self.kur,
            self.doviz_tutar,
        ]


@dataclass(frozen=True, slots=True)
class DeviceBreakdown:
    cihaz_no: int
    bolum: str
    aktif: bool
    nakit: Decimal
    pos: Decimal
    pos_hesap: str
    matrah_1: Decimal
    kdv_1: Decimal
    matrah_10: Decimal
    kdv_10: Decimal
    matrah_20: Decimal
    kdv_20: Decimal
    toplam_satis: Decimal
    toplam_kdv: Decimal


def parse_period(donem_str: str) -> tuple[int, int]:
    """'10/2026', '2026-10', '202610' veya 'Ekim 2026' biçiminden (yıl, ay) çıkarır."""
    m = re.search(r"(\d{4})\D?(\d{2})", donem_str)
    if m and 1 <= int(m.group(2)) <= 12:
        return int(m.group(1)), int(m.group(2))
    m2 = re.search(r"(\d{2})\D(\d{4})", donem_str)
    if m2 and 1 <= int(m2.group(1)) <= 12:
        return int(m2.group(2)), int(m2.group(1))
    raise ValueError(f"Dönem bilgisi ayrıştırılamadı: '{donem_str}'")


def _split_vat(gross: Decimal, rate: Decimal) -> tuple[Decimal, Decimal]:
    if gross == ZERO:
        return ZERO, ZERO
    matrah = (gross / (Decimal("1") + rate)).quantize(TWO_PLACES, rounding=ROUND_HALF_UP)
    kdv = (gross - matrah).quantize(TWO_PLACES, rounding=ROUND_HALF_UP)
    return matrah, kdv


def _reconcile_device_vat(row: OkcDeviceRow) -> tuple[dict[int, Decimal], dict[int, Decimal]]:
    """İç yüzde matrah/KDV hesaplar ve İVD Toplam KDV Tutarı ile kuruş mutabakatı yapar."""
    m1, k1 = _split_vat(row.kdv_1_dahil, Decimal("0.01"))
    m10, k10 = _split_vat(row.kdv_10_dahil, Decimal("0.10"))
    m20, k20 = _split_vat(row.kdv_20_dahil, Decimal("0.20"))

    matrahlar = {1: m1, 10: m10, 20: m20}
    kdvler = {1: k1, 10: k10, 20: k20}

    hesaplanan_kdv = k1 + k10 + k20
    fark = (row.toplam_kdv - hesaplanan_kdv).quantize(TWO_PLACES)
    if fark != ZERO:
        aktif_oranlar = [oran for oran, kdv in kdvler.items() if kdv > ZERO]
        if aktif_oranlar:
            hedef = max(aktif_oranlar, key=lambda oran: kdvler[oran])
            kdvler[hedef] = (kdvler[hedef] + fark).quantize(TWO_PLACES)
            matrahlar[hedef] = (matrahlar[hedef] - fark).quantize(TWO_PLACES)

    return matrahlar, kdvler


def build_okc_voucher(
    devices: list[OkcDeviceRow],
    config: OkcAccountConfig,
) -> tuple[list[Luca14Row], list[DeviceBreakdown], str]:
    """ÖKC bildirim satırlarından tek bir Luca 14 sütun mahsup fişi ve cihaz özetini üretir."""
    if not devices:
        raise ValueError("İşlenecek ÖKC cihaz satırı bulunamadı.")

    year, month = parse_period(devices[0].donem)
    last_day = calendar.monthrange(year, month)[1]
    fis_tarihi = date(year, month, last_day).strftime("%d/%m/%Y")
    donem_label = f"{AY_ADLARI[month]} {year}"
    evrak_no = f"ÖKC-{year}{month:02d}"
    fis_aciklama = f"{donem_label} ÖKC Satış ve Tahsilat Kaydı"

    luca_rows: list[Luca14Row] = []
    breakdowns: list[DeviceBreakdown] = []

    toplam_matrah = {1: ZERO, 10: ZERO, 20: ZERO}
    toplam_kdv = {1: ZERO, 10: ZERO, 20: ZERO}

    for dev in devices:
        if dev.is_passive:
            breakdowns.append(
                DeviceBreakdown(
                    cihaz_no=dev.cihaz_no,
                    bolum="Pasif (Satış Yok)",
                    aktif=False,
                    nakit=ZERO,
                    pos=ZERO,
                    pos_hesap="-",
                    matrah_1=ZERO,
                    kdv_1=ZERO,
                    matrah_10=ZERO,
                    kdv_10=ZERO,
                    matrah_20=ZERO,
                    kdv_20=ZERO,
                    toplam_satis=ZERO,
                    toplam_kdv=ZERO,
                )
            )
            continue

        sadece_20 = (
            dev.kdv_20_dahil > ZERO and dev.kdv_1_dahil == ZERO and dev.kdv_10_dahil == ZERO
        )
        pos_hesap = config.pos_sadece_20 if sadece_20 else config.pos_diger
        bolum = config.pos_sadece_20_etiket if sadece_20 else config.pos_diger_etiket

        matrahlar, kdvler = _reconcile_device_vat(dev)
        for oran in (1, 10, 20):
            toplam_matrah[oran] += matrahlar[oran]
            toplam_kdv[oran] += kdvler[oran]

        if dev.nakit > ZERO:
            luca_rows.append(
                Luca14Row(
                    fis_no=1,
                    fis_tarihi=fis_tarihi,
                    fis_aciklama=fis_aciklama,
                    hesap_kodu=config.kasa_hesap,
                    evrak_no=evrak_no,
                    evrak_tarihi=fis_tarihi,
                    detay_aciklama=(
                        f"{donem_label} ÖKC Nakit Tahsilat - Cihaz {dev.cihaz_no} ({bolum})"
                    ),
                    borc=dev.nakit,
                    alacak=ZERO,
                )
            )

        if dev.pos > ZERO:
            luca_rows.append(
                Luca14Row(
                    fis_no=1,
                    fis_tarihi=fis_tarihi,
                    fis_aciklama=fis_aciklama,
                    hesap_kodu=pos_hesap,
                    evrak_no=evrak_no,
                    evrak_tarihi=fis_tarihi,
                    detay_aciklama=(
                        f"{donem_label} ÖKC POS Tahsilat - Cihaz {dev.cihaz_no} ({bolum})"
                    ),
                    borc=dev.pos,
                    alacak=ZERO,
                )
            )

        breakdowns.append(
            DeviceBreakdown(
                cihaz_no=dev.cihaz_no,
                bolum=bolum,
                aktif=True,
                nakit=dev.nakit,
                pos=dev.pos,
                pos_hesap=pos_hesap,
                matrah_1=matrahlar[1],
                kdv_1=kdvler[1],
                matrah_10=matrahlar[10],
                kdv_10=kdvler[10],
                matrah_20=matrahlar[20],
                kdv_20=kdvler[20],
                toplam_satis=dev.toplam_satis,
                toplam_kdv=dev.toplam_kdv,
            )
        )

    gelir_kdv_specs = [
        (1, config.gelir_1, config.kdv_1),
        (10, config.gelir_10, config.kdv_10),
        (20, config.gelir_20, config.kdv_20),
    ]
    for oran, gelir_hesap, kdv_hesap in gelir_kdv_specs:
        if toplam_matrah[oran] > ZERO:
            luca_rows.append(
                Luca14Row(
                    fis_no=1,
                    fis_tarihi=fis_tarihi,
                    fis_aciklama=fis_aciklama,
                    hesap_kodu=gelir_hesap,
                    evrak_no=evrak_no,
                    evrak_tarihi=fis_tarihi,
                    detay_aciklama=f"{donem_label} %{oran} KDV'li ÖKC Satış Matrahı",
                    borc=ZERO,
                    alacak=toplam_matrah[oran],
                )
            )
        if toplam_kdv[oran] > ZERO:
            luca_rows.append(
                Luca14Row(
                    fis_no=1,
                    fis_tarihi=fis_tarihi,
                    fis_aciklama=fis_aciklama,
                    hesap_kodu=kdv_hesap,
                    evrak_no=evrak_no,
                    evrak_tarihi=fis_tarihi,
                    detay_aciklama=f"{donem_label} %{oran} Hesaplanan ÖKC KDV",
                    borc=ZERO,
                    alacak=toplam_kdv[oran],
                )
            )

    borc_top = sum((r.borc for r in luca_rows), ZERO)
    alacak_top = sum((r.alacak for r in luca_rows), ZERO)
    if borc_top != alacak_top:
        raise ValueError(
            f"ÖKC fişi dengesiz! Borç={borc_top:.2f}, Alacak={alacak_top:.2f}, "
            f"Fark={borc_top - alacak_top:.2f}"
        )

    return luca_rows, breakdowns, donem_label
