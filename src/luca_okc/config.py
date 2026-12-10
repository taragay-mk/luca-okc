"""ÖKC hesap planı ve cihaz sınıflandırma yapılandırması."""

from __future__ import annotations

import json
from dataclasses import dataclass
from pathlib import Path


@dataclass(frozen=True, slots=True)
class OkcAccountConfig:
    kasa_hesap: str = "100.01.0001"
    pos_sadece_20: str = "108.01.0001"
    pos_sadece_20_etiket: str = "Genel (%20)"
    pos_diger: str = "108.01.0002"
    pos_diger_etiket: str = "Tesis (%1/%10)"
    gelir_1: str = "600.01.0001"
    gelir_10: str = "600.01.0010"
    gelir_20: str = "600.01.0020"
    kdv_1: str = "391.01.01"
    kdv_10: str = "391.01.10"
    kdv_20: str = "391.01.20"


def load_config(path: Path | None = None) -> OkcAccountConfig:
    """Varsayılan THP hesap planını yükler; varsa kullanıcı JSON'u ile günceller."""
    base = OkcAccountConfig()
    if path is None:
        return base
    raw = json.loads(path.read_text(encoding="utf-8"))
    kwargs = {
        field: str(raw[field]).strip()
        for field in base.__dataclass_fields__
        if field in raw and str(raw[field]).strip()
    }
    return OkcAccountConfig(**kwargs)
