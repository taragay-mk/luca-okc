# luca-okc

İnteraktif Vergi Dairesi (İVD) **Yeni Nesil ÖKC Aylık Satış Rapor Bildirimi** (`.xlsx` / `.csv`) dosyalarından **kuruşu kuruşuna denk** (`Decimal` hassasiyetli), e-Defter uyumlu **Luca MMP 14 sütunlu mahsup fişi Excel (`.xlsx`)** dosyası ve özet kontrol tablosu üreten çevrimdışı CLI aracı.

---

## Kurulum

### Linux (CachyOS / Arch)
```bash
sudo pacman -S git uv
uv tool install git+https://github.com/taragay-mk/luca-okc.git
```

### Windows 11 (PowerShell)
```powershell
winget install --id=Git.Git -e
winget install --id=astral-sh.uv -e
uv tool install git+https://github.com/taragay-mk/luca-okc.git
```

---

## Kullanım

```bash
# Standart İVD ÖKC Excel/CSV dosyasından Luca mahsup fişi üret
luca-okc ivd_okc_202610.xlsx

# Özel çıktı yolu ve firma hesap planı config'i ile
luca-okc ivd_okc_202610.xlsx --config ./okc_config.json --output Luca_OKC_202610.xlsx
```

### Temel Muhasebe Kuralları
* **Pasif Cihaz Kuralı:** `Toplam Satış Tutarı = 0` ve `Toplam KDV Tutarı = 0` olan cihazlar muhasebe fişine dahil edilmez; yalnızca özet sekmesinde bilgi amaçlı gösterilir.
* **İç Yüzde & Kuruş Mutabakatı:** `%1`, `%10` ve `%20` KDV dahil satışlardan iç yüzde ile matrah ve KDV ayrıştırılır. İVD raporundaki `Toplam KDV Tutarı` ile hesaplanan KDV toplamı arasında kuruş yuvarlama farkı çıkarsa fark en yüksek KDV dilimine yansıtılarak raporla tam mutabakat sağlanır.
* **Cihaz Bazlı Tahsilat:** Her aktif cihazın Nakit (`100`) ve Banka/Kredi Kartı POS (`108`) tahsilatı ayrı borç satırı olarak yazılır.
* **Luca 14 Sütun Şablonu:** `Fiş No = 1`, `Fiş Tarihi = Ay Sonu (GG/AA/YYYY)`, `Evrak No = ÖKC-YYYYAA`, `Belge Türü = MF`, `Para Birimi = TL`.

### Opsiyonel Firma Hesap Planı (`okc_config.json`)
Farklı KDV profillerine (ör. yalnızca `%20` satış yapan cihazlar vs `%1`/`%10` satış yapan cihazlar) özel POS ve 600/391 alt hesapları tanımlamak için `--config` parametresini kullanabilirsiniz (bu dosya `.gitignore` içindedir):

```json
{
  "kasa_hesap": "100.01.0001",
  "pos_sadece_20": "108.01.0001",
  "pos_sadece_20_etiket": "Bölüm A",
  "pos_diger": "108.01.0002",
  "pos_diger_etiket": "Bölüm B",
  "gelir_1": "600.01.0001",
  "gelir_10": "600.01.0010",
  "gelir_20": "600.01.0020",
  "kdv_1": "391.01.01",
  "kdv_10": "391.01.10",
  "kdv_20": "391.01.20"
}
```

---

## Geliştirme & Yerel Kontroller

```bash
uv sync --dev
uv run ruff check src tests
uv run ruff format --check src tests
uv run pytest -v
```

## Lisans

MIT
