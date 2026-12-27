"""
EKAP Pro - Konfigürasyon
Tüm ayarları buradan yönet, kodlara dokunma.

KLASÖR YAPISI (önerilen):
    ekap_pro/
    ├── main.py
    ├── config.py
    ├── modules/
    ├── indirmeler/      <- EKAP'tan indirilen ZIP'ler buraya gelir
    │   └── ihale_001/   <- ZIP açılınca alt klasörler oluşur
    │       ├── idari_sartname.docx
    │       ├── sozlesme.docx
    │       └── birim_fiyat.docx
    └── raporlar/        <- Excel raporları buraya kaydedilir
"""

import os

# Scriptin bulunduğu klasör — config.py neredeyse orası BASE_DIR olur
BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# Word dosyalarının bulunduğu ana klasör — alt klasörler otomatik taranır
# EKAP botundan gelen ZIP'ler de buraya indirilir
HEDEF_KLASOR = os.path.join(BASE_DIR, "indirmeler")

# Excel raporlarının kaydedileceği klasör
KAYIT_KLASORU = os.path.join(BASE_DIR, "raporlar")

# Klasörler yoksa otomatik oluştur
os.makedirs(HEDEF_KLASOR, exist_ok=True)
os.makedirs(KAYIT_KLASORU, exist_ok=True)

# ─── EKAP WEB ─────────────────────────────────────────────────────────────────
EKAP_ARAMA_URL = "https://ekapv2.kik.gov.tr/ekap/search"
DOWNLOAD_TIMEOUT = 30
CAPTCHA_WAIT = 60
ISTEK_ARALIK = 1.5

# ─── EXCEL SUTUNLARI ──────────────────────────────────────────────────────────
IHALE_SUTUNLARI = [
    "Klasör", "İhale Kayıt No", "İdare Adı", "İş Adı",
    "Adres", "Telefon", "Faks", "E-Posta",
    "İş Miktarı", "İş Yeri", "Yetkili Kişi", "İş Süresi",
    "İhale Tarihi", "İhale Saati", "İhale Yeri", "Teminat", "Ek Bilgiler",
]

BIRIM_FIYAT_SUTUNLARI = [
    "İhale/İş Adı", "İKN", "Kısım", "Sıra No",
    "İş Kalemi Açıklaması", "Birim", "Miktar",
]

# ─── RENKLER ──────────────────────────────────────────────────────────────────
RENK_BASLIK   = "#1F497D"
RENK_BEYAZ    = "#FFFFFF"
RENK_ACIK_GRI = "#F2F2F2"

# ─── LOGLAMA ──────────────────────────────────────────────────────────────────
LOG_LEVEL = "INFO"  # DEBUG | INFO | WARNING | ERROR
