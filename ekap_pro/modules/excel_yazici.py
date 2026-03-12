"""
EKAP Pro - Excel Yazıcı
"""

import os
import logging
from datetime import datetime

import pandas as pd
import xlsxwriter

logger = logging.getLogger(__name__)

RENK_BASLIK      = "#1F497D"   # Koyu mavi
RENK_WEB_BASLIK  = "#17375E"   # Daha koyu — web sütunları
RENK_ALT_SAT     = "#EBF1F7"   # Açık mavi
RENK_BEYAZ       = "#FFFFFF"
RENK_YESIL       = "#E2EFDA"   # Birim fiyat ihale ayracı
RENK_TURUNCU     = "#FCE4D6"   # Web verisi olan satırlar

# Sütun sırası — web verileri önce, word verileri sonra
IHALE_SUTUNLARI = [
    # Kimlik
    "İhale Kayıt No (IKN)",
    # Web'den gelen
    "İhale Türü",
    "İhale Usulü",
    "İhale Durumu",
    "e-İhale",
    "İlan Tarihi",
    "Branş Kodu",
    "Yaklaşık Maliyet",
    "İtirazen Şikayet Bedeli",
    # Word'den gelen
    "İdare Adı",
    "İş Adı",
    "Adres",
    "Telefon",
    "Faks",
    "E-Posta",
    "İş Miktarı / Türü",
    "İşin Yapılacağı Yer",
    "Yetkili Kişi",
    "İş Süresi",
    "İhale Tarihi",
    "İhale Saati",
    "İhale Yeri",
    "Teminat",
    # Sözleşme sonuçları (web'den)
    "Sözleşme Bedeli",
    "Sözleşme Tarihi",
    "Yüklenici",
    "En Yüksek Teklif",
    "En Düşük Teklif",
    # Klasör
    "Klasör",
]

BIRIM_FIYAT_SUTUNLARI = [
    "İhale Kayıt No (IKN)",
    "İhale/İş Adı",
    "Kısım",
    "Sıra No",
    "İş Kalemi Açıklaması",
    "Birim",
    "Miktar",
]

# Web'den gelen sütunlar (farklı renk için)
WEB_SUTUNLARI = {
    "İhale Türü", "İhale Usulü", "İhale Durumu", "e-İhale",
    "İlan Tarihi", "Branş Kodu", "Yaklaşık Maliyet", "İtirazen Şikayet Bedeli",
    "Sözleşme Bedeli", "Sözleşme Tarihi", "Yüklenici",
    "En Yüksek Teklif", "En Düşük Teklif",
}


def _gen(df, sutun, min_g=12, max_g=60):
    baslik = len(str(sutun))
    veri = 0
    if not df.empty and sutun in df.columns:
        v = df[sutun].astype(str).head(100).map(len).max()
        veri = 0 if pd.isna(v) else int(v)
    return max(min_g, min(max_g, max(baslik, veri) + 2))


def excel_raporu_olustur(ihale_listesi, birim_fiyat_listesi, kayit_klasoru, dosya_adi=None):
    os.makedirs(kayit_klasoru, exist_ok=True)

    if not dosya_adi:
        tarih = datetime.now().strftime("%Y-%m-%d_%H-%M")
        dosya_adi = f"EKAP_Analiz_{tarih}.xlsx"

    tam_yol = os.path.join(kayit_klasoru, dosya_adi)
    logger.info(f"\n📊 Excel raporu yazılıyor: {dosya_adi}")

    wb = xlsxwriter.Workbook(tam_yol)

    # ── FORMATLAR ────────────────────────────────────────────────────────────
    def fmt(extra={}):
        base = {"text_wrap": True, "valign": "top", "border": 1, "font_size": 9}
        base.update(extra)
        return wb.add_format(base)

    f_baslik_word = fmt({"bold": True, "align": "center", "valign": "vcenter",
                         "fg_color": RENK_BASLIK, "font_color": RENK_BEYAZ, "font_size": 10})
    f_baslik_web  = fmt({"bold": True, "align": "center", "valign": "vcenter",
                         "fg_color": RENK_WEB_BASLIK, "font_color": RENK_BEYAZ, "font_size": 10})
    f_hucre       = fmt()
    f_hucre_alt   = fmt({"fg_color": RENK_ALT_SAT})
    f_hucre_web   = fmt({"fg_color": "#DEEAF1"})   # Web verisi olan hücreler hafif mavi
    f_ayrac       = fmt({"bold": True, "align": "center", "valign": "vcenter",
                         "fg_color": RENK_YESIL, "font_size": 10})

    # ── SEKME 1: İHALE BİLGİLERİ ─────────────────────────────────────────────
    df1 = pd.DataFrame(ihale_listesi) if ihale_listesi else pd.DataFrame()
    mevcut = [s for s in IHALE_SUTUNLARI if s in (df1.columns if not df1.empty else [])]
    if df1.empty:
        mevcut = IHALE_SUTUNLARI
        df1 = pd.DataFrame(columns=mevcut)
    else:
        # Eksik sütunları boş ekle
        for s in IHALE_SUTUNLARI:
            if s not in df1.columns:
                df1[s] = ""
        df1 = df1[IHALE_SUTUNLARI]

    ws1 = wb.add_worksheet("İhale_Bilgileri")
    ws1.freeze_panes(1, 2)  # IKN ve İhale Türü freeze
    ws1.set_zoom(85)

    for col_i, baslik in enumerate(df1.columns):
        f_b = f_baslik_web if baslik in WEB_SUTUNLARI else f_baslik_word
        ws1.write(0, col_i, baslik, f_b)
        ws1.set_column(col_i, col_i, _gen(df1, baslik))
    ws1.set_row(0, 28)

    for row_i, row in df1.iterrows():
        ws1.set_row(row_i + 1, 45)
        for col_i, (sutun, deger) in enumerate(row.items()):
            deger_str = "" if pd.isna(deger) or deger is None else str(deger)
            # Web sütunları farklı renk
            if sutun in WEB_SUTUNLARI and deger_str:
                f = f_hucre_web
            elif row_i % 2 == 0:
                f = f_hucre
            else:
                f = f_hucre_alt
            ws1.write(row_i + 1, col_i, deger_str, f)

    logger.info(f"  ✓ İhale_Bilgileri: {len(df1)} kayıt")

    # ── SEKME 2: BİRİM FİYATLAR ──────────────────────────────────────────────
    df2 = pd.DataFrame(birim_fiyat_listesi) if birim_fiyat_listesi else pd.DataFrame()
    if df2.empty:
        df2 = pd.DataFrame(columns=BIRIM_FIYAT_SUTUNLARI)
    else:
        for s in BIRIM_FIYAT_SUTUNLARI:
            if s not in df2.columns:
                df2[s] = ""
        mevcut2 = [s for s in BIRIM_FIYAT_SUTUNLARI if s in df2.columns]
        df2 = df2[mevcut2]

    ws2 = wb.add_worksheet("Birim_Fiyatlar")
    ws2.freeze_panes(1, 0)
    ws2.set_zoom(90)

    for col_i, baslik in enumerate(df2.columns):
        ws2.write(0, col_i, baslik, f_baslik_word)
        ws2.set_column(col_i, col_i, _gen(df2, baslik))
    ws2.set_row(0, 28)

    mevcut_ikn = None
    renk_toggle = False
    for row_i, row in df2.iterrows():
        ikn = str(row.get("İhale Kayıt No (IKN)", "") or "")
        # IKN değişince ayraç satırı
        if ikn and ikn != mevcut_ikn:
            if mevcut_ikn is not None:
                # Boş ayraç satırı
                ws2.set_row(row_i + 1, 8)
                for col_i in range(len(df2.columns)):
                    ws2.write(row_i + 1, col_i, "", f_ayrac)
            mevcut_ikn = ikn
            renk_toggle = not renk_toggle

        f = f_hucre if renk_toggle else f_hucre_alt
        ws2.set_row(row_i + 1, 30)
        for col_i, deger in enumerate(row):
            deger_str = "" if pd.isna(deger) or deger is None else str(deger)
            ws2.write(row_i + 1, col_i, deger_str, f)

    logger.info(f"  ✓ Birim_Fiyatlar: {len(df2)} kalem")

    wb.close()
    logger.info(f"\n✅ RAPOR HAZIR: {tam_yol}")
    return tam_yol
