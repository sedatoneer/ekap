"""
EKAP Pro - Ana Program
"""

import os
import sys
import logging
from datetime import datetime

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from config import HEDEF_KLASOR, KAYIT_KLASORU, LOG_LEVEL
from modules.zip_acici import zip_ac
from modules.word_okuyucu import klasor_tara
from modules.excel_yazici import excel_raporu_olustur


def loglama_ayarla():
    log_dosya = os.path.join(KAYIT_KLASORU, "ekap_log.txt")
    handlers = [logging.StreamHandler()]
    try:
        handlers.append(logging.FileHandler(log_dosya, encoding="utf-8", mode="a"))
    except Exception:
        pass
    logging.basicConfig(
        level=getattr(logging, LOG_LEVEL.upper(), logging.INFO),
        format="%(asctime)s │ %(levelname)-7s │ %(message)s",
        datefmt="%H:%M:%S",
        handlers=handlers,
    )


def menu_goster():
    print("\n" + "=" * 65)
    print("  EKAP PRO - İHALE ANALİZ SİSTEMİ")
    print("=" * 65)
    print(f"  Hedef Klasör : {HEDEF_KLASOR}")
    print(f"  Kayıt Klasörü: {KAYIT_KLASORU}")
    print("-" * 65)
    print("  [1] Word dosyalarını analiz et → Excel raporu oluştur")
    print("  [2] ZIP dosyalarını aç")
    print("  [3] ZIP aç + Word analiz et + Excel oluştur (TAM)")
    print("  [4] EKAP Bot → İndir + Web verisi çek + Analiz et (TAM OTOMASYON)")
    print("  [5] Çıkış")
    print("=" * 65)
    return input("\nSeçiminiz [1-5]: ").strip()


def word_analiz_et(web_verileri: dict = None):
    """ZIP aç + Word oku + Web verisiyle eşleştir + Excel yaz"""
    print(f"\n📂 Klasör taranıyor: {HEDEF_KLASOR}")
    ihaleler, birim_fiyatlar = klasor_tara(HEDEF_KLASOR, web_verileri)

    if not ihaleler and not birim_fiyatlar:
        print("\n⚠️  Hiç veri bulunamadı. Klasörde .docx dosyası var mı?")
        return

    rapor_yolu = excel_raporu_olustur(ihaleler, birim_fiyatlar, KAYIT_KLASORU)
    print(f"\n{'='*65}")
    print(f"  ✅ TAMAMLANDI")
    print(f"{'='*65}")
    print(f"  📊 {len(ihaleler)} ihale | {len(birim_fiyatlar)} birim fiyat kalemi")
    if web_verileri:
        eslesen = sum(1 for ih in ihaleler if ih.get("Yaklaşık Maliyet") or ih.get("İhale Türü"))
        print(f"  🌐 {eslesen} ihale web verisiyle eşleşti")
    print(f"  💾 Rapor: {rapor_yolu}")


def zip_ac_gorev():
    sonuc = zip_ac(HEDEF_KLASOR)
    print(f"\n✅ ZIP işlemi: {sonuc['acilan']} açıldı, {sonuc['hata']} hata")


def tam_analiz():
    zip_ac_gorev()
    word_analiz_et()


def tam_otomasyon():
    """
    TAM OTOMASYON:
    1. Bot → EKAP sitesine git, web verilerini çek, ZIP'leri indir
    2. ZIP'leri aç
    3. Word'leri oku + web verisiyle IKN üzerinden eşleştir
    4. Excel raporu oluştur
    """
    from modules.ekap_bot import EkapBot

    print("\n🤖 TAM OTOMASYON başlatılıyor...")
    print("   Adımlar: Web verisi çek → İndir → ZIP aç → Word oku → Excel\n")

    # 1. Bot çalıştır
    bot = EkapBot(indirme_klasoru=HEDEF_KLASOR)
    web_verileri = bot.baslat()

    print(f"\n📦 ZIP'ler açılıyor...")
    zip_ac(HEDEF_KLASOR)

    print(f"\n📖 Word dosyaları okunuyor ve web verisiyle eşleştiriliyor...")
    word_analiz_et(web_verileri)


def main():
    loglama_ayarla()

    if len(sys.argv) > 1:
        arg = sys.argv[1].lower()
        if arg == "word":       word_analiz_et()
        elif arg == "zip":      zip_ac_gorev()
        elif arg in ("all","tam"): tam_analiz()
        elif arg == "bot":      tam_otomasyon()
        else:
            print(f"Kullanım: py main.py [word|zip|all|bot]")
        return

    while True:
        secim = menu_goster()
        if secim == "1":    word_analiz_et()
        elif secim == "2":  zip_ac_gorev()
        elif secim == "3":  tam_analiz()
        elif secim == "4":  tam_otomasyon()
        elif secim == "5":
            print("\nÇıkılıyor...")
            break
        else:
            print("Geçersiz seçim.")
        input("\nDevam etmek için ENTER'a basın...")


if __name__ == "__main__":
    main()
