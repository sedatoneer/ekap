"""
EKAP Pro - EKAP Bot
Her ihale için:
  1. İhale satırındaki web bilgilerini çeker (IKN, tür, usul, durum, maliyet vs.)
  2. ZIP dosyasını indirir
  3. IKN'yi döndürür → word_okuyucu ile eşleştirme için
"""

import os
import re
import time
import logging
from dataclasses import dataclass, field
from pathlib import Path

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.service import Service
from webdriver_manager.chrome import ChromeDriverManager

logger = logging.getLogger(__name__)

ISTEK_ARALIK = 1.5


# ─── WEB VERİSİ MODELİ ───────────────────────────────────────────────────────

@dataclass
class WebVerisi:
    ikn: str = ""
    ilan_tarihi: str = ""
    ihale_turu: str = ""
    ihale_usulu: str = ""
    ihale_durumu: str = ""
    e_ihale: str = ""
    yaklasik_maliyet: str = ""
    brans_kodu: str = ""
    isin_yapilacagi_yer: str = ""
    ihale_yeri_web: str = ""
    itiraz_basvuru_bedeli: str = ""
    sozlesme_bedeli: str = ""
    sozlesme_tarihi: str = ""
    yuklenici: str = ""
    en_yuksek_teklif: str = ""
    en_dusuk_teklif: str = ""


def _temizle(text: str) -> str:
    if not text:
        return ""
    return re.sub(r"\s+", " ", str(text)).strip()


# ─── BOT ─────────────────────────────────────────────────────────────────────

class EkapBot:
    def __init__(self, indirme_klasoru: str):
        self.indirme_klasoru = str(Path(indirme_klasoru).resolve())
        Path(self.indirme_klasoru).mkdir(parents=True, exist_ok=True)
        self.driver = None
        self.wait = None
        # IKN → WebVerisi sözlüğü — word_okuyucu'ya verilecek
        self.web_verileri: dict[str, WebVerisi] = {}

    def _driver_baslat(self):
        options = webdriver.ChromeOptions()
        options.add_argument("--start-maximized")
        options.add_experimental_option("detach", True)
        prefs = {
            "download.default_directory": self.indirme_klasoru,
            "download.prompt_for_download": False,
            "download.directory_upgrade": True,
        }
        options.add_experimental_option("prefs", prefs)
        self.driver = webdriver.Chrome(
            service=Service(ChromeDriverManager().install()),
            options=options,
        )
        self.wait = WebDriverWait(self.driver, 20)

    def baslat(self) -> dict:
        """
        Botu başlatır, ihaleleri işler.
        Returns: {ikn: WebVerisi} sözlüğü
        """
        self._driver_baslat()
        driver = self.driver

        try:
            driver.get("https://ekapv2.kik.gov.tr/ekap/search")

            print("\n" + "=" * 60)
            print("  EKAP PRO - İNDİRME BOTU")
            print("=" * 60)
            print(f"  İndirme klasörü: {self.indirme_klasoru}")
            print("-" * 60)
            print("  1. Filtreleri ayarlayın ve 'Sorgula'ya basın")
            print("  2. Sonuçlar yüklenince ENTER'a basın")
            input("\n  Hazır olunca ENTER'a basın...")

            # Tüm ihale kartlarını bul
            kartlar = driver.find_elements(By.CSS_SELECTOR, "ihale-liste-item")
            toplam = len(kartlar)

            if toplam == 0:
                print("  ⚠️  İhale kartı bulunamadı!")
                return {}

            print(f"\n  {toplam} ihale bulundu. İşleniyor...\n")

            ana_pencere = driver.current_window_handle
            indirilen = 0
            hatali = 0

            for i in range(toplam):
                try:
                    print(f"  [{i+1}/{toplam}] ", end="", flush=True)

                    # Kartları her iterasyonda yeniden bul (DOM refresh'e karşı)
                    kartlar = driver.find_elements(By.CSS_SELECTOR, "ihale-liste-item")
                    if i >= len(kartlar):
                        print("kart kayboldu.")
                        hatali += 1
                        continue

                    kart = kartlar[i]

                    # Web verisini karttan çek (popup gerekmez)
                    web = self._karttan_veri_cek(kart)
                    if web and web.ikn:
                        self.web_verileri[web.ikn] = web
                        print(f"IKN:{web.ikn} [{web.ihale_turu}/{web.ihale_usulu}] | ", end="", flush=True)

                    # Download butonu var mı? (bazı kartlarda yok - ör: tasarım yarışması)
                    indir_butonlari = kart.find_elements(By.CSS_SELECTOR, "dx-button#download-button")
                    if not indir_butonlari:
                        print("indirme butonu yok, atlanıyor.")
                        continue

                    # Butona scroll + tıkla
                    btn = indir_butonlari[0]
                    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", btn)
                    time.sleep(0.8)
                    btn.click()
                    time.sleep(1)

                    # "İhale Dokümanı" seçeneğini tıkla (popover listesi açılır)
                    adaylar = driver.find_elements(
                        By.XPATH,
                        "//div[contains(@class,'dx-list-item') and contains(.,'İhale Dokümanı')]"
                    )
                    tiklandi = False
                    for aday in adaylar:
                        if aday.is_displayed():
                            aday.click()
                            tiklandi = True
                            break

                    if not tiklandi:
                        print("menü bulunamadı.")
                        hatali += 1
                        continue

                    # Yeni sekme açıldı mı?
                    time.sleep(1.5)
                    if len(driver.window_handles) > 1:
                        yeni = [p for p in driver.window_handles if p != ana_pencere][0]
                        driver.switch_to.window(yeni)
                        time.sleep(2)

                        # CAPTCHA kontrolü
                        captcha = driver.find_elements(By.XPATH, "//*[contains(text(),'Doğrula')]")
                        if captcha:
                            print(f"\n  ⚠️  CAPTCHA! Çöz ve Doğrula'ya bas.")
                            input("  İndirme başladıysa ENTER'a bas...")
                        else:
                            time.sleep(4)

                        driver.close()
                        driver.switch_to.window(ana_pencere)
                    else:
                        time.sleep(3)

                    time.sleep(ISTEK_ARALIK)
                    print("✓ indirildi")
                    indirilen += 1

                except Exception as e:
                    print(f"HATA: {e}")
                    hatali += 1
                    for h in driver.window_handles:
                        if h != ana_pencere:
                            try:
                                driver.switch_to.window(h)
                                driver.close()
                            except Exception:
                                pass
                    try:
                        driver.switch_to.window(ana_pencere)
                    except Exception:
                        pass

            print(f"\n  ✅ Tamamlandı: {indirilen} indirildi, {hatali} hata")
            print(f"  📋 {len(self.web_verileri)} ihale web verisi çekildi")
            print(f"  📁 Konum: {self.indirme_klasoru}")

        except Exception as e:
            logger.error(f"Kritik hata: {e}")

        return self.web_verileri

    def _karttan_veri_cek(self, kart) -> WebVerisi:
        """
        HTML yapısına göre ihale kartından veri çeker:
          .ikn         → IKN
          .ihale       → İhale adı (is_adi için)
          .idare       → İdare adı
          .il-saat     → İl + Tarih/Saat
          .badges span → Durum / Tür / Usul
        """
        w = WebVerisi()
        try:
            # IKN
            ikn_el = kart.find_elements(By.CSS_SELECTOR, "span.ikn")
            if ikn_el:
                w.ikn = _temizle(ikn_el[0].text)

            # İhale tarihi + il
            il_saat_el = kart.find_elements(By.CSS_SELECTOR, "span.il-saat")
            if il_saat_el:
                il_saat = _temizle(il_saat_el[0].text)
                # Format: "ÇANAKKALE, 15.04.2026 11:30"
                tarih_m = re.search(r"(\d{2}\.\d{2}\.\d{4})", il_saat)
                if tarih_m:
                    w.ilan_tarihi = tarih_m.group(1)

            # Badge'lerden tür, usul ve durum
            badge_el = kart.find_elements(By.CSS_SELECTOR, "div.badges span.badge")
            for badge in badge_el:
                metin = _temizle(badge.text)
                if not metin:
                    continue
                # CSS sınıfına göre ayır
                cls = badge.get_attribute("class") or ""
                if "badge--success" in cls or "badge--info" in cls:
                    # İhale durumu: "Katılıma Açık", "İhale Yapıldı" vs.
                    w.ihale_durumu = metin
                elif "badge--warning" in cls or "badge--primary" in cls or \
                     "badge--danger" in cls or "badge--purple" in cls:
                    # İhale türü: Yapım / Mal / Hizmet / Danışmanlık
                    w.ihale_turu = metin
                elif "badge--secondary" in cls:
                    # İhale usulü: "Açık", "Belli İstekliler Arasında", "Pazarlık" vs.
                    w.ihale_usulu = _temizle(metin)

        except Exception as e:
            logger.debug(f"Kart veri hatası: {e}")

        return w





if __name__ == "__main__":
    import sys
    logging.basicConfig(level=logging.INFO, format="%(levelname)s | %(message)s")
    klasor = sys.argv[1] if len(sys.argv) > 1 else input("İndirme klasörü: ").strip()
    bot = EkapBot(indirme_klasoru=klasor)
    bot.baslat()
