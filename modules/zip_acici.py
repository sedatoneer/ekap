"""
EKAP Pro - ZIP Açıcı
EKAP'tan indirilen ZIP paketlerini açar ve klasör yapısını düzenler.
İç içe zip'leri de halleder.
"""

import os
import zipfile
import logging

logger = logging.getLogger(__name__)


def zip_ac(hedef_klasor: str) -> dict:
    """
    Hedef klasördeki tüm ZIP dosyalarını açar.
    İç içe ZIP'leri de tekrarlı olarak işler.

    Returns:
        dict: {"acilan": int, "hata": int, "atlanan": int}
    """
    sonuc = {"acilan": 0, "hata": 0, "atlanan": 0}

    if not os.path.exists(hedef_klasor):
        logger.error(f"Klasör bulunamadı: {hedef_klasor}")
        return sonuc

    logger.info(f"ZIP taraması başlıyor: {hedef_klasor}")

    tur = 0
    islenen = set()  # açılamayan ZIP yerinde kalır; bir daha denenirse döngü bitmez
    while True:
        tur += 1
        bulunan_zip = []

        for root, _, files in os.walk(hedef_klasor):
            for f in files:
                yol = os.path.join(root, f)
                if f.lower().endswith(".zip") and not f.startswith("~$") and yol not in islenen:
                    bulunan_zip.append(yol)

        if not bulunan_zip:
            logger.info(f"Tur {tur}: Açılacak ZIP kalmadı. Bitti.")
            break

        logger.info(f"Tur {tur}: {len(bulunan_zip)} ZIP bulundu.")

        for zip_yolu in bulunan_zip:
            islenen.add(zip_yolu)
            klasor_adi = os.path.splitext(zip_yolu)[0]

            # Aynı isimde klasör varsa üzerine yazma; ZIP'i de silme, içi farklı olabilir
            if os.path.exists(klasor_adi):
                logger.warning(f"Aynı adda klasör var, atlıyorum: {os.path.basename(zip_yolu)}")
                sonuc["atlanan"] += 1
                continue

            try:
                logger.info(f"Açılıyor: {os.path.basename(zip_yolu)}")
                with zipfile.ZipFile(zip_yolu, "r") as zf:
                    # Türkçe karakter sorunu için encoding dene
                    try:
                        zf.extractall(klasor_adi)
                    except UnicodeDecodeError:
                        # cp437 ile dene (Windows zip encoding)
                        for info in zf.infolist():
                            try:
                                info.filename = info.filename.encode("cp437").decode("cp857")
                            except:
                                pass
                            zf.extract(info, klasor_adi)

                os.remove(zip_yolu)
                sonuc["acilan"] += 1
                logger.info(f"  → {klasor_adi}")

            except zipfile.BadZipFile:
                logger.warning(f"Bozuk ZIP: {zip_yolu}")
                sonuc["hata"] += 1
            except Exception as e:
                logger.error(f"ZIP hatası ({os.path.basename(zip_yolu)}): {e}")
                sonuc["hata"] += 1

    logger.info(
        f"ZIP işlemi tamamlandı: "
        f"{sonuc['acilan']} açıldı, "
        f"{sonuc['atlanan']} atlandı, "
        f"{sonuc['hata']} hata"
    )
    return sonuc


if __name__ == "__main__":
    import sys
    logging.basicConfig(level=logging.INFO, format="%(levelname)s | %(message)s")
    klasor = sys.argv[1] if len(sys.argv) > 1 else input("Klasör yolu: ").strip()
    zip_ac(klasor)
