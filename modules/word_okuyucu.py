"""
EKAP Pro - Word Okuyucu
Word dosyalarından veri çıkarır + web verisiyle IKN üzerinden birleştirir.
"""

import os
import re
import logging
from dataclasses import dataclass, field

import docx

logger = logging.getLogger(__name__)


# ─── DOC → DOCX ───────────────────────────────────────────────────────────────

def doc_to_docx(klasor_yolu: str):
    # Word'ü açmak yavaş; çevrilecek eski .doc yoksa hiç başlatma
    if not any(
        f.lower().endswith(".doc") and not f.startswith("~$")
        for _, _, files in os.walk(klasor_yolu)
        for f in files
    ):
        return
    try:
        import comtypes.client
        word = comtypes.client.CreateObject('Word.Application')
        word.Visible = False
        donusturulen = 0
        for root, _, files in os.walk(klasor_yolu):
            for f in files:
                if f.lower().endswith(".doc") and not f.lower().endswith(".docx") and not f.startswith("~$"):
                    tam_yol = os.path.join(root, f)
                    yeni_yol = tam_yol + "x"
                    if not os.path.exists(yeni_yol):
                        try:
                            d = word.Documents.Open(tam_yol)
                            d.SaveAs(yeni_yol, FileFormat=16)
                            d.Close()
                            donusturulen += 1
                            logger.info(f"  Dönüştürüldü: {f}")
                        except Exception as e:
                            logger.warning(f"  Dönüştürme hatası ({f}): {e}")
        word.Quit()
        if donusturulen:
            logger.info(f"  {donusturulen} .doc → .docx dönüştürüldü.")
    except Exception as e:
        logger.warning(f"  Word COM başlatılamadı: {e}")


# ─── VERİ MODELİ ──────────────────────────────────────────────────────────────

@dataclass
class IhaleKaydi:
    klasor: str = ""
    ikn: str = ""
    # Word verileri
    idare_adi: str = ""
    is_adi: str = ""
    adres: str = ""
    telefon: str = ""
    faks: str = ""
    e_posta: str = ""
    is_miktari: str = ""
    is_yeri: str = ""
    yetkili_kisi: str = ""
    yetkili_unvan: str = ""
    is_suresi: str = ""
    ihale_tarihi: str = ""
    ihale_saati: str = ""
    ihale_yeri: str = ""
    teminat: str = ""
    # Web verileri (bot tarafından doldurulur)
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
    ilan_tarihi: str = ""

    def web_verisini_birlestir(self, web):
        if not web:
            return
        for alan, kaynak in [
            ("ihale_turu",            web.ihale_turu),
            ("ihale_usulu",           web.ihale_usulu),
            ("ihale_durumu",          web.ihale_durumu),
            ("e_ihale",               web.e_ihale),
            ("yaklasik_maliyet",      web.yaklasik_maliyet),
            ("brans_kodu",            web.brans_kodu),
            ("isin_yapilacagi_yer",   web.isin_yapilacagi_yer),
            ("ihale_yeri_web",        web.ihale_yeri_web),
            ("itiraz_basvuru_bedeli", web.itiraz_basvuru_bedeli),
            ("sozlesme_bedeli",       web.sozlesme_bedeli),
            ("sozlesme_tarihi",       web.sozlesme_tarihi),
            ("yuklenici",             web.yuklenici),
            ("en_yuksek_teklif",      web.en_yuksek_teklif),
            ("en_dusuk_teklif",       web.en_dusuk_teklif),
            ("ilan_tarihi",           web.ilan_tarihi),
        ]:
            if kaynak:
                setattr(self, alan, kaynak)

    def to_dict(self) -> dict:
        yetkili = self.yetkili_kisi
        if self.yetkili_unvan and self.yetkili_unvan not in yetkili:
            yetkili = f"{yetkili} - {self.yetkili_unvan}".strip(" -")

        return {
            "İhale Kayıt No (IKN)":      self.ikn,
            # Web
            "İhale Türü":                self.ihale_turu,
            "İhale Usulü":               self.ihale_usulu,
            "İhale Durumu":              self.ihale_durumu,
            "e-İhale":                   self.e_ihale,
            "İlan Tarihi":               self.ilan_tarihi,
            "Branş Kodu":                self.brans_kodu,
            "Yaklaşık Maliyet":          self.yaklasik_maliyet,
            "İtirazen Şikayet Bedeli":   self.itiraz_basvuru_bedeli,
            # Word
            "İdare Adı":                 self.idare_adi,
            "İş Adı":                    self.is_adi,
            "Adres":                     self.adres,
            "Telefon":                   self.telefon,
            "Faks":                      self.faks,
            "E-Posta":                   self.e_posta,
            "İş Miktarı / Türü":         self.is_miktari,
            "İşin Yapılacağı Yer":       self.is_yeri or self.isin_yapilacagi_yer,
            "Yetkili Kişi":              yetkili,
            "İş Süresi":                 self.is_suresi,
            "İhale Tarihi":              self.ihale_tarihi,
            "İhale Saati":               self.ihale_saati,
            "İhale Yeri":                self.ihale_yeri or self.ihale_yeri_web,
            "Teminat":                   self.teminat,
            # Sözleşme
            "Sözleşme Bedeli":           self.sozlesme_bedeli,
            "Sözleşme Tarihi":           self.sozlesme_tarihi,
            "Yüklenici":                 self.yuklenici,
            "En Yüksek Teklif":          self.en_yuksek_teklif,
            "En Düşük Teklif":           self.en_dusuk_teklif,
            "Klasör":                    self.klasor,
        }


@dataclass
class BirimFiyatKalemi:
    ikn: str
    ihale_adi: str
    kisim: str
    sira_no: str
    aciklama: str
    birim: str
    miktar: str

    def to_dict(self) -> dict:
        return {
            "İhale Kayıt No (IKN)": self.ikn,
            "İhale/İş Adı":         self.ihale_adi,
            "Kısım":                self.kisim,
            "Sıra No":              self.sira_no,
            "İş Kalemi Açıklaması": self.aciklama,
            "Birim":                self.birim,
            "Miktar":               self.miktar,
        }


# ─── YARDIMCILAR ──────────────────────────────────────────────────────────────

def _temizle(text: str) -> str:
    if not text:
        return ""
    return re.sub(r"\s+", " ", str(text)).strip()


def _renkli_yazilari_topla(paragraph) -> str:
    parcalar = []
    for run in paragraph.runs:
        text = _temizle(run.text)
        if not text or len(text) <= 1:
            continue
        if text in {":", ".", "-", ")", "(", ",", ";", "–"}:
            continue
        renk_var = False
        try:
            color = run.font.color
            if color and color.rgb:
                rgb = str(color.rgb)
                if rgb not in {"000000", "auto"} and rgb.lower() != "none":
                    renk_var = True
            elif color and color.theme_color is not None:
                renk_var = True
            elif color and color.type and color.type not in {0, 101}:
                renk_var = True
        except Exception:
            pass
        if renk_var:
            parcalar.append(text)
    return _temizle(" ".join(parcalar))


def _mavi_gecerli_mi(mavi: str) -> bool:
    if not mavi or len(mavi) < 3:
        return False
    kelime_sayisi = len(mavi.split())
    if kelime_sayisi > 60:
        return False
    # Tek kelime genelde eksik bir parçadır; rakam ve e-posta adresi hariç
    if kelime_sayisi < 2 and "@" not in mavi and not any(c.isdigit() for c in mavi):
        return False
    kotu = [
        "dokümanı kapsamında", "verilecek belgeler", "teklif verecek",
        "şartname", "düzenlenmiş", "eklenecek", "ibraz edilecek",
        "sunulacak", "istenecek", "gönderilecek",
    ]
    return not any(k in mavi.lower() for k in kotu)


def _rakam_mi(s: str) -> bool:
    d = sum(c.isdigit() for c in s)
    a = sum(c.isalpha() for c in s)
    return d > 0 and d >= a


def _teminat_mi(mavi: str) -> bool:
    """Gerçek teminat değeri mi? (tarih veya süre değil)"""
    # Sadece tarih içeriyorsa teminat değil
    if re.fullmatch(r"\d{2}[./]\d{2}[./]\d{4}", mavi.strip()):
        return False
    # "X ay", "X gün" gibi süreyse teminat değil
    if re.search(r"^\d+\s*(ay|gün|takvim)", mavi.lower()):
        return False
    # TL, %, rakam içeriyorsa teminat
    if any(x in mavi for x in ["TL", "%", "₺"]) or re.search(r"\d+[\.,]\d+", mavi):
        return True
    # Sadece rakam içeriyorsa teminat olabilir
    if re.search(r"\d{4,}", mavi):
        return True
    return False


def _yetkili_kisi_mi(mavi: str, lower: str) -> bool:
    """Gerçek yetkili kişi bilgisi mi?"""
    # Sadece sayı içeriyorsa kişi değil (ör: "30 15")
    if re.fullmatch(r"[\d\s]+", mavi):
        return False
    # Çok kısa ise alma
    if len(mavi) < 5:
        return False
    # İsim + unvan formatı (en az bir harf kelimesi olmalı)
    kelimeler = mavi.split()
    harf_kelime = sum(1 for k in kelimeler if k.isalpha() and len(k) > 1)
    return harf_kelime >= 1


def _belge_tipi(dosya_adi: str) -> str:
    ad = dosya_adi.lower()
    if any(k in ad for k in ["sozlesme", "sözleşme"]):
        return "sozlesme"
    if any(k in ad for k in ["idari", "sartname", "şartname"]):
        return "idari"
    if any(k in ad for k in ["fiyat", "cetvel", "teklif"]):
        return "birim_fiyat"
    if any(k in ad for k in ["ilan", "on_ilan"]):
        return "ilan"
    return "diger"


# ─── WORD OKUYUCU ─────────────────────────────────────────────────────────────

class WordOkuyucu:
    def __init__(self, klasor_yolu: str):
        self.klasor_yolu = klasor_yolu
        self.kayit = IhaleKaydi(klasor=os.path.basename(klasor_yolu))
        self.birim_fiyatlar: list = []

    def isle(self):
        dosyalar = [f for f in os.listdir(self.klasor_yolu)
                    if f.lower().endswith(".docx") and not f.startswith("~$")]

        def oncelik(ad):
            return {"sozlesme": 0, "idari": 1, "birim_fiyat": 2, "ilan": 3}.get(_belge_tipi(ad), 4)

        dosyalar.sort(key=oncelik)

        for f in dosyalar:
            tam_yol = os.path.join(self.klasor_yolu, f)
            tip = _belge_tipi(f)
            logger.info(f"  Okunuyor [{tip}]: {f}")
            try:
                doc = docx.Document(tam_yol)
                if tip in ("sozlesme", "idari"):
                    self._meta_cek(doc, tip)
                elif tip == "birim_fiyat":
                    self._birim_fiyat_cek(doc)
                elif tip == "ilan":
                    self._ilan_cek(doc)
            except Exception as e:
                logger.warning(f"  Hata ({f}): {e}")

        if self.kayit.ikn or self.kayit.is_adi:
            return self.kayit, self.birim_fiyatlar
        return None, self.birim_fiyatlar

    def _meta_cek(self, doc, tip: str):
        k = self.kayit
        aktif_madde = 0
        idare_bolumu = False

        for para in doc.paragraphs:
            raw = _temizle(para.text)
            if not raw:
                continue
            lower = raw.lower()

            # Bağlam takibi
            if "idarenin" in lower or "idareye ilişkin" in lower:
                idare_bolumu = True
            elif "yüklenicinin" in lower or "isteklinin" in lower:
                idare_bolumu = False

            # Madde takibi — daha kesin eşleşme
            madde_m = re.match(r"^madde\s+(\d+)", lower)
            if madde_m:
                aktif_madde = int(madde_m.group(1))
            elif re.match(r"^(\d+)\.1\.", raw):
                aktif_madde = int(re.match(r"^(\d+)", raw).group(1))

            mavi = _renkli_yazilari_topla(para)

            # ── IKN ──
            if not k.ikn:
                ikn_m = re.search(r"20\d{2}/\d{4,}", mavi or raw)
                if ikn_m and ("kayıt" in lower or "ikn" in lower or "numarası" in lower):
                    k.ikn = ikn_m.group()

            # ── İDARE ADI ──
            if not k.idare_adi and (idare_bolumu or aktif_madde == 1):
                if ("a) adı" in lower or "adı:" in lower or "1.1" in lower) and "işin" not in lower:
                    if mavi and len(mavi) > 3:
                        k.idare_adi = mavi
                    elif not mavi:
                        parts = raw.split(":")
                        if len(parts) > 1:
                            aday = _temizle(parts[-1])
                            if 3 < len(aday) < 120 and "..." not in aday:
                                k.idare_adi = aday

            # ── İŞ ADI ──
            if not k.is_adi and tip == "sozlesme" and aktif_madde == 0:
                if (len(raw) > 10 and "sözleşme" not in lower
                        and "madde" not in lower and "tasarısı" not in lower
                        and "tarih" not in lower):
                    k.is_adi = raw

            if aktif_madde == 2 and not k.is_adi:
                if ("a) adı" in lower or "adı:" in lower or "3.1" in lower) and mavi:
                    k.is_adi = mavi

            if not _mavi_gecerli_mi(mavi):
                continue

            # ── ADRES ──
            if not k.adres and "adres" in lower:
                if any(x in mavi.lower() for x in ["mah", "cad", "sok", "bul", "il ", "ilçe", "no:"]):
                    k.adres = mavi

            # ── TELEFON ──
            if not k.telefon and "telefon" in lower and "faks" not in lower:
                rakam = re.sub(r"\D", "", mavi)
                if len(rakam) >= 7:
                    k.telefon = mavi

            # ── FAKS ──
            if not k.faks and ("faks" in lower or "fax" in lower) and "telefon" not in lower:
                rakam = re.sub(r"\D", "", mavi)
                if len(rakam) >= 7:
                    k.faks = mavi

            # ── E-POSTA ──
            if not k.e_posta and ("e-posta" in lower or "mail" in lower or "kep" in lower):
                if "@" in mavi:
                    k.e_posta = mavi

            # ── YETKİLİ KİŞİ ──
            # Sadece "yetkili adı" veya "yetkili kişi" satırındaki isim alınır
            # "ünvan" satırını ayrı al
            if not k.yetkili_kisi and "yetkili" in lower:
                if ("adı" in lower or "kişi" in lower) and _yetkili_kisi_mi(mavi, lower):
                    k.yetkili_kisi = mavi
            if not k.yetkili_unvan and ("ünvan" in lower or "unvan" in lower):
                if _yetkili_kisi_mi(mavi, lower):
                    k.yetkili_unvan = mavi

            # ── İŞ MİKTARI ──
            if aktif_madde == 2 and ("miktarı" in lower or "türü" in lower) and "teslim" not in lower:
                if len(mavi) < 300:
                    k.is_miktari = (k.is_miktari + " | " + mavi).strip(" |") if k.is_miktari else mavi

            # ── İŞ YERİ ──
            if not k.is_yeri and aktif_madde in (2, 3):
                if ("teslim" in lower or "yapılacağı" in lower or "iş yeri" in lower) and len(mavi) < 300:
                    k.is_yeri = mavi

            # ── İŞ SÜRESİ ──
            # "takvim günü", "ay", "gün" gibi ifadeler içermeli
            if not k.is_suresi and "süre" in lower:
                if any(c.isdigit() for c in mavi) and any(
                    x in mavi.lower() for x in ["gün", "ay", "takvim", "hafta"]
                ):
                    k.is_suresi = mavi

            # ── İHALE TARİHİ ──
            if not k.ihale_tarihi and "tarih" in lower:
                if re.search(r"\d{2}[./]\d{2}[./]\d{4}", mavi):
                    # Sadece tarih içeriyorsa al, uzun cümle değilse
                    if len(mavi.split()) <= 5:
                        k.ihale_tarihi = mavi

            # ── İHALE SAATİ ──
            if not k.ihale_saati and "saat" in lower:
                saat_m = re.search(r"\d{1,2}:\d{2}", mavi)
                if saat_m and len(mavi.split()) <= 5:
                    k.ihale_saati = saat_m.group()

            # ── İHALE YERİ ──
            if not k.ihale_yeri and aktif_madde == 3:
                if ("yapılacağı" in lower or "açılacağı" in lower) and "adres" in lower:
                    k.ihale_yeri = mavi

            # ── TEMİNAT ──
            # Gerçek teminat değeri: TL veya % içeren, tarih olmayan
            if "teminat" in lower and _teminat_mi(mavi):
                k.teminat = (k.teminat + " | " + mavi).strip(" |") if k.teminat else mavi

    def _ilan_cek(self, doc):
        k = self.kayit
        for para in doc.paragraphs:
            raw = _temizle(para.text)
            if not raw:
                continue
            lower = raw.lower()
            if not k.ikn:
                ikn = re.search(r"20\d{2}/\d{4,}", raw)
                if ikn and "kayıt" in lower:
                    k.ikn = ikn.group()
            if not k.idare_adi and ("1.1" in raw or "a) adı" in lower):
                mavi = _renkli_yazilari_topla(para)
                if mavi and len(mavi) > 3:
                    k.idare_adi = mavi

    def _birim_fiyat_cek(self, doc):
        ikn = ""
        for para in doc.paragraphs[:20]:
            m = re.search(r"20\d{2}/\d{4,}", para.text)
            if m:
                ikn = m.group()
                if not self.kayit.ikn:
                    self.kayit.ikn = ikn
                break
        ihale_adi = self.kayit.is_adi or self.kayit.klasor
        for table in doc.tables:
            self._tablo_isle(table, ihale_adi, ikn)

    def _tablo_isle(self, table, ihale_adi: str, ikn: str):
        baslik_idx = -1
        col_map = {}
        mevcut_kisim = ""

        for i, row in enumerate(table.rows[:6]):
            satirlar = [_temizle(c.text).lower() for c in row.cells]
            satir = " ".join(satirlar)
            if ("sıra" in satir or "sira" in satir or "no" in satir[:10]) and "miktar" in satir:
                baslik_idx = i
                for idx, hucre in enumerate(row.cells):
                    metin = _temizle(hucre.text).lower()
                    if re.match(r"^(sıra|sira|no\.?)\b", metin):
                        col_map["sira"] = idx
                    elif re.search(r"açıklama|aciklama|kalem|mal|iş", metin):
                        col_map["aciklama"] = idx
                    elif "birim" in metin and "fiyat" not in metin:
                        col_map["birim"] = idx
                    elif "miktar" in metin:
                        col_map["miktar"] = idx
                break

        if baslik_idx == -1:
            return

        col_map.setdefault("sira", 0)
        col_map.setdefault("aciklama", 1)
        col_map.setdefault("birim", 2)
        col_map.setdefault("miktar", 3)

        for row in table.rows[baslik_idx + 1:]:
            hucreler = row.cells

            def al(k):
                idx = col_map.get(k, -1)
                if idx < 0 or idx >= len(hucreler):
                    return ""
                return _temizle(hucreler[idx].text.replace("\n", " "))

            sira     = al("sira")
            aciklama = al("aciklama")
            birim    = al("birim")
            miktar   = al("miktar")

            if re.match(r"^\d+\.?\s*KISIM", aciklama or sira, re.IGNORECASE):
                mevcut_kisim = aciklama or sira
                continue
            if not sira or "toplam" in sira.lower() or "toplam" in aciklama.lower():
                continue
            if not re.search(r"\d", sira):
                continue
            if _rakam_mi(birim) and not _rakam_mi(miktar):
                miktar, birim = birim, "-"

            self.birim_fiyatlar.append(BirimFiyatKalemi(
                ikn=ikn,
                ihale_adi=ihale_adi,
                kisim=mevcut_kisim,
                sira_no=sira,
                aciklama=aciklama,
                birim=birim if birim else "-",
                miktar=miktar,
            ).to_dict())


# ─── TOPLU TARAMA ─────────────────────────────────────────────────────────────

def klasor_tara(hedef_klasor: str, web_verileri: dict = None) -> tuple:
    if not os.path.exists(hedef_klasor):
        logger.error(f"Klasör bulunamadı: {hedef_klasor}")
        return [], []

    ihale_listesi = []
    birim_fiyat_listesi = []

    logger.info(f"\nKlasör taranıyor: {hedef_klasor}")
    doc_to_docx(hedef_klasor)

    # Docx içeren tüm klasörleri bul
    docx_klasorler = set()
    for root, _, files in os.walk(hedef_klasor):
        for f in files:
            if f.lower().endswith(".docx") and not f.startswith("~$"):
                docx_klasorler.add(root)
                break

    logger.info(f"  {len(docx_klasorler)} klasör bulundu.")

    for klasor in sorted(docx_klasorler):
        logger.info(f"\n📁 {os.path.relpath(klasor, hedef_klasor)}")
        okuyucu = WordOkuyucu(klasor)
        kayit, birim_fiyatlar = okuyucu.isle()

        if kayit:
            if web_verileri and kayit.ikn:
                if kayit.ikn in web_verileri:
                    kayit.web_verisini_birlestir(web_verileri[kayit.ikn])
                    logger.info(f"  ✓ Web verisi eşleşti: {kayit.ikn}")
                else:
                    logger.info(f"  ⚠ Web verisi yok: {kayit.ikn}")

            ihale_listesi.append(kayit.to_dict())
            logger.info(f"  ✓ {kayit.is_adi[:60] if kayit.is_adi else '(isimsiz)'}")

        birim_fiyat_listesi.extend(birim_fiyatlar)
        if birim_fiyatlar:
            logger.info(f"  ✓ {len(birim_fiyatlar)} birim fiyat kalemi")

    return ihale_listesi, birim_fiyat_listesi


if __name__ == "__main__":
    import sys
    logging.basicConfig(level=logging.INFO, format="%(levelname)s | %(message)s")
    klasor = sys.argv[1] if len(sys.argv) > 1 else input("Klasör yolu: ").strip()
    ihaleler, bf = klasor_tara(klasor)
    print(f"\nSonuç: {len(ihaleler)} ihale, {len(bf)} birim fiyat")
