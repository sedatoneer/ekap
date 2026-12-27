import sys
import zipfile
from pathlib import Path

import docx
import openpyxl
import pytest
from docx.shared import RGBColor

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from modules.ekap_bot import WebVerisi
from modules.excel_yazici import excel_raporu_olustur
from modules.word_okuyucu import klasor_tara
from modules.zip_acici import zip_ac


def sartname(yol: Path):
    """EKAP şablonu gibi: sabit metin siyah, idarenin doldurduğu yerler mavi."""
    belge = docx.Document()
    for etiket, deger in [
        ("Madde 1 - İdareye ilişkin bilgiler", ""),
        ("a) Adı: ", "Örnek Belediyesi Fen İşleri"),
        ("b) Adresi: ", "Merkez Mah. Okul Cad. No:1"),
        ("c) Telefon numarası: ", "0380 000 00 00"),
        ("d) Elektronik posta adresi (e-posta): ", "ihale@ornek.bel.tr"),
        ("Madde 2 - İhale konusu", ""),
        ("a) Adı: ", "Park Yapım İşi"),
        ("b) İhale kayıt numarası: ", "2026/123456"),
    ]:
        paragraf = belge.add_paragraph()
        paragraf.add_run(etiket)
        if deger:
            paragraf.add_run(deger).font.color.rgb = RGBColor(0, 0, 255)
    belge.save(yol)


def cetvel(yol: Path):
    belge = docx.Document()
    belge.add_paragraph("İhale kayıt numarası: 2026/123456")
    tablo = belge.add_table(rows=0, cols=4)
    for satir in [
        ("Sıra No", "İş Kaleminin Adı", "Birimi", "Miktarı"),
        ("1", "Beton dökümü", "m3", "120"),
        ("2", "Çim serilmesi", "m2", "450"),
        ("TOPLAM", "", "", ""),
    ]:
        for hucre, metin in zip(tablo.add_row().cells, satir):
            hucre.text = metin
    belge.save(yol)


@pytest.fixture
def ihale(tmp_path):
    klasor = tmp_path / "indirmeler" / "ihale_001"
    klasor.mkdir(parents=True)
    sartname(klasor / "idari_sartname.docx")
    cetvel(klasor / "birim_fiyat_cetveli.docx")
    return tmp_path / "indirmeler"


def test_sartnameden_alanlar_okunur(ihale):
    kayitlar, _ = klasor_tara(str(ihale))
    assert len(kayitlar) == 1
    kayit = kayitlar[0]
    assert kayit["İhale Kayıt No (IKN)"] == "2026/123456"
    assert kayit["İdare Adı"] == "Örnek Belediyesi Fen İşleri"
    assert kayit["İş Adı"] == "Park Yapım İşi"
    assert kayit["Telefon"] == "0380 000 00 00"
    assert kayit["E-Posta"] == "ihale@ornek.bel.tr"


def test_toplam_satiri_kalem_sayilmaz(ihale):
    _, kalemler = klasor_tara(str(ihale))
    assert [(k["Sıra No"], k["Birim"], k["Miktar"]) for k in kalemler] == [("1", "m3", "120"), ("2", "m2", "450")]


def test_web_verisi_kayit_numarasiyla_eslesir(ihale):
    web = {"2026/123456": WebVerisi(ikn="2026/123456", ihale_turu="Yapım")}
    kayitlar, _ = klasor_tara(str(ihale), web)
    assert kayitlar[0]["İhale Türü"] == "Yapım"


def test_excel_raporu_verileri_icerir(ihale, tmp_path):
    kayitlar, kalemler = klasor_tara(str(ihale))
    yol = excel_raporu_olustur(kayitlar, kalemler, str(tmp_path))
    kitap = openpyxl.load_workbook(yol)
    hucreler = {h for sayfa in kitap for satir in sayfa.iter_rows(values_only=True) for h in satir}
    assert {"2026/123456", "Park Yapım İşi", "Beton dökümü"} <= hucreler


def test_ic_ice_zip_acilir(tmp_path):
    ic = tmp_path / "ic.zip"
    with zipfile.ZipFile(ic, "w") as z:
        z.writestr("belge.txt", "merhaba")
    with zipfile.ZipFile(tmp_path / "dis.zip", "w") as z:
        z.write(ic, "ic.zip")
    ic.unlink()
    assert zip_ac(str(tmp_path))["acilan"] == 2
    assert (tmp_path / "dis" / "ic" / "belge.txt").read_text() == "merhaba"


@pytest.mark.timeout(10)
def test_bozuk_zip_programi_kilitlemez(tmp_path):
    bozuk = tmp_path / "bozuk.zip"
    bozuk.write_bytes(b"zip degil")
    assert zip_ac(str(tmp_path)) == {"acilan": 0, "hata": 1, "atlanan": 0}
    assert bozuk.exists()


def test_acilmamis_zip_silinmez(tmp_path):
    (tmp_path / "ihale").mkdir()
    with zipfile.ZipFile(tmp_path / "ihale.zip", "w") as z:
        z.writestr("belge.txt", "merhaba")
    assert zip_ac(str(tmp_path))["atlanan"] == 1
    assert (tmp_path / "ihale.zip").exists()
