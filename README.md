# EKAP ihale okuyucu

EKAP, Türkiye'deki kamu ihalelerinin yayımlandığı sitedir. Bu araç ihale dokümanlarını indirir, Word dosyalarındaki bilgileri okur ve hepsini tek bir Excel raporunda toplar.

*Collects tender documents from EKAP, Turkey's public procurement site, reads the Word files and puts the fields and price items into one Excel report.*

## Nasıl çalışır

1. `modules/ekap_bot.py` Chrome'u Selenium ile açar. Filtreleri siz seçersiniz, araç listedeki ihalelerin dokümanlarını indirir. CAPTCHA çıkarsa durur ve sizi bekler.
2. `modules/zip_acici.py` indirilen ZIP dosyalarını açar, iç içe olanlar dahil.
3. `modules/word_okuyucu.py` idari şartname, sözleşme ve birim fiyat cetvelini okur. EKAP şablonlarında idarenin doldurduğu yerler renkli yazıldığı için alanları metin rengine göre ayırır.
4. `modules/excel_yazici.py` ihaleleri ve birim fiyat kalemlerini Excel'e yazar.

## Kurulum

```bash
pip install -r requirements.txt
```

Bot için Chrome gerekir. Eski `.doc` dosyaları yalnızca Windows'ta, Microsoft Word kuruluysa okunur.

## Kullanım

```bash
python main.py        # menü
python main.py bot    # indir, aç, oku, raporla
python main.py all    # indirmeler/ klasöründeki dosyaları aç ve raporla
```

Dosyalar `indirmeler/`, raporlar `raporlar/` klasörüne gelir.

## Sınırlar

- Şablonu değiştirilmiş veya renksiz kaydedilmiş belgelerde bazı alanlar boş kalır.
- Bot, EKAP sayfasının yapısına bağlıdır. Site değişirse seçicilerin güncellenmesi gerekir.
- Testler örnek belgelerle çalışır, EKAP sitesine bağlanmaz.

## Test

```bash
pip install -r requirements-dev.txt
pytest
```
