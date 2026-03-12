# EKAP Pro - İhale Analiz Sistemi

## Mimari

```
ekap_pro/
├── modules/
│   ├── zip_acici.py       → ZIP dosyalarını açar
│   ├── word_okuyucu.py    → Word dosyalarından veri çıkarır
│   ├── excel_yazici.py    → Excel raporu oluşturur
│   └── ekap_bot.py        → EKAP sitesinden veri çeker (requests + BS4)
├── config.py              → Tüm ayarlar tek yerde
├── main.py                → Ana giriş noktası
└── README.md
```

## Teknoloji Seçimi

| Görev | Eski | Yeni | Neden |
|-------|------|------|-------|
| Web scraping | Selenium | requests + BeautifulSoup | Daha hızlı, sunucu yükü yok, JS gerektirmeyen sayfalar için ideal |
| Excel | xlsxwriter | openpyxl + xlsxwriter | Hem okuma hem yazma |
| Word okuma | python-docx | python-docx (optimize) | En iyi seçenek, değişmedi |

> **Not:** EKAP'ın bazı sayfaları JavaScript gerektiriyorsa Playwright (headless Chromium) devreye girer.
> Selenium'dan farkı: async, daha hızlı, daha stabil, auto-wait built-in.
