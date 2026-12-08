# Tokat S3 Büro Analiz ve Raporlama Programı

**Tokat İl Emniyet Müdürlüğü — S3 Büro** için geliştirilmiş analiz ve raporlama uygulaması.

## Teknoloji

- **Frontend:** React 19 + Vite 7
- **Port:** `http://localhost:5121/`
- **Stil:** Vanilla CSS

## Geliştirme Ortamı

```bash
npm install
npm run dev
```

Uygulama `http://localhost:5121/` adresinde açılır.

## Modüller

- **Genel İstatistik** — Excel/veri analizi
- **PDF'den Kişi Kartı Oluştur** — PDF'den otomatik kişi kartı
- **NCMEC Rapor Analizi** — NCMEC PDF raporlarını Türkçe analiz raporuna dönüştürme

## Yardımcı Scriptler

| Script | Açıklama |
|--------|----------|
| `scripts/surum-guncelle.bat` | Sürüm numarasını günceller |
| `scripts/masaustu-kisayol-olustur.ps1` | Masaüstü kısayolu oluşturur |
| `scripts/open-chrome-when-ready.mjs` | Vite hazır olunca Chrome açar |
| `scripts/print-lan-url.mjs` | Ağdaki erişim adreslerini gösterir |
