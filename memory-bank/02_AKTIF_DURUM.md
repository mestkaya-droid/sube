# Şube Yönetim Sistemi — Aktif Durum (`v13.20`)

> Bu dosya her zaman **kısa ve güncel** tutulur (maks. ~100 satır). Eski kayıtlar git geçmişinde ve `docs/PROJECT_STATE_ARCHIVE.md` içinde saklanır.

## Şu Anki Durum
* **Sürüm:** `v13.20`
* **En Son Tamamlanan Özellikler:**
  * **S3 Büro — İnceleme ve Analiz Raporlama (`/s3/inceleme_analiz_raporlama`):**
    * Word (`.docx`), PDF (`.pdf`), Excel (`.xlsx`) İmaj Alma ve İnceleme Raporlarından künye tablosu (*Talep Eden Makam, Kararı Veren Makam, Materyal Sahibi*), gömülü telefon ekranı fotoğrafları ve altındaki Adli Bilişim MD5 Hash tablolarının otomatik sökümü (`incelemeAnalizRaporHelper.js`).
    * Dış çekim telefon fotoğraflarından siyah çerçeve kırpma, yan (90°/270°) fotoğrafları otomatik düzeltme ve **RapidOCR (PP-OCRv6 ONNX) + Microsoft Windows Türkçe OCR (`winocr`)** hibrit çevrimdışı motoruyla Telegram **Profil Kartı / Cihazda Kurulu Kendi Hesabı / Sohbet Balonları (Sol Karşı Taraf vs. Sağ Cihaz Sahibi)** yüksek doğruluklu ayrıştırma sistemi (`backend/services/telegramChatOcr.js`, `backend/services/modernOcrWorker.py`, `backend/routes/s3IncelemeAnaliz.js`).
    * Dinamik kriter yönetimi (ekrandan kural/kelime ekleme + Word/Excel/PDF kriter dosyası yükleme, `+18 / 18 Yaş Altı` akıllı tespiti) ve kırmızı (`#FF0000`) vurgulama ile Word (`.docx`), Excel (`.xlsx` RichText) ve PDF rapor çıktıları (`IncelemeAnalizRaporlama.jsx`).
  * **Aİ Bürosu:** `adliisl/adliisl.sqlite` veritabanı ve **SİBERAY** modülü (`AISiberay.tsx`) tamamlandı; `AIAlinanIfadeler.tsx` ve `AIArananSahislar.tsx` şablon olarak hazır bekliyor.
  * **AB Modülü:** Aylık/tarih aralığı özeti, `adlibilisimydk` 3 aylık otomatik Excel yedeklemesi ve haftalık Excel tablet/devreden şahıs düzeltmeleri yapıldı.

## Sıradaki Yapılacaklar
* Aİ Bürosu altındaki **Aranan Şahıslar** ve **Alınan İfadeler** modüllerinin geliştirilmesi veya kullanıcıdan gelecek yeni talepler.
* **Not (Yeni PC Kurulumu):** `frontend/public/tesseract/tur.traineddata.gz` (7.69 MB) ağ boyut sınırı nedeniyle `.gitignore` içindedir; yeni bilgisayarda çevrimdışı OCR için bu dosya bir kez kopyalanmalıdır.
