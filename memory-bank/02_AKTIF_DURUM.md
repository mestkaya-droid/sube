# Şube Yönetim Sistemi — Aktif Durum (`v13.28`)

> Bu dosya her zaman **kısa ve güncel** tutulur (maks. ~100 satır). Eski kayıtlar git geçmişinde ve `docs/PROJECT_STATE_ARCHIVE.md` içinde saklanır.

## Şu Anki Durum
* **Sürüm:** `v13.28`
* **En Son Tamamlanan Özellikler:**
  * **S3 Büro — İmaj İnceleme Raporlama (`/s3/inceleme_analiz_raporlama`):**
    * Modül ve rapor çıktı başlıkları **İmaj İnceleme Raporlama / İMAJ İNCELEME RAPORU** olarak güncellendi; künye alanlarındaki örnek `placeholder` verileri temizlendi.
    * Word (`.docx`) içinden görsel çıkarılırken hem JPEG EXIF yönü hem de Word `<a:xfrm rot / flipH / flipV>` döndürmesi piksellere birebir işlenerek orijinal Word'deki düzgün yönün korunması sağlandı (`incelemeAnalizRaporHelper.js`).
    * Dış çekim telefon ekranı kırpması yüksek çözünürlüğe (`920–1320 px`) yükseltildi; alt çerçeve tespiti aşağıdan yukarıya tam genişlik analiziyle düzeltilerek koyu fotoğrafların altındaki mesajların (`"Gönder lütfen"` vb.) kesilmesi önlendi.
    * Sohbet içinde gönderilmiş fotoğraf/video karelerinin üzerindeki yazılar, koyu video üstü beyaz yazılar (`outer ring` ve kontrast yönü kontrolü), boyut/süre etiketleri ve `"Şuradan iletildi / İsim"` video başlıkları tamamen filtrelendi; saat kalıntısı temizliği (`Q1:50`, `02 17`) güçlendirildi (`backend/services/telegramChatOcr.js`, `backend/services/modernOcrWorker.py`).
    * İnternetsiz ve eski Windows (`10.0.17763`) bilgisayarlar için taşınabilir `backend/python_ocr` -> `%LOCALAPPDATA%\Python\pythoncore-3.14-64` otomatik senkronizasyonu (VC++ runtime DLL eşitlemesi dahil), bellek-güvenli doğrudan WinRT OCR (heap corruption `0xC0000374` düzeltmesi), otomatik `--no-winocr` kurtarma modu ve `/api/s3/inceleme-analiz/ocr-teshis` teşhis uç noktası eklendi.
  * **Aİ Bürosu:** `adliisl/adliisl.sqlite` veritabanı ve **SİBERAY** modülü (`AISiberay.tsx`) tamamlandı; `AIAlinanIfadeler.tsx` ve `AIArananSahislar.tsx` şablon olarak hazır bekliyor.
  * **AB Modülü:** Aylık/tarih aralığı özeti, `adlibilisimydk` 3 aylık otomatik Excel yedeklemesi ve haftalık Excel tablet/devreden şahıs düzeltmeleri yapıldı.

## Sıradaki Yapılacaklar
* Aİ Bürosu altındaki **Aranan Şahıslar** ve **Alınan İfadeler** modüllerinin geliştirilmesi veya kullanıcıdan gelecek yeni talepler.
* **Not (Yeni PC Kurulumu):** `backend/python_ocr/` (`.gitignore` içinde) DB Hariç Güncelleme paketine dahildir ve hedef PC'de otomatik olarak `%LOCALAPPDATA%\Python\pythoncore-3.14-64` altına kurulur.
