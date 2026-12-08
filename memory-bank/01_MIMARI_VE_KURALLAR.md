# Şube Yönetim Sistemi — Mimari ve Kesin Kurallar

## 1. Veri Katmanı (Dokunma / Bozma!)
* **Ana Veritabanı:** `backend/store.js` üzerinden yerleşik `node:sqlite` (`backend/sube.sqlite`, WAL modu) kullanılır. Eski `db.json` yapısına geri dönme; tüm koleksiyon işlemlerini `store` metodları üzerinden yap.
* **Büro Veritabanı (S3 vb.):** `backend/bureauDb.js` üzerinden SQLite WAL (`S3/data/s3-veritabani/s3.sqlite` ve `data/bureaus/<buro>`) çalışır.
* **Büyük Medya Ayıklama:** `onl_resen_data` ve `onl_istihbarat_data` içindeki `_thumb` ve `_preview` base64 görselleri `externalizeRecordMedia` ile `backend/uploads/` altına kaydedilir; veritabanını şişirme.

## 2. Derleme ve Çalıştırma
* Canlı sunucu `server.js` (Port `8060`, HTTPS) üzerinden `frontend/dist/` klasörünü sunar.
* `frontend/src/` altında yapılan her değişiklikten sonra mutlaka `frontend` klasöründe `npm run build` çalıştırılmalı ve TypeScript/Vite hatası olmadığı doğrulanmalıdır.

## 3. Kod Koruma Kuralları (Yapay Zeka İçin)
1. **Hedefli Düzenleme:** Büyük dosyaları (`server.js`, `AdminPage.tsx`, `NcmecRaporAnaliz.jsx`, `ONLResenList.tsx` vb.) baştan sona yeniden yazma; sadece ilgili satır aralığını `edit_file` ile güncelle.
2. **Mevcut Kodu Silme:** Kullanıcı açıkça istemedikçe çalışan fonksiyonları, API uç noktalarını, butonları veya tasarım bileşenlerini silme / basitleştirme.
3. **Tek İşe Odaklan:** Bir sohbette yalnızca istenen modüle ve dosyalara odaklan; ilgisiz modüllere dokunma.
4. **Dil:** Tüm arayüz metinleri, hata mesajları ve bildirimler kurumsal Türkçe olmalıdır.
5. **Git Disiplini:** İşe başlamadan önce `git status` kontrol et; büyük bir değişikliğe girmeden önce çalışan halin commit'li olduğundan emin ol.
