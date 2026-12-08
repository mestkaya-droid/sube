# Şube Yönetim Sistemi — Yapay Zeka Çalışma Kuralları (Otomatik Yüklenir)

Bu dosya, farklı bilgisayarlar, hesaplar veya yeni oturumlar arasında geçiş yapıldığında **bağlam kaybını önlemek** ve **mevcut çalışan kodların bozulmasını engellemek** için her oturumda otomatik olarak yüklenir.

---

## 🚨 1. İLK ADIM: HAFIZA VE HARİTA DOSYALARINI OKU
Yeni bir sohbete başlandığında veya kullanıcı bir görev verdiğinde **ilk iş olarak** `memory-bank/` klasöründeki şu 3 kısa dosyayı oku:
1. [`memory-bank/00_PROJE_HARITASI.md`](./memory-bank/00_PROJE_HARITASI.md) — Tüm modüllerin ve dosyaların haritası.
2. [`memory-bank/01_MIMARI_VE_KURALLAR.md`](./memory-bank/01_MIMARI_VE_KURALLAR.md) — Veritabanı, build ve koruma kuralları.
3. [`memory-bank/02_AKTIF_DURUM.md`](./memory-bank/02_AKTIF_DURUM.md) — En güncel durum ve sıradaki işler.

> **Önemli:** Eski 341 KB'lık arşiv [`docs/PROJECT_STATE_ARCHIVE.md`](./docs/PROJECT_STATE_ARCHIVE.md) dosyasına yalnızca geçmişte yapılmış eski bir detayı araştırırken bak; her oturumda baştan okuma.

---

## 🛡️ 2. KOD KORUMA VE GÜVENLİK KURALLARI (KESİN KURALLAR)
1. **Çalışan Kodu Bozma / Silme:** Kullanıcının açıkça değiştirilmesini istemediği hiçbir mevcut özelliği, fonksiyonu, API uç noktasını (endpoint) veya tasarım bileşenini silme, basitleştirme veya kendi kafana göre yeniden yazma.
2. **Hedefli Düzenleme Yap (`edit_file`):** Büyük dosyaları (`server.js`, `ONLResenList.tsx`, `AdminPage.tsx`, `NcmecRaporAnaliz.jsx` vb.) baştan sona yeniden yazmak yerine yalnızca ilgili satır aralığını `edit_file` ile dikkatlice güncelle.
3. **Mimarinin Doğasını Koru:**
   - **Ana Veritabanı:** `backend/store.js` üzerinden yerleşik `node:sqlite` (`backend/sube.sqlite`) kullanılır. Eski `db.json` yapısına geri dönme; tüm koleksiyon işlemlerini `store` metodları üzerinden yap.
   - **Büro Veritabanı (S3 vb.):** `backend/bureauDb.js` üzerinden SQLite WAL (`S3/data/s3-veritabani/s3.sqlite` ve `data/bureaus/<buro>`) çalışır.
   - **Büyük Medya Ayıklama:** `onl_resen_data` ve `onl_istihbarat_data` içindeki `_thumb` ve `_preview` base64 görselleri `externalizeRecordMedia` ile `backend/uploads/` altına kaydedilir; veritabanını şişirme.
4. **Frontend Derleme (`frontend/dist`) Zorunluluğu:**
   - Uygulama canlıda `server.js` (Port `8060`, HTTPS) üzerinden `frontend/dist` klasörünü statik olarak sunar.
   - `frontend/src/` altında herhangi bir değişiklik yaptığında, işin bittiğinde mutlaka `frontend` dizininde `npm run build` çalıştırarak `frontend/dist` klasörünü güncelle ve derleme (TypeScript/Vite) hatası olmadığından emin ol.
5. **Türkçe Dil ve Kurumsal Terminoloji:** Tüm arayüz metinleri, bildirimler, hata mesajları ve açıklamalar kurumsal Türkçe ile yazılmalıdır.

---

## 🔄 3. DEVİR TESLİM VE GİT KURALI
- Büyük bir değişikliğe başlamadan önce `git status` kontrolü yap; çalışma alanı kirliyse kullanıcıyı uyar veya mevcut sağlam durumu commit'le.
- Önemli bir özelliği tamamladığında veya kullanıcı **"Durumu kaydet" / "Bilgisayar değiştireceğim"** dediğinde:
  1. [`memory-bank/02_AKTIF_DURUM.md`](./memory-bank/02_AKTIF_DURUM.md) dosyasını kısa ve öz şekilde güncelle (100 satırı geçirme).
  2. `git status` kontrolü yap, büyük/gereksiz geçici dosyaların eklenmediğinden emin ol ve anlamlı bir mesajla `git commit` (+ varsa `git push`) al.
