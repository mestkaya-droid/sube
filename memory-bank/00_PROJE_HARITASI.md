# Şube Yönetim Sistemi — Proje Haritası (`v13.28`)

Bu dosya, projenin tüm modüllerini ve dosya konumlarını özetler. Yapay zeka her yeni görevde önce ilgili modülün dosyalarını buradan bulur; tüm projeyi baştan taramaz.

---

## 1. Genel Yapı (Kök Dizin)
* `server.js` — Ana HTTPS Express sunucusu (Port `8060`). `frontend/dist/` klasörünü statik sunar.
* `baslat.bat` / `derle.bat` — Sunucu başlatma (otomatik yeniden başlatmalı döngü) ve frontend derleme betikleri.
* `version.txt` — Güncel uygulama sürümü (`v13.28`).
* `GEMINI.md` — Yapay zeka çalışma ve kod koruma kuralları (otomatik yüklenir).
* `memory-bank/` — Kısa, güncel proje hafızası (`00_PROJE_HARITASI.md`, `01_MIMARI_VE_KURALLAR.md`, `02_AKTIF_DURUM.md`).
* `docs/PROJECT_STATE_ARCHIVE.md` — Eski 341 KB'lık geçmiş kayıt arşivi (yalnızca geçmiş araştırılacaksa bakılır).

---

## 2. Backend (`backend/`)
* `backend/store.js` — Ana veritabanı katmanı (`node:sqlite`, dosya: `backend/sube.sqlite`, WAL modu).
* `backend/bureauDb.js` — Büro bazlı veritabanı (`S3/data/s3-veritabani/s3.sqlite` ve `data/bureaus/<buro>`).
* `backend/ocrService.js` (ve kökte `ocrService.js`), `backend/runOcr.js` — PDF/görsel OCR servisleri (`tesseract.js`, `pdfjs-dist`).
* `backend/routes/`:
  * `aiRoutes.js` — Yapay zeka entegrasyon uç noktaları.
  * `dbRoutes.js` — Veritabanı, koleksiyon ve yedekleme uç noktaları.
  * `ncmecDuzenleme.js` — S3 NCMEC klasör/rapor düzenleme ve loglama uç noktaları.
  * `s3IncelemeAnaliz.js` — S3 İmaj İnceleme Raporlama telefon ekranı OCR, `/ocr-teshis` ve yerel AI düzeltme uç noktaları.
* `backend/services/`:
  * `dbMaintenance.js` — Veritabanı bakım ve temizlik servisleri.
  * `telegramChatOcr.js` — Dış çekim telefon ekranı kırpma, otomatik yön düzeltme ve Telegram profil/sohbet balon (sol/sağ) OCR ayrıştırma servisi.
  * `modernOcrWorker.py` — Kalıcı Python OCR işçisi (`RapidOCR` PP-OCRv6 ONNX + `Microsoft Windows Türkçe OCR` / `winocr`).
* `backend/uploads/` — Harici medya/PDF dosyaları (`onl_resen_pdfs/`, `onl_thumbs/`, `onl_previews/`) — `.gitignore` içinde.

---

## 3. Frontend (`frontend/src/`)
React 18 + TypeScript + Vite + Ant Design + Zustand + ECharts. Derleme çıktısı `frontend/dist/` içine yazılır.

* `frontend/src/App.tsx` — Tüm rotalar, `AdminRoute` ve `BureauRoute` yetki kontrolleri.
* `frontend/src/components/layout/AppLayout.tsx` — Ana yerleşim ve sol menü.
* `frontend/src/store/index.ts` — Zustand store (`useAuthStore`, `useThemeStore`, `useUsersStore`).
* `frontend/src/constants/index.ts` — Sabitler, büro ve rol tanımları.
* `frontend/src/utils/` — Ortak yardımcılar (`dataCache.ts`, `birimResolver.ts`, `pdfParser.ts`, `erisimEngellemePdfParser.ts`, `resenExcelParser.ts`, `resenReportParser.ts`, `fileDropHelper.ts`, `validators.ts`).

### Frontend Modülleri (`frontend/src/pages/`)
* **Genel & Yönetim:**
  * `Dashboard.tsx`, `ProfilePage.tsx`, `ProfileActivityStats.tsx`, `NotificationsPage.tsx`, `BureauPlaceholder.tsx`
  * `auth/LoginPage.tsx`
  * `admin/AdminPage.tsx` — Kullanıcı, veritabanı, yedekleme ve sistem güncelleme yönetimi.
  * `cases/` (`CasesPage.tsx`, `CaseNewPage.tsx`, `CaseDetailPage.tsx`) — Suç kayıtları ve büro entegrasyonu.
  * `documents/DocumentsPage.tsx`, `evidences/EvidencesPage.tsx`, `statistics/StatisticsPage.tsx`
* **AB (Araştırma Bürosu — `frontend/src/pages/ab/`):**
  * `ABDashboard.tsx`, `ABDosyaDefteri.tsx`, `ABHaftalikIstatistik.tsx`, `ABIstatistikRapor.tsx`
  * OCR & Excel İçe Aktarım: `ABHaftalikOCRScanner.tsx`, `abHaftalikOcrParser.ts`, `ABStatOCRScanner.tsx`, `abStatOcrParser.ts`, `ABExcelImportDiffModal.tsx`, `abExcelDiffHelper.ts`, `ABHaftalikSyncModal.tsx`, `ABAdminDataModal.tsx`, `abInitialSeed.ts`, `abTypesAndHelpers.ts`
* **ONL (Önleme Bürosu — `frontend/src/pages/onl/`):**
  * `ONLDashboard.tsx`, `ONLResenList.tsx`, `ONLResenForm.tsx`, `ONLIstihbaratList.tsx`, `ONLIstihbaratForm.tsx`, `ONLEvrakList.tsx`
  * Erişim Engelleme & Kontrol: `ONLErisimEngelleme.tsx`, `ONLErisimEngeliTakibi.tsx`, `ErisimEngellemeSyncModal.tsx`, `ONLKontrolEdilen.tsx`
  * İstatistik & Suç Konuları: `ONLStatistik.tsx`, `ONLSucKonulari.tsx`
* **S3 (Çocuk Koruma Bürosu — `frontend/src/pages/s3/` ve `S3/src/`):**
  * Ana giriş: `S3Page.tsx`, `S3App.jsx`, `s3Storage.js`, `s3Constants.js`, `yetkiSistemi.js`
  * NCMEC Modülleri: `NcmecRaporAnaliz.jsx`, `NcmecTopluPdfTakip.jsx`, `NcmecPaketRaporlama.jsx`, `NcmecKlasorDuzenleme.jsx`, `NcmecCaprazEslesme.jsx`, `NcmecMatbuSablonModal.jsx`, `ncmecMatbuSablonHelper.js`, `ncmecWordRaporHelper.js`, `ncmecArsivHelper.js`, `ncmecTableDetector.js`, `ncmecDictionary.js`
  * Diğer S3 Araçları: `IncelemeAnalizRaporlama.jsx`, `incelemeAnalizRaporHelper.js`, `OtelBirliktelikAnalizi.jsx`, `WordExcelAktarim.jsx`, `PdfKisiKartiModal.jsx`, `syncArsivAnahtarlari.js`, `syncClient.js`, `tesseractOffline.js`
  * ⚠️ **Dikkat:** `S3/src/` klasöründe `frontend/src/pages/s3/` ile paralel duran eski/bağımsız S3 kopyaları vardır. S3 değişikliği yaparken hangi dosyanın canlıda kullanıldığını (`frontend/src/pages/s3/`) ve `S3/src/` ile senkron gerekip gerekmediğini kontrol et.
