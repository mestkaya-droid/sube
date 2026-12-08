# Şube Yönetim Sistemi — Aktif Durum (`v13.16`)

> Bu dosya her zaman **kısa ve güncel** tutulur (maks. ~100 satır). Eski kayıtlar git geçmişinde ve `docs/PROJECT_STATE_ARCHIVE.md` içinde saklanır.

## Şu Anki Durum
* **Sürüm:** `v13.16`
* **Hafıza Sistemi:** Eski 341 KB'lık `PROJECT_STATE.md` dosyası `docs/PROJECT_STATE_ARCHIVE.md` olarak arşivlendi; yerine `memory-bank/` yapısı kuruldu.
* **Son Çalışılan Alanlar (Git'e Kaydedilenler):**
  * **AB Modülü:** `ABDashboard`, `ABDosyaDefteri`, `ABHaftalikIstatistik`, `ABIstatistikRapor`, OCR tarayıcılar (`ABHaftalikOCRScanner`, `ABStatOCRScanner`) ve Excel fark/içe aktarım (`ABExcelImportDiffModal`, `abInitialSeed`).
  * **ONL Modülü:** `ONLErisimEngeliTakibi`, `ONLErisimEngelleme`, `ErisimEngellemeSyncModal`, `ONLEvrakList`, `ONLStatistik`.
  * **S3 / NCMEC:** `NcmecCaprazEslesme`, `NcmecMatbuSablonModal`, `ncmecArsivHelper`, `NcmecRaporAnaliz`, `NcmecTopluPdfTakip`, `backend/routes/ncmecDuzenleme.js`.
  * **Backend:** `aiRoutes.js`, `dbRoutes.js`, `dbMaintenance.js`, `store.js`.

## Sıradaki Yapılacaklar
* GitHub üzerinde (private) bir repo oluşturup `origin` olarak bağlamak ve `git push` ile diğer bilgisayarlardan senkron geliştirmeye başlamak.
* Sonraki özellik/düzeltme talepleri geldikçe bu dosya güncellenecek.
