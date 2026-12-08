/**
 * Veritabanı Otomatik Bütünlük Kontrolü ve Optimizasyon Servisi (Scheduled Integrity Check & Optimize)
 * 
 * - Her gece otomatik olarak (03:00-04:00 arası) PRAGMA integrity_check ve PRAGMA optimize çalıştırır.
 * - sube.sqlite ve s3.sqlite veritabanlarının fiziksel dosya sağlığını denetler.
 * - WAL günlüklerini temizler (PRAGMA wal_checkpoint).
 * - Sorgu planlayıcı istatistiklerini güncelleyerek 200.000+ kayıtta maksimum hız sağlar.
 */

let lastMaintenanceResult = null;
let maintenanceTimer = null;
let lastRanDate = '';

function runIntegrityAndOptimize(store, bureauDb, abStore, aiStore) {
  const stamp = new Date().toISOString();
  console.log(`[DB Maintenance] Veritabanı bütünlük kontrolü ve optimizasyon başlatıldı (${new Date().toLocaleTimeString('tr-TR')})...`);

  // 1. Ana Şube Veritabanı (sube.sqlite)
  let subeCheck = { ok: false };
  let subeOpt = { ok: false };
  try {
    subeCheck = store.integrityCheck ? store.integrityCheck() : { ok: true, status: 'skipped' };
    subeOpt = store.optimize ? store.optimize() : { ok: true };
    if (store.checkpoint) store.checkpoint();
  } catch (e) {
    subeCheck = { ok: false, error: e.message };
  }

  // 2. S3 Büro Amirliği Veritabanı (s3.sqlite)
  let s3Check = { ok: false };
  let s3Opt = { ok: false };
  try {
    s3Check = bureauDb.integrityCheck ? bureauDb.integrityCheck('s3') : { ok: true, status: 'skipped' };
    s3Opt = bureauDb.optimize ? bureauDb.optimize('s3') : { ok: true };
  } catch (e) {
    s3Check = { ok: false, error: e.message };
  }

  // 3. Adli Bilişim Büro Amirliği Veritabanı (ab.sqlite)
  let abCheck = { ok: true, status: 'skipped' };
  let abOpt = { ok: true };
  if (abStore) {
    try {
      abCheck = abStore.integrityCheck ? abStore.integrityCheck() : { ok: true, status: 'skipped' };
      abOpt = abStore.optimize ? abStore.optimize() : { ok: true };
      if (abStore.checkpoint) abStore.checkpoint();
    } catch (e) {
      abCheck = { ok: false, error: e.message };
    }
  }

  // 4. Adli İşlemler Büro Amirliği Veritabanı (adliisl/adliisl.sqlite)
  let aiCheck = { ok: true, status: 'skipped' };
  let aiOpt = { ok: true };
  if (aiStore) {
    try {
      aiCheck = aiStore.integrityCheck ? aiStore.integrityCheck() : { ok: true, status: 'skipped' };
      aiOpt = aiStore.optimize ? aiStore.optimize() : { ok: true };
      if (aiStore.checkpoint) aiStore.checkpoint();
    } catch (e) {
      aiCheck = { ok: false, error: e.message };
    }
  }

  const isHealthy = (subeCheck.ok !== false) && (s3Check.ok !== false) && (abCheck.ok !== false) && (aiCheck.ok !== false);
  lastMaintenanceResult = {
    time: stamp,
    durum: isHealthy ? 'SAGLIKLI' : 'DIKKAT',
    sube: {
      dosya: 'backend/sube.sqlite',
      butunluk: subeCheck,
      optimizasyon: subeOpt,
    },
    s3: {
      dosya: 'S3/data/s3-veritabani/s3.sqlite',
      butunluk: s3Check,
      optimizasyon: s3Opt,
    },
    ab: {
      dosya: 'data/bureaus/ab/ab.sqlite',
      butunluk: abCheck,
      optimizasyon: abOpt,
    },
    ai: {
      dosya: 'adliisl/adliisl.sqlite',
      butunluk: aiCheck,
      optimizasyon: aiOpt,
    },
  };

  if (isHealthy) {
    console.log('[DB Maintenance] ✓ Bütünlük kontrolü ve optimizasyon başarıyla tamamlandı (Tüm veritabanları SAĞLIKLI).');
  } else {
    console.warn('[DB Maintenance] ⚠ Bütünlük kontrolünde uyarı veya hata tespit edildi:', JSON.stringify(lastMaintenanceResult, null, 2));
  }

  return lastMaintenanceResult;
}

function startScheduledMaintenance(store, bureauDb, abStore, aiStore) {
  if (maintenanceTimer) clearInterval(maintenanceTimer);

  // Açılıştan 30 saniye sonra ilk hafif kontrol
  setTimeout(() => {
    try {
      runIntegrityAndOptimize(store, bureauDb, abStore, aiStore);
    } catch (e) {
      console.error('[DB Maintenance] İlk bakım hatası:', e.message);
    }
  }, 30000);

  // Her 30 dakikada bir kontrol et, gece 03:00 - 04:00 arasındaysa ve bugün çalışmadıysa çalıştır
  maintenanceTimer = setInterval(() => {
    const now = new Date();
    const todayStr = now.toISOString().slice(0, 10);
    const hour = now.getHours();

    if (hour === 3 && lastRanDate !== todayStr) {
      lastRanDate = todayStr;
      try {
        runIntegrityAndOptimize(store, bureauDb, abStore, aiStore);
      } catch (e) {
        console.error('[DB Maintenance] Gece bakımı hatası:', e.message);
      }
    }
  }, 30 * 60 * 1000);

  console.log('[DB Maintenance] Gece otomatik veritabanı bütünlük kontrolü ve optimizasyon zamanlayıcısı aktif.');
}

function getLastMaintenanceResult() {
  return lastMaintenanceResult;
}

module.exports = {
  runIntegrityAndOptimize,
  startScheduledMaintenance,
  getLastMaintenanceResult,
};
