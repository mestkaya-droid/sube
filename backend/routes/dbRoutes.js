/**
 * Veritabanı Yönetimi, Yedekleme ve Bütünlük Kontrolü Uç Noktaları
 */
const express = require('express');
const fs = require('fs');
const path = require('path');
const multer = require('multer');
const { DatabaseSync } = require('node:sqlite');

const upload = multer({ limits: { fileSize: 200 * 1024 * 1024 } }); // 200 MB

function dbRoutes({ store, abStore, abBackupDir, aiStore, aiBackupDir, bureauDb, dbMaintenance, backupDir, addChangeLog, defaultDb, onlThumbDir, onlPreviewDir, stampNow, listBackups }) {
  const router = express.Router();

  // ─── Adli Bilişim (ab.sqlite) İstatistik & Yedekleme Uç Noktaları ─────────
  const listAbBackups = () => {
    if (!abBackupDir || !fs.existsSync(abBackupDir)) return [];
    return fs.readdirSync(abBackupDir)
      .filter(f => f.endsWith('.sqlite') || f.endsWith('.json'))
      .map(f => {
        const s = fs.statSync(path.join(abBackupDir, f));
        return { name: f, size: s.size, tarih: s.mtime.toLocaleString('tr-TR') };
      })
      .sort((a, b) => b.name.localeCompare(a.name));
  };

  router.get('/api/db/ab/stats', (req, res) => {
    if (!abStore) return res.status(404).json({ error: 'AB veritabanı aktif değil' });
    try {
      const collections = abStore.stats();
      res.json({
        dosyaBoyutu: abStore.dbSize(),
        sonGuncelleme: abStore.dbMtime().toLocaleString('tr-TR'),
        koleksiyonSayisi: collections.length,
        toplamKayit: collections.filter(c => c.type === 'array').reduce((acc, c) => acc + c.count, 0),
        collections,
        backups: listAbBackups(),
        dbPath: abStore.dbFile,
        ftsActive: typeof abStore.hasFts === 'function' ? abStore.hasFts() : false,
      });
    } catch (err) {
      res.status(500).json({ error: err.message });
    }
  });

  router.post('/api/db/ab/backup', (req, res) => {
    if (!abStore || !abBackupDir) return res.status(404).json({ error: 'AB veritabanı aktif değil' });
    try {
      const { etiket, kullanici } = req.body || {};
      const fileName = `ab_yedek_${etiket ? etiket.replace(/[^a-zA-Z0-9_\-ğüşıöçĞÜŞİÖÇ]/g, '_') + '_' : ''}${stampNow()}.sqlite`;
      const targetPath = path.join(abBackupDir, fileName);
      abStore.backupTo(targetPath);
      const stat = fs.statSync(targetPath);
      addChangeLog({ koleksiyon: 'AB VERİTABANI', islem: 'Yedekleme', detay: `AB yedeği oluşturuldu: ${fileName}`, kullanici });
      res.json({ success: true, fileName, size: stat.size, tarih: stat.mtime.toLocaleString('tr-TR') });
    } catch (err) {
      res.status(500).json({ error: err.message });
    }
  });

  router.get('/api/db/ab/download', (req, res) => {
    if (!abStore) return res.status(404).json({ error: 'AB veritabanı aktif değil' });
    try {
      if (abStore.checkpoint) abStore.checkpoint();
      res.download(abStore.dbFile, `ab_${stampNow()}.sqlite`);
    } catch (err) {
      res.status(500).json({ error: err.message });
    }
  });

  // ─── Adli İşlemler (adliisl/adliisl.sqlite) İstatistik & Yedekleme Uç Noktaları ───
  const listAiBackups = () => {
    if (!aiBackupDir || !fs.existsSync(aiBackupDir)) return [];
    return fs.readdirSync(aiBackupDir)
      .filter(f => f.endsWith('.sqlite') || f.endsWith('.json'))
      .map(f => {
        const s = fs.statSync(path.join(aiBackupDir, f));
        return { name: f, size: s.size, tarih: s.mtime.toLocaleString('tr-TR') };
      })
      .sort((a, b) => b.name.localeCompare(a.name));
  };

  router.get('/api/db/ai/stats', (req, res) => {
    if (!aiStore) return res.status(404).json({ error: 'Adli İşlemler veritabanı aktif değil' });
    try {
      const collections = aiStore.stats();
      res.json({
        dosyaBoyutu: aiStore.dbSize(),
        sonGuncelleme: aiStore.dbMtime().toLocaleString('tr-TR'),
        koleksiyonSayisi: collections.length,
        toplamKayit: collections.filter(c => c.type === 'array').reduce((acc, c) => acc + c.count, 0),
        collections,
        backups: listAiBackups(),
        dbPath: aiStore.dbFile,
        ftsActive: typeof aiStore.hasFts === 'function' ? aiStore.hasFts() : false,
      });
    } catch (err) {
      res.status(500).json({ error: err.message });
    }
  });

  router.post('/api/db/ai/backup', (req, res) => {
    if (!aiStore || !aiBackupDir) return res.status(404).json({ error: 'Adli İşlemler veritabanı aktif değil' });
    try {
      const { etiket, kullanici } = req.body || {};
      const fileName = `adliisl_yedek_${etiket ? etiket.replace(/[^a-zA-Z0-9_\-]/g, '_') + '_' : ''}${stampNow()}.sqlite`;
      const targetPath = path.join(aiBackupDir, fileName);
      aiStore.backupTo(targetPath);
      const stat = fs.statSync(targetPath);
      addChangeLog({ koleksiyon: 'AI VERİTABANI', islem: 'Yedekleme', detay: `Adli İşlemler yedeği oluşturuldu: ${fileName}`, kullanici });
      res.json({ success: true, fileName, size: stat.size, tarih: stat.mtime.toLocaleString('tr-TR') });
    } catch (err) {
      res.status(500).json({ error: err.message });
    }
  });

  router.get('/api/db/ai/download', (req, res) => {
    if (!aiStore) return res.status(404).json({ error: 'Adli İşlemler veritabanı aktif değil' });
    try {
      if (aiStore.checkpoint) aiStore.checkpoint();
      res.download(aiStore.dbFile, `adliisl_${stampNow()}.sqlite`);
    } catch (err) {
      res.status(500).json({ error: err.message });
    }
  });

  // ─── Veritabanı İstatistikleri ────────────────────────────────────────────
  router.get('/api/db/stats', (req, res) => {
    try {
      const collections = store.stats();
      res.json({
        dosyaBoyutu: store.dbSize(),
        sonGuncelleme: store.dbMtime().toLocaleString('tr-TR'),
        koleksiyonSayisi: collections.length,
        toplamKayit: collections.filter(c => c.type === 'array').reduce((acc, c) => acc + c.count, 0),
        collections,
        backups: listBackups(),
        dbPath: store.dbFile,
        ftsActive: typeof store.hasFts === 'function' ? store.hasFts() : false,
      });
    } catch (err) {
      res.status(500).json({ error: err.message });
    }
  });

  // ─── Bütünlük Kontrolü ve Optimizasyon Durumu ───────────────────────────
  router.get('/api/db/integrity', (req, res) => {
    try {
      const result = dbMaintenance.getLastMaintenanceResult();
      res.json(result || { durum: 'BILINMIYOR', mesaj: 'Henüz bakım çalıştırılmadı.' });
    } catch (err) {
      res.status(500).json({ error: err.message });
    }
  });

  router.post('/api/db/integrity-check', (req, res) => {
    try {
      const result = dbMaintenance.runIntegrityAndOptimize(store, bureauDb, abStore, aiStore);
      res.json({ success: true, ...result });
    } catch (err) {
      res.status(500).json({ error: err.message });
    }
  });

  router.post('/api/db/optimize', (req, res) => {
    try {
      const subeOpt = store.optimize ? store.optimize() : { ok: true };
      const s3Opt = bureauDb.optimize ? bureauDb.optimize('s3') : { ok: true };
      const abOpt = abStore && abStore.optimize ? abStore.optimize() : { ok: true };
      const aiOpt = aiStore && aiStore.optimize ? aiStore.optimize() : { ok: true };
      if (store.checkpoint) store.checkpoint();
      if (abStore && abStore.checkpoint) abStore.checkpoint();
      if (aiStore && aiStore.checkpoint) aiStore.checkpoint();
      res.json({ success: true, sube: subeOpt, s3: s3Opt, ab: abOpt, ai: aiOpt });
    } catch (err) {
      res.status(500).json({ error: err.message });
    }
  });

  // ─── FTS5 Tam Metin İndeksini Yeniden Oluşturma ──────────────────────────
  router.post('/api/db/rebuild-fts', (req, res) => {
    try {
      if (typeof store.rebuildFts === 'function') {
        store.rebuildFts();
        if (abStore && typeof abStore.rebuildFts === 'function') abStore.rebuildFts();
        if (aiStore && typeof aiStore.rebuildFts === 'function') aiStore.rebuildFts();
        res.json({ success: true, message: 'FTS5 tam metin arama indeksi başarıyla senkronize edildi.' });
      } else {
        res.json({ success: false, message: 'FTS5 motoru aktif değil.' });
      }
    } catch (err) {
      res.status(500).json({ error: err.message });
    }
  });

  // ─── Ham Veritabanı Okuma (tüm veritabanı JSON olarak) ────────────────────
  router.get('/api/db/raw', (req, res) => {
    try {
      res.json({ content: JSON.stringify(store.exportAll(), null, 2) });
    } catch (err) {
      res.status(500).json({ error: err.message });
    }
  });

  // ─── Ham Veritabanı Yazma / Veritabanı (.json) Yükleme ────────────────────
  router.post('/api/db/raw', (req, res) => {
    try {
      const { content, kullanici, islem, detay } = req.body;
      const parsed = typeof content === 'string' ? JSON.parse(content) : content;
      if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) {
        return res.status(400).json({ error: 'Geçersiz veritabanı formatı: Kök nesne bir JSON objesi olmalıdır.' });
      }
      store.backupTo(path.join(backupDir, `auto_${stampNow()}.sqlite`));
      store.importAll(parsed, { replace: true });
      addChangeLog({
        koleksiyon: 'TÜM VERİTABANI',
        islem: islem || 'Ham Düzenleme',
        detay: detay || 'JSON editörü ile manuel güncelleme',
        kullanici
      });
      res.json({ success: true });
    } catch (err) {
      res.status(400).json({ error: 'Geçersiz JSON: ' + err.message });
    }
  });

  // ─── Yedekleme Al ────────────────────────────────────────────────────────
  router.post('/api/db/backup', (req, res) => {
    try {
      const { etiket, kullanici } = req.body || {};
      const fileName = `yedek_${etiket ? etiket.replace(/[^a-zA-Z0-9_\-ğüşıöçĞÜŞİÖÇ]/g, '_') + '_' : ''}${stampNow()}.sqlite`;
      const targetPath = path.join(backupDir, fileName);
      store.backupTo(targetPath);
      const stat = fs.statSync(targetPath);
      addChangeLog({ koleksiyon: 'SİSTEM', islem: 'Yedekleme', detay: `Yedek oluşturuldu: ${fileName}`, kullanici });
      res.json({ success: true, fileName, size: stat.size, tarih: stat.mtime.toLocaleString('tr-TR') });
    } catch (err) {
      res.status(500).json({ error: err.message });
    }
  });

  // ─── Yedek Listesi ───────────────────────────────────────────────────────
  router.get('/api/db/backups', (req, res) => {
    try {
      res.json(listBackups());
    } catch (err) {
      res.status(500).json({ error: err.message });
    }
  });

  // ─── Yedekten Geri Yükle (.sqlite ve eski .json yedekleri) ───────────────
  router.post('/api/db/restore', (req, res) => {
    try {
      const { fileName, kullanici } = req.body;
      const srcPath = path.join(backupDir, path.basename(String(fileName || '')));
      if (!fs.existsSync(srcPath)) return res.status(404).json({ error: 'Yedek dosyası bulunamadı' });
      store.backupTo(path.join(backupDir, `onceki_${stampNow()}.sqlite`));
      if (srcPath.endsWith('.sqlite')) {
        store.restoreFromSqlite(srcPath);
      } else {
        store.importAll(JSON.parse(fs.readFileSync(srcPath, 'utf-8')), { replace: true });
      }
      addChangeLog({ koleksiyon: 'SİSTEM', islem: 'Geri Yükleme', detay: `${path.basename(srcPath)} yedeğinden geri yüklendi`, kullanici });
      res.json({ success: true });
    } catch (err) {
      res.status(500).json({ error: err.message });
    }
  });

  // ─── Yüklenen .sqlite Yedeğinden Geri Yükle ──────────────────────────────
  router.post('/api/db/restore-upload', upload.single('file'), (req, res) => {
    let tmpPath = null;
    try {
      if (!req.file || !req.file.buffer) return res.status(400).json({ error: 'Dosya yüklenmedi' });
      const buf = req.file.buffer;
      if (buf.length < 100 || buf.subarray(0, 16).toString('latin1') !== 'SQLite format 3\u0000') {
        return res.status(400).json({ error: 'Geçerli bir SQLite yedek dosyası değil' });
      }
      tmpPath = path.join(backupDir, `yuklenen_${stampNow()}.sqlite`);
      fs.writeFileSync(tmpPath, buf);

      const probe = new DatabaseSync(tmpPath, { readOnly: true });
      try {
        const tables = probe.prepare("SELECT name FROM sqlite_master WHERE type='table'").all().map(r => r.name);
        if (!['colls', 'kv', 'records'].every(t => tables.includes(t))) {
          return res.status(400).json({ error: 'Bu SQLite dosyası Şube Yönetim veritabanı yedeği değil' });
        }
      } finally {
        try { probe.close(); } catch (_) {}
      }

      store.backupTo(path.join(backupDir, `onceki_${stampNow()}.sqlite`));
      store.restoreFromSqlite(tmpPath);
      const kullanici = (req.body && req.body.kullanici) || 'admin';
      addChangeLog({ koleksiyon: 'SİSTEM', islem: 'Geri Yükleme', detay: `${req.file.originalname} dosyasından geri yüklendi`, kullanici });
      res.json({ success: true });
    } catch (err) {
      res.status(500).json({ error: err.message });
    } finally {
      if (tmpPath) { try { fs.rmSync(tmpPath, { force: true }); } catch (_) {} }
    }
  });

  // ─── Veritabanını Temizle (Kullanıcılar ve Sistem Ayarları Korunur) ──────
  router.post('/api/db/clear', (req, res) => {
    try {
      const { kullanici } = req.body || {};
      store.backupTo(path.join(backupDir, `temizlik_oncesi_${stampNow()}.sqlite`));

      const preservedKeys = new Set([
        'users',
        'app_version',
        'system_roles',
        'system_bureaus',
        'onl_extra_units',
        'onl_extra_judicial'
      ]);
      const clearedKeys = [
        'onl_resen_data',
        'onl_istihbarat_data',
        'onl_evrak_data',
        'onl_erisim_engelleme',
        'onl_kontrol_listesi',
        'system_logs',
        'db_change_log'
      ];

      for (const entry of store.stats()) {
        if (!preservedKeys.has(entry.key)) store.deleteKey(entry.key);
      }
      if (!store.isArrayColl('users')) store.setArray('users', defaultDb.users);
      if (!store.hasKey('app_version')) store.setValue('app_version', 'v7.03');
      for (const k of clearedKeys) store.setArray(k, []);

      const dirsToClean = [
        path.join(__dirname, '..', 'uploads', 'onl_resen_pdfs'),
        onlThumbDir,
        onlPreviewDir
      ];
      for (const dir of dirsToClean) {
        if (fs.existsSync(dir)) {
          const files = fs.readdirSync(dir);
          for (const f of files) {
            try { fs.unlinkSync(path.join(dir, f)); } catch {}
          }
        }
      }

      addChangeLog({
        koleksiyon: 'TÜM VERİTABANI',
        islem: 'Temizleme',
        detay: 'Kullanıcılar ve sistem ayarları korunarak tüm kayıtlar temizlendi',
        kullanici: kullanici || 'admin'
      });

      res.json({ success: true });
    } catch (err) {
      res.status(500).json({ error: err.message });
    }
  });

  // ─── Yedek Sil ───────────────────────────────────────────────────────────
  router.delete('/api/db/backups/:name', (req, res) => {
    try {
      const filePath = path.join(backupDir, req.params.name);
      if (!fs.existsSync(filePath)) return res.status(404).json({ error: 'Dosya bulunamadı' });
      fs.unlinkSync(filePath);
      res.json({ success: true });
    } catch (err) {
      res.status(500).json({ error: err.message });
    }
  });

  // ─── Yedek İndir ─────────────────────────────────────────────────────────
  router.get('/api/db/backups/:name/download', (req, res) => {
    try {
      const filePath = path.join(backupDir, req.params.name);
      if (!fs.existsSync(filePath)) return res.status(404).json({ error: 'Dosya bulunamadı' });
      res.download(filePath);
    } catch (err) {
      res.status(500).json({ error: err.message });
    }
  });

  return router;
}

module.exports = dbRoutes;
