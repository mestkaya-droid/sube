/**
 * Büro bazlı ayrı veritabanları (SQLite motoru - yerleşik node:sqlite).
 *
 *  - Her büronun kendi SQLite veritabanı vardır (örn. S3 için: S3/data/s3-veritabani/s3.sqlite);
 *    bürolar birbirinin verisini görmez.
 *  - Eski anahtarlar altındaki JSON ve koleksiyonlar altındaki dosyalar ilk açılışta otomatik olarak
 *    ilgili büronun SQLite veritabanına aktarılır (sıfır veri kaybı, tam geriye dönük uyum).
 *  - Dizin yapısı:
 *      <buro>.sqlite             -> SQLite ana veritabanı (WAL modunda, indeksli)
 *      dosyalar/<ad>             -> ikili dosyalar (örn. Excel yedeği)
 *      yedekler/<zaman>_<etiket>/-> otomatik anlık görüntüler (SQLite VACUUM INTO ile atomik yedek)
 */
const fs = require('fs')
const path = require('path')
const { DatabaseSync } = require('node:sqlite')
const KOK = path.resolve(__dirname, '..')
const express = require(require.resolve('express', { paths: [KOK] }))

const BURO_DIZINLERI = {
  s3: path.join(KOK, 'S3', 'data', 's3-veritabani'),
  ai: path.join(KOK, 'adliisl'),
  adliisl: path.join(KOK, 'adliisl'),
}

const MAKS_YEDEK = 15

function buroDizini(buro) {
  if (!/^[a-z0-9_-]{1,32}$/.test(buro)) return null
  return BURO_DIZINLERI[buro] || path.join(KOK, 'data', 'bureaus', buro)
}

function sqliteDosyaYolu(buro) {
  const d = buroDizini(buro)
  if (!d) return null
  return path.join(d, `${buro}.sqlite`)
}

function dizinHazirla(d) {
  if (!fs.existsSync(d)) {
    fs.mkdirSync(d, { recursive: true })
  }
}

function jsonOku(yol) {
  try {
    return JSON.parse(fs.readFileSync(yol, 'utf8'))
  } catch {
    return null
  }
}

const adCoz = (dosya) => decodeURIComponent(dosya.replace(/\.json$/, ''))

// ─── SQLite Bağlantı Yönetimi ve Otomatik Migrasyon ────────────────────────
const dbHavuzu = new Map()

function dbAl(buro) {
  const d = buroDizini(buro)
  if (!d) return null
  if (dbHavuzu.has(buro)) return dbHavuzu.get(buro)

  dizinHazirla(d)
  const sqliteYol = sqliteDosyaYolu(buro)
  const db = new DatabaseSync(sqliteYol)

  // Yüksek performanslı ve kilitlenmeyen PRAGMA ayarları
  db.exec(`
    PRAGMA journal_mode = WAL;
    PRAGMA synchronous = NORMAL;
    PRAGMA busy_timeout = 5000;
    PRAGMA cache_size = -32768;
    
    CREATE TABLE IF NOT EXISTS kv (
      key TEXT PRIMARY KEY,
      value TEXT NOT NULL,
      version INTEGER NOT NULL DEFAULT 1,
      updated_by TEXT,
      updated_at TEXT
    );

    CREATE TABLE IF NOT EXISTS records (
      coll TEXT NOT NULL,
      id TEXT NOT NULL,
      data TEXT NOT NULL,
      created_at TEXT,
      updated_at TEXT,
      PRIMARY KEY (coll, id)
    );
    CREATE INDEX IF NOT EXISTS idx_records_coll ON records(coll);

    CREATE VIRTUAL TABLE IF NOT EXISTS records_fts USING fts5(
      coll UNINDEXED,
      id UNINDEXED,
      data,
      tokenize = 'unicode61 remove_diacritics 2'
    );

    CREATE TRIGGER IF NOT EXISTS bureau_records_ai AFTER INSERT ON records BEGIN
      INSERT INTO records_fts(coll, id, data) VALUES (new.coll, new.id, new.data);
    END;

    CREATE TRIGGER IF NOT EXISTS bureau_records_ad AFTER DELETE ON records BEGIN
      DELETE FROM records_fts WHERE coll = old.coll AND id = old.id;
    END;

    CREATE TRIGGER IF NOT EXISTS bureau_records_au AFTER UPDATE ON records BEGIN
      DELETE FROM records_fts WHERE coll = old.coll AND id = old.id;
      INSERT INTO records_fts(coll, id, data) VALUES (new.coll, new.id, new.data);
    END;
  `)

  // ── Otomatik Veri Aktarımı (Eski JSON dosyalarından SQLite'a) ──
  try {
    const kvCount = db.prepare('SELECT COUNT(*) c FROM kv').get()?.c || 0
    const anahtarlarDizini = path.join(d, 'anahtarlar')

    if (kvCount === 0 && fs.existsSync(anahtarlarDizini)) {
      const dosyalar = fs.readdirSync(anahtarlarDizini).filter((f) => f.endsWith('.json'))
      if (dosyalar.length > 0) {
        console.log(`[BureauDb] ${buro.toUpperCase()} eski JSON anahtarları SQLite veritabanına aktarılıyor (${dosyalar.length} dosya)...`)
        const stmt = db.prepare(`
          INSERT INTO kv (key, value, version, updated_by, updated_at)
          VALUES (?, ?, ?, ?, ?)
          ON CONFLICT(key) DO UPDATE SET
            value = excluded.value,
            version = excluded.version,
            updated_by = excluded.updated_by,
            updated_at = excluded.updated_at
        `)
        db.exec('BEGIN IMMEDIATE')
        for (const f of dosyalar) {
          try {
            const kayit = jsonOku(path.join(anahtarlarDizini, f))
            if (kayit) {
              const k = kayit.anahtar || adCoz(f)
              const v = typeof kayit.deger === 'string' ? kayit.deger : JSON.stringify(kayit.deger ?? '')
              const ver = Number(kayit.versiyon) || 1
              const gunc = kayit.guncelleyen || 'migrasyon'
              const z = kayit.zaman || new Date().toISOString()
              stmt.run(k, v, ver, gunc, z)
            }
          } catch (errKayit) {
            console.warn(`[BureauDb] ${f} aktarılamadı:`, errKayit.message)
          }
        }
        db.exec('COMMIT')
        console.log(`[BureauDb] ${buro.toUpperCase()} anahtarları başarıyla ${buro}.sqlite veritabanına aktarıldı.`)
      }
    }

    // Koleksiyonları aktar (örn. S formu PDF arşivi)
    const recCount = db.prepare('SELECT COUNT(*) c FROM records').get()?.c || 0
    const koleksiyonlarDizini = path.join(d, 'koleksiyonlar')
    if (recCount === 0 && fs.existsSync(koleksiyonlarDizini)) {
      const kols = fs.readdirSync(koleksiyonlarDizini)
      const recStmt = db.prepare(`
        INSERT INTO records (coll, id, data, created_at, updated_at)
        VALUES (?, ?, ?, ?, ?)
        ON CONFLICT(coll, id) DO UPDATE SET
          data = excluded.data,
          updated_at = excluded.updated_at
      `)
      db.exec('BEGIN IMMEDIATE')
      for (const kol of kols) {
        const kd = path.join(koleksiyonlarDizini, kol)
        if (fs.existsSync(kd) && fs.statSync(kd).isDirectory()) {
          for (const f of fs.readdirSync(kd).filter((x) => x.endsWith('.json'))) {
            try {
              const raw = fs.readFileSync(path.join(kd, f), 'utf8')
              const id = adCoz(f)
              const now = new Date().toISOString()
              recStmt.run(kol, id, raw, now, now)
            } catch (errRec) {
              console.warn(`[BureauDb] Koleksiyon ${kol}/${f} aktarılamadı:`, errRec.message)
            }
          }
        }
      }
      db.exec('COMMIT')
    }
  } catch (errMig) {
    console.error(`[BureauDb] ${buro} SQLite migrasyon hatası:`, errMig.message)
  }

  dbHavuzu.set(buro, db)
  return db
}

// ─── Anahtar / Değer İşlemleri (SQL) ──────────────────────────────────
function anahtarlariOku(buro) {
  const db = dbAl(buro)
  if (!db) return {}
  try {
    const rows = db.prepare('SELECT key, value FROM kv').all()
    const sonuc = {}
    for (const r of rows) {
      sonuc[r.key] = r.value
    }
    return sonuc
  } catch (e) {
    console.error(`[BureauDb] ${buro} anahtarlar okunamadı:`, e.message)
    return {}
  }
}

function anahtarYaz(buro, anahtar, deger, kullanici) {
  const db = dbAl(buro)
  if (!db) return
  const strDeger = String(deger ?? '')
  const now = new Date().toISOString()
  try {
    const stmt = db.prepare(`
      INSERT INTO kv (key, value, version, updated_by, updated_at)
      VALUES (?, ?, 1, ?, ?)
      ON CONFLICT(key) DO UPDATE SET
        value = excluded.value,
        version = kv.version + 1,
        updated_by = excluded.updated_by,
        updated_at = excluded.updated_at
    `)
    stmt.run(anahtar, strDeger, kullanici || 'sistem', now)
  } catch (e) {
    console.error(`[BureauDb] ${buro} anahtar yazılamadı (${anahtar}):`, e.message)
    throw e
  }
}

function anahtarSil(buro, anahtar) {
  const db = dbAl(buro)
  if (!db) return
  try {
    db.prepare('DELETE FROM kv WHERE key = ?').run(anahtar)
  } catch (e) {
    console.error(`[BureauDb] ${buro} anahtar silinemedi (${anahtar}):`, e.message)
    throw e
  }
}

// ─── Koleksiyon İşlemleri (SQL) ───────────────────────────────────────
const gecerliAd = (s) => /^[A-Za-z0-9_.-]{1,120}$/.test(s) && !s.includes('..')

function koleksiyonListele(buro, kol) {
  const db = dbAl(buro)
  if (!db) return []
  try {
    const rows = db.prepare('SELECT data FROM records WHERE coll = ?').all(kol)
    return rows
      .map((r) => {
        try {
          return JSON.parse(r.data)
        } catch {
          return null
        }
      })
      .filter(Boolean)
  } catch (e) {
    console.error(`[BureauDb] ${buro} koleksiyon okunamadı (${kol}):`, e.message)
    return []
  }
}

function koleksiyonKaydet(buro, kol, id, veri) {
  const db = dbAl(buro)
  if (!db) return
  const strVeri = typeof veri === 'string' ? veri : JSON.stringify(veri)
  const now = new Date().toISOString()
  try {
    const stmt = db.prepare(`
      INSERT INTO records (coll, id, data, created_at, updated_at)
      VALUES (?, ?, ?, ?, ?)
      ON CONFLICT(coll, id) DO UPDATE SET
        data = excluded.data,
        updated_at = excluded.updated_at
    `)
    stmt.run(kol, String(id), strVeri, now, now)
  } catch (e) {
    console.error(`[BureauDb] ${buro} koleksiyon kaydedilemedi (${kol}/${id}):`, e.message)
    throw e
  }
}

function koleksiyonSil(buro, kol, id) {
  const db = dbAl(buro)
  if (!db) return
  try {
    db.prepare('DELETE FROM records WHERE coll = ? AND id = ?').run(kol, String(id))
  } catch (e) {
    console.error(`[BureauDb] ${buro} koleksiyon silinemedi (${kol}/${id}):`, e.message)
    throw e
  }
}

// ─── İkili Dosya Yardımcısı ───────────────────────────────────────────
function atomikYaz(yol, veri) {
  dizinHazirla(path.dirname(yol))
  try {
    fs.writeFileSync(yol, veri)
  } catch (err) {
    try {
      const gecici = `${yol}.tmp.${Date.now()}`
      fs.writeFileSync(gecici, veri)
      fs.copyFileSync(gecici, yol)
      try {
        fs.unlinkSync(gecici)
      } catch (_) {}
    } catch (e2) {
      console.error('[BureauDb] Dosya yazma hatasi:', yol, e2.message)
    }
  }
}

function guvenliKopyala(kaynak, hedef) {
  if (!fs.existsSync(kaynak)) return
  const stat = fs.statSync(kaynak)
  if (stat.isDirectory()) {
    dizinHazirla(hedef)
    for (const f of fs.readdirSync(kaynak)) {
      guvenliKopyala(path.join(kaynak, f), path.join(hedef, f))
    }
  } else {
    dizinHazirla(path.dirname(hedef))
    fs.copyFileSync(kaynak, hedef)
  }
}

// ─── Atomik SQLite Yedekleme ──────────────────────────────────────────
function anlikGoruntuAl(buro, etiket) {
  const d = buroDizini(buro)
  if (!d || !fs.existsSync(d)) return null

  const pad = (n) => String(n).padStart(2, '0')
  const t = new Date()
  const ad = `${t.getFullYear()}-${pad(t.getMonth() + 1)}-${pad(t.getDate())}_${pad(t.getHours())}-${pad(t.getMinutes())}-${pad(t.getSeconds())}_${etiket}`
  const hedef = path.join(d, 'yedekler', ad)
  dizinHazirla(hedef)

  const sqliteYol = sqliteDosyaYolu(buro)
  if (fs.existsSync(sqliteYol)) {
    const db = dbAl(buro)
    const hedefSqlite = path.join(hedef, `${buro}.sqlite`)
    try {
      // SQLite VACUUM INTO ile canlı, kilitlenmeyen, tertemiz yedek
      const guvenliYol = hedefSqlite.replace(/'/g, "''")
      db.exec(`VACUUM INTO '${guvenliYol}'`)
    } catch (errVacuum) {
      // Fallback
      fs.copyFileSync(sqliteYol, hedefSqlite)
    }
  }

  // İkili dosyalar (varsa)
  const dosyalarYol = path.join(d, 'dosyalar')
  if (fs.existsSync(dosyalarYol)) {
    guvenliKopyala(dosyalarYol, path.join(hedef, 'dosyalar'))
  }

  // Eski yedekleri sınırla (MAKS_YEDEK = 15)
  const yedekDizini = path.join(d, 'yedekler')
  try {
    const eskiler = fs
      .readdirSync(yedekDizini)
      .map((item) => ({ item, z: fs.statSync(path.join(yedekDizini, item)).mtimeMs }))
      .sort((a, b) => b.z - a.z)
      .slice(MAKS_YEDEK)
    for (const e of eskiler) {
      fs.rmSync(path.join(yedekDizini, e.item), { recursive: true, force: true })
    }
  } catch (_) {}

  return ad
}

const sonYedekGunu = {}
function gunlukYedek(buro) {
  const gun = new Date().toISOString().slice(0, 10)
  if (sonYedekGunu[buro] === gun) return
  sonYedekGunu[buro] = gun
  try {
    anlikGoruntuAl(buro, 'gunluk')
  } catch (e) {
    console.error('[BureauDb] Günlük yedek alınamadı:', e.message)
  }
}

function durum(buro) {
  const d = buroDizini(buro)
  const db = dbAl(buro)
  const sqliteYol = sqliteDosyaYolu(buro)

  let anahtarSayisi = 0
  let anahtarListesi = []
  let toplamKayit = 0

  if (db) {
    try {
      const kRows = db.prepare('SELECT key FROM kv').all()
      anahtarSayisi = kRows.length
      anahtarListesi = kRows.map((r) => r.key)
      const rRow = db.prepare('SELECT COUNT(*) c FROM records').get()
      toplamKayit = rRow ? rRow.c : 0
    } catch (_) {}
  }

  const sqliteBoyut = fs.existsSync(sqliteYol) ? fs.statSync(sqliteYol).size : 0
  const yedekDizini = path.join(d, 'yedekler')
  const yedekSayisi = fs.existsSync(yedekDizini) ? fs.readdirSync(yedekDizini).length : 0

  return {
    durum: 'aktif',
    motor: 'SQLite (node:sqlite)',
    buro,
    dataDizini: d,
    veritabaniDosyasi: sqliteYol,
    anahtarSayisi,
    anahtarListesi,
    toplamKayit,
    boyutKb: Math.round(sqliteBoyut / 1024),
    yedekSayisi,
  }
}

function integrityCheck(buro) {
  const db = dbAl(buro)
  if (!db) return { ok: false, details: ['Veritabani acilamadi'], time: new Date().toISOString() }
  try {
    const rows = db.prepare('PRAGMA integrity_check').all()
    const isOk = rows.length === 1 && (rows[0].integrity_check === 'ok' || rows[0]['integrity_check'] === 'ok')
    return { ok: isOk, details: rows.map((r) => r.integrity_check || JSON.stringify(r)), time: new Date().toISOString() }
  } catch (e) {
    return { ok: false, details: [e.message], time: new Date().toISOString() }
  }
}

function optimize(buro) {
  const db = dbAl(buro)
  if (!db) return { ok: false, error: 'Veritabani acilamadi', time: new Date().toISOString() }
  try {
    db.exec('PRAGMA optimize')
    return { ok: true, time: new Date().toISOString() }
  } catch (e) {
    return { ok: false, error: e.message, time: new Date().toISOString() }
  }
}

function checkpoint(buro = 's3') {
  try {
    const db = dbAl(buro)
    if (db) db.exec('PRAGMA wal_checkpoint(TRUNCATE)')
    return { ok: true }
  } catch (e) {
    return { ok: false, error: e.message }
  }
}

// ─── Express Yönlendiricisi ─────────────────────────────────────────────
function router() {
  const r = express.Router()

  // Geçerli büro kontrolü
  r.param('buro', (req, res, next, buro) => {
    if (!buroDizini(buro)) return res.status(400).json({ error: 'Geçersiz büro kimliği' })
    next()
  })

  r.get('/:buro', (req, res) => {
    res.json({ anahtarlar: anahtarlariOku(req.params.buro) })
  })

  r.get('/:buro/durum', (req, res) => res.json(durum(req.params.buro)))

  r.put('/:buro/anahtar/:anahtar', (req, res) => {
    try {
      gunlukYedek(req.params.buro)
      anahtarYaz(req.params.buro, req.params.anahtar, req.body?.deger, req.body?.kullanici)
      res.json({ success: true })
    } catch (e) {
      res.status(500).json({ success: false, error: e.message })
    }
  })

  r.delete('/:buro/anahtar/:anahtar', (req, res) => {
    try {
      anahtarSil(req.params.buro, req.params.anahtar)
      res.json({ success: true })
    } catch (e) {
      res.status(500).json({ success: false, error: e.message })
    }
  })

  // Koleksiyonlar
  r.get('/:buro/koleksiyon/:kol', (req, res) => {
    if (!gecerliAd(req.params.kol)) return res.status(400).json({ error: 'Geçersiz koleksiyon' })
    res.json(koleksiyonListele(req.params.buro, req.params.kol))
  })

  r.put('/:buro/koleksiyon/:kol/:id', (req, res) => {
    const { kol, id, buro } = req.params
    if (!gecerliAd(kol) || !gecerliAd(id)) return res.status(400).json({ error: 'Geçersiz ad' })
    try {
      gunlukYedek(buro)
      koleksiyonKaydet(buro, kol, id, req.body)
      res.json({ success: true })
    } catch (e) {
      res.status(500).json({ success: false, error: e.message })
    }
  })

  r.delete('/:buro/koleksiyon/:kol/:id', (req, res) => {
    const { kol, id, buro } = req.params
    if (!gecerliAd(kol) || !gecerliAd(id)) return res.status(400).json({ error: 'Geçersiz ad' })
    try {
      koleksiyonSil(buro, kol, id)
      res.json({ success: true })
    } catch (e) {
      res.status(500).json({ success: false, error: e.message })
    }
  })

  // Sayfalamalı ve FTS5 tam metin aramalı sorgu (büyük koleksiyonlar için hazır endpoint)
  r.get('/:buro/query/:kol', (req, res) => {
    const { buro, kol } = req.params
    if (!gecerliAd(kol)) return res.status(400).json({ error: 'Geçersiz koleksiyon' })
    const page = Math.max(1, parseInt(req.query.page) || 1)
    const size = Math.min(500, Math.max(1, parseInt(req.query.size) || 25))
    const offset = (page - 1) * size
    const db = dbAl(buro)
    if (!db) return res.status(500).json({ error: 'Veritabanı açılamadı' })
    try {
      let where = 'coll = ?'
      const params = [kol]
      if (req.query.q && String(req.query.q).trim()) {
        const cleaned = String(req.query.q).replace(/['"():*^~+<>{}\[\]\\]/g, ' ').trim()
        const words = cleaned.split(/\s+/).filter(Boolean)
        if (words.length) {
          const ftsQ = words.map(w => `"${w.replace(/"/g, '""')}"*`).join(' AND ')
          where += ' AND id IN (SELECT id FROM records_fts WHERE coll = ? AND records_fts MATCH ?)'
          params.push(kol, ftsQ)
        }
      }
      const total = db.prepare(`SELECT COUNT(*) c FROM records WHERE ${where}`).get(...params)?.c || 0
      const rows = db.prepare(`SELECT id, data FROM records WHERE ${where} LIMIT ? OFFSET ?`).all(...params, size, offset)
      const items = rows
        .map((r) => {
          try {
            return JSON.parse(r.data)
          } catch {
            return null
          }
        })
        .filter(Boolean)
      res.json({ total, page, size, items })
    } catch (e) {
      res.status(500).json({ error: e.message })
    }
  })

  // Yedekleme (Manuel anlık görüntü)
  r.post('/:buro/yedek', (req, res) => {
    try {
      res.json({ success: true, ad: anlikGoruntuAl(req.params.buro, 'manuel') })
    } catch (e) {
      res.status(500).json({ success: false, error: e.message })
    }
  })

  // Tam dışa aktarım / içe aktarım (JSON uyumlu)
  r.get('/:buro/disari-aktar', (req, res) => {
    const buro = req.params.buro
    const db = dbAl(buro)
    const koleksiyonlar = {}
    if (db) {
      try {
        const rows = db.prepare('SELECT coll, data FROM records').all()
        for (const r of rows) {
          if (!koleksiyonlar[r.coll]) koleksiyonlar[r.coll] = []
          try {
            koleksiyonlar[r.coll].push(JSON.parse(r.data))
          } catch (_) {}
        }
      } catch (_) {}
    }
    const ad = `${buro.toUpperCase()}_Yedek_${new Date().toISOString().replace(/[:.]/g, '-')}.json`
    res.setHeader('Content-Type', 'application/json; charset=utf-8')
    res.setHeader('Content-Disposition', `attachment; filename="${ad}"`)
    res.send(JSON.stringify({ buro, tarih: new Date().toISOString(), anahtarlar: anahtarlariOku(buro), koleksiyonlar }))
  })

  r.post('/:buro/iceri-aktar', (req, res) => {
    const buro = req.params.buro
    const db = dbAl(buro)
    try {
      const { anahtarlar, koleksiyonlar } = req.body || {}
      if (!anahtarlar || typeof anahtarlar !== 'object') throw new Error('Geçersiz yedek dosyası')
      anlikGoruntuAl(buro, 'iceri-aktarim-oncesi')

      db.exec('BEGIN IMMEDIATE')
      for (const [k, v] of Object.entries(anahtarlar)) {
        anahtarYaz(buro, k, v, 'iceri-aktarim')
      }
      for (const [kol, kayitlar] of Object.entries(koleksiyonlar || {})) {
        if (!gecerliAd(kol) || !Array.isArray(kayitlar)) continue
        for (const kayit of kayitlar) {
          if (kayit?.id && gecerliAd(String(kayit.id))) {
            koleksiyonKaydet(buro, kol, kayit.id, kayit)
          }
        }
      }
      db.exec('COMMIT')
      res.json({ success: true, durum: durum(buro) })
    } catch (e) {
      try {
        db?.exec('ROLLBACK')
      } catch (_) {}
      res.status(400).json({ success: false, error: e.message })
    }
  })

  // Genel İstatistik Excel yedeği (ham ikili dosya)
  r.post('/:buro/dosya/:ad', express.raw({ type: '*/*', limit: '200mb' }), (req, res) => {
    if (!gecerliAd(req.params.ad)) return res.status(400).json({ error: 'Geçersiz dosya adı' })
    try {
      atomikYaz(path.join(buroDizini(req.params.buro), 'dosyalar', req.params.ad), req.body)
      res.json({ success: true })
    } catch (e) {
      res.status(500).json({ success: false, error: e.message })
    }
  })

  // Büro alt klasörüne ikili dosya kaydet (örn. /api/bureau-db/ab/klasor/adlibilisimydk/rapor.xlsx)
  r.post('/:buro/klasor/:klasor/:ad', express.raw({ type: '*/*', limit: '200mb' }), (req, res) => {
    const buroDir = buroDizini(req.params.buro)
    if (!buroDir || !gecerliAd(req.params.klasor) || !gecerliAd(req.params.ad)) {
      return res.status(400).json({ error: 'Geçersiz büro, klasör veya dosya adı' })
    }
    try {
      const klasorYol = path.join(buroDir, req.params.klasor)
      const hedefYol = path.join(klasorYol, req.params.ad)
      atomikYaz(hedefYol, req.body)

      // adlibilisimydk klasöründe tam Excel yedekleri için yalnızca son 3 ayı tut, eskileri eskiden yeniye sil
      if (req.params.klasor === 'adlibilisimydk' && fs.existsSync(klasorYol)) {
        const xlsxDosyalar = fs
          .readdirSync(klasorYol)
          .filter((f) => f.toLowerCase().endsWith('.xlsx'))
          .sort((a, b) => a.localeCompare(b))
        if (xlsxDosyalar.length > 3) {
          const silinecekler = xlsxDosyalar.slice(0, xlsxDosyalar.length - 3)
          for (const eski of silinecekler) {
            try {
              fs.unlinkSync(path.join(klasorYol, eski))
            } catch (_) {}
          }
        }
      }

      res.json({ success: true, path: hedefYol })
    } catch (e) {
      res.status(500).json({ success: false, error: e.message })
    }
  })

  r.get('/:buro/klasor/:klasor/:ad/var-mi', (req, res) => {
    const buroDir = buroDizini(req.params.buro)
    if (!buroDir || !gecerliAd(req.params.klasor) || !gecerliAd(req.params.ad)) {
      return res.status(400).json({ error: 'Geçersiz büro, klasör veya dosya adı' })
    }
    const hedefYol = path.join(buroDir, req.params.klasor, req.params.ad)
    res.json({ exists: fs.existsSync(hedefYol) })
  })

  return r
}

const GENEL_ISTATISTIK_ANAHTARI = 'genel_istatistik_excel_satirlari_v1'

// S3 arayüzünün eski uç noktaları — S3 SQLite veritabanına bağlanır
function s3EskiUcNoktalar(app) {
  const buro = 's3'

  app.get('/api/genel-istatistik', (req, res) => {
    const ham = anahtarlariOku(buro)[GENEL_ISTATISTIK_ANAHTARI]
    let satirlar = []
    try {
      satirlar = ham ? JSON.parse(ham) : []
    } catch {
      satirlar = []
    }
    res.json({ satirlar: Array.isArray(satirlar) ? satirlar : [] })
  })

  app.post('/api/genel-istatistik', (req, res) => {
    try {
      const satirlar = Array.isArray(req.body?.satirlar) ? req.body.satirlar : []
      gunlukYedek(buro)
      anahtarYaz(buro, GENEL_ISTATISTIK_ANAHTARI, JSON.stringify(satirlar), 'Web API')
      res.json({ success: true, count: satirlar.length })
    } catch (e) {
      res.status(400).json({ success: false, error: e.message })
    }
  })

  app.post('/genel-istatistik-yedek-kaydet', express.raw({ type: '*/*', limit: '200mb' }), (req, res) => {
    try {
      atomikYaz(path.join(buroDizini(buro), 'dosyalar', 'Genel_Istatistik_Otomatik_Yedek.xlsx'), req.body)
      res.json({ success: true, message: 'Excel yedeği başarıyla kaydedildi.' })
    } catch (e) {
      res.status(500).json({ success: false, error: e.message })
    }
  })

  app.get('/api/depo-durum', (req, res) => {
    const d = durum(buro)
    res.json({
      durum: d.durum,
      motor: d.motor,
      dataDizini: d.dataDizini,
      veritabaniDosyasi: d.veritabaniDosyasi,
      veritabaniBoyutKb: d.boyutKb,
      excelBoyutKb: 0,
      anahtarSayisi: d.anahtarSayisi,
      anahtarListesi: d.anahtarListesi,
      yedekSayisi: d.yedekSayisi,
      sonYedekler: [],
    })
  })

  // S3 modalındaki "Tam Disk Yedeğini İndir" butonu için doğrudan rota
  app.get('/api/yedek-indir', (req, res) => {
    const db = dbAl(buro)
    const koleksiyonlar = {}
    if (db) {
      try {
        const rows = db.prepare('SELECT coll, data FROM records').all()
        for (const r of rows) {
          if (!koleksiyonlar[r.coll]) koleksiyonlar[r.coll] = []
          try {
            koleksiyonlar[r.coll].push(JSON.parse(r.data))
          } catch (_) {}
        }
      } catch (_) {}
    }
    const ad = `S3_Yedek_${new Date().toISOString().replace(/[:.]/g, '-')}.json`
    res.setHeader('Content-Type', 'application/json; charset=utf-8')
    res.setHeader('Content-Disposition', `attachment; filename="${ad}"`)
    res.send(JSON.stringify({ buro, tarih: new Date().toISOString(), anahtarlar: anahtarlariOku(buro), koleksiyonlar }))
  })

  // S3 modalındaki "Yedekten Geri Yükle" butonu için doğrudan rota
  app.post('/api/yedek-yukle', (req, res) => {
    const db = dbAl(buro)
    try {
      const { anahtarlar, koleksiyonlar } = req.body || {}
      if (!anahtarlar || typeof anahtarlar !== 'object') throw new Error('Geçersiz yedek dosyası')
      anlikGoruntuAl(buro, 'iceri-aktarim-oncesi')

      db.exec('BEGIN IMMEDIATE')
      for (const [k, v] of Object.entries(anahtarlar)) {
        anahtarYaz(buro, k, v, 'yedek-yukle')
      }
      for (const [kol, kayitlar] of Object.entries(koleksiyonlar || {})) {
        if (!gecerliAd(kol) || !Array.isArray(kayitlar)) continue
        for (const kayit of kayitlar) {
          if (kayit?.id && gecerliAd(String(kayit.id))) {
            koleksiyonKaydet(buro, kol, kayit.id, kayit)
          }
        }
      }
      db.exec('COMMIT')
      res.json({ success: true, durum: durum(buro) })
    } catch (e) {
      try {
        db?.exec('ROLLBACK')
      } catch (_) {}
      res.status(400).json({ success: false, error: e.message })
    }
  })
}

module.exports = { router, s3EskiUcNoktalar, buroDizini, sqliteDosyaYolu, dbAl, integrityCheck, optimize, checkpoint }
