/**
 * Şube Yönetim - SQLite veri katmanı (yerleşik node:sqlite, ek paket gerekmez; Node >= 22.13).
 *
 * Eski db.json (tek dosya, her değişiklikte tamamı yeniden yazılıyordu) yerine:
 *   - Her dizi koleksiyonu (users, onl_resen_data, onl_kontrol_listesi, ...) `records` tablosunda
 *     satır satır tutulur. Tek kayıt eklemek/güncellemek/silmek yalnızca o satırı yazar.
 *   - Dizi olmayan değerler (app_version, ayar nesneleri vb.) `kv` tablosunda tutulur.
 *   - Sayfalama / arama / filtre / sıralama SQL tarafında yapılır (50.000+ kayıtta sabit hız).
 *
 * İlk açılışta mevcut backend/db.json otomatik içe aktarılır ve db.json.migrated-<zaman>.bak
 * adıyla saklanır (silinmez).
 */
const fs = require('fs')
const path = require('path')
const { DatabaseSync } = require('node:sqlite')

const trLower = (v) => String(v ?? '').toLocaleLowerCase('tr-TR')

const trNorm = (s) => (s ? String(s)
  .toLocaleLowerCase('tr-TR')
  .replace(/ı/g, 'i')
  .replace(/ğ/g, 'g')
  .replace(/ü/g, 'u')
  .replace(/ş/g, 's')
  .replace(/ö/g, 'o')
  .replace(/ç/g, 'c')
  .trim() : '');

function userMatches(candidate, targets) {
  if (!candidate || !targets || !targets.length) return false
  const c = trNorm(candidate)
  if (!c || c === '-' || c === 'bilinmeyen' || c === 'bilinmiyor' || c === 'sistem') return false
  for (const t of targets) {
    if (!t) continue
    const tl = trNorm(t)
    if (!tl) continue
    if (c === tl || c.includes(tl) || tl.includes(c)) return true
  }
  return false
}

/** 'GG.AA.YYYY' | 'G/A/YYYY' | 'YYYY-AA-GG' (+ saat eki) -> yerel gece yarısı ms; geçersizse 0 */
function parseDateMs(v) {
  if (v === null || v === undefined) return 0
  const s = String(v).trim()
  if (!s || s === '—' || s === '-') return 0
  let m = s.match(/^(\d{1,2})[./-](\d{1,2})[./-](\d{4})/)
  if (m) return new Date(Number(m[3]), Number(m[2]) - 1, Number(m[1])).getTime()
  m = s.match(/^(\d{4})[./-](\d{1,2})[./-](\d{1,2})/)
  if (m) return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3])).getTime()
  return 0
}

function parseFullDateMs(v) {
  if (v === null || v === undefined) return 0
  if (typeof v === 'number') return v
  const s = String(v).trim()
  if (!s || s === '-' || s === '—') return 0
  let m = s.match(/^(\d{1,2})[./-](\d{1,2})[./-](\d{4})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?)?/)
  if (m) {
    return new Date(+m[3], +m[2] - 1, +m[1], +(m[4] || 0), +(m[5] || 0), +(m[6] || 0)).getTime()
  }
  m = s.match(/^(\d{4})[./-](\d{1,2})[./-](\d{1,2})/)
  if (m) {
    return new Date(+m[1], +m[2] - 1, +m[3]).getTime()
  }
  const p = Date.parse(s)
  return isNaN(p) ? 0 : p
}

const FIELD_RE = /^[A-Za-z0-9_]{1,64}$/

function deriveTag(coll, item) {
  if (coll === 'onl_resen_data' || coll === 'onl_istihbarat_data') {
    // Bölge: Gönderilen birim il dışı belirtileri taşıyorsa il_disi, aksi halde il_ici
    const gb = trLower(item.gonderilen_birim || '')
    const ilDisi = gb.includes('ssm') || gb.includes('daire') || gb.includes('iller') ||
      gb.includes('baskanlig') || gb.includes('başkanlığ')
    return ilDisi ? 'il_disi' : 'il_ici'
  }
  return null
}

function buildSearchText(item) {
  const parts = []
  for (const [k, v] of Object.entries(item)) {
    if (k.startsWith('_')) continue
    if (typeof v === 'string') {
      if (v.startsWith('data:')) continue
      parts.push(v.length > 300 ? v.slice(0, 300) : v)
    } else if (typeof v === 'number') {
      parts.push(String(v))
    }
  }
  return trLower(parts.join(' '))
}

function createStore({ dir, dbFileName, legacyJsonPath, externalize, defaultData } = {}) {
  const dataDir = dir ? path.resolve(dir) : path.resolve(__dirname)
  fs.mkdirSync(dataDir, { recursive: true })
  const dbFile = path.join(dataDir, dbFileName || 'sube.sqlite')
  let db = null

  // ── Sürüm sayaçları (ETag için): koleksiyon her değiştiğinde artar ──
  const nonce = Date.now().toString(36)
  const versions = new Map()
  const ver = (coll) => versions.get(coll) || 0
  const bump = (coll) => versions.set(coll, ver(coll) + 1)
  const bumpAll = () => {
    for (const c of listCollections().map((x) => x.key)) bump(c)
    bump('__kv__')
  }
  const etag = (coll, extra = '') => `W/"${nonce}.${ver(coll)}${extra ? '.' + extra : ''}"`

  let hasFts = false

  function buildFtsQuery(q) {
    if (!q || typeof q !== 'string') return null
    const cleaned = q.replace(/['"():*^~+<>{}\[\]\\]/g, ' ').trim()
    if (!cleaned) return null
    const words = cleaned.split(/\s+/).filter(Boolean)
    if (!words.length) return null
    return words.map((w) => `"${w.replace(/"/g, '""')}"*`).join(' AND ')
  }

  function open() {
    db = new DatabaseSync(dbFile)
    try { db.function('tr_norm', trNorm) } catch (_) {}
    db.exec(
      'PRAGMA journal_mode=WAL; PRAGMA synchronous=NORMAL; PRAGMA busy_timeout=5000; ' +
      'PRAGMA cache_size=-65536; PRAGMA mmap_size=268435456; PRAGMA journal_size_limit=67108864;'
    )
    db.exec(`
      CREATE TABLE IF NOT EXISTS colls (name TEXT PRIMARY KEY);
      CREATE TABLE IF NOT EXISTS kv (key TEXT PRIMARY KEY, value TEXT NOT NULL);
      CREATE TABLE IF NOT EXISTS meta (k TEXT PRIMARY KEY, v TEXT);
      CREATE TABLE IF NOT EXISTS records (
        coll TEXT NOT NULL,
        id   TEXT NOT NULL,
        ord  INTEGER NOT NULL,
        d1   INTEGER NOT NULL DEFAULT 0,
        d2   INTEGER NOT NULL DEFAULT 0,
        tag  TEXT,
        s    TEXT,
        data TEXT NOT NULL,
        PRIMARY KEY (coll, id)
      ) WITHOUT ROWID;
      CREATE INDEX IF NOT EXISTS idx_rec_ord ON records(coll, ord);
      CREATE INDEX IF NOT EXISTS idx_rec_d1  ON records(coll, d1);
      CREATE INDEX IF NOT EXISTS idx_rec_d2  ON records(coll, d2);

      CREATE VIRTUAL TABLE IF NOT EXISTS records_fts USING fts5(
        coll UNINDEXED,
        id UNINDEXED,
        s,
        tokenize = 'unicode61 remove_diacritics 2'
      );

      CREATE TRIGGER IF NOT EXISTS records_ai AFTER INSERT ON records BEGIN
        INSERT INTO records_fts(coll, id, s) VALUES (new.coll, new.id, new.s);
      END;

      CREATE TRIGGER IF NOT EXISTS records_ad AFTER DELETE ON records BEGIN
        DELETE FROM records_fts WHERE coll = old.coll AND id = old.id;
      END;

      CREATE TRIGGER IF NOT EXISTS records_au AFTER UPDATE ON records BEGIN
        DELETE FROM records_fts WHERE coll = old.coll AND id = old.id;
        INSERT INTO records_fts(coll, id, s) VALUES (new.coll, new.id, new.s);
      END;
    `)

    try {
      const ftsCount = db.prepare('SELECT count(*) as c FROM records_fts').get()?.c || 0
      const recCount = db.prepare('SELECT count(*) as c FROM records').get()?.c || 0
      if (recCount > 0 && ftsCount === 0) {
        db.exec('INSERT INTO records_fts (coll, id, s) SELECT coll, id, s FROM records WHERE s IS NOT NULL')
      }
      hasFts = true
    } catch (eFts) {
      console.warn('[Store] FTS5 baslatilamadi, instr ile devam edilecek:', eFts.message)
      hasFts = false
    }
  }

  const tx = (fn) => {
    db.exec('BEGIN IMMEDIATE')
    try {
      const r = fn()
      db.exec('COMMIT')
      return r
    } catch (e) {
      try { db.exec('ROLLBACK') } catch (_) {}
      throw e
    }
  }

  // ── Satır üretimi ──
  function makeRow(coll, item, ord, seen) {
    if (item === null || typeof item !== 'object' || Array.isArray(item)) {
      item = { id: `${Date.now().toString(36)}_${ord}`, value: item }
    }
    if (externalize) {
      try { externalize(coll, item, ord) } catch (_) {}
    }
    let rawId = item.id ?? item.key
    if (rawId === undefined || rawId === null || rawId === '') {
      rawId = `${Date.now().toString(36)}${Math.random().toString(36).slice(2, 8)}`
      item.id = rawId
    }
    let id = String(rawId)
    if (seen) {
      if (seen.has(id)) {
        let n = 2
        while (seen.has(`${id}~${n}`)) n++
        id = `${id}~${n}`
      }
      seen.add(id)
    }
    const d1 = parseDateMs(item.rapor_tarihi ?? item.tarih ?? item.talep_tarihi ?? item.date)
    const d2 = parseDateMs(item.yukleme_tarihi) || d1
    return {
      id,
      ord,
      d1,
      d2,
      tag: deriveTag(coll, item),
      s: buildSearchText(item),
      data: JSON.stringify(item),
    }
  }

  const insertSql = 'INSERT OR REPLACE INTO records (coll,id,ord,d1,d2,tag,s,data) VALUES (?,?,?,?,?,?,?,?)'
  const putRow = (coll, r, stmt) => stmt.run(coll, r.id, r.ord, r.d1, r.d2, r.tag, r.s, r.data)

  const registerColl = (coll) => db.prepare('INSERT OR IGNORE INTO colls (name) VALUES (?)').run(coll)

  // ── Genel okuma / yazma (eski readDb/writeDb eşdeğeri; küçük koleksiyonlar için) ──
  function isArrayColl(key) {
    return !!db.prepare('SELECT 1 FROM colls WHERE name=?').get(key)
  }

  function getArray(coll) {
    const rows = db.prepare('SELECT data FROM records WHERE coll=? ORDER BY ord').all(coll)
    return rows.map((r) => JSON.parse(r.data))
  }

  /** Tüm kayıtların ham JSON dizi metni (parse etmeden - büyük koleksiyonlar için hızlı) */
  function getArrayJson(coll) {
    const rows = db.prepare('SELECT data FROM records WHERE coll=? ORDER BY ord').all(coll)
    return '[' + rows.map((r) => r.data).join(',') + ']'
  }

  function hasKey(key) {
    return isArrayColl(key) || !!db.prepare('SELECT 1 FROM kv WHERE key=?').get(key)
  }

  function getValue(key, fallback = undefined) {
    if (isArrayColl(key)) return getArray(key)
    const r = db.prepare('SELECT value FROM kv WHERE key=?').get(key)
    if (r) return JSON.parse(r.value)
    return fallback
  }

  /** Dizi: satır bazlı fark (diff) ile yazar - yalnızca değişen satırlar yazılır. */
  function setArray(coll, arr) {
    tx(() => {
      db.prepare('DELETE FROM kv WHERE key=?').run(coll)
      registerColl(coll)
      const existing = new Map()
      for (const r of db.prepare('SELECT id, ord, data FROM records WHERE coll=?').all(coll)) {
        existing.set(r.id, r)
      }
      const stmt = db.prepare(insertSql)
      const seen = new Set()
      arr.forEach((item, i) => {
        const row = makeRow(coll, item, i, seen)
        const old = existing.get(row.id)
        if (!old || old.ord !== row.ord || old.data !== row.data) putRow(coll, row, stmt)
        existing.delete(row.id)
      })
      const del = db.prepare('DELETE FROM records WHERE coll=? AND id=?')
      for (const id of existing.keys()) del.run(coll, id)
    })
    bump(coll)
  }

  function setValue(key, value) {
    if (Array.isArray(value)) return setArray(key, value)
    tx(() => {
      db.prepare('DELETE FROM records WHERE coll=?').run(key)
      db.prepare('DELETE FROM colls WHERE name=?').run(key)
      db.prepare('INSERT OR REPLACE INTO kv (key,value) VALUES (?,?)').run(key, JSON.stringify(value ?? null))
    })
    bump(key)
    bump('__kv__')
  }

  function deleteKey(key) {
    tx(() => {
      db.prepare('DELETE FROM records WHERE coll=?').run(key)
      db.prepare('DELETE FROM colls WHERE name=?').run(key)
      db.prepare('DELETE FROM kv WHERE key=?').run(key)
    })
    bump(key)
  }

  // ── Satır bazlı işlemler (çok kullanıcılı güvenli) ──
  function count(coll) {
    return db.prepare('SELECT COUNT(*) c FROM records WHERE coll=?').get(coll).c
  }

  /** prepend=true: yeni kayıtlar listenin başına (eski davranış: [yeni, ...mevcut]) */
  function insertMany(coll, items, { prepend = true } = {}) {
    if (!items.length) return 0
    tx(() => {
      registerColl(coll)
      db.prepare('DELETE FROM kv WHERE key=?').run(coll)
      const r = db.prepare('SELECT MIN(ord) mn, MAX(ord) mx FROM records WHERE coll=?').get(coll)
      const mn = r.mn === null ? 0 : r.mn
      const mx = r.mx === null ? -1 : r.mx
      const stmt = db.prepare(insertSql)
      const seenIds = new Set(db.prepare('SELECT id FROM records WHERE coll=?').all(coll).map((x) => x.id))
      items.forEach((item, i) => {
        const ord = prepend ? mn - items.length + i : mx + 1 + i
        putRow(coll, makeRow(coll, item, ord, seenIds), stmt)
      })
    })
    bump(coll)
    return items.length
  }

  const findRow = (coll, id) =>
    db.prepare(
      "SELECT id, ord, data FROM records WHERE coll=? AND (id=? OR CAST(json_extract(data,'$.key') AS TEXT)=?) LIMIT 1"
    ).get(coll, String(id), String(id))

  function getOne(coll, id) {
    const r = findRow(coll, id)
    return r ? JSON.parse(r.data) : null
  }

  /** Mevcut kaydın üzerine birleştirir ({...eski, ...yeni}); yoksa null */
  function updateOne(coll, id, patch) {
    let result = null
    tx(() => {
      const row = findRow(coll, id)
      if (!row) return
      const merged = { ...JSON.parse(row.data), ...patch }
      const nr = makeRow(coll, merged, row.ord, null)
      nr.id = row.id
      putRow(coll, nr, db.prepare(insertSql))
      result = merged
    })
    if (result) bump(coll)
    return result
  }

  /** Koleksiyondaki tüm kayıtlarda `field` değeri oldV olanları newV yapar; güncellenen kayıt sayısını döndürür */
  function renameFieldValue(coll, field, oldV, newV) {
    if (!FIELD_RE.test(field) || !isArrayColl(coll)) return 0
    let n = 0
    tx(() => {
      const rows = db.prepare('SELECT id, ord, data FROM records WHERE coll=? AND json_extract(data, ?) = ?')
        .all(coll, '$.' + field, String(oldV))
      const stmt = db.prepare(insertSql)
      for (const row of rows) {
        const merged = { ...JSON.parse(row.data), [field]: newV }
        const nr = makeRow(coll, merged, row.ord, null)
        nr.id = row.id
        putRow(coll, nr, stmt)
        n++
      }
    })
    if (n) bump(coll)
    return n
  }

  /** `field` değerlerinin kayıt sayısı: { değer: adet } */
  function valueCounts(coll, field) {
    if (!FIELD_RE.test(field) || !isArrayColl(coll)) return {}
    const rows = db.prepare('SELECT json_extract(data, ?) AS v, COUNT(*) AS c FROM records WHERE coll=? GROUP BY v')
      .all('$.' + field, coll)
    const out = {}
    for (const r of rows) if (r.v !== null && r.v !== undefined && r.v !== '') out[String(r.v)] = Number(r.c)
    return out
  }

  function deleteMany(coll, ids) {
    let deleted = 0
    tx(() => {
      const stmt = db.prepare(
        "DELETE FROM records WHERE coll=? AND (id=? OR CAST(json_extract(data,'$.key') AS TEXT)=?)"
      )
      for (const id of ids) {
        const r = stmt.run(coll, String(id), String(id))
        deleted += Number(r.changes)
      }
    })
    if (deleted) bump(coll)
    return deleted
  }

  /** Verilen kimliklerin yalnızca seçili alanlarını döndürür (silmeden önce PDF/kontrol bağlantısını almak için) */
  function getFields(coll, idList, fields) {
    const safe = fields.filter((f) => FIELD_RE.test(f))
    if (!safe.length || !idList.length) return []
    const cols = safe.map((f) => `json_extract(data,'$.${f}') AS "${f}"`).join(', ')
    const stmt = db.prepare(
      `SELECT id AS _rid, ${cols} FROM records WHERE coll=? AND (id=? OR CAST(json_extract(data,'$.key') AS TEXT)=?)`
    )
    const out = []
    for (const id of idList) {
      const r = stmt.get(coll, String(id), String(id))
      if (r) out.push({ ...r })
    }
    return out
  }

  /** Koleksiyondaki alan değerlerinin (küçük harf, kırpılmış) tekil listesi - mükerrer kontrolü için */
  function distinctValues(coll, field) {
    return [...existingValues(coll, field)]
  }

  /** Koleksiyonu en fazla `max` kayda indirir (en baştakiler kalır; günlük koleksiyonları için) */
  /** Büyük, yalnızca-ekleme koleksiyonları için hafif tekil ekleme (tüm id'leri okumadan) */
  function appendFast(coll, item) {
    tx(() => {
      registerColl(coll)
      const r = db.prepare('SELECT MIN(ord) mn FROM records WHERE coll=?').get(coll)
      const ord = (r.mn === null ? 0 : r.mn) - 1
      const row = makeRow(coll, item, ord, null)
      putRow(coll, row, db.prepare(insertSql))
    })
    bump(coll)
  }

  /** Kullanıcı işlem günlüğü: belirli kullanıcının sinceMs (gün başı ms) sonrası kayıtları (hafif alanlar) */
  function userActivityRows(coll, kullanici, sinceMs = 0) {
    if (coll !== 'user_activity') return []
    if (!userActIdx) {
      db.exec("CREATE INDEX IF NOT EXISTS idx_user_activity ON records(json_extract(data,'$.kullanici'), d1) WHERE coll='user_activity'")
      userActIdx = true
    }
    return db
      .prepare(
        "SELECT d1, json_extract(data,'$.ts') AS ts, json_extract(data,'$.modul') AS modul, " +
        "json_extract(data,'$.islem') AS islem, json_extract(data,'$.kategori') AS kategori, " +
        "json_extract(data,'$.detay') AS detay " +
        "FROM records WHERE coll='user_activity' AND json_extract(data,'$.kullanici')=? AND d1>=? ORDER BY ord"
      )
      .all(kullanici, sinceMs)
  }
  let userActIdx = false

  /**
   * Profil istatistikleri: kullanıcının Resen Çalışmalar, Adli Evrak ve Erişim Engelleme
   * modüllerindeki tüm işlemlerini (ekleme, zimmet, işleme, tamamlama, silme) eksiksiz çıkarır.
   */
  function getUserOperations(rawTargets = []) {
    const targets = (Array.isArray(rawTargets) ? rawTargets : [rawTargets])
      .map(x => String(x || '').trim())
      .filter(x => x && x !== '-' && x !== 'sistem' && x !== 'bilinmeyen' && x !== 'bilinmiyor')
    if (!targets.length) return []

    const events = []

    // 1. Resen Çalışmalar
    try {
      const rows = db.prepare("SELECT d1, d2, data FROM records WHERE coll = 'onl_resen_data'").all()
      for (const r of rows) {
        const d = JSON.parse(r.data)
        if (userMatches(d.personel, targets) || userMatches(d.ekleyen, targets)) {
          const dt = parseFullDateMs(d.yukleme_tarihi || d.rapor_tarihi || d.tarih) || r.d2 || r.d1
          events.push({
            id: 'resen_' + (d.id || r.d1),
            modul: 'Resen Çalışmalar',
            kategori: d.tespit_durumu ? `Resen (${d.tespit_durumu})` : 'Resen Çalışma',
            islem: d.tespit_durumu ? `Resen (${d.tespit_durumu})` : 'Resen Çalışma',
            tespit: d.tespit_durumu || '-',
            ts: dt,
            tarihStr: d.yukleme_tarihi || d.rapor_tarihi || d.tarih || '',
            detay: [d.rapor_no, d.suc_konusu, d.supheli].filter(x => x && x !== '-').join(' — ')
          })
        }
      }
    } catch (e) {
      console.error('[Profile] resen error:', e.message)
    }

    // 2. Adli Evrak
    try {
      const rows = db.prepare("SELECT d1, d2, data FROM records WHERE coll = 'onl_evrak_data'").all()
      for (const r of rows) {
        const d = JSON.parse(r.data)
        let matchedLog = false
        if (Array.isArray(d.log)) {
          for (const l of d.log) {
            if (userMatches(l.personel, targets)) {
              matchedLog = true
              const dt = parseFullDateMs(l.zaman) || parseFullDateMs(d.yukleme_tarihi || d.tarih) || r.d2 || r.d1
              events.push({
                id: 'evrak_log_' + (d.id || '') + '_' + Math.random().toString(36).slice(2, 6),
                modul: 'Adli Evrak',
                kategori: l.islem || 'Evrak Hareketi',
                islem: l.islem || 'Evrak Hareketi',
                durum: d.durum || '-',
                ts: dt,
                tarihStr: l.zaman || d.yukleme_tarihi || '',
                detay: `Evrak No: ${d.evrak_no || '-'} (${l.islem || ''})`
              })
            }
          }
        }
        if (!matchedLog) {
          if (userMatches(d.atanan_personel, targets) || userMatches(d.rapor_personel, targets) || userMatches(d.ekleyen, targets)) {
            const dt = parseFullDateMs(d.yukleme_tarihi || d.tarih) || r.d2 || r.d1
            events.push({
              id: 'evrak_' + (d.id || r.d1),
              modul: 'Adli Evrak',
              kategori: d.durum === 'tamamlandi' ? 'Evrak Tamamlandı' : (d.atanan_personel ? 'Evrak Zimmetli' : 'Evrak Eklendi'),
              islem: d.durum === 'tamamlandi' ? 'Evrak Tamamlandı' : (d.atanan_personel ? 'Evrak Zimmetli' : 'Evrak Eklendi'),
              durum: d.durum || '-',
              ts: dt,
              tarihStr: d.yukleme_tarihi || d.tarih || '',
              detay: `Evrak No: ${d.evrak_no || '-'} — ${d.konu || d.suc_konusu || '-'}`
            })
          }
        }
      }
    } catch (e) {
      console.error('[Profile] evrak error:', e.message)
    }

    // 3. Erişim Engelleme
    try {
      const rows = db.prepare("SELECT d1, d2, data FROM records WHERE coll = 'onl_erisim_engelleme'").all()
      for (const r of rows) {
        const d = JSON.parse(r.data)
        if (userMatches(d.ekleyen, targets) || userMatches(d.personel, targets) || userMatches(d.kullanici, targets)) {
          const dt = parseFullDateMs(d.kayit_zamani || d.talep_tarihi) || r.d1 || r.d2
          events.push({
            id: 'erisim_' + (d.id || r.d1),
            modul: 'Erişim Engelleme',
            kategori: 'Erişim Engelleme Talebi',
            islem: 'Erişim Engelleme Talebi',
            durum: d.durum || 'beklemede',
            urlSayisi: Number(d.talep_url_sayisi) || 0,
            ts: dt,
            tarihStr: d.talep_tarihi || '',
            detay: `${d.kurum || '-'} — ${d.suc_konusu || '-'} (${d.talep_url_sayisi || 0} URL)`
          })
        }
      }
    } catch (e) {
      console.error('[Profile] erisim error:', e.message)
    }

    // 4. db_change_log (Silme / Toplu Silme / Temizleme)
    try {
      const clRows = db.prepare("SELECT data FROM records WHERE coll = 'db_change_log'").all()
      for (const r of clRows) {
        const d = JSON.parse(r.data)
        if (!userMatches(d.kullanici, targets)) continue
        let modul = ''
        if (d.koleksiyon === 'onl_resen_data') modul = 'Resen Çalışmalar'
        else if (d.koleksiyon === 'onl_evrak_data') modul = 'Adli Evrak'
        else if (d.koleksiyon === 'onl_erisim_engelleme') modul = 'Erişim Engelleme'
        else continue

        if (d.islem === 'Silme' || d.islem === 'Toplu Silme' || d.islem === 'Temizleme') {
          events.push({
            id: 'cl_' + (d.id || Math.random()),
            modul,
            kategori: 'Silme',
            islem: d.islem,
            ts: parseFullDateMs(d.tarih),
            tarihStr: d.tarih || '',
            detay: d.detay || `${modul} kaydı silindi`
          })
        }
      }
    } catch (e) {
      console.error('[Profile] changelog error:', e.message)
    }

    return events
  }

  function trim(coll, max) {
    const r = db
      .prepare(
        'DELETE FROM records WHERE coll=? AND id IN (SELECT id FROM records WHERE coll=? ORDER BY ord LIMIT -1 OFFSET ?)'
      )
      .run(coll, coll, max)
    if (Number(r.changes)) bump(coll)
    return Number(r.changes)
  }

  function clearColl(coll) {
    const n = count(coll)
    db.prepare('DELETE FROM records WHERE coll=?').run(coll)
    registerColl(coll)
    bump(coll)
    return n
  }

  // ── FTS5 ve Güvenli Sorgu Yürütme ──
  function executeSafe(fn) {
    try {
      return fn(true)
    } catch (err) {
      if (hasFts) {
        console.warn('[Store] FTS sorgusu hatasi, instr fallback deneniyor:', err.message)
        return fn(false)
      }
      throw err
    }
  }

  function rebuildFts() {
    if (!hasFts) return false
    tx(() => {
      db.exec('DELETE FROM records_fts; INSERT INTO records_fts (coll, id, s) SELECT coll, id, s FROM records WHERE s IS NOT NULL;')
    })
    return true
  }

  // ── Sorgu (sayfalama / arama / filtre / sıralama) ──
  /**
   * o: { q, f:[{field,op,value}], tag, dateCol:'d1'|'d2', from, to (ms), sort:'ord'|'d1'|'d2', order:'asc'|'desc' }
   * op: eq | neq | truthy | falsy
   */
  function buildWhere(coll, o = {}, useFts = true) {
    const w = ['coll=?']
    const p = [coll]
    if (o.q && String(o.q).trim()) {
      const ftsQ = useFts && hasFts ? buildFtsQuery(o.q) : null
      if (ftsQ) {
        w.push('id IN (SELECT id FROM records_fts WHERE coll=? AND records_fts MATCH ?)')
        p.push(coll, ftsQ)
      } else {
        w.push('instr(s,?)>0')
        p.push(trLower(String(o.q).trim()))
      }
    }
    if (o.tag) {
      w.push('tag=?')
      p.push(String(o.tag))
    }
    for (const f of Array.isArray(o.f) ? o.f : []) {
      if (!f || !FIELD_RE.test(String(f.field))) continue
      const ex = `json_extract(data,'$.${f.field}')`
      if (f.op === 'eq') { w.push(`${ex}=?`); p.push(f.value) }
      else if (f.op === 'neq') { w.push(`(${ex} IS NULL OR ${ex}<>?)`); p.push(f.value) }
      else if (f.op === 'truthy') w.push(`(${ex} IS NOT NULL AND ${ex} NOT IN (0,'','false'))`)
      else if (f.op === 'falsy') w.push(`(${ex} IS NULL OR ${ex} IN (0,'','false'))`)
    }
    if (o.dateCol === 'd1' || o.dateCol === 'd2') {
      // Tarihi olmayan/okunamayan kayıtlar (0) her dönemde görünür (eski liste davranışı)
      if (Number.isFinite(o.from) && Number.isFinite(o.to)) {
        w.push(`(${o.dateCol}=0 OR (${o.dateCol}>=? AND ${o.dateCol}<=?))`)
        p.push(o.from, o.to)
      }
    }
    return { where: w.join(' AND '), params: p }
  }

  function orderBy(o = {}) {
    const col = o.sort === 'd1' || o.sort === 'd2' ? o.sort : 'ord'
    const dir = String(o.order).toLowerCase() === 'desc' ? 'DESC' : 'ASC'
    return col === 'ord' ? `ord ${dir}` : `${col} ${dir}, ord ASC`
  }

  /** @returns {{ itemsJson:string, total:number, groups:Object }} items ham JSON (parse etmeden) */
  function query(coll, o = {}, { page = 1, size = 25, groupBy } = {}) {
    return executeSafe((useFts) => {
      const { where, params } = buildWhere(coll, o, useFts)
      const total = db.prepare(`SELECT COUNT(*) c FROM records WHERE ${where}`).get(...params).c
      const lim = Math.max(1, Math.min(Number(size) || 25, 1000))
      const off = (Math.max(1, Number(page) || 1) - 1) * lim
      // 1. adım: yalnızca sayfadaki kimlikler (filtre yoksa kapsayıcı indeksten, varsa tek tarama + sıralama)
      const hasFilter = where !== 'coll=?'
      const idRows = db
        .prepare(
          `SELECT id FROM records${hasFilter ? ' NOT INDEXED' : ''} WHERE ${where} ORDER BY ${orderBy(o)} LIMIT ? OFFSET ?`
        )
        .all(...params, lim, off)
      // 2. adım: yalnızca o satırların verisi
      let itemsJson = '[]'
      if (idRows.length) {
        const ids = idRows.map((r) => r.id)
        const byId = new Map()
        for (const r of db
          .prepare(`SELECT id, data FROM records WHERE coll=? AND id IN (${ids.map(() => '?').join(',')})`)
          .all(coll, ...ids)) {
          byId.set(r.id, r.data)
        }
        itemsJson = '[' + ids.map((id) => byId.get(id)).filter(Boolean).join(',') + ']'
      }
      let groups
      if (groupBy && FIELD_RE.test(groupBy)) groups = group(coll, groupBy, o)
      return { itemsJson, total, groups }
    })
  }

  function group(coll, field, o = {}) {
    if (!FIELD_RE.test(field)) return {}
    return executeSafe((useFts) => {
      const { where, params } = buildWhere(coll, o, useFts)
      const rows = db
        .prepare(
          `SELECT json_extract(data,'$.${field}') AS g, COUNT(*) AS c FROM records WHERE ${where} GROUP BY g ORDER BY c DESC`
        )
        .all(...params)
      const out = {}
      for (const r of rows) out[r.g === null || r.g === undefined ? '' : String(r.g)] = r.c
      return out
    })
  }

  /** Filtreye uyan tüm kayıtların kimlikleri (özgün tipiyle: sayı/metin) */
  function ids(coll, o = {}) {
    return executeSafe((useFts) => {
      const { where, params } = buildWhere(coll, o, useFts)
      const rows = db
        .prepare(
          `SELECT COALESCE(json_extract(data,'$.id'), json_extract(data,'$.key'), id) AS i FROM records WHERE ${where} ORDER BY ${orderBy(o)}`
        )
        .all(...params)
      return rows.map((r) => r.i)
    })
  }

  /** Koleksiyon toplam ve özet istatistikleri (Erişim engelleme vb. için) */
  function aggregates(coll, o = {}) {
    return executeSafe((useFts) => {
      const { where, params } = buildWhere(coll, o, useFts)
      if (coll === 'onl_erisim_engelleme') {
        const row = db
          .prepare(`
            SELECT
              COUNT(*) AS totalCount,
              COALESCE(SUM(CAST(json_extract(data, '$.talep_url_sayisi') AS INTEGER)), 0) AS totalTalep,
              COALESCE(SUM(CAST(json_extract(data, '$.kabul_sayisi') AS INTEGER)), 0) AS totalKabul,
              COALESCE(SUM(CAST(json_extract(data, '$.red_sayisi') AS INTEGER)), 0) AS totalRed
            FROM records WHERE ${where}
          `)
          .get(...params)
        const talep = row ? row.totalTalep : 0
        const kabul = row ? row.totalKabul : 0
        const successRate = talep > 0 ? Math.round((kabul / talep) * 100) : 0
        return { ...(row || {}), successRate }
      }
      if (coll === 'onl_kontrol_listesi') {
        const row = db
          .prepare(`
            SELECT
              COUNT(*) AS totalCount,
              COALESCE(SUM(CAST(COALESCE(json_extract(data, '$.sayi'), json_extract(data, '$.hesap_sayisi'), 0) AS INTEGER)), 0) AS totalHesap
            FROM records WHERE ${where}
          `)
          .get(...params)
        return { totalCount: row ? row.totalCount : 0, totalHesap: row ? row.totalHesap : 0 }
      }
      return { count: db.prepare(`SELECT COUNT(*) c FROM records WHERE ${where}`).get(...params).c }
    })
  }

  // Mükerrer kontrolü için alan değer kümeleri (sürüme bağlı önbellek)
  const valueSetCache = new Map()
  function existingValues(coll, field) {
    if (!FIELD_RE.test(field)) return new Set()
    const k = `${coll}|${field}`
    const c = valueSetCache.get(k)
    if (c && c.v === ver(coll)) return c.set
    const set = new Set()
    for (const r of db
      .prepare(`SELECT json_extract(data,'$.${field}') AS v FROM records WHERE coll=?`)
      .all(coll)) {
      if (r.v !== null && r.v !== undefined) set.add(String(r.v).toLowerCase().trim())
    }
    valueSetCache.set(k, { v: ver(coll), set })
    return set
  }

  // ── Toplu (yönetici) işlemleri ──
  function listCollections() {
    const names = db.prepare('SELECT name FROM colls ORDER BY name').all().map((r) => r.name)
    return names.map((n) => ({ key: n, count: count(n), type: 'array' }))
  }

  function listKv() {
    return db.prepare('SELECT key FROM kv ORDER BY key').all().map((r) => r.key)
  }

  function stats() {
    const collections = listCollections()
    const kv = listKv().map((key) => {
      const v = JSON.parse(db.prepare('SELECT value FROM kv WHERE key=?').get(key).value)
      return {
        key,
        count: v && typeof v === 'object' ? Object.keys(v).length : 1,
        type: v === null ? 'null' : typeof v,
      }
    })
    return [...collections, ...kv]
  }

  /** Tüm veritabanını eski db.json biçiminde nesne olarak döndürür (yedek/aktarım için) */
  function exportAll() {
    const out = {}
    for (const c of listCollections()) out[c.key] = getArray(c.key)
    for (const k of listKv()) out[k] = getValue(k)
    return out
  }

  /** Eski db.json biçimindeki nesneyi içe aktarır. replace=true: önce her şeyi siler */
  function importAll(obj, { replace = true } = {}) {
    tx(() => {
      if (replace) {
        db.exec('DELETE FROM records; DELETE FROM colls; DELETE FROM kv;')
      }
      for (const [key, value] of Object.entries(obj || {})) {
        if (Array.isArray(value)) {
          db.prepare('DELETE FROM records WHERE coll=?').run(key)
          db.prepare('DELETE FROM kv WHERE key=?').run(key)
          registerColl(key)
          const stmt = db.prepare(insertSql)
          const seen = new Set()
          value.forEach((item, i) => putRow(key, makeRow(key, item, i, seen), stmt))
        } else {
          db.prepare('DELETE FROM records WHERE coll=?').run(key)
          db.prepare('DELETE FROM colls WHERE name=?').run(key)
          db.prepare('INSERT OR REPLACE INTO kv (key,value) VALUES (?,?)').run(key, JSON.stringify(value ?? null))
        }
      }
    })
    bumpAll()
  }

  function checkpoint() {
    try { db.exec('PRAGMA wal_checkpoint(TRUNCATE)') } catch (_) {}
  }

  function integrityCheck() {
    if (!db) open()
    try {
      const rows = db.prepare('PRAGMA integrity_check').all()
      const isOk = rows.length === 1 && (rows[0].integrity_check === 'ok' || rows[0]['integrity_check'] === 'ok')
      return { ok: isOk, details: rows.map(r => r.integrity_check || JSON.stringify(r)), time: new Date().toISOString() }
    } catch (e) {
      return { ok: false, details: [e.message], time: new Date().toISOString() }
    }
  }

  function optimize() {
    if (!db) open()
    try {
      db.exec('PRAGMA optimize')
      return { ok: true, time: new Date().toISOString() }
    } catch (e) {
      return { ok: false, error: e.message, time: new Date().toISOString() }
    }
  }

  /** Tutarlı anlık görüntü (çalışırken güvenli): hedef .sqlite dosyası */
  function backupTo(file) {
    if (fs.existsSync(file)) fs.rmSync(file, { force: true })
    db.exec(`VACUUM INTO '${file.replace(/\\/g, '/').replace(/'/g, "''")}'`)
    return file
  }

  /** .sqlite yedeğini geri yükler (mevcut veri değiştirilir) */
  function restoreFromSqlite(file) {
    try { db.close() } catch (_) {}
    for (const ext of ['-wal', '-shm']) {
      try { fs.rmSync(dbFile + ext, { force: true }) } catch (_) {}
    }
    fs.copyFileSync(file, dbFile)
    open()
    valueSetCache.clear()
    bumpAll()
  }

  const dbSize = () => {
    try { return fs.statSync(dbFile).size } catch { return 0 }
  }
  const dbMtime = () => {
    try { return fs.statSync(dbFile).mtime } catch { return new Date() }
  }

  // ── Başlatma + eski db.json göçü ──
  function init() {
    open()
    const migrated = db.prepare("SELECT v FROM meta WHERE k='migrated_from_json'").get()
    if (migrated) return { migrated: false }

    let source = null
    if (legacyJsonPath && fs.existsSync(legacyJsonPath)) {
      try { source = JSON.parse(fs.readFileSync(legacyJsonPath, 'utf-8')) } catch (e) {
        console.error('[Store] db.json okunamadı, varsayılan veri kullanılacak:', e.message)
      }
    }
    const hasAny = db.prepare('SELECT COUNT(*) c FROM colls').get().c + listKv().length
    if (source && typeof source === 'object' && !Array.isArray(source)) {
      importAll(source, { replace: !hasAny })
      const stamp = new Date().toISOString().replace(/[:.]/g, '-')
      try { fs.renameSync(legacyJsonPath, `${legacyJsonPath}.migrated-${stamp}.bak`) } catch (e) {
        try { fs.copyFileSync(legacyJsonPath, `${legacyJsonPath}.migrated-${stamp}.bak`) } catch (_) {}
      }
      console.log(`[Store] db.json SQLite'a aktarıldı (${Object.keys(source).length} koleksiyon/anahtar).`)
    } else if (!hasAny && defaultData) {
      importAll(defaultData, { replace: false })
    }
    db.prepare("INSERT OR REPLACE INTO meta (k,v) VALUES ('migrated_from_json', ?)").run(new Date().toISOString())
    return { migrated: !!source }
  }

  return {
    init, dbFile, dbSize, dbMtime, etag, ver, nonce,
    isArrayColl, hasKey, getValue, getArray, getArrayJson, setValue, setArray, deleteKey,
    count, insertMany, getOne, updateOne, renameFieldValue, valueCounts, deleteMany, clearColl, trim, getFields, distinctValues, userActivityRows, appendFast, getUserOperations,
    query, group, ids, aggregates, existingValues,
    listCollections, listKv, stats, exportAll, importAll,
    checkpoint, backupTo, restoreFromSqlite,
    integrityCheck, optimize,
    hasFts: () => hasFts, rebuildFts,
    parseDateMs, parseFullDateMs, trLower, trNorm, userMatches,
  }
}

module.exports = { createStore, parseDateMs, parseFullDateMs, trLower, trNorm, userMatches }
