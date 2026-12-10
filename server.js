process.on('exit', (code) => {
    console.error('[PROCESS EXIT] Code:', code);
});
process.on('uncaughtException', (err) => {
    console.error('[UNCAUGHT EXCEPTION]', err.stack || err);
});
process.on('unhandledRejection', (reason) => {
    console.error('[UNHANDLED REJECTION]', reason && reason.stack ? reason.stack : reason);
});

const express = require('express');
const cors = require('cors');
const fs = require('fs');
const path = require('path');
const os = require('os');
const zlib = require('zlib');
const crypto = require('crypto');
const multer = require('multer');
const { processPdfOcr } = require('./ocrService');

const upload = multer({
    storage: multer.memoryStorage(),
    limits: { fileSize: 500 * 1024 * 1024 }
});

const app = express();
app.use(cors());
app.use(express.json({ limit: '500mb' }));
app.use(express.urlencoded({ limit: '500mb', extended: true }));

// ─── HTTP Gzip Sıkıştırma & Koşullu İstek (ETag / 304) Ara Katmanı ───────
app.use((req, res, next) => {
    const origJson = res.json.bind(res);
    res.json = (body) => {
        try {
            const jsonStr = JSON.stringify(body);
            if (req.method === 'GET') {
                const hash = crypto.createHash('md5').update(jsonStr).digest('hex').slice(0, 16);
                const etag = `W/"${jsonStr.length.toString(16)}-${hash}"`;
                res.setHeader('ETag', etag);
                res.setHeader('Cache-Control', 'no-cache');
                if (req.headers['if-none-match'] === etag) {
                    return res.status(304).end();
                }
            }
            const acceptEncoding = req.headers['accept-encoding'] || '';
            if (jsonStr.length > 1024 && acceptEncoding.includes('gzip')) {
                const compressed = zlib.gzipSync(Buffer.from(jsonStr, 'utf-8'), { level: 1 });
                res.setHeader('Content-Type', 'application/json; charset=utf-8');
                res.setHeader('Content-Encoding', 'gzip');
                res.setHeader('Vary', 'Accept-Encoding');
                return res.send(compressed);
            }
            res.setHeader('Content-Type', 'application/json; charset=utf-8');
            return res.send(jsonStr);
        } catch {
            return origJson(body);
        }
    };
    next();
});

app.use((req, res, next) => {
    // Akıllı Loglama: Sadece veri değişikliklerini (POST, DELETE vb.) arka plandaki dosyaya yaz.
    // 5 saniyede bir olan rutin GET (veri çekme) isteklerini tamamen yoksay (spam'i önle).
    if (req.method !== 'GET') {
        const logLine = `[${new Date().toISOString()}] ${req.method} ${req.url}\n`;
        const fs = require('fs');
        const path = require('path');
        fs.appendFile(path.join(__dirname, 'server.log'), logLine, () => {});
    }
    next();
});

// Veritabanı Yolu
const dbPath = path.resolve(__dirname, 'backend', 'db.json');
const onlThumbDir = path.join(__dirname, 'backend', 'uploads', 'onl_thumbs');
const onlPreviewDir = path.join(__dirname, 'backend', 'uploads', 'onl_previews');
if (!fs.existsSync(onlThumbDir)) fs.mkdirSync(onlThumbDir, { recursive: true });
if (!fs.existsSync(onlPreviewDir)) fs.mkdirSync(onlPreviewDir, { recursive: true });

// İlk kullanıcıları içeren veritabanı (db.json yoksa kullanılır)
const defaultDb = {
    users: [
        { key: 1, id: 1, full_name: 'Mesut KAYA', username: '331533', sicil_no: '331533', email: '331533@sys.gov.tr', bureau: '', role: 'admin', active: true, last_login: '—', created: new Date().toLocaleDateString('tr-TR'), password: '331533' },
        { key: 2, id: 2, full_name: 'Admin Kullanıcı', username: 'admin', sicil_no: '100001', email: 'admin@sys.gov.tr', bureau: '', role: 'admin', active: true, last_login: '—', created: new Date().toLocaleDateString('tr-TR'), password: '123' },
        { key: 3, id: 3, full_name: 'Mehmet Kaya', username: 'mehmet.k', sicil_no: '100002', email: 'mehmet.k@sys.gov.tr', bureau: 'ONL', role: 'chief', active: true, last_login: '—', created: new Date().toLocaleDateString('tr-TR'), password: '123' }
    ]
};

// ─── SQLite Veri Katmanı ─────────────────────────────────────────────────
// Tüm koleksiyonlar (users, onl_resen_data, onl_kontrol_listesi ...) backend/sube.sqlite içinde satır satır
// tutulur. Eski backend/db.json ilk açılışta otomatik içe aktarılır (db.json.migrated-*.bak olarak saklanır).
// Test/taşıma için veri klasörü SUBE_DATA_DIR ortam değişkeniyle değiştirilebilir.
const { createStore } = require('./backend/store');

// ─── Büyük Base64 Görselleri (_preview ve _thumb) Veritabanı Dışına Ayıklama ───
// Kayıtların megabaytlarca şişmesini ve her sorguda ağ + tarayıcıyı kilitlemesini önler.
const MEDIA_COLLECTIONS = new Set(['onl_resen_data', 'onl_istihbarat_data']);
const externalizeRecordMedia = (col, item, idx) => {
    if (!MEDIA_COLLECTIONS.has(col) || !item || typeof item !== 'object') return;
    const rawId = String(item.id ?? item.key ?? `${col}_${idx}`);
    const safeId = rawId.replace(/[^a-zA-Z0-9_.-]/g, '_').slice(0, 80);

    // 1. _thumb base64 ise dosyaya kaydet ve URL'ye dönüştür
    if (typeof item._thumb === 'string' && item._thumb.startsWith('data:image/')) {
        const commaIdx = item._thumb.indexOf(',');
        if (commaIdx > 0) {
            try {
                const thumbFile = `thumb_${safeId}.jpg`;
                fs.writeFileSync(path.join(onlThumbDir, thumbFile), Buffer.from(item._thumb.slice(commaIdx + 1), 'base64'));
                item._thumb = `/api/onl/thumb/${encodeURIComponent(thumbFile)}`;
            } catch {}
        }
    }

    // 2. _preview base64 dizisi/string ise ayrı JSON dosyasına taşı ve URL'ye dönüştür
    const hasInlinePreview = item._preview && (
        (Array.isArray(item._preview) && item._preview.length > 0) ||
        (typeof item._preview === 'string' && item._preview.startsWith('data:image/'))
    );
    if (hasInlinePreview) {
        try {
            const firstImg = Array.isArray(item._preview) ? item._preview[0] : item._preview;
            if (!item._thumb && typeof firstImg === 'string' && firstImg.startsWith('data:image/')) {
                const commaIdx = firstImg.indexOf(',');
                if (commaIdx > 0) {
                    const thumbFile = `thumb_${safeId}.jpg`;
                    fs.writeFileSync(path.join(onlThumbDir, thumbFile), Buffer.from(firstImg.slice(commaIdx + 1), 'base64'));
                    item._thumb = `/api/onl/thumb/${encodeURIComponent(thumbFile)}`;
                }
            }
            if (!item._page_count && Array.isArray(item._preview)) {
                item._page_count = item._preview.length;
            }
            const previewFile = `preview_${safeId}.json`;
            fs.writeFileSync(path.join(onlPreviewDir, previewFile), JSON.stringify({ preview: item._preview }), 'utf-8');
            item._preview_url = `/api/onl/preview/${encodeURIComponent(safeId)}`;
            delete item._preview;
        } catch {}
    }
};

const DATA_DIR = process.env.SUBE_DATA_DIR
    ? path.resolve(process.env.SUBE_DATA_DIR)
    : path.resolve(__dirname, 'backend');
const store = createStore({
    dir: DATA_DIR,
    legacyJsonPath: process.env.SUBE_DATA_DIR ? path.join(DATA_DIR, 'db.json') : dbPath,
    externalize: externalizeRecordMedia,
    defaultData: defaultDb,
});
store.init();

// ─── Adli Bilişim Büro Amirliği (AB) Ayrı SQLite Veritabanı ───────────────
// S3 bürosu gibi Adli Bilişim verileri de ana sube.sqlite'tan ayrı olarak
// data/bureaus/ab/ab.sqlite dosyasında (WAL + FTS5 + kendi günlük yedekleriyle) tutulur.
const AB_ARRAY_KEYS = ['ab_dosya_kayitlari', 'ab_sahis_raporlari', 'ab_haftalik_donemler'];
const AB_OBJECT_KEYS = ['ab_aylik_tablolar', 'ab_yillik_tablo'];
const AB_ALL_KEYS = new Set([...AB_ARRAY_KEYS, ...AB_OBJECT_KEYS]);
const isAbKey = (key) => {
    const k = String(key || '');
    return AB_ALL_KEYS.has(k) || k.startsWith('ab_');
};

const AB_DATA_DIR = process.env.AB_DATA_DIR
    ? path.resolve(process.env.AB_DATA_DIR)
    : path.resolve(__dirname, 'data', 'bureaus', 'ab');
const AB_DEFAULT_DATA = {
    ab_dosya_kayitlari: [],
    ab_sahis_raporlari: [],
    ab_haftalik_donemler: [],
    ab_aylik_tablolar: {},
    ab_yillik_tablo: {},
};
const abStore = createStore({
    dir: AB_DATA_DIR,
    dbFileName: 'ab.sqlite',
    defaultData: AB_DEFAULT_DATA,
});
abStore.init();

// Ana sube.sqlite içinde önceden kalmış ab_* verileri varsa kayıpsız olarak ab.sqlite'a taşı
try {
    let migratedAny = false;
    for (const k of AB_ARRAY_KEYS) {
        const abExisting = abStore.getArray(k);
        const mainExisting = store.isArrayColl(k) ? store.getArray(k) : [];
        if ((!abExisting || abExisting.length === 0) && Array.isArray(mainExisting) && mainExisting.length > 0) {
            abStore.setArray(k, mainExisting);
            store.setArray(k, []);
            migratedAny = true;
            console.log(`[AB-DB] ${k} (${mainExisting.length} kayıt) sube.sqlite -> data/bureaus/ab/ab.sqlite aktarıldı.`);
        }
    }
    for (const k of AB_OBJECT_KEYS) {
        const abExisting = abStore.getValue(k, {});
        const mainExisting = store.getValue(k, null);
        const abEmpty = !abExisting || typeof abExisting !== 'object' || Object.keys(abExisting).length === 0;
        const mainHas = mainExisting && typeof mainExisting === 'object' && Object.keys(mainExisting).length > 0;
        if (abEmpty && mainHas) {
            abStore.setValue(k, mainExisting);
            store.setValue(k, {});
            migratedAny = true;
            console.log(`[AB-DB] ${k} sube.sqlite -> data/bureaus/ab/ab.sqlite aktarıldı.`);
        }
    }
    if (migratedAny) {
        abStore.checkpoint();
        store.checkpoint();
    }
} catch (migErr) {
    console.error('[AB-DB] Migrasyon uyarısı:', migErr.message);
}

const storeFor = (key) => (isAbKey(key) ? abStore : isAiKey(key) ? aiStore : store);
console.log(`[AB-DB] Adli Bilişim veritabanı aktif: ${abStore.dbFile}`);

// ─── Adli İşlemler Büro Amirliği (AI) Ayrı SQLite Veritabanı (adliisl/) ──────
// Adli İşlemler bürosuna ait tüm koleksiyonlar (SİBERAY, Aranan Şahıslar, Alınan İfadeler vb.)
// ve veritabanı adliisl/adliisl.sqlite altında bağımsız olarak tutulur.
const AI_ARRAY_KEYS = [
    'ai_siberay_etkinlikler',
    'ai_siberay_okullar',
    'ai_aranan_sahislar',
    'ai_alinan_ifadeler',
];
const AI_ALL_KEYS = new Set(AI_ARRAY_KEYS);
function isAiKey(key) {
    const k = String(key || '');
    return AI_ALL_KEYS.has(k) || k.startsWith('ai_');
}

const AI_DATA_DIR = process.env.AI_DATA_DIR
    ? path.resolve(process.env.AI_DATA_DIR)
    : path.resolve(__dirname, 'adliisl');
const AI_DEFAULT_DATA = {
    ai_siberay_etkinlikler: [],
    ai_siberay_okullar: [],
    ai_aranan_sahislar: [],
    ai_alinan_ifadeler: [],
};
const aiStore = createStore({
    dir: AI_DATA_DIR,
    dbFileName: 'adliisl.sqlite',
    defaultData: AI_DEFAULT_DATA,
});
aiStore.init();

// Ana sube.sqlite içinde önceden kalmış ai_* verileri varsa kayıpsız olarak adliisl/adliisl.sqlite'a taşı
try {
    let migratedAi = false;
    for (const k of AI_ARRAY_KEYS) {
        const aiExisting = aiStore.getArray(k);
        const mainExisting = store.isArrayColl(k) ? store.getArray(k) : [];
        if ((!aiExisting || aiExisting.length === 0) && Array.isArray(mainExisting) && mainExisting.length > 0) {
            aiStore.setArray(k, mainExisting);
            store.setArray(k, []);
            migratedAi = true;
            console.log(`[AI-DB] ${k} (${mainExisting.length} kayıt) sube.sqlite -> adliisl/adliisl.sqlite aktarıldı.`);
        }
    }
    if (migratedAi) {
        aiStore.checkpoint();
        store.checkpoint();
    }
} catch (migAiErr) {
    console.error('[AI-DB] Migrasyon uyarısı:', migAiErr.message);
}
console.log(`[AI-DB] Adli İşlemler veritabanı aktif: ${aiStore.dbFile}`);

// Sürüm kontrolü (version.txt varsa ve farklıysa veritabanına mühürle)
try {
    const versionFile = path.join(__dirname, 'version.txt');
    if (fs.existsSync(versionFile)) {
        const fileVer = fs.readFileSync(versionFile, 'utf8').trim();
        if (fileVer && fileVer !== store.getValue('app_version')) {
            store.setValue('app_version', fileVer);
        }
    }
} catch (_) {}

// ─── JSON yanıt gönderimi (ETag + 304 + gzip; sürüm tabanlı, DB'ye dokunmadan 304) ───
const jsonStrCache = new Map();  // key -> { etag, json }   (büyük koleksiyon yanıtları)
const gzipCache = new Map();     // key -> { etag, buf }
const sendJsonRaw = (req, res, jsonStr, etag, cacheKey) => {
    res.setHeader('ETag', etag);
    res.setHeader('Cache-Control', 'no-cache');
    res.setHeader('Content-Type', 'application/json; charset=utf-8');
    const acceptEncoding = req.headers['accept-encoding'] || '';
    if (jsonStr.length > 1024 && acceptEncoding.includes('gzip')) {
        res.setHeader('Content-Encoding', 'gzip');
        res.setHeader('Vary', 'Accept-Encoding');
        const c = cacheKey ? gzipCache.get(cacheKey) : null;
        if (c && c.etag === etag) return res.send(c.buf);
        return zlib.gzip(Buffer.from(jsonStr, 'utf-8'), { level: 1 }, (err, buf) => {
            if (err) {
                res.removeHeader('Content-Encoding');
                return res.send(jsonStr);
            }
            if (cacheKey) gzipCache.set(cacheKey, { etag, buf });
            res.send(buf);
        });
    }
    return res.send(jsonStr);
};

const notModified = (req, res, etag) => {
    if (req.headers['if-none-match'] !== etag) return false;
    res.setHeader('ETag', etag);
    res.setHeader('Cache-Control', 'no-cache');
    res.status(304).end();
    return true;
};

const sendCachedDbKey = (req, res, key, fallbackVal = []) => {
    const targetStore = storeFor(key);
    const etag = targetStore.etag(key);
    if (notModified(req, res, etag)) return;
    let jsonStr;
    const cached = jsonStrCache.get(key);
    if (cached && cached.etag === etag) {
        jsonStr = cached.json;
    } else {
        if (targetStore.isArrayColl(key)) {
            jsonStr = targetStore.getArrayJson(key);
        } else {
            const v = targetStore.getValue(key, fallbackVal);
            jsonStr = JSON.stringify(v === undefined ? fallbackVal : v);
        }
        if (jsonStr.length > 200000) jsonStrCache.set(key, { etag, json: jsonStr });
    }
    return sendJsonRaw(req, res, jsonStr, etag, key);
};

// ─── Yedekleme dizini ────────────────────────────────────────────────────
const backupDir = path.join(DATA_DIR, 'backups');
if (!fs.existsSync(backupDir)) fs.mkdirSync(backupDir, { recursive: true });

const stampNow = () => new Date().toISOString().replace(/[:.]/g, '-');

// Yedek listesi: yeni (.sqlite) ve eski (.json) yedekler
const listBackups = () => {
    if (!fs.existsSync(backupDir)) return [];
    return fs.readdirSync(backupDir)
        .filter(f => f.endsWith('.sqlite') || f.endsWith('.json'))
        .map(f => {
            const s = fs.statSync(path.join(backupDir, f));
            return { name: f, size: s.size, tarih: s.mtime.toLocaleString('tr-TR') };
        })
        .sort((a, b) => b.name.localeCompare(a.name));
};

// Otomatik günlük yedek (çalışırken güvenli anlık görüntü) - son 14 günlük yedek tutulur
const abBackupDir = path.join(AB_DATA_DIR, 'yedekler');
if (!fs.existsSync(abBackupDir)) fs.mkdirSync(abBackupDir, { recursive: true });
const aiBackupDir = path.join(AI_DATA_DIR, 'yedekler');
if (!fs.existsSync(aiBackupDir)) fs.mkdirSync(aiBackupDir, { recursive: true });

const dailyBackup = () => {
    try {
        const day = new Date().toISOString().slice(0, 10);
        const target = path.join(backupDir, `otomatik_${day}.sqlite`);
        if (!fs.existsSync(target)) {
            store.backupTo(target);
            const olds = fs.readdirSync(backupDir).filter(f => /^otomatik_.*\.sqlite$/.test(f)).sort().reverse().slice(14);
            for (const f of olds) { try { fs.unlinkSync(path.join(backupDir, f)); } catch {} }
        }
        // Adli Bilişim (ab.sqlite) ayrı günlük yedeği
        const abTarget = path.join(abBackupDir, `otomatik_${day}.sqlite`);
        if (!fs.existsSync(abTarget)) {
            abStore.backupTo(abTarget);
            const abOlds = fs.readdirSync(abBackupDir).filter(f => /^otomatik_.*\.sqlite$/.test(f)).sort().reverse().slice(14);
            for (const f of abOlds) { try { fs.unlinkSync(path.join(abBackupDir, f)); } catch {} }
        }
        // Adli İşlemler (adliisl/adliisl.sqlite) ayrı günlük yedeği
        const aiTarget = path.join(aiBackupDir, `otomatik_${day}.sqlite`);
        if (!fs.existsSync(aiTarget)) {
            aiStore.backupTo(aiTarget);
            const aiOlds = fs.readdirSync(aiBackupDir).filter(f => /^otomatik_.*\.sqlite$/.test(f)).sort().reverse().slice(14);
            for (const f of aiOlds) { try { fs.unlinkSync(path.join(aiBackupDir, f)); } catch {} }
        }
    } catch (e) {
        console.error('[Yedek] Günlük yedek alınamadı:', e.message);
    }
};
setTimeout(dailyBackup, 15000);
setInterval(dailyBackup, 6 * 60 * 60 * 1000).unref();

// ─── Kullanıcı İşlem İstatistikleri (Profil) ─────────────────────────────
// system_logs ve db_change_log kırpılan (500-1500) günlüklerdir; yıllık istatistik
// için her kullanıcı işlemi hafif bir kayıt olarak ayrı 'user_activity' koleksiyonunda tutulur.
const USER_ACTIVITY_COLL = 'user_activity';
const USER_ACTIVITY_MAX = 300000;
const MODUL_ADLARI = {
    onl_resen_data: 'Resen Çalışmalar',
    onl_istihbarat_data: 'İstihbarat',
    onl_evrak_data: 'Evrak',
    onl_erisim_engelleme: 'Erişim Engelleme',
    onl_erisim_engeli_takibi: 'Erişim Engeli Takibi',
    onl_kontrol_listesi: 'Kontrol Listesi',
    onl_suc_konulari: 'Suç Konuları',
    ab_dosya_kayitlari: 'AB Dosya Defteri',
    ab_haftalik_donemler: 'AB Haftalık İstatistik',
    ab_sahis_raporlari: 'AB Şahıs Raporları',
    ab_aylik_tablolar: 'AB Aylık İstatistik',
    ab_yillik_tablo: 'AB Yıllık İstatistik',
    users: 'Kullanıcılar',
};
const ATLANAN_KULLANICILAR = new Set(['', '-', 'sistem', 'bilinmeyen', 'bilinmiyor', 'undefined', 'null']);
const islemKategorisi = (islem = '') => {
    const s = String(islem).toLocaleLowerCase('tr-TR');
    if (/sil|temizle/.test(s)) return 'Silme';
    if (/güncel|guncel|düzenle|duzenle|değiştir|degistir/.test(s)) return 'Güncelleme';
    if (/aktar|import|excel|tara/.test(s)) return 'İçe Aktarma';
    if (/yedek|geri yük|geri yuk/.test(s)) return 'Yedekleme';
    if (/ekle|oluştur|olustur|kayıt|kayit|yeni|gönder|gonder|tamamla|işleme/.test(s)) return 'Ekleme';
    return 'Diğer';
};
const pad2 = (n) => String(n).padStart(2, '0');
const trTarihSaat = (d) => `${pad2(d.getDate())}.${pad2(d.getMonth() + 1)}.${d.getFullYear()} ${pad2(d.getHours())}:${pad2(d.getMinutes())}:${pad2(d.getSeconds())}`;
const tarihtenMs = (tarih) => {
    const m = String(tarih || '').match(/^(\d{1,2})[./-](\d{1,2})[./-](\d{4})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?)?/);
    if (!m) return 0;
    return new Date(+m[3], +m[2] - 1, +m[1], +(m[4] || 0), +(m[5] || 0), +(m[6] || 0)).getTime();
};
// Aynı işlem hem koleksiyon API'si (db_change_log) hem de /api/logs/append ile
// bildirildiğinde çift sayımı önlemek için kısa süreli önbellek
const sonAktivite = new Map();
const AKTIVITE_TEKIL_MS = 8000;
const recordUserActivity = ({ kullanici, modul, islem, detay, kaynak, ts }) => {
    try {
        const ad = String(kullanici || '').trim();
        if (ATLANAN_KULLANICILAR.has(ad.toLocaleLowerCase('tr-TR'))) return;
        const zaman = ts || Date.now();
        const kategori = islemKategorisi(islem);
        const anahtar = `${ad}|${kategori}`;
        const onceki = sonAktivite.get(anahtar);
        if (onceki && Math.abs(zaman - onceki.ts) < AKTIVITE_TEKIL_MS &&
            (onceki.kaynak !== kaynak || modul === 'Kontrol Listesi' || onceki.modul === 'Kontrol Listesi')) {
            return; // aynı işlemin ikinci bildirimi
        }
        sonAktivite.set(anahtar, { ts: zaman, kaynak, modul });
        if (sonAktivite.size > 2000) sonAktivite.clear();
        store.appendFast(USER_ACTIVITY_COLL, {
            id: zaman.toString(36) + Math.random().toString(36).slice(2, 7),
            tarih: trTarihSaat(new Date(zaman)),
            ts: zaman,
            kullanici: ad,
            modul: modul || 'Genel',
            islem: islem || '',
            kategori,
            detay: String(detay || '').slice(0, 200),
            kaynak: kaynak || '',
        });
        if (Math.random() < 0.01) store.trim(USER_ACTIVITY_COLL, USER_ACTIVITY_MAX);
    } catch (e) {
        console.error('[UserActivity] yazılamadı:', e.message);
    }
};
const recordSystemLogActivity = (entry) => {
    if (!entry || typeof entry !== 'object') return;
    recordUserActivity({
        kullanici: entry.kullanici,
        modul: entry.modul,
        islem: entry.islem,
        detay: entry.detay,
        kaynak: 'log',
        ts: tarihtenMs(entry.tarih) || Date.now(),
    });
};

// ─── Değişiklik günlüğü ──────────────────────────────────────────────────
const addChangeLog = ({ koleksiyon, islem, detay, kullanici }) => {
    if (koleksiyon !== 'system_logs' && koleksiyon !== USER_ACTIVITY_COLL && koleksiyon !== 'db_change_log') {
        recordUserActivity({
            kullanici,
            modul: MODUL_ADLARI[koleksiyon] || (koleksiyon === 'SİSTEM' ? 'Sistem' : koleksiyon),
            islem,
            detay,
            kaynak: 'changelog',
        });
    }
    try {
        store.insertMany('db_change_log', [{
            id: Date.now().toString() + Math.random().toString(36).slice(2, 5),
            tarih: new Date().toLocaleString('tr-TR'),
            koleksiyon,
            islem,
            detay,
            kullanici: kullanici || 'sistem',
        }], { prepend: true });
        store.trim('db_change_log', 500);
    } catch (e) {
        console.error('[ChangeLog] yazılamadı:', e.message);
    }
};

// İlk açılışta mevcut günlüklerden geriye dönük doldurma (bir kez)
setTimeout(() => {
    try {
        if (store.count(USER_ACTIVITY_COLL) > 0) return;
        const birlesik = [];
        for (const e of (store.getArray('system_logs') || [])) {
            birlesik.push({ ...e, _ts: tarihtenMs(e.tarih), _kaynak: 'log' });
        }
        for (const e of (store.getArray('db_change_log') || [])) {
            if (e.koleksiyon === 'system_logs') continue;
            birlesik.push({ ...e, modul: MODUL_ADLARI[e.koleksiyon] || e.koleksiyon, _ts: tarihtenMs(e.tarih), _kaynak: 'changelog' });
        }
        birlesik.filter(e => e._ts).sort((a, b) => a._ts - b._ts).forEach(e => recordUserActivity({
            kullanici: e.kullanici, modul: e.modul, islem: e.islem, detay: e.detay, kaynak: e._kaynak, ts: e._ts,
        }));
        sonAktivite.clear();
        console.log(`[UserActivity] Geriye dönük ${store.count(USER_ACTIVITY_COLL)} işlem aktarıldı.`);
    } catch (e) {
        console.error('[UserActivity] geriye dönük doldurma hatası:', e.message);
    }
}, 5000);

// GET /api/profile/activity-stats?kullanici=Ad Soyad
// Kaynak: Resen Çalışmalar (personel), Adli Evrak (log hareketleri / rapor_personel),
// Erişim Engelleme (ekleyen) kayıtları
const PROFIL_MODULLER = ['Resen Çalışmalar', 'Adli Evrak', 'Erişim Engelleme'];
// Yeni eklenen ONL ve AB kayıtlarına ekleyen kullanıcı ve kayıt zamanı damgası
const DAMGALI_KOLEKSIYONLAR = new Set([
    'onl_resen_data',
    'onl_istihbarat_data',
    'onl_evrak_data',
    'onl_erisim_engelleme',
    'onl_erisim_engeli_takibi',
    'ab_dosya_kayitlari',
    'ab_haftalik_donemler',
    'ab_sahis_raporlari',
]);
const damgalaEkleyen = (key, item, kullanici) => {
    if (!DAMGALI_KOLEKSIYONLAR.has(key) || !item || typeof item !== 'object') return item;
    const ad = String(kullanici || '').trim();
    const out = { ...item };
    if (!out.kayit_zamani) out.kayit_zamani = trTarihSaat(new Date());
    if (!out.ekleyen && ad && !ATLANAN_KULLANICILAR.has(ad.toLocaleLowerCase('tr-TR'))) out.ekleyen = ad;
    return out;
};
const evrakKategori = (islem = '') => {
    const s = String(islem).toLocaleLowerCase('tr-TR');
    if (/eklendi/.test(s)) return 'Evrak Ekleme';
    if (/zimmet/.test(s)) return 'Evrak Zimmet';
    if (/işleme|isleme/.test(s)) return 'Evrak İşleme';
    if (/gönder|gonder/.test(s)) return 'Evrak Gönderme';
    if (/tamam/.test(s)) return 'Evrak Tamamlama';
    return 'Evrak Diğer';
};
const gunBasiMs = (ms) => { const d = new Date(ms); return new Date(d.getFullYear(), d.getMonth(), d.getDate()).getTime(); };
const zamanMs = (v) => {
    if (!v) return 0;
    if (typeof v === 'number') return v;
    const t = tarihtenMs(v);
    if (t) return t;
    const p = Date.parse(v);
    return isNaN(p) ? 0 : p;
};

app.get('/api/profile/activity-stats', (req, res) => {
    try {
        const kullanici = String(req.query.kullanici || '').trim();
        const sicil = String(req.query.sicil || '').trim();
        const username = String(req.query.username || '').trim();
        const targets = [kullanici, sicil, username].filter(Boolean);
        if (!targets.length) return res.status(400).json({ error: 'Kullanıcı belirtilmedi.' });

        const olaylar = store.getUserOperations(targets);

        const now = new Date();
        const gunBasi = new Date(now.getFullYear(), now.getMonth(), now.getDate()).getTime();
        const haftaGunu = (now.getDay() + 6) % 7; // Pazartesi = 0
        const haftaBasi = new Date(now.getFullYear(), now.getMonth(), now.getDate() - haftaGunu).getTime();
        const ayBasi = new Date(now.getFullYear(), now.getMonth(), 1).getTime();
        const yilBasi = new Date(now.getFullYear(), 0, 1).getTime();
        const son7Basi = new Date(now.getFullYear(), now.getMonth(), now.getDate() - 6).getTime();
        const son30Basi = new Date(now.getFullYear(), now.getMonth(), now.getDate() - 29).getTime();

        const bos = () => ({
            toplam: 0,
            moduller: { 'Resen Çalışmalar': 0, 'Adli Evrak': 0, 'Erişim Engelleme': 0 },
            kategoriler: {},
            resen: { toplam: 0, tespitli: 0, tespitsiz: 0 },
            evrak: { toplam: 0, tamamlanan: 0, islenen: 0, zimmetli: 0, eklendi: 0 },
            erisim: { toplam: 0, urlSayisi: 0 }
        });

        const donemler = {
            gunluk: bos(),
            haftalik: bos(),
            aylik: bos(),
            yillik: bos(),
            tumu: bos(),
        };

        const seri = (n) => Object.fromEntries(PROFIL_MODULLER.map(m => [m, Array(n).fill(0)]));
        const saatlik = seri(24);
        const son7 = seri(7);
        const son30 = seri(30);
        const aylik12 = seri(12);

        const ekle = (d, o) => {
            d.toplam++;
            const m = o.modul || 'Diğer';
            d.moduller[m] = (d.moduller[m] || 0) + 1;
            const k = o.kategori || o.islem || 'Diğer';
            d.kategoriler[k] = (d.kategoriler[k] || 0) + 1;

            if (m === 'Resen Çalışmalar') {
                d.resen.toplam++;
                if (o.tespit === 'Tespitli') d.resen.tespitli++;
                else if (o.tespit === 'Tespitsiz') d.resen.tespitsiz++;
            } else if (m === 'Adli Evrak') {
                d.evrak.toplam++;
                const isl = String(o.islem || '').toLowerCase();
                if (isl.includes('tamam')) d.evrak.tamamlanan++;
                else if (isl.includes('işle') || isl.includes('isle')) d.evrak.islenen++;
                else if (isl.includes('zimmet')) d.evrak.zimmetli++;
                else if (isl.includes('ekle')) d.evrak.eklendi++;
            } else if (m === 'Erişim Engelleme') {
                d.erisim.toplam++;
                d.erisim.urlSayisi += (Number(o.urlSayisi) || 0);
            }
        };

        const gunFarki = (a, b) => Math.round((a - b) / 86400000);
        const bugunSonu = gunBasi + 86400000;

        for (const o of olaylar) {
            const ts = Number(o.ts) || 0;
            if (!ts) {
                ekle(donemler.tumu, o);
                continue;
            }
            const d = new Date(ts);
            const gun = new Date(d.getFullYear(), d.getMonth(), d.getDate()).getTime();

            ekle(donemler.tumu, o);

            if (gun >= gunBasi && gun < bugunSonu) {
                ekle(donemler.gunluk, o);
                const h = d.getHours();
                if (o.modul && saatlik[o.modul]) saatlik[o.modul][h]++;
            }
            if (gun >= haftaBasi && gun < bugunSonu) {
                ekle(donemler.haftalik, o);
            }
            if (gun >= ayBasi && gun < bugunSonu) {
                ekle(donemler.aylik, o);
            }
            if (gun >= yilBasi && gun < bugunSonu) {
                ekle(donemler.yillik, o);
                const mon = d.getMonth();
                if (o.modul && aylik12[o.modul]) aylik12[o.modul][mon]++;
            }

            if (gun >= son7Basi && gun < bugunSonu) {
                const idx = gunFarki(gun, son7Basi);
                if (idx >= 0 && idx < 7 && o.modul && son7[o.modul]) son7[o.modul][idx]++;
            }
            if (gun >= son30Basi && gun < bugunSonu) {
                const idx = gunFarki(gun, son30Basi);
                if (idx >= 0 && idx < 30 && o.modul && son30[o.modul]) son30[o.modul][idx]++;
            }
        }

        const sonIslemler = olaylar
            .sort((a, b) => (Number(b.ts) || 0) - (Number(a.ts) || 0))
            .slice(0, 15)
            .map(o => ({
                id: o.id,
                ts: o.ts,
                tarihStr: o.tarihStr,
                modul: o.modul,
                islem: o.islem,
                kategori: o.kategori,
                detay: o.detay,
            }));

        res.json({
            kullanici,
            targets,
            simdi: now.getTime(),
            moduller: PROFIL_MODULLER,
            donemler,
            seriler: { saatlik, son7, son30, aylik12, son7Basi, son30Basi },
            sonIslemler,
            genelToplam: {
                resen: donemler.tumu.resen.toplam,
                evrak: donemler.tumu.evrak.toplam,
                erisim: donemler.tumu.erisim.toplam,
                toplam: donemler.tumu.toplam
            }
        });
    } catch (err) {
        console.error('activity-stats hatası:', err);
        res.status(500).json({ error: err.message });
    }
});

// --- API YOLLARI ---
app.get('/api/users', (req, res) => {
    sendCachedDbKey(req, res, 'users', []);
});

app.post('/api/users/sync', (req, res) => {
    try {
        store.setArray('users', Array.isArray(req.body) ? req.body : []);
        res.json({ success: true });
    } catch (err) {
        res.status(500).json({ error: err.message });
    }
});

app.get('/api/data/:key', (req, res) => {
    sendCachedDbKey(req, res, req.params.key, []);
});

app.post('/api/data/:key', (req, res) => {
    try {
        let body = req.body;
        if (req.params.key === 'system_logs' && Array.isArray(body) && body.length > 1500) body = body.slice(0, 1500);
        if (req.params.key === 'system_logs' && Array.isArray(body)) {
            // Tüm liste yeniden yazılıyor: yalnızca yeni eklenen günlük satırlarını istatistiğe işle
            try {
                const mevcut = new Set((store.getArray('system_logs') || []).map(e => String(e && e.id)));
                body.filter(e => e && typeof e === 'object' && !mevcut.has(String(e.id))).slice(0, 50).forEach(recordSystemLogActivity);
            } catch (_) {}
        }
        storeFor(req.params.key).setValue(req.params.key, body);
        res.json({ success: true });
    } catch (err) {
        res.status(500).json({ error: err.message });
    }
});

// ─── Sunucu Taraflı Sorgu (sayfalama / arama / filtre / sıralama) ─────────
// GET /api/query/:coll?page=1&size=25&q=metin&tag=il_ici&sort=ord|d1|d2&order=asc|desc
//     &dateCol=d1|d2&from=YYYY-MM-DD&to=YYYY-MM-DD&f=[{"field":"suc_konusu","op":"eq","value":"X"}]&groupBy=tespit_durumu
const parseQueryOpts = (qs) => {
    const toMs = (v) => {
        if (v === undefined || v === null || v === '') return NaN;
        if (/^\d{4}-\d{2}-\d{2}$/.test(String(v))) return store.parseDateMs(v) || NaN;
        return Number(v);
    };
    let f = [];
    if (qs.f) { try { const p = JSON.parse(qs.f); if (Array.isArray(p)) f = p; } catch {} }
    return {
        q: qs.q,
        tag: qs.tag,
        f,
        dateCol: qs.dateCol,
        from: toMs(qs.from),
        to: toMs(qs.to),
        sort: qs.sort,
        order: qs.order,
    };
};

const queryEtag = (req, coll) =>
    storeFor(coll).etag(coll, crypto.createHash('md5').update(req.originalUrl).digest('hex').slice(0, 10));

app.get('/api/query/:coll', (req, res) => {
    try {
        const coll = req.params.coll;
        const targetStore = storeFor(coll);
        const etag = queryEtag(req, coll);
        if (notModified(req, res, etag)) return;
        const page = Math.max(1, Number(req.query.page) || 1);
        const size = Math.max(1, Math.min(Number(req.query.size) || 25, 1000));
        const r = targetStore.query(coll, parseQueryOpts(req.query), { page, size, groupBy: req.query.groupBy });
        const json = `{"items":${r.itemsJson},"total":${r.total},"page":${page},"size":${size},"groups":${JSON.stringify(r.groups || {})}}`;
        sendJsonRaw(req, res, json, etag);
    } catch (err) {
        res.status(500).json({ error: err.message });
    }
});

// Filtreye uyan tüm kayıtların kimlikleri ("Tümünü seç" / "Listelenenleri sil" için)
app.get('/api/query/:coll/ids', (req, res) => {
    try {
        const etag = queryEtag(req, req.params.coll);
        if (notModified(req, res, etag)) return;
        sendJsonRaw(req, res, JSON.stringify(storeFor(req.params.coll).ids(req.params.coll, parseQueryOpts(req.query))), etag);
    } catch (err) {
        res.status(500).json({ error: err.message });
    }
});

// Alan değerlerinin tekil listesi (küçük harf) -> { alan: [değerler] } (mükerrer kontrolü için)
app.get('/api/query/:coll/values', (req, res) => {
    try {
        const etag = queryEtag(req, req.params.coll);
        if (notModified(req, res, etag)) return;
        const targetStore = storeFor(req.params.coll);
        const out = {};
        const fList = String(req.query.fields || req.query.field || '').split(',').map(s => s.trim()).filter(Boolean);
        for (const f of fList) out[f] = targetStore.distinctValues(req.params.coll, f);
        sendJsonRaw(req, res, JSON.stringify(out), etag);
    } catch (err) {
        res.status(500).json({ error: err.message });
    }
});

// Bir alana göre gruplu sayım (grafikler / özet için) -> { "değer": adet }
app.get('/api/query/:coll/group', (req, res) => {
    try {
        const etag = queryEtag(req, req.params.coll);
        if (notModified(req, res, etag)) return;
        sendJsonRaw(req, res, JSON.stringify(storeFor(req.params.coll).group(req.params.coll, String(req.query.field || ''), parseQueryOpts(req.query))), etag);
    } catch (err) {
        res.status(500).json({ error: err.message });
    }
});

// Koleksiyon toplam ve özet istatistikleri (Erişim engelleme vb. için)
app.get('/api/query/:coll/stats', (req, res) => {
    try {
        const etag = queryEtag(req, req.params.coll);
        if (notModified(req, res, etag)) return;
        const opts = parseQueryOpts(req.query);
        sendJsonRaw(req, res, JSON.stringify(storeFor(req.params.coll).aggregates(req.params.coll, opts)), etag);
    } catch (err) {
        res.status(500).json({ error: err.message });
    }
});

// ─── ONL: Atomik Toplu Kayıt Ekleme (Ağ Üzerinden Yarış Durumlarını Önler) ───
app.post('/api/onl/bulk-import-resen', (req, res) => {
    try {
        const { newRecords = [], newKontrolEntries = [], logEntry = null } = req.body || {};
        if (!Array.isArray(newRecords)) {
            return res.status(400).json({ error: 'Geçersiz kayıt listesi.' });
        }
        store.insertMany('onl_resen_data', newRecords.map(r => damgalaEkleyen('onl_resen_data', r, logEntry && logEntry.kullanici)), { prepend: true });

        if (Array.isArray(newKontrolEntries) && newKontrolEntries.length > 0) {
            store.insertMany('onl_kontrol_listesi', newKontrolEntries, { prepend: true });
        }

        if (logEntry && typeof logEntry === 'object') {
            recordSystemLogActivity(logEntry);
            store.insertMany('system_logs', [logEntry], { prepend: true });
            store.trim('system_logs', 1000);
        }

        res.json({
            success: true,
            inserted: newRecords.length,
            totalResenCount: store.count('onl_resen_data'),
        });
    } catch (err) {
        console.error('bulk-import-resen hatası:', err);
        res.status(500).json({ error: 'Kayıtlar eklenirken sunucu hatası oluştu: ' + err.message });
    }
});

// ─── Resen Çalışma Silindiğinde Bağlı İstihbarat ve Evrak Kayıtlarını Temizleme ───
function cleanLinkedRecordsOnResenDelete(deletedResen, who = 'Sistem') {
    if (!deletedResen) return;
    try {
        const raporNo = deletedResen.rapor_no;
        const resenId = deletedResen.id;
        const nowStr = trTarihSaat(new Date());
        const dateOnlyStr = nowStr.split(' ')[0];

        // 1. İstihbarat Notlarını Temizle
        const istList = store.getArray('onl_istihbarat_data');
        if (Array.isArray(istList)) {
            for (const ist of istList) {
                const isMatched = (resenId && ist.resen_id && String(ist.resen_id) === String(resenId)) ||
                                  (raporNo && ist.resen_rapor_no && String(ist.resen_rapor_no).trim() === String(raporNo).trim()) ||
                                  (deletedResen.istihbarat_id && String(ist.id) === String(deletedResen.istihbarat_id)) ||
                                  (deletedResen.istihbarat_rapor_no && ist.rapor_no === deletedResen.istihbarat_rapor_no) ||
                                  (raporNo && Array.isArray(ist.log) && ist.log.some(l => l?.islem && l.islem.includes(`Resen Çalışma (${raporNo})`)));

                if (isMatched) {
                    const updated = { ...ist };
                    const oldRaporNo = updated.resen_rapor_no || raporNo || '';
                    updated.resen_rapor_no = null;
                    updated.resen_id = null;
                    updated.resen_aktarildi = false;
                    if (updated.adli_akibet === 'Gönderildi') {
                        updated.adli_akibet = 'Devam Ediyor';
                    }
                    if (deletedResen.gonderilen_birim && updated.gonderilen_birim === deletedResen.gonderilen_birim) {
                        updated.gonderilen_birim = null;
                    }
                    if (deletedResen.ebys_no && updated.ebys_no === deletedResen.ebys_no) {
                        updated.ebys_no = null;
                    }

                    let logList = Array.isArray(updated.log) ? [...updated.log] : [];
                    const lastLog = logList[logList.length - 1];
                    if (!lastLog || !lastLog.islem || !lastLog.islem.includes('silindi')) {
                        logList.push({
                            zaman: dateOnlyStr,
                            islem: `Bağlı Resen Çalışma (${oldRaporNo}) silindi, kayıt tekrar aktarıma açıldı`,
                            personel: who || 'Sistem'
                        });
                        updated.log = logList;
                    }

                    store.updateOne('onl_istihbarat_data', ist.id, updated);
                }
            }
        }

        // 2. Evrak Takip Kayıtlarını Temizle
        const evrakList = store.getArray('onl_evrak_data');
        if (Array.isArray(evrakList)) {
            for (const evrak of evrakList) {
                const isMatched = (resenId && evrak.resen_id && String(evrak.resen_id) === String(resenId)) ||
                                  (raporNo && evrak.resen_rapor_no && String(evrak.resen_rapor_no).trim() === String(raporNo).trim()) ||
                                  (deletedResen.evrak_id && String(evrak.id) === String(deletedResen.evrak_id)) ||
                                  (deletedResen.evrak_no && evrak.evrak_no === deletedResen.evrak_no) ||
                                  (raporNo && Array.isArray(evrak.log) && evrak.log.some(l => l?.islem && l.islem.includes(`Resen Çalışma (${raporNo})`)));

                if (isMatched) {
                    const updated = { ...evrak };
                    const oldRaporNo = updated.resen_rapor_no || raporNo || '';
                    updated.resen_rapor_no = null;
                    updated.resen_id = null;
                    updated.resen_aktarildi = false;
                    if (updated.durum === 'gonderildi') {
                        updated.durum = updated.atanan_personel ? 'zimmetlendi' : 'beklemede';
                    }
                    if (updated.gonderilme) {
                        updated.gonderilme = null;
                    }

                    let logList = Array.isArray(updated.log) ? [...updated.log] : [];
                    const lastLog = logList[logList.length - 1];
                    if (!lastLog || !lastLog.islem || !lastLog.islem.includes('silindi')) {
                        logList.push({
                            zaman: dateOnlyStr,
                            islem: `Bağlı Resen Çalışma (${oldRaporNo}) silindi, evrak tekrar işleme alındı`,
                            personel: who || 'Sistem'
                        });
                        updated.log = logList;
                    }

                    store.updateOne('onl_evrak_data', evrak.id, updated);
                }
            }
        }
    } catch (err) {
        console.error('cleanLinkedRecordsOnResenDelete hatası:', err);
    }
}

// ─── Otomatik Bağlantı ve Senkronizasyon (Resen Çalışmalar <-> İstihbarat Notları & Evraklar) ───
function syncAllLinkedResenRecords() {
    try {
        const resenList = store.getArray('onl_resen_data');
        const istList = store.getArray('onl_istihbarat_data');
        const evrakList = store.getArray('onl_evrak_data');
        const nowStr = trTarihSaat(new Date());
        const dateOnlyStr = nowStr.split(' ')[0];

        let updatedIstCount = 0;
        let updatedEvrakCount = 0;

        // 1. İstihbarat Notlarını Resen Çalışmalarla Eşle ve Silinenleri Temizle
        if (Array.isArray(istList) && istList.length > 0) {
            for (const ist of istList) {
                // Rapor no alanı veya log geçmişinde bağlı bir resen varsa:
                let linkedRaporNo = (ist.resen_rapor_no && ist.resen_rapor_no !== '—' && ist.resen_rapor_no !== '-') ? ist.resen_rapor_no : null;
                if (!linkedRaporNo && Array.isArray(ist.log)) {
                    for (let i = ist.log.length - 1; i >= 0; i--) {
                        const islem = ist.log[i]?.islem;
                        if (typeof islem === 'string') {
                            if (islem.includes('silindi') && islem.includes('Resen Çalışma')) break;
                            const m = islem.match(/Resen Çalışma \(([^)]+)\)/);
                            if (m && m[1]) {
                                linkedRaporNo = m[1].trim();
                                break;
                            }
                        }
                    }
                }

                // Eğer bir resen_rapor_no tespit edildiyse ama onl_resen_data içinde ARTIK YOKSA:
                if (linkedRaporNo) {
                    const exists = Array.isArray(resenList) && resenList.some(r =>
                        r.rapor_no === linkedRaporNo ||
                        (ist.resen_id && String(r.id) === String(ist.resen_id))
                    );
                    if (!exists) {
                        const updated = { ...ist };
                        const oldRaporNo = updated.resen_rapor_no || linkedRaporNo;
                        updated.resen_rapor_no = null;
                        updated.resen_id = null;
                        updated.resen_aktarildi = false;
                        if (updated.adli_akibet === 'Gönderildi') {
                            updated.adli_akibet = 'Devam Ediyor';
                        }
                        if (updated.gonderilen_birim) {
                            updated.gonderilen_birim = null;
                        }
                        if (updated.ebys_no) {
                            updated.ebys_no = null;
                        }
                        let logList = Array.isArray(updated.log) ? [...updated.log] : [];
                        const lastLog = logList[logList.length - 1];
                        if (!lastLog || !lastLog.islem || !lastLog.islem.includes('silindi')) {
                            logList.push({
                                zaman: dateOnlyStr,
                                islem: `Bağlı Resen Çalışma (${oldRaporNo}) silindi, kayıt tekrar aktarıma açıldı`,
                                personel: 'Sistem'
                            });
                            updated.log = logList;
                        }
                        store.updateOne('onl_istihbarat_data', ist.id, updated);
                        updatedIstCount++;
                        continue;
                    }
                }

                // Henüz bağlı değilse ve resen_aktarildi true değilse eşleştirmeyi dene:
                if (!ist.resen_rapor_no || ist.resen_rapor_no === '—' || ist.resen_rapor_no === '-' || !ist.resen_aktarildi) {
                    if (Array.isArray(resenList) && resenList.length > 0) {
                        const matchedResen = resenList.find(r => {
                            if (r.istihbarat_id && String(r.istihbarat_id) === String(ist.id)) return true;
                            if (r.istihbarat_rapor_no && r.istihbarat_rapor_no === ist.rapor_no) return true;
                            if (r.rapor_no && ist.log && Array.isArray(ist.log)) {
                                const hasLog = ist.log.some(l => l.islem && l.islem.includes(`Resen Çalışma (${r.rapor_no})`));
                                if (hasLog) return true;
                            }
                            if (ist.tc_kimlik && String(ist.tc_kimlik).trim().length >= 11 && r.tc_kimlik && String(r.tc_kimlik).trim() === String(ist.tc_kimlik).trim()) {
                                return true;
                            }
                            if (ist.kullanici && String(ist.kullanici).trim().length > 3 && r.kullanici && String(r.kullanici).trim().toLowerCase() === String(ist.kullanici).trim().toLowerCase()) {
                                return true;
                            }
                            if (ist._kaynak && String(ist._kaynak).trim().length > 5 && r._kaynak && String(r._kaynak).trim().toLowerCase() === String(ist._kaynak).trim().toLowerCase()) {
                                return true;
                            }
                            return false;
                        });

                        if (matchedResen) {
                            const updated = { ...ist };
                            updated.resen_rapor_no = matchedResen.rapor_no;
                            updated.resen_id = matchedResen.id;
                            updated.resen_aktarildi = true;
                            if (matchedResen.gonderilen_birim && matchedResen.gonderilen_birim !== '—') {
                                updated.gonderilen_birim = matchedResen.gonderilen_birim;
                            }
                            if (matchedResen.ebys_no && matchedResen.ebys_no !== '—') {
                                updated.ebys_no = matchedResen.ebys_no;
                            }
                            updated.adli_akibet = 'Gönderildi';

                            let logList = Array.isArray(updated.log) ? [...updated.log] : [];
                            const alreadyHasResenLog = logList.some(l => l.islem && l.islem.includes(`Resen Çalışma (${matchedResen.rapor_no})`));
                            if (!alreadyHasResenLog) {
                                logList.push({
                                    zaman: matchedResen.rapor_tarihi || dateOnlyStr,
                                    islem: `Resen Çalışma (${matchedResen.rapor_no}) üzerinden ${updated.gonderilen_birim || 'İlgili Birim'} birimine gönderildi${updated.ebys_no ? ` (EBYS: ${updated.ebys_no})` : ''}`,
                                    personel: matchedResen.personel || updated.personel || 'Sistem'
                                });
                                updated.log = logList;
                            }

                            store.updateOne('onl_istihbarat_data', ist.id, updated);
                            updatedIstCount++;
                        }
                    }
                }
            }
        }

        // 2. Evrak Takip Kayıtlarını Resen Çalışmalarla Eşle ve Silinenleri Temizle
        if (Array.isArray(evrakList) && evrakList.length > 0) {
            for (const evrak of evrakList) {
                // Rapor no alanı veya log geçmişinde bağlı bir resen varsa:
                let linkedRaporNo = (evrak.resen_rapor_no && evrak.resen_rapor_no !== '—' && evrak.resen_rapor_no !== '-') ? evrak.resen_rapor_no : null;
                if (!linkedRaporNo && Array.isArray(evrak.log)) {
                    for (let i = evrak.log.length - 1; i >= 0; i--) {
                        const islem = evrak.log[i]?.islem;
                        if (typeof islem === 'string') {
                            if (islem.includes('silindi') && islem.includes('Resen Çalışma')) break;
                            const m = islem.match(/Resen Çalışma \(([^)]+)\)/);
                            if (m && m[1]) {
                                linkedRaporNo = m[1].trim();
                                break;
                            }
                        }
                    }
                }

                // Eğer bir resen_rapor_no tespit edildiyse ama onl_resen_data içinde ARTIK YOKSA:
                if (linkedRaporNo) {
                    const exists = Array.isArray(resenList) && resenList.some(r =>
                        r.rapor_no === linkedRaporNo ||
                        (evrak.resen_id && String(r.id) === String(evrak.resen_id))
                    );
                    if (!exists) {
                        const updated = { ...evrak };
                        const oldRaporNo = updated.resen_rapor_no || linkedRaporNo;
                        updated.resen_rapor_no = null;
                        updated.resen_id = null;
                        updated.resen_aktarildi = false;
                        if (updated.durum === 'gonderildi') {
                            updated.durum = updated.atanan_personel ? 'zimmetlendi' : 'beklemede';
                        }
                        if (updated.gonderilme) {
                            updated.gonderilme = null;
                        }
                        let logList = Array.isArray(updated.log) ? [...updated.log] : [];
                        const lastLog = logList[logList.length - 1];
                        if (!lastLog || !lastLog.islem || !lastLog.islem.includes('silindi')) {
                            logList.push({
                                zaman: dateOnlyStr,
                                islem: `Bağlı Resen Çalışma (${oldRaporNo}) silindi, evrak tekrar işleme alındı`,
                                personel: 'Sistem'
                            });
                            updated.log = logList;
                        }
                        store.updateOne('onl_evrak_data', evrak.id, updated);
                        updatedEvrakCount++;
                        continue;
                    }
                }

                // Henüz bağlı değilse eşleştirmeyi dene:
                if (!evrak.resen_rapor_no || evrak.resen_rapor_no === '—' || evrak.resen_rapor_no === '-' || !evrak.resen_aktarildi) {
                    if (Array.isArray(resenList) && resenList.length > 0) {
                        const matchedResen = resenList.find(r => {
                            if (r.evrak_id && String(r.evrak_id) === String(evrak.id)) return true;
                            if (r.evrak_no && r.evrak_no === evrak.evrak_no) return true;
                            if (evrak.ebys_no && String(evrak.ebys_no).trim().length > 4 && r.ebys_no && String(r.ebys_no).trim() === String(evrak.ebys_no).trim()) {
                                return true;
                            }
                            if (r.rapor_no && evrak.log && Array.isArray(evrak.log)) {
                                const hasLog = evrak.log.some(l => l.islem && l.islem.includes(`Resen Çalışma (${r.rapor_no})`));
                                if (hasLog) return true;
                            }
                            return false;
                        });

                        if (matchedResen) {
                            const updated = { ...evrak };
                            updated.resen_rapor_no = matchedResen.rapor_no;
                            updated.resen_id = matchedResen.id;
                            updated.resen_aktarildi = true;
                            updated.durum = 'gonderildi';
                            if (!updated.gonderilme || updated.gonderilme === '-' || updated.gonderilme === '—') {
                                updated.gonderilme = matchedResen.rapor_tarihi || dateOnlyStr;
                            }
                            if (matchedResen.ebys_no && matchedResen.ebys_no !== '—') {
                                updated.ebys_no = matchedResen.ebys_no;
                            }

                            let logList = Array.isArray(updated.log) ? [...updated.log] : [];
                            const alreadyHasResenLog = logList.some(l => l.islem && l.islem.includes(`Resen Çalışma (${matchedResen.rapor_no})`));
                            if (!alreadyHasResenLog) {
                                logList.push({
                                    zaman: matchedResen.rapor_tarihi || dateOnlyStr,
                                    islem: `Resen Çalışma (${matchedResen.rapor_no}) üzerinden ${matchedResen.gonderilen_birim || 'İlgili Birim'} birimine gönderildi${updated.ebys_no ? ` (EBYS: ${updated.ebys_no})` : ''}`,
                                    personel: matchedResen.personel || updated.atanan_personel || 'Sistem'
                                });
                                updated.log = logList;
                            }

                            store.updateOne('onl_evrak_data', evrak.id, updated);
                            updatedEvrakCount++;
                        }
                    }
                }
            }
        }

        return { updatedIstCount, updatedEvrakCount };
    } catch (err) {
        console.error('syncAllLinkedResenRecords hatası:', err);
        return { error: err.message };
    }
}

app.all(['/api/onl/sync-resen-links'], (req, res) => {
    try {
        const result = syncAllLinkedResenRecords();
        res.json({ success: true, ...result });
    } catch (err) {
        res.status(500).json({ error: err.message });
    }
});

// ─── ONL: Resen Çalışmadan İstihbarat Notunu Gönderildi Yapma ve Eşleme ───
app.post('/api/onl/complete-istihbarat-from-resen', (req, res) => {
    try {
        const {
            istihbaratId,
            istihbaratRaporNo,
            tc_kimlik,
            kullanici,
            kaynakDosya,
            resenRaporNo,
            resenId,
            gonderilenBirim,
            ebysNo,
            personel,
            kullaniciAdi
        } = req.body || {};

        const items = store.getArray('onl_istihbarat_data');
        let matched = null;

        // 1. Doğrudan ID ile arama
        if (istihbaratId !== undefined && istihbaratId !== null && String(istihbaratId).trim() !== '') {
            matched = items.find(i => String(i.id) === String(istihbaratId) || String(i.key) === String(istihbaratId));
        }

        // 2. Rapor No ile arama
        if (!matched && istihbaratRaporNo) {
            matched = items.find(i => i.rapor_no === istihbaratRaporNo);
        }

        // 3. TC Kimlik No ile arama (önce açık olanlar, yoksa herhangi biri)
        if (!matched && tc_kimlik && String(tc_kimlik).trim().length >= 11) {
            const cleanTc = String(tc_kimlik).trim();
            matched = items.find(i => String(i.tc_kimlik || '').trim() === cleanTc && i.adli_akibet !== 'Gönderildi');
            if (!matched) {
                matched = items.find(i => String(i.tc_kimlik || '').trim() === cleanTc);
            }
        }

        // 4. Kullanıcı / Hesap Adı ile arama (önce açık olanlar, yoksa herhangi biri)
        if (!matched && kullanici && String(kullanici).trim().length > 3) {
            const cleanKullanici = String(kullanici).trim().toLowerCase();
            matched = items.find(i => i.kullanici && String(i.kullanici).trim().toLowerCase() === cleanKullanici && i.adli_akibet !== 'Gönderildi');
            if (!matched) {
                matched = items.find(i => i.kullanici && String(i.kullanici).trim().toLowerCase() === cleanKullanici);
            }
        }

        // 5. Kaynak dosya adı ile arama (önce açık olanlar, yoksa herhangi biri)
        if (!matched && kaynakDosya && String(kaynakDosya).trim().length > 5) {
            const cleanDosya = String(kaynakDosya).trim().toLowerCase();
            matched = items.find(i => i._kaynak && String(i._kaynak).trim().toLowerCase() === cleanDosya && i.adli_akibet !== 'Gönderildi');
            if (!matched) {
                matched = items.find(i => i._kaynak && String(i._kaynak).trim().toLowerCase() === cleanDosya);
            }
        }

        // 6. EBYS No ile arama
        if (!matched && ebysNo && String(ebysNo).trim().length > 4 && String(ebysNo).trim() !== '—' && String(ebysNo).trim() !== '-') {
            const cleanEbys = String(ebysNo).trim();
            matched = items.find(i => i.ebys_no && String(i.ebys_no).trim() === cleanEbys);
        }

        if (!matched) {
            return res.json({ success: false, notFound: true, message: 'Eşleşen istihbarat notu bulunamadı.' });
        }

        // Güncelle
        const nowStr = trTarihSaat(new Date());
        const dateOnlyStr = nowStr.split(' ')[0];
        const who = personel || kullaniciAdi || matched.personel || 'Bilinmeyen';
        const birimStr = gonderilenBirim && gonderilenBirim !== '—' ? gonderilenBirim : (matched.gonderilen_birim || 'İlgili Birim');
        const ebysStr = ebysNo && ebysNo !== '—' ? ebysNo : (matched.ebys_no || '');

        const updated = { ...matched };
        updated.adli_akibet = 'Gönderildi';
        if (gonderilenBirim && gonderilenBirim !== '—') updated.gonderilen_birim = gonderilenBirim;
        if (ebysNo && ebysNo !== '—') updated.ebys_no = ebysNo;
        if (resenRaporNo) updated.resen_rapor_no = resenRaporNo;
        if (resenId) updated.resen_id = resenId;
        updated.resen_aktarildi = true;

        let logList = Array.isArray(updated.log) ? [...updated.log] : [];
        if (logList.length === 0) {
            const tarih = updated.yukleme_tarihi || updated.rapor_tarihi || dateOnlyStr;
            logList.push({
                zaman: tarih,
                islem: updated._kaynak ? `Evrak sisteme yüklendi (${updated._kaynak})` : 'İstihbarat Notu sisteme yüklendi',
                personel: updated.ekleyen || who
            });
            if (updated.personel && updated.personel !== '—') {
                logList.push({
                    zaman: tarih,
                    islem: `Personele zimmetlendi: ${updated.personel}`,
                    personel: updated.personel
                });
            }
        }

        const logMsg = `Resen Çalışma (${resenRaporNo || 'Rapor'}) üzerinden ${birimStr} birimine gönderildi${ebysStr ? ` (EBYS: ${ebysStr})` : ''}`;
        logList.push({
            zaman: dateOnlyStr,
            islem: logMsg,
            personel: who
        });
        updated.log = logList;

        store.updateOne('onl_istihbarat_data', matched.id, updated);

        // Sistem logu kaydı
        const sysLog = {
            id: String(Math.random()),
            tarih: nowStr,
            kullanici: who,
            modul: 'Önleme Büro',
            islem: 'İstihbarat Notu Resen ile Kapatıldı',
            detay: `İstihbarat Notu (${matched.rapor_no}) Resen Çalışma (${resenRaporNo || ''}) ile ${birimStr} birimine sevk edildi. (EBYS: ${ebysStr || '-'})`
        };
        store.insertMany('system_logs', [sysLog], { prepend: true });
        store.trim('system_logs', 1000);

        res.json({
            success: true,
            updatedRaporNo: matched.rapor_no,
            updatedId: matched.id,
            adliAkibet: 'Gönderildi',
            ebysNo: updated.ebys_no,
            gonderilenBirim: updated.gonderilen_birim
        });
    } catch (err) {
        console.error('complete-istihbarat-from-resen hatası:', err);
        res.status(500).json({ error: 'İstihbarat notu güncellenirken sunucu hatası: ' + err.message });
    }
});

// ─── ONL: Resen Çalışmadan Evrak Takip Kaydını Gönderildi Yapma ve Eşleme ───
app.post('/api/onl/complete-evrak-from-resen', (req, res) => {
    try {
        const {
            evrakId,
            evrakNo,
            ebysNo,
            resenRaporNo,
            resenId,
            gonderilenBirim,
            personel,
            kullaniciAdi
        } = req.body || {};

        const items = store.getArray('onl_evrak_data');
        let matched = null;

        // 1. Doğrudan ID ile arama
        if (evrakId !== undefined && evrakId !== null && String(evrakId).trim() !== '') {
            matched = items.find(i => String(i.id) === String(evrakId) || String(i.key) === String(evrakId));
        }

        // 2. EBYS No ile arama (tamamlanmamış olanlar)
        if (!matched && ebysNo && String(ebysNo).trim() !== '' && String(ebysNo).trim() !== '-') {
            const cleanEbys = String(ebysNo).trim();
            matched = items.find(i => i.ebys_no && String(i.ebys_no).trim() === cleanEbys && i.durum !== 'tamamlandi');
        }

        // 3. Evrak No ile arama (tamamlanmamış olanlar)
        if (!matched && evrakNo && String(evrakNo).trim() !== '' && String(evrakNo).trim() !== '-') {
            const cleanEvrakNo = String(evrakNo).trim();
            matched = items.find(i => i.evrak_no && String(i.evrak_no).trim() === cleanEvrakNo && i.durum !== 'tamamlandi');
        }

        if (!matched) {
            return res.json({ success: false, notFound: true, message: 'Eşleşen evrak bulunamadı.' });
        }

        // Güncelle
        const nowStr = trTarihSaat(new Date());
        const dateOnlyStr = nowStr.split(' ')[0];
        const who = personel || kullaniciAdi || matched.atanan_personel || 'Bilinmeyen';
        const birimStr = gonderilenBirim && gonderilenBirim !== '—' ? gonderilenBirim : (matched.gonderen || 'İlgili Birim');
        const ebysStr = ebysNo && ebysNo !== '—' ? ebysNo : (matched.ebys_no || '');

        const updated = { ...matched };
        updated.durum = 'gonderildi';
        updated.gonderilme = dateOnlyStr;
        if (ebysNo && ebysNo !== '—') updated.ebys_no = ebysNo;
        if (resenRaporNo) updated.resen_rapor_no = resenRaporNo;
        if (resenId) updated.resen_id = resenId;
        updated.resen_aktarildi = true;

        let logList = Array.isArray(updated.log) ? [...updated.log] : [];
        if (logList.length === 0) {
            const tarih = updated.yukleme_tarihi || updated.tarih || dateOnlyStr;
            logList.push({
                zaman: tarih,
                islem: 'Evrak sisteme eklendi',
                personel: updated.rapor_personel || who
            });
            if (updated.atanan_personel && updated.atanan_personel !== '—') {
                logList.push({
                    zaman: tarih,
                    islem: `Personele zimmetlendi: ${updated.atanan_personel}`,
                    personel: updated.atanan_personel
                });
            }
        }

        const logMsg = `Resen Çalışma (${resenRaporNo || 'Rapor'}) üzerinden ${birimStr} birimine gönderildi${ebysStr ? ` (EBYS: ${ebysStr})` : ''}`;
        logList.push({
            zaman: dateOnlyStr,
            islem: logMsg,
            personel: who
        });
        updated.log = logList;

        store.updateOne('onl_evrak_data', matched.id, updated);

        // Sistem logu kaydı
        const sysLog = {
            id: String(Math.random()),
            tarih: nowStr,
            kullanici: who,
            modul: 'Önleme Büro',
            islem: 'Evrak Resen ile Gönderildi',
            detay: `Evrak (${matched.evrak_no || matched.ebys_no || ''}) Resen Çalışma (${resenRaporNo || ''}) ile ${birimStr} birimine sevk edildi. (EBYS: ${ebysStr || '-'})`
        };
        store.insertMany('system_logs', [sysLog], { prepend: true });
        store.trim('system_logs', 1000);

        res.json({
            success: true,
            updatedEvrakNo: matched.evrak_no,
            updatedId: matched.id,
            durum: 'gonderildi',
            gonderilme: updated.gonderilme,
            ebysNo: updated.ebys_no
        });
    } catch (err) {
        console.error('complete-evrak-from-resen hatası:', err);
        res.status(500).json({ error: 'Evrak güncellenirken sunucu hatası: ' + err.message });
    }
});

// ─── ONL: Ağ veya Yerel Klasörden Toplu Excel Tarama ─────────────────────

// Performans: Tek log satiri ekle (tum listeyi okuma/yazma olmadan)
app.post('/api/logs/append', (req, res) => {
    try {
        const entry = req.body;
        if (!entry || typeof entry !== 'object') return res.status(400).json({ error: 'Gecersiz log' });
        const logEntry = {
            id: entry.id || (Date.now().toString(36) + Math.random().toString(36).slice(2,6)),
            tarih: entry.tarih || new Date().toLocaleString('tr-TR'),
            kullanici: entry.kullanici || 'sistem',
            modul: entry.modul || '',
            islem: entry.islem || '',
            detay: entry.detay || '',
        };
        store.insertMany('system_logs', [logEntry], { prepend: true });
        store.trim('system_logs', 1000);
        recordSystemLogActivity(logEntry);
        res.json({ success: true });
    } catch (err) { res.status(500).json({ error: err.message }); }
});

// Performans: Kontrol listesinden ID listesiyle kayit sil
app.post('/api/kontrol/delete-by-ids', (req, res) => {
    try {
        const { ids } = req.body || {};
        if (!Array.isArray(ids) || ids.length === 0) return res.status(400).json({ error: 'ids gerekli' });
        const idArr = ids.map(String);
        let deletedCount = 0;
        try { deletedCount = store.deleteMany('onl_kontrol_listesi', idArr); } catch (_) {}
        if (deletedCount === 0) {
            try {
                const list = store.getValue('onl_kontrol_listesi', []);
                if (Array.isArray(list)) {
                    const filtered = list.filter(k => !idSet.has(String(k.id ?? k.key)));
                    store.setValue('onl_kontrol_listesi', filtered);
                    deletedCount = list.length - filtered.length;
                }
            } catch (_) {}
        }
        res.json({ success: true, deletedCount });
    } catch (err) { res.status(500).json({ error: err.message }); }
});

app.post('/api/onl/scan-excel-folder', (req, res) => {
    try {
        const { folderPath } = req.body || {};
        if (!folderPath || typeof folderPath !== 'string') {
            return res.status(400).json({ error: 'Lütfen geçerli bir klasör veya ağ yolu belirtin.' });
        }

        const targetDir = folderPath.trim();
        if (!fs.existsSync(toWinLongPath(targetDir))) {
            return res.status(404).json({ error: 'Belirtilen klasör veya ağ yolu bulunamadı ya da erişim izni yok.' });
        }

        const stat = fs.statSync(toWinLongPath(targetDir));
        if (!stat.isDirectory()) {
            return res.status(400).json({ error: 'Belirtilen yol bir klasör değil.' });
        }

        const excelFiles = [];
        const MAX_FILES = 500;

        function scan(dir) {
            if (excelFiles.length >= MAX_FILES) return;
            try {
                const entries = fs.readdirSync(toWinLongPath(dir), { withFileTypes: true });
                for (const entry of entries) {
                    if (excelFiles.length >= MAX_FILES) break;
                    const full = path.join(dir, entry.name);
                    if (entry.isDirectory()) {
                        scan(full);
                    } else if (entry.isFile()) {
                        const ext = path.extname(entry.name).toLowerCase();
                        if ((ext === '.xlsx' || ext === '.xls') && !entry.name.startsWith('~$')) {
                            excelFiles.push({ name: entry.name, fullPath: full });
                        }
                    }
                }
            } catch (e) {
                // İzin verilmeyen alt klasörleri sessizce geç
            }
        }

        scan(toWinLongPath(targetDir));

        const filesData = [];
        for (const file of excelFiles) {
            try {
                const buf = fs.readFileSync(toWinLongPath(file.fullPath));
                filesData.push({
                    name: file.name,
                    fullPath: file.fullPath,
                    base64: buf.toString('base64'),
                    size: buf.length
                });
            } catch (err) {
                filesData.push({
                    name: file.name,
                    fullPath: file.fullPath,
                    error: err.message
                });
            }
        }

        res.json({
            success: true,
            folderPath: targetDir,
            totalFound: excelFiles.length,
            files: filesData
        });
    } catch (err) {
        res.status(500).json({ error: 'Klasör taranırken bir hata oluştu: ' + err.message });
    }
});

// Windows 260 karakter (MAX_PATH) sinirini asmak icin \\?\ (yerel) veya \\?\UNC\ (ag) on eki yardimcisi.
// path.resolve() kullanmiyoruz: UNC yollarinda (\\sunucu\paylasim) yanlis sonuc uretir.
const toWinLongPath = (p) => {
    try {
        if (process.platform !== 'win32') return p;
        const s = String(p).replace(/\//g, '\\');
        if (s.startsWith('\\\\?\\')) return s;           // Zaten on ekli
        if (s.startsWith('\\\\')) return '\\\\?\\UNC\\' + s.slice(2);  // UNC ag yolu
        if (/^[A-Za-z]:\\/.test(s)) return '\\\\?\\' + s;             // Yerel mutlak yol
        // Goreli ise mutlak yola cevir
        if (typeof path.toNamespacedPath === 'function') return path.toNamespacedPath(path.resolve(s));
        return s;
    } catch { return p; }
};

// ─── ONL: Ağ veya Yerel Klasörden Toplu PDF Tarama ───────────────────────
app.post('/api/onl/scan-pdf-folder', (req, res) => {
    try {
        const { folderPath, onlyEngellemePrefix = false, filterMode } = req.body || {};
        if (!folderPath || typeof folderPath !== 'string') {
            return res.status(400).json({ error: 'Lütfen geçerli bir klasör veya ağ yolu belirtin.' });
        }

        const effectiveMode = filterMode || (onlyEngellemePrefix ? 'prefix' : 'smart');

        const normalizeTrFileKey = (str) => String(str || '')
            .replace(/\.(pdf|udf)$/i, '')
            .normalize('NFD')
            .replace(/[\u0300-\u036f]/g, '')
            .toLowerCase()
            .replace(/ı/g, 'i')
            .replace(/ğ/g, 'g')
            .replace(/ü/g, 'u')
            .replace(/ş/g, 's')
            .replace(/ö/g, 'o')
            .replace(/ç/g, 'c')
            .replace(/[^a-z0-9]+/g, '_');

        const isEngellemeDecisionPdf = (fileName) => {
            const norm = normalizeTrFileKey(fileName);
            return norm.includes('internet_iceriginin_engellenmesi') ||
                norm.includes('iceriginin_engellenmesi') ||
                (norm.includes('internet') && norm.includes('engellenmesi'));
        };

        const isDefinitelyNonDecisionPdf = (fileName) => {
            const base = String(fileName || '').replace(/^.*[\\/]/, '');
            const norm = normalizeTrFileKey(base);
            if (
                norm.includes('karar') ||
                norm.includes('sulh_ceza') ||
                norm.includes('engellenme') ||
                norm.includes('degisik_is') ||
                norm.includes('mahkeme')
            ) {
                return false;
            }
            if (/^e[-_.]\d{4,}/i.test(base)) return true;
            const nonDecisionTokens = [
                'arastirma_rapor', 'arastirma_tutanag', 'sanal_devriye', 'acik_kaynak',
                'ekran_goruntu', 'ekran_alinti', 'ust_yazi', 'talep_yazisi',
                'fezleke', 'nufus_kayit', 'adli_sicil', 'btk_cevap', 'kimlik_tespit'
            ];
            return nonDecisionTokens.some(tok => norm.includes(tok));
        };

        const targetDir = folderPath.trim();
        const longTargetDir = toWinLongPath(targetDir);
        if (!fs.existsSync(longTargetDir)) {
            return res.status(404).json({ error: 'Belirtilen klasör veya ağ yolu bulunamadı ya da erişim izni yok.' });
        }

        const stat = fs.statSync(longTargetDir);
        if (!stat.isDirectory()) {
            return res.status(400).json({ error: 'Belirtilen yol bir klasör değil.' });
        }

        const pdfFiles = [];
        const folderStats = [];
        let skippedByPrefixCount = 0;
        const MAX_FILES = effectiveMode === 'all' ? 500 : 2000;

        function scan(dir, relFolder) {
            if (pdfFiles.length >= MAX_FILES) return;
            try {
                const entries = fs.readdirSync(toWinLongPath(dir), { withFileTypes: true });
                let totalPdfCount = 0;
                let candidatePdfCount = 0;
                let skippedNameCount = 0;
                let subDirCount = 0;

                for (const entry of entries) {
                    if (pdfFiles.length >= MAX_FILES) break;
                    const full = path.join(dir, entry.name);
                    if (entry.isDirectory()) {
                        if (!entry.name.endsWith('_files') && !entry.name.endsWith('_dosyalar')) {
                            subDirCount++;
                            const nextRel = relFolder ? `${relFolder}/${entry.name}` : entry.name;
                            scan(full, nextRel);
                        }
                    } else if (entry.isFile()) {
                        const ext = path.extname(entry.name).toLowerCase();
                        const validExt = (ext === '.pdf' || ext === '.udf');
                        if (validExt && !entry.name.startsWith('~$')) {
                            totalPdfCount++;
                            if (effectiveMode === 'prefix' && !isEngellemeDecisionPdf(entry.name)) {
                                skippedByPrefixCount++;
                                skippedNameCount++;
                                continue;
                            }
                            if (effectiveMode === 'smart' && isDefinitelyNonDecisionPdf(entry.name)) {
                                skippedByPrefixCount++;
                                skippedNameCount++;
                                continue;
                            }
                            candidatePdfCount++;
                            pdfFiles.push({
                                name: entry.name,
                                fullPath: full,
                                folderRel: relFolder || path.basename(targetDir)
                            });
                        }
                    }
                }

                // Yaprak klasörse veya doğrudan içinde PDF/alt-klasör durumu takip edilecekse kaydet
                if (subDirCount === 0 || totalPdfCount > 0) {
                    const cleanDisplayDir = String(dir).replace(/^\\\\\?\\UNC\\/, '\\\\').replace(/^\\\\\?\\/, '');
                    folderStats.push({
                        folderRel: relFolder || path.basename(targetDir) || targetDir,
                        fullPath: cleanDisplayDir,
                        totalPdfCount,
                        candidatePdfCount,
                        skippedNameCount,
                        hasSubDirs: subDirCount > 0
                    });
                }
            } catch (e) {
                // İzin verilmeyen alt klasörleri sessizce geç
            }
        }

        // Taramayı doğrudan toWinLongPath ile başlat (uzun UNC yolları dahil)
        scan(toWinLongPath(targetDir), '');

        const filesData = [];
        for (const file of pdfFiles) {
            try {
                const buf = fs.readFileSync(toWinLongPath(file.fullPath));
                filesData.push({
                    name: file.name,
                    fullPath: file.fullPath,
                    folderRel: file.folderRel,
                    base64: buf.toString('base64'),
                    size: buf.length
                });
            } catch (err) {
                filesData.push({
                    name: file.name,
                    fullPath: file.fullPath,
                    folderRel: file.folderRel,
                    error: err.message
                });
            }
        }

        res.json({
            success: true,
            folderPath: targetDir,
            totalFound: pdfFiles.length,
            skippedByPrefixCount,
            folderStats,
            files: filesData
        });
    } catch (err) {
        res.status(500).json({ error: 'Klasör taranırken bir hata oluştu: ' + err.message });
    }
});

// ─── ONL: Karar Bulunamayan / İlgili Klasörü Windows Gezgini'nde Aç ──────────
app.post('/api/onl/open-folder', (req, res) => {
    try {
        const { fullPath, relativePath, baseFolderPath } = req.body || {};
        const candidates = [];

        if (fullPath && typeof fullPath === 'string') {
            candidates.push(fullPath.trim());
        }
        if (relativePath && typeof relativePath === 'string') {
            const relClean = relativePath.replace(/\//g, '\\').replace(/^\\+/, '');
            if (baseFolderPath && typeof baseFolderPath === 'string') {
                const baseClean = baseFolderPath.trim().replace(/[\\/]+$/, '');
                const baseName = path.basename(baseClean);
                const firstSeg = relClean.split('\\')[0];
                if (firstSeg && firstSeg.toLowerCase() === baseName.toLowerCase()) {
                    const rest = relClean.slice(firstSeg.length).replace(/^\\+/, '');
                    candidates.push(rest ? path.join(baseClean, rest) : baseClean);
                }
                candidates.push(path.join(baseClean, relClean));
            }

            // Tarayıcı Klasör Seç / Sürükle-Bırak ile geldiyse yaygın kök dizinlerde ara
            const userHome = require('os').homedir();
            const roots = [
                path.join(userHome, 'Desktop'),
                path.join(userHome, 'OneDrive', 'Desktop'),
                path.join(userHome, 'Documents'),
                path.join(userHome, 'Downloads'),
                'D:\\',
                'C:\\',
                'E:\\',
            ];
            for (const r of roots) {
                candidates.push(path.join(r, relClean));
            }
        }

        let resolvedTarget = null;
        for (const cand of candidates) {
            if (!cand) continue;
            try {
                if (fs.existsSync(toWinLongPath(cand))) {
                    resolvedTarget = cand.replace(/^\\\\\?\\UNC\\/, '\\\\').replace(/^\\\\\?\\/, '');
                    break;
                }
            } catch {}
        }

        if (!resolvedTarget) {
            return res.status(404).json({
                error: 'Klasör yolu yerel diskte otomatik bulunamadı. Doğrudan Ağ/Klasör Yolu sekmesinden tararsanız tam yoluyla açılabilir.',
                tried: candidates.slice(0, 4)
            });
        }

        const { spawn } = require('child_process');
        const child = spawn('explorer.exe', [resolvedTarget], {
            detached: true,
            stdio: 'ignore'
        });
        child.unref();

        res.json({ success: true, openedPath: resolvedTarget });
    } catch (err) {
        res.status(500).json({ error: 'Klasör açılamadı: ' + err.message });
    }
});

// ─── ONL: Tarayıcı Sürükle-Bırak Sırasında 260 Karakter (MAX_PATH) Nedeniyle
// Okunamayan Klasörleri Sunucu Üzerinden (\\?\ Uzun Yol Desteğiyle) Kurtarma ───
app.post('/api/onl/recover-dropped-folders', (req, res) => {
    try {
        const { allFolderNames = [], missingFolderNames = [], networkHints = [] } = req.body || {};
        if (!Array.isArray(missingFolderNames) || missingFolderNames.length === 0) {
            return res.json({ success: true, recovered: [] });
        }

        const searchTargets = new Set(
            [...allFolderNames, ...missingFolderNames]
                .map(n => String(n || '').trim())
                .filter(Boolean)
        );

        const home = os.homedir();

        // ─── Ağ sürücülerini otomatik keşfet ───────────────────────────────────
        // 1. Bağlı ağ sürücülerini (Z:\, Y:\...) bul
        const networkDriveRoots = [];
        try {
            const { execSync } = require('child_process');
            // "net use" komutu bağlı paylaşımları listeler
            const netOut = execSync('net use', { encoding: 'utf8', timeout: 3000 });
            // Hem UNC hedef yolunu hem drive harfini çıkar
            const rows = netOut.split(/\r?\n/);
            for (const row of rows) {
                // OK   Z:   \\TKTSBR\arsiv  ...
                const m = row.match(/^(?:OK|Yok|Tamam|Kesiliyor)?\s+([A-Za-z]:)\s+(\\\\[^\s]+)/i);
                if (m) {
                    networkDriveRoots.push(m[1] + '\\');      // Z:\
                    networkDriveRoots.push(m[2]);               // \\TKTSBR\arsiv
                }
                // Harfsiz paylaşım: UNC yolu doğrudan
                const m2 = row.match(/(\\\\[^\s]+)/);
                if (m2 && !networkDriveRoots.includes(m2[1])) {
                    networkDriveRoots.push(m2[1]);
                }
            }
        } catch { /* net use çalışmadıysa yoksay */ }

        // 2. Frontend'den gelen doğrudan ağ yolu ipuçlarını ekle (networkHints)
        const hintPaths = Array.isArray(networkHints)
            ? networkHints.map(h => String(h || '').trim()).filter(Boolean)
            : [];
        for (const h of hintPaths) {
            if (!networkDriveRoots.includes(h)) networkDriveRoots.push(h);
            // Üst klasörünü de ekle (örn. \\TKTSBR\arsiv\ÖNLEME → \\TKTSBR\arsiv)
            const parent = path.dirname(h);
            if (parent && parent !== h && !networkDriveRoots.includes(parent)) {
                networkDriveRoots.push(parent);
            }
        }

        const candidateRoots = [
            ...networkDriveRoots,                           // Ağ sürücüleri ÖNCE
            path.join(home, 'Desktop'),
            path.join(home, 'Masaustu'),
            path.join(home, 'Documents'),
            path.join(home, 'Belgeler'),
            path.join(home, 'Downloads'),
            path.join(home, 'Indirilenler'),
            path.join(home, 'OneDrive', 'Desktop'),
            path.join(home, 'OneDrive', 'Documents'),
            path.resolve(__dirname, '..'),
            home,
            'C:\\',
            'D:\\',
            'E:\\',
            'F:\\',
            'Z:\\',
        ];

        const skipDirs = new Set([
            'node_modules', '.git', 'windows', 'program files', 'program files (x86)',
            'programdata', 'appdata', '$recycle.bin', 'system volume information',
            'recovery', 'perflogs', 'msocache', 'dist', 'build', '.gemini'
        ]);

        let foundParentDir = null;
        const visited = new Set();
        const startTime = Date.now();
        const MAX_SEARCH_MS = 8000;  // Ağ yolları için süreyi artırdık

        const queue = [];
        for (const root of candidateRoots) {
            try {
                // UNC yollar için path.resolve() kullanma — toWinLongPath doğrudan uygula
                const longRoot = toWinLongPath(root);
                const key = root.toLowerCase();
                if (!visited.has(key) && fs.existsSync(longRoot)) {
                    visited.add(key);
                    queue.push({ dir: root, depth: 0 });
                }
            } catch {
                // geç
            }
        }

        while (queue.length > 0 && !foundParentDir) {
            if (Date.now() - startTime > MAX_SEARCH_MS) break;
            const { dir, depth } = queue.shift();
            if (depth > 6) continue;

            try {
                const entries = fs.readdirSync(toWinLongPath(dir), { withFileTypes: true });
                const subDirs = [];
                let matchCount = 0;

                for (const entry of entries) {
                    if (entry.isDirectory()) {
                        if (searchTargets.has(entry.name)) {
                            matchCount++;
                        }
                        subDirs.push(entry.name);
                    }
                }

                if (matchCount > 0) {
                    foundParentDir = dir;
                    break;
                }

                if (depth < 6) {
                    for (const subName of subDirs) {
                        if (skipDirs.has(subName.toLowerCase()) || subName.startsWith('.')) continue;
                        const nextDir = path.join(dir, subName);
                        const key = nextDir.toLowerCase();
                        if (!visited.has(key)) {
                            visited.add(key);
                            queue.push({ dir: nextDir, depth: depth + 1 });
                        }
                    }
                }
            } catch {
                // Izin olmayan dizinleri atla
            }
        }

        if (!foundParentDir) {
            return res.json({ success: true, parentFound: false, recovered: [] });
        }

        const recovered = [];

        for (const folderName of missingFolderNames) {
            const folderFull = path.join(foundParentDir, folderName);
            const longFolder = toWinLongPath(folderFull);
            if (!fs.existsSync(longFolder)) {
                recovered.push({ folderName, status: 'not_found', files: [] });
                continue;
            }

            const foundPdfs = [];
            const foundDocx = [];
            const otherFiles = [];

            function scanMissingFolder(currentDir) {
                try {
                    const entries = fs.readdirSync(toWinLongPath(currentDir), { withFileTypes: true });
                    for (const entry of entries) {
                        const full = path.join(currentDir, entry.name);
                        if (entry.isDirectory()) {
                            if (!entry.name.endsWith('_files') && !entry.name.endsWith('_dosyalar')) {
                                scanMissingFolder(full);
                            }
                        } else if (entry.isFile()) {
                            if (entry.name.startsWith('~$') || entry.name === 'Thumbs.db' || entry.name === 'desktop.ini') {
                                continue;
                            }
                            const ext = path.extname(entry.name).toLowerCase();
                            if (ext === '.pdf') {
                                foundPdfs.push({ name: entry.name, fullPath: full });
                            } else if (ext === '.docx' || ext === '.udf') {
                                foundDocx.push({ name: entry.name, fullPath: full, ext });
                            } else {
                                otherFiles.push(entry.name);
                            }
                        }
                    }
                } catch {
                    // gec
                }
            }

            scanMissingFolder(folderFull);

            if (foundPdfs.length > 0) {
                const fileItems = [];
                for (const pf of foundPdfs) {
                    try {
                        const buf = fs.readFileSync(toWinLongPath(pf.fullPath));
                        fileItems.push({
                            name: pf.name,
                            type: 'pdf',
                            base64: buf.toString('base64')
                        });
                    } catch {
                        // okunamadi
                    }
                }
                recovered.push({
                    folderName,
                    status: fileItems.length > 0 ? 'pdf_recovered' : 'read_error',
                    files: fileItems,
                    otherFiles
                });
            } else if (foundDocx.length > 0) {
                const fileItems = [];
                for (const df of foundDocx) {
                    try {
                        const buf = fs.readFileSync(toWinLongPath(df.fullPath));
                        fileItems.push({
                            name: df.name,
                            type: df.ext === '.udf' ? 'udf' : 'docx',
                            base64: buf.toString('base64')
                        });
                    } catch {
                        // okunamadi
                    }
                }
                recovered.push({
                    folderName,
                    status: fileItems.length > 0 ? 'docx_recovered' : 'read_error',
                    files: fileItems,
                    otherFiles
                });
            } else {
                recovered.push({
                    folderName,
                    status: 'no_report_in_folder',
                    files: [],
                    otherFiles
                });
            }
        }

        res.json({
            success: true,
            parentFound: true,
            parentDir: foundParentDir,
            recovered
        });
    } catch (err) {
        res.status(500).json({ error: err.message });
    }
});

// ─── Büro bazlı ayrı veritabanları (S3 → S3/data/s3-veritabani) ──────────
const bureauDb = require('./backend/bureauDb');
app.use('/api/bureau-db', bureauDb.router());
bureauDb.s3EskiUcNoktalar(app);

// S3: NCMEC Yerel Klasor Tarama (Toplu PDF Okuma — Ön Eleme Destekli)
function serverDosyaAdiRaporNoMu(fileName) {
    const clean = String(fileName || '').replace(/\.pdf$/i, '').trim();
    if (!clean || /^[eE][-._]\d{6,}/.test(clean)) return false;
    const m = clean.match(/^(?:\d{1,4}\s*[-_]\s*)?(?:(?:ncmec|cybertipline|tipline|cyber[_\s-]*tip|ct|report|rapor)[_\s-#]*)?(\d{7,12})(?:[_\s-]*(?:ncmec|cybertipline|report))?(?:\s*(?:\(\d+\)|\[\d+\]|[-_]\s*\d+|copy|kopya))?$/i);
    if (!m) return false;
    const num = m[1];
    // YYYYMMDD tarih formatındaki 8 haneli sayılar NCMEC rapor numarası değildir
    if (/^(?:19|20)\d{2}(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01])$/.test(num)) return false;
    return true;
}

function serverAcikcaNcmecDisiDosyaAdiMi(fileName) {
    const clean = String(fileName || '').replace(/\.pdf$/i, '').trim();
    if (!clean) return true;
    if (serverDosyaAdiRaporNoMu(fileName)) return false;
    // EBYS resmi paket dosya adları (Örn: E-12345678-... veya E.2025062317310293716)
    if (/^[eE][-._]\d{6,}/.test(clean)) return true;
    return /(?:ust[_\s-]*yazi|üstyazı|ustyazi|talimat|fezleke|ifade|tutanak|tutanağı|tutanagi|müzekkere|muzekkere|savcılık|savcilik|başsavcılık|bassavcilik|mahkeme|hakimlik|hakimliği|hakimligi|sulh[_\s-]*ceza|arama[_\s-]*karar|elkoyma|el[_\s-]*koyma|iddianame|yetkisizlik|görevsizlik|gorevsizlik|nufus|nüfus|mernis|kimlik[_\s-]*tespit|adli[_\s-]*sicil|sabika|sabıka|tebligat|bilirkişi|bilirkisi|acik[_\s-]*kaynak|açık[_\s-]*kaynak|arastirma|araştırma|analiz|ceviri|çeviri|turkce|türkçe|ip[_\s-]*talep|abone|cgnat|hts|btk|uyap|ebys|belgenet|ekran[_\s-]*goruntu|ekran[_\s-]*görüntü|screenshot|dilekce|dilekçe|cimer|s[_\s-]*formu)/i.test(clean);
}

app.post('/api/s3/scan-ncmec-folder', (req, res) => {
    try {
        let folderPath = req.body?.folderPath;
        const metaOnly = Boolean(req.body?.metaOnly);
        const onlyReportNamed = Boolean(req.body?.onlyReportNamed);
        if (!folderPath || typeof folderPath !== 'string' || !folderPath.trim()) {
            folderPath = 'C:\\Users\\331533\\Desktop\\NC';
        }
        folderPath = path.resolve(folderPath.trim());
        if (path.parse(folderPath).root === folderPath) {
            return res.status(400).json({ error: 'Sürücü kök dizini taranamaz; lütfen bir alt klasör belirtin.' });
        }
        if (!fs.existsSync(folderPath) || !fs.statSync(folderPath).isDirectory()) {
            return res.status(404).json({ error: 'Belirtilen klasor bulunamadi: ' + folderPath });
        }
        const pdfFiles = [];
        let totalPdfCount = 0;
        let preFilteredCount = 0;
        const preFilteredFiles = [];
        function walk(dir) {
            let list = [];
            try { list = fs.readdirSync(dir, { withFileTypes: true }); } catch (_) { return; }
            for (const item of list) {
                const fullPath = path.join(dir, item.name);
                if (item.isDirectory()) {
                    walk(fullPath);
                } else if (item.isFile() && item.name.toLowerCase().endsWith('.pdf') && !item.name.startsWith('~$')) {
                    totalPdfCount++;
                    const rel = path.relative(folderPath, fullPath).replace(/\\/g, '/');
                    const skipByReportNameMode = onlyReportNamed && !serverDosyaAdiRaporNoMu(item.name);
                    const skipByNonNcmecName = serverAcikcaNcmecDisiDosyaAdiMi(item.name);
                    if (skipByReportNameMode || skipByNonNcmecName) {
                        preFilteredCount++;
                        if (preFilteredFiles.length < 100) preFilteredFiles.push(rel);
                        continue;
                    }
                    try {
                        const s = fs.statSync(fullPath);
                        pdfFiles.push({ name: item.name, fullPath, relativePath: rel, size: s.size });
                    } catch (_) {}
                }
            }
        }
        walk(folderPath);
        const results = pdfFiles.map(f => {
            const rel = f.relativePath || path.relative(folderPath, f.fullPath).replace(/\\/g, '/');
            if (metaOnly) {
                return {
                    name: f.name,
                    path: f.fullPath,
                    relativePath: rel,
                    size: f.size
                };
            }
            const buf = fs.readFileSync(f.fullPath);
            return {
                name: f.name,
                path: f.fullPath,
                relativePath: rel,
                size: f.size,
                base64: buf.toString('base64')
            };
        });
        res.json({
            success: true,
            folder: folderPath,
            totalPdfCount,
            preFilteredCount,
            preFilteredFiles,
            count: results.length,
            files: results
        });
    } catch (err) {
        console.error('scan-ncmec-folder hatasi:', err);
        res.status(500).json({ error: err.message });
    }
});

// S3: NCMEC Düzenleme (PDF'in bir üst klasörünü "<sıra>-<RaporNo> <ADRES>" olarak yeniden adlandırma + geri alma)
require('./backend/routes/ncmecDuzenleme')(app);
// S3: İnceleme ve Analiz Raporlama (Telefon ekranı & Telegram sohbet OCR + yerel AI düzeltme)
require('./backend/routes/s3IncelemeAnaliz')(app);

// ─── Veritabanı Yönetimi, Yedekleme ve Bütünlük Denetimi (dbRoutes & dbMaintenance) ───
const dbMaintenance = require('./backend/services/dbMaintenance');
const dbRoutes = require('./backend/routes/dbRoutes');
app.use(dbRoutes({
    store,
    abStore,
    abBackupDir,
    aiStore,
    aiBackupDir,
    bureauDb,
    dbMaintenance,
    backupDir,
    addChangeLog,
    defaultDb,
    onlThumbDir,
    onlPreviewDir,
    stampNow,
    listBackups
}));
dbMaintenance.startScheduledMaintenance(store, bureauDb, abStore, aiStore);

// ─── Koleksiyon: Tüm Kayıtlar ────────────────────────────────────────────
app.get('/api/collection/:key', (req, res) => {
    const targetStore = storeFor(req.params.key);
    if (!targetStore.isArrayColl(req.params.key)) return res.status(404).json({ error: 'Koleksiyon bulunamadı' });
    sendCachedDbKey(req, res, req.params.key, []);
});

// ─── Koleksiyon: Tek Kayıt Getir ─────────────────────────────────────────
app.get('/api/collection/:key/:id', (req, res) => {
    try {
        const item = storeFor(req.params.key).getOne(req.params.key, req.params.id);
        if (!item) return res.status(404).json({ error: 'Kayıt bulunamadı' });
        res.json(item);
    } catch (err) {
        res.status(500).json({ error: err.message });
    }
});

// ─── Koleksiyon: Tek Kayıt Güncelle (yalnızca o satır yazılır) ───────────
app.put('/api/collection/:key/:id', (req, res) => {
    try {
        const { key, id } = req.params;
        const targetStore = storeFor(key);
        let { data, kullanici } = req.body;
        if (!targetStore.isArrayColl(key)) return res.status(400).json({ error: 'Bu koleksiyon bir dizi değil' });

        // users koleksiyonu için password_confirm temizle
        if (key === 'users' && data && data.password_confirm !== undefined) {
            const { password_confirm, ...cleanData } = data;
            data = cleanData;
        }

        const item = targetStore.updateOne(key, id, data || {});
        if (!item) return res.status(404).json({ error: 'Kayıt bulunamadı' });
        addChangeLog({ koleksiyon: key, islem: 'Güncelleme', detay: `ID: ${id} güncellendi`, kullanici });
        res.json({ success: true, item });
    } catch (err) {
        res.status(500).json({ error: err.message });
    }
});

// ─── Koleksiyon: Kayıt Sil ───────────────────────────────────────────────
app.delete('/api/collection/:key/:id', (req, res) => {
    try {
        const { key, id } = req.params;
        const targetStore = storeFor(key);
        const { kullanici } = req.body || {};
        if (!targetStore.isArrayColl(key)) return res.status(400).json({ error: 'Bu koleksiyon bir dizi değil' });

        let deletedResenRecord = null;
        if (key === 'onl_resen_data') {
            deletedResenRecord = store.getOne(key, id);
        }

        if (targetStore.deleteMany(key, [id]) === 0) return res.status(404).json({ error: 'Kayıt bulunamadı' });

        if (deletedResenRecord) {
            cleanLinkedRecordsOnResenDelete(deletedResenRecord, kullanici);
        }

        addChangeLog({ koleksiyon: key, islem: 'Silme', detay: `ID: ${id} silindi`, kullanici });
        res.json({ success: true });
    } catch (err) {
        res.status(500).json({ error: err.message });
    }
});

// ─── Koleksiyon: Yeni Kayıt ──────────────────────────────────────────────
app.post('/api/collection/:key', (req, res) => {
    try {
        const { key } = req.params;
        const targetStore = storeFor(key);
        let { data, kullanici } = req.body;
        data = data || {};

        // users koleksiyonu için password_confirm temizle
        if (key === 'users' && data.password_confirm !== undefined) {
            const { password_confirm, ...cleanData } = data;
            data = cleanData;
        }

        // users için otomatik id/key ata
        if (key === 'users' && (!data.id || !data.key)) {
            const users = store.getArray('users');
            const maxId = users.length > 0 ? Math.max(...users.map(u => Number(u.id) || 0)) : 0;
            data = { ...data, id: maxId + 1, key: maxId + 1 };
        }

        const newItem = damgalaEkleyen(key, { ...data, id: data.id || Date.now().toString() }, kullanici);
        const prepend = req.body && req.body.prepend !== undefined ? !!req.body.prepend : true;
        targetStore.insertMany(key, [newItem], { prepend });
        addChangeLog({ koleksiyon: key, islem: 'Ekleme', detay: `Yeni kayıt eklendi`, kullanici });
        if (key === 'system_logs') recordSystemLogActivity(newItem);
        res.json({ success: true, item: newItem });
    } catch (err) {
        res.status(500).json({ error: err.message });
    }
});

// ─── Koleksiyon: Toplu Ekleme (atomik; prepend=true -> listenin başına) ──
app.post('/api/collection/:key/bulk', (req, res) => {
    try {
        const { key } = req.params;
        const targetStore = storeFor(key);
        const { items, prepend = true, kullanici } = req.body || {};
        if (!Array.isArray(items)) return res.status(400).json({ error: 'items dizisi gerekli' });
        const inserted = targetStore.insertMany(key, items.map(it => damgalaEkleyen(key, it, kullanici)), { prepend: prepend !== false });
        if (key !== 'system_logs') {
            addChangeLog({ koleksiyon: key, islem: 'Toplu Ekleme', detay: `${inserted} kayıt eklendi`, kullanici });
        } else {
            store.trim('system_logs', 1500);
            items.forEach(recordSystemLogActivity);
        }
        res.json({ success: true, inserted, total: targetStore.count(key) });
    } catch (err) {
        res.status(500).json({ error: err.message });
    }
});

// ─── Koleksiyon: Toplu Silme (kimlik listesiyle) ─────────────────────────
app.post('/api/collection/:key/bulk-delete', (req, res) => {
    try {
        const { key } = req.params;
        const targetStore = storeFor(key);
        const { ids, kullanici, returning } = req.body || {};
        if (!Array.isArray(ids)) return res.status(400).json({ error: 'ids dizisi gerekli' });

        let deletedResenRecords = [];
        if (key === 'onl_resen_data') {
            const allResen = store.getArray('onl_resen_data');
            const idSet = new Set(ids.map(String));
            deletedResenRecords = allResen.filter(r => idSet.has(String(r.id)) || (r.key && idSet.has(String(r.key))));
        }

        // Silmeden önce istenen alanları (örn. _pdf_url, kontrol_id) yakala
        const info = Array.isArray(returning) ? targetStore.getFields(key, ids, returning) : undefined;
        const deleted = targetStore.deleteMany(key, ids);

        if (deletedResenRecords.length > 0) {
            for (const r of deletedResenRecords) {
                cleanLinkedRecordsOnResenDelete(r, kullanici);
            }
        }

        addChangeLog({ koleksiyon: key, islem: 'Toplu Silme', detay: `${deleted} kayıt silindi`, kullanici });
        res.json({ success: true, deleted, total: targetStore.count(key), info });
    } catch (err) {
        res.status(500).json({ error: err.message });
    }
});

// ─── ONL: Suç konusu adı değişince eski kayıtlarda da güncelle ───────────
// body: { eski, yeni, kullanici } -> { success, updated: { koleksiyon: adet }, total }
app.post('/api/onl/suc-konusu-guncelle', (req, res) => {
    try {
        const { eski, yeni, kullanici } = req.body || {};
        if (typeof eski !== 'string' || typeof yeni !== 'string' || !eski.trim() || !yeni.trim()) {
            return res.status(400).json({ error: 'eski ve yeni suç konusu gerekli' });
        }
        const colls = ['onl_resen_data', 'onl_istihbarat_data', 'onl_evrak_data', 'onl_erisim_engelleme'];
        const updated = {};
        let total = 0;
        for (const c of colls) {
            updated[c] = store.renameFieldValue(c, 'suc_konusu', eski, yeni.trim());
            total += updated[c];
        }
        if (total > 0) {
            addChangeLog({ koleksiyon: 'onl_suc_konulari', islem: 'Güncelleme', detay: `"${eski}" -> "${yeni.trim()}" (${total} kayıt)`, kullanici });
        }
        res.json({ success: true, updated, total });
    } catch (err) {
        res.status(500).json({ error: err.message });
    }
});

// ─── ONL: Suç konusu kullanım sayıları ───────────────────────────────────
// -> { total: { suç: adet }, byColl: { koleksiyon: { suç: adet } } }
app.get('/api/onl/suc-konusu-kullanim', (req, res) => {
    try {
        const colls = ['onl_resen_data', 'onl_istihbarat_data', 'onl_evrak_data', 'onl_erisim_engelleme'];
        const total = {};
        const byColl = {};
        for (const c of colls) {
            byColl[c] = store.valueCounts(c, 'suc_konusu');
            for (const [k, n] of Object.entries(byColl[c])) total[k] = (total[k] || 0) + n;
        }
        res.json({ total, byColl });
    } catch (err) {
        res.status(500).json({ error: err.message });
    }
});

// ─── Koleksiyon: Mükerrer Kontrolü ───────────────────────────────────────
// body: { fields: { kullanici: ['a','b'], tc_kimlik: ['123'] } } -> { kullanici: ['a'], tc_kimlik: [] }
// (veritabanında zaten kayıtlı olan değerler; karşılaştırma küçük harf + kırpılmış)
app.post('/api/collection/:key/exists', (req, res) => {
    try {
        const { key } = req.params;
        const fields = (req.body && req.body.fields) || {};
        const out = {};
        for (const [field, values] of Object.entries(fields)) {
            const set = store.existingValues(key, field);
            out[field] = (Array.isArray(values) ? values : []).filter(v => set.has(String(v).toLowerCase().trim()));
        }
        res.json(out);
    } catch (err) {
        res.status(500).json({ error: err.message });
    }
});

// ─── Koleksiyon Temizle ───────────────────────────────────────────────────
app.delete('/api/collection/:key', (req, res) => {
    try {
        const { key } = req.params;
        const { kullanici } = req.body || {};
        if (!store.isArrayColl(key)) return res.status(400).json({ error: 'Bu koleksiyon bir dizi değil' });
        const count = store.clearColl(key);
        addChangeLog({ koleksiyon: key, islem: 'Temizleme', detay: `${count} kayıt silindi`, kullanici });
        res.json({ success: true, deletedCount: count });
    } catch (err) {
        res.status(500).json({ error: err.message });
    }
});

// ─── Yerel Sistem (Ollama / Local LLM) Servisi ────────────────────────
const aiRoutes = require('./backend/routes/aiRoutes');
app.use(aiRoutes({ store }));
if (typeof aiRoutes.ensureOllamaReady === 'function') {
    aiRoutes.ensureOllamaReady(4000).catch(() => {});
} else if (typeof aiRoutes.tryStartOllama === 'function') {
    aiRoutes.tryStartOllama();
}

// ─── Değişiklik Günlüğü ──────────────────────────────────────────────────
app.get('/api/db/changelog', (req, res) => {
    res.json(store.getArray('db_change_log'));
});

// ─── Değişiklikleri İndir (Patch) ──────────────────────────────────────
app.get('/api/system/export-changes', (req, res) => {
    try {
        const fileName = `veritabani_yedek_${Date.now()}.json`;
        res.setHeader('Content-disposition', `attachment; filename=${fileName}`);
        res.setHeader('Content-type', 'application/json');
        res.send(JSON.stringify(store.exportAll(), null, 2));
    } catch (err) {
        res.status(500).json({ error: err.message });
    }
});
// ─── Tam Uygulamayı İndir (Zip) ───────────────────────────────────────
app.get('/api/system/export-app', (req, res) => {
    try {
        let { version, nodb } = req.query;
        if (!version) {
            const versionFile = path.join(__dirname, 'version.txt');
            if (fs.existsSync(versionFile)) {
                try { version = fs.readFileSync(versionFile, 'utf8').trim(); } catch (_) {}
            }
        }
        if (version) {
            store.setValue('app_version', version);
            addChangeLog({ koleksiyon: 'SİSTEM', islem: 'Versiyon Güncelleme', detay: `Sistem ${version} versiyonuna yükseltildi`, kullanici: 'admin' });
            
            // Güncelleme paketinin içine versiyon bilgisini gömmek için version.txt oluştur
            fs.writeFileSync(path.join(__dirname, 'version.txt'), version, 'utf8');
        }
        
        const { execSync } = require('child_process');
        const fileName = nodb === 'true'
            ? `uygulama_guncelleme_${Date.now()}.zip`
            : `tam_yedek_${Date.now()}.zip`;
        const filePath = path.join(__dirname, fileName);
        
        // Ortak hariç tutulacak klasör ve geçici dosyalar (büyük yerel dil modelleri ve geçici dosyalar dahil edilmez)
        const excludes = [
            'frontend/node_modules',
            'frontend/.vite',
            'backend/node_modules',
            'backend/backups',
            '*.zip',
            '*.rar',
            '~$*',
            'uploaded_update.zip',
            'server.log',
            'debug_server.log',
            'ollama_s3.log',
            'update-error.log',
            'S3/node_modules',
            'S3/models',
            'S3/ollama',
            'S3/.ollama',
            'S3/ollama_models',
            '.git',
            './scratch_*',
            './check_db.js',
            './test_*',
            '.ollama',
            './ollama',
            'ollama_models',
        ];

        if (nodb === 'true') {
            // DB HARİÇ güncelleme paketi:
            // Sadece kod güncellemeleri için; hedef sistemde zaten node_modules, SSL sertifikası ve veritabanı var
            excludes.push('node_modules');
            excludes.push('backend/db.json');
            excludes.push('backend/db.json.migrated-*');
            excludes.push('backend/sube.sqlite');
            excludes.push('backend/sube.sqlite-wal');
            excludes.push('backend/sube.sqlite-shm');
            excludes.push('backend/uploads');
            excludes.push('backend/cert.pem');
            excludes.push('backend/key.pem');
            excludes.push('S3/data');
            excludes.push('./data');
            excludes.push('./adliisl');
        } else {
            // TAM YEDEK (Uygulama + DB):
            // Başka bilgisayara doğrudan taşınabilir, offline çalışan tam paket!
            // Kök dizindeki node_modules dahil edilir, böylece tıklandığı anda çalışır.
            // WAL günlüğünü ana SQLite dosyasına işle:
            store.checkpoint();
            try { if (abStore && abStore.checkpoint) abStore.checkpoint(); } catch (_) {}
            try { if (aiStore && aiStore.checkpoint) aiStore.checkpoint(); } catch (_) {}
            try { if (bureauDb && bureauDb.checkpoint) bureauDb.checkpoint('s3'); } catch (_) {}
        }

        const excludeArgs = excludes.map(e => `--exclude="${e}"`).join(' ');
        const tarCmd = `tar -a -c ${excludeArgs} -f "${fileName}" .`;
        execSync(tarCmd, { cwd: __dirname });
        
        res.download(filePath, fileName, (err) => {
            if (!err) {
                try { fs.unlinkSync(filePath); } catch (e) {}
            } else {
                console.error('İndirme hatası:', err);
            }
        });
    } catch (err) {
        console.error('export-app hatası:', err);
        res.status(500).json({ error: err.message });
    }
});

// ─── Versiyon Güncelleme ───────────────────────────────────────────────
const SERVER_BOOT_ID = Date.now().toString(36) + '_' + process.pid;

app.get('/api/system/version', (req, res) => {
    let ver = store.getValue('app_version');
    const versionFile = path.join(__dirname, 'version.txt');
    if (fs.existsSync(versionFile)) {
        try {
            const fileVer = fs.readFileSync(versionFile, 'utf8').trim();
            if (fileVer && fileVer !== ver) {
                ver = fileVer;
                store.setValue('app_version', ver);
            }
        } catch (_) {}
    }
    res.setHeader('Cache-Control', 'no-store, no-cache, must-revalidate');
    res.json({ version: ver || 'v12.00', bootId: SERVER_BOOT_ID });
});

app.post('/api/system/update', (req, res) => {
    try {
        const { version, kullanici } = req.body;
        // Otomatik ön yedek al
        store.backupTo(path.join(backupDir, `pre_update_${stampNow()}.sqlite`));
        // Versiyonu güncelle
        store.setValue('app_version', version);
        addChangeLog({ koleksiyon: 'SİSTEM', islem: 'Versiyon Güncelleme', detay: `Sistem ${version} versiyonuna yükseltildi`, kullanici });
        res.json({ success: true, version });
    } catch (err) {
        res.status(500).json({ error: err.message });
    }
});

// ─── Tam Uygulama Güncelleme (Zip Yükleme - Disk Tabanlı, Bellek Şişirmez) ────
const updateUpload = multer({
    storage: multer.diskStorage({
        destination: (req, file, cb) => cb(null, __dirname),
        filename: (req, file, cb) => cb(null, 'uploaded_update.zip')
    }),
    limits: { fileSize: 4 * 1024 * 1024 * 1024 }
});

app.post('/api/system/update-app', (req, res, next) => {
    updateUpload.single('file')(req, res, (err) => {
        if (err) {
            return res.status(400).json({ error: 'Güncelleme paketi yüklenemedi: ' + err.message });
        }
        next();
    });
}, (req, res) => {
    const zipPath = path.join(__dirname, 'uploaded_update.zip');
    try {
        const { content, kullanici, version } = req.body || {};
        const { execSync, spawn } = require('child_process');

        if (req.file && req.file.path && fs.existsSync(req.file.path)) {
            // DiskStorage doğrudan uploaded_update.zip olarak kaydetti
        } else if (req.file && req.file.buffer) {
            fs.writeFileSync(zipPath, req.file.buffer);
        } else if (content && typeof content === 'string' && content.startsWith('data:')) {
            const base64Data = content.split(',')[1];
            fs.writeFileSync(zipPath, Buffer.from(base64Data, 'base64'));
        } else {
            throw new Error("Geçersiz dosya formatı veya dosya yüklenmedi.");
        }

        // Güvenlik: Güncelleme uygulanmadan önce mevcut SQLite veritabanlarının anlık yedeğini al
        try {
            store.backupTo(path.join(backupDir, `pre_update_${stampNow()}.sqlite`));
            if (abStore && abBackupDir) {
                abStore.backupTo(path.join(abBackupDir, `pre_update_${stampNow()}.sqlite`));
            }
            if (aiStore && aiBackupDir) {
                aiStore.backupTo(path.join(aiBackupDir, `pre_update_${stampNow()}.sqlite`));
            }
        } catch (_) {}

        // Paket içinde yeni frontend derlemesi varsa eski assets kalıntılarını temizle
        try {
            const entriesOut = execSync('tar -tf uploaded_update.zip', { cwd: __dirname, encoding: 'utf8', maxBuffer: 32 * 1024 * 1024 });
            if (entriesOut.includes('frontend/dist/index.html')) {
                const oldAssetsDir = path.join(__dirname, 'frontend', 'dist', 'assets');
                if (fs.existsSync(oldAssetsDir)) {
                    fs.rmSync(oldAssetsDir, { recursive: true, force: true });
                }
            }
        } catch (_) {}

        // Açık Python OCR işçisi varsa dosya kilidi bırakması için kapat
        try {
            require('./backend/services/telegramChatOcr').shutdownModernOcrBridge();
        } catch (_) {}

        // Zip'i kök dizine çıkart (üzerine yaz)
        execSync('tar -xf uploaded_update.zip', { cwd: __dirname, maxBuffer: 64 * 1024 * 1024 });

        try { staticGzipCache.clear(); } catch (_) {}
        try { fs.unlinkSync(zipPath); } catch (_) {}

        // Db version log
        let appVersion = store.getValue('app_version');
        if (version) appVersion = version;

        // Eğer zip içinden version.txt çıktıysa, versiyonu buradan al
        const versionFile = path.join(__dirname, 'version.txt');
        if (fs.existsSync(versionFile)) {
            const extractedVersion = fs.readFileSync(versionFile, 'utf8').trim();
            if (extractedVersion) appVersion = extractedVersion;
        }

        if (appVersion) store.setValue('app_version', appVersion);
        addChangeLog({ koleksiyon: 'SİSTEM', islem: 'Uygulama Güncelleme', detay: `Uygulama güncelleme paketi yüklendi (${appVersion || ''})`, kullanici });

        // Güncelleme uygulandıktan sonra hemen Resen <-> İstihbarat/Evrak bağlarını senkronize et
        try {
            syncAllLinkedResenRecords();
        } catch (_) {}

        // Taşınabilir Python OCR ortamını %LOCALAPPDATA%\Python altına arka planda kur
        try {
            require('./backend/services/telegramChatOcr').ensureLocalPythonOcr();
        } catch (_) {}

        res.json({ success: true, version: appVersion, previousBootId: SERVER_BOOT_ID });

        // Güvenlik bekçisi: baslat.bat döngüsü dışında başlatılmışsa dahi sunucunun 6.5 sn içinde ayağa kalkmasını garanti et
        try {
            const portNum = Number(process.env.PORT) || 8060;
            const watchdogCode = `
                const net = require('net');
                const { spawn } = require('child_process');
                setTimeout(() => {
                    const s = net.createConnection({ port: ${portNum}, host: '127.0.0.1' });
                    s.on('connect', () => { s.destroy(); process.exit(0); });
                    s.on('error', () => {
                        const p = spawn(process.execPath, ['--disable-warning=ExperimentalWarning', 'server.js'], {
                            cwd: ${JSON.stringify(__dirname)},
                            detached: true,
                            stdio: 'ignore',
                            windowsHide: true
                        });
                        p.unref();
                        process.exit(0);
                    });
                }, 6500);
            `;
            const wd = spawn(process.execPath, ['-e', watchdogCode], {
                cwd: __dirname,
                detached: true,
                stdio: 'ignore',
                windowsHide: true
            });
            wd.unref();
        } catch (_) {}

        // Yeniden başlatma tetikle (baslat.bat döngüsü devreye girecek)
        setTimeout(() => {
            process.exit(0);
        }, 1200);
    } catch (err) {
        console.error('update-app hatası:', err);
        try { fs.unlinkSync(zipPath); } catch(_) {}
        try { fs.writeFileSync('update-error.log', err.stack || err.message); } catch(_) {}
        res.status(500).json({ error: err.message });
    }
});
// --- OCR API YENİ ---
app.post('/api/debug-ocr', express.text({ limit: '50mb' }), (req, res) => {
  fs.writeFileSync('debug_ocr_output.txt', req.body || '');
  res.json({ success: true });
});

app.post('/api/ocr', upload.single('pdf'), async (req, res) => {
    if (!req.file) {
        return res.status(400).json({ error: 'Lütfen bir PDF dosyası yükleyin.' });
    }
    
    try {
        console.log(`[OCR] Gelen dosya boyutu: ${req.file.size} bytes`);
        const text = await processPdfOcr(req.file.buffer, (msg) => {
            console.log(`[OCR İlerleme] ${msg}`);
        });
        
        console.log(`[OCR] Tamamlandı. Metin uzunluğu: ${text.length}`);
        res.json({ success: true, text });
    } catch (error) {
        console.error('[OCR Hatası]', error);
        res.status(500).json({ error: 'OCR İşlemi Başarısız: ' + error.message });
    }
});

// --- ONL RESEN PDF ARŞİVİ (Sıkıştırılmış Çok Sayfalı PDF Saklama) ---
const onlResenPdfDir = path.join(__dirname, 'backend', 'uploads', 'onl_resen_pdfs');
if (!fs.existsSync(onlResenPdfDir)) {
    fs.mkdirSync(onlResenPdfDir, { recursive: true });
}

app.post('/api/onl/upload-pdf', upload.single('pdf'), (req, res) => {
    if (!req.file) {
        return res.status(400).json({ error: 'PDF dosyası bulunamadı.' });
    }
    try {
        const raporNoRaw = String(req.body?.raporNo || req.file.originalname || 'rapor')
            .replace(/\.pdf$/i, '')
            .replace(/[^a-zA-Z0-9_\-ğüşıöçĞÜŞİÖÇ]/g, '_')
            .slice(0, 60);
        const uniqueSuffix = `${Date.now()}_${Math.random().toString(36).slice(2, 7)}`;
        const filename = `${raporNoRaw || 'rapor'}_${uniqueSuffix}.pdf`;
        const targetPath = path.join(onlResenPdfDir, filename);

        fs.writeFileSync(targetPath, req.file.buffer);
        res.json({
            success: true,
            filename,
            pdfUrl: `/api/onl/pdf/${encodeURIComponent(filename)}`,
            size: req.file.size,
        });
    } catch (err) {
        console.error('[ONL PDF Yükleme Hatası]', err);
        res.status(500).json({ error: 'PDF kaydedilemedi: ' + err.message });
    }
});

app.get('/api/onl/pdf/:filename', (req, res) => {
    try {
        const safeName = path.basename(decodeURIComponent(req.params.filename || ''));
        const filePath = path.join(onlResenPdfDir, safeName);
        if (!fs.existsSync(filePath)) {
            return res.status(404).json({ error: 'PDF dosyası bulunamadı.' });
        }
        res.setHeader('Content-Type', 'application/pdf');
        res.setHeader('Content-Disposition', `inline; filename="${encodeURIComponent(safeName)}"`);
        res.sendFile(filePath);
    } catch (err) {
        res.status(500).json({ error: err.message });
    }
});

app.delete('/api/onl/pdf/:filename', (req, res) => {
    try {
        const safeName = path.basename(decodeURIComponent(req.params.filename || ''));
        const filePath = path.join(onlResenPdfDir, safeName);
        if (fs.existsSync(filePath)) {
            fs.unlinkSync(filePath);
        }
        res.json({ success: true });
    } catch (err) {
        res.status(500).json({ error: err.message });
    }
});

// --- S3 NCMEC PDF & THUMBNAIL ARŞİVİ (Kalıcı Evrak & Optimize Kapak Önizleme Saklama) ---
const s3NcmecPdfDir = path.join(__dirname, 'backend', 'uploads', 's3_ncmec_pdfs');
if (!fs.existsSync(s3NcmecPdfDir)) {
    fs.mkdirSync(s3NcmecPdfDir, { recursive: true });
}

const s3NcmecThumbDir = path.join(__dirname, 'backend', 'uploads', 's3_ncmec_thumbs');
if (!fs.existsSync(s3NcmecThumbDir)) {
    fs.mkdirSync(s3NcmecThumbDir, { recursive: true });
}

app.post('/api/s3/upload-ncmec-pdf', upload.single('pdf'), (req, res) => {
    if (!req.file) {
        return res.status(400).json({ error: 'PDF dosyası bulunamadı.' });
    }
    try {
        const raporNoRaw = String(req.body?.raporNo || req.file.originalname || 'ncmec')
            .replace(/\.pdf$/i, '')
            .replace(/[^a-zA-Z0-9_\-ğüşıöçĞÜŞİÖÇ]/g, '_')
            .slice(0, 60);
        const uniqueSuffix = `${Date.now()}_${Math.random().toString(36).slice(2, 7)}`;
        const filename = `${raporNoRaw || 'ncmec'}_${uniqueSuffix}.pdf`;
        const targetPath = path.join(s3NcmecPdfDir, filename);

        fs.writeFileSync(targetPath, req.file.buffer);

        // Kapak görseli (thumbnail) gönderildiyse harici dosyaya kaydet (veritabanını base64 ile şişirmemek için)
        let thumbUrl = '';
        const thumbBase64Raw = req.body?.thumb || req.body?.thumbBase64;
        if (typeof thumbBase64Raw === 'string' && thumbBase64Raw.startsWith('data:image/')) {
            const commaIdx = thumbBase64Raw.indexOf(',');
            if (commaIdx > 0) {
                try {
                    const thumbFilename = `thumb_${raporNoRaw || 'ncmec'}_${uniqueSuffix}.jpg`;
                    const thumbPath = path.join(s3NcmecThumbDir, thumbFilename);
                    fs.writeFileSync(thumbPath, Buffer.from(thumbBase64Raw.slice(commaIdx + 1), 'base64'));
                    thumbUrl = `/api/s3/ncmec-thumb/${encodeURIComponent(thumbFilename)}`;
                } catch (tErr) {
                    console.warn('[S3 Thumbnail Kayıt Uyarısı]', tErr.message);
                }
            }
        }

        res.json({
            success: true,
            filename,
            pdfUrl: `/api/s3/ncmec-pdf/${encodeURIComponent(filename)}`,
            thumbUrl,
            size: req.file.size,
        });
    } catch (err) {
        console.error('[S3 NCMEC PDF Yükleme Hatası]', err);
        res.status(500).json({ error: 'PDF kaydedilemedi: ' + err.message });
    }
});

app.get('/api/s3/ncmec-pdf/:filename', (req, res) => {
    try {
        const safeName = path.basename(decodeURIComponent(req.params.filename || ''));
        const filePath = path.join(s3NcmecPdfDir, safeName);
        if (!fs.existsSync(filePath)) {
            return res.status(404).json({ error: 'PDF dosyası bulunamadı.' });
        }
        res.setHeader('Content-Type', 'application/pdf');
        res.setHeader('Content-Disposition', `inline; filename="${encodeURIComponent(safeName)}"`);
        res.sendFile(filePath);
    } catch (err) {
        res.status(500).json({ error: err.message });
    }
});

app.delete('/api/s3/ncmec-pdf/:filename', (req, res) => {
    try {
        const safeName = path.basename(decodeURIComponent(req.params.filename || ''));
        const filePath = path.join(s3NcmecPdfDir, safeName);
        if (fs.existsSync(filePath)) {
            fs.unlinkSync(filePath);
        }
        // İlgili thumbnail varsa onu da temizle
        const thumbCandidate = safeName.replace(/\.pdf$/i, '.jpg');
        const thumbPath = path.join(s3NcmecThumbDir, `thumb_${thumbCandidate}`);
        if (fs.existsSync(thumbPath)) {
            fs.unlinkSync(thumbPath);
        }
        res.json({ success: true });
    } catch (err) {
        res.status(500).json({ error: err.message });
    }
});

app.get('/api/s3/ncmec-thumb/:filename', (req, res) => {
    try {
        const safeName = path.basename(decodeURIComponent(req.params.filename || ''));
        const filePath = path.join(s3NcmecThumbDir, safeName);
        if (!fs.existsSync(filePath)) {
            return res.status(404).end();
        }
        res.setHeader('Content-Type', 'image/jpeg');
        res.setHeader('Cache-Control', 'public, max-age=604800, immutable');
        res.sendFile(filePath);
    } catch (err) {
        res.status(500).end();
    }
});

app.delete('/api/s3/ncmec-thumb/:filename', (req, res) => {
    try {
        const safeName = path.basename(decodeURIComponent(req.params.filename || ''));
        const filePath = path.join(s3NcmecThumbDir, safeName);
        if (fs.existsSync(filePath)) {
            fs.unlinkSync(filePath);
        }
        res.json({ success: true });
    } catch (err) {
        res.status(500).json({ error: err.message });
    }
});

// --- ONL KÜÇÜK RESİM (THUMBNAIL) VE ESKİ ÖNİZLEME (PREVIEW) SERVİSLERİ ---
app.get('/api/onl/thumb/:filename', (req, res) => {
    try {
        const safeName = path.basename(decodeURIComponent(req.params.filename || ''));
        const filePath = path.join(onlThumbDir, safeName);
        if (!fs.existsSync(filePath)) {
            return res.status(404).end();
        }
        res.setHeader('Content-Type', 'image/jpeg');
        res.setHeader('Cache-Control', 'public, max-age=31536000, immutable');
        res.sendFile(filePath);
    } catch {
        res.status(500).end();
    }
});

app.get('/api/onl/preview/:id', (req, res) => {
    try {
        const safeId = String(decodeURIComponent(req.params.id || '')).replace(/[^a-zA-Z0-9_.-]/g, '_').slice(0, 80);
        const filePath = path.join(onlPreviewDir, `preview_${safeId}.json`);
        if (!fs.existsSync(filePath)) {
            return res.status(404).json({ error: 'Önizleme bulunamadı.' });
        }
        const parsed = JSON.parse(fs.readFileSync(filePath, 'utf-8'));
        res.setHeader('Cache-Control', 'public, max-age=31536000, immutable');
        res.json(parsed);
    } catch (err) {
        res.status(500).json({ error: err.message });
    }
});

// --- STATİK DOSYALAR (FRONTEND) ---
// JS/CSS/MJS/WASM/SVG varlıkları için bellek içi Gzip önbelleği (ilk açılış hızını 4-5 kat artırır)
const staticGzipCache = new Map();
const distDir = path.join(__dirname, 'frontend', 'dist');
const MIME_BY_EXT = {
    '.js': 'application/javascript; charset=utf-8',
    '.mjs': 'application/javascript; charset=utf-8',
    '.css': 'text/css; charset=utf-8',
    '.svg': 'image/svg+xml; charset=utf-8',
    '.json': 'application/json; charset=utf-8',
    '.wasm': 'application/wasm'
};

app.use((req, res, next) => {
    if (req.method !== 'GET' && req.method !== 'HEAD') return next();
    if (req.path.startsWith('/api/')) return next();
    const ext = path.extname(req.path).toLowerCase();
    const mime = MIME_BY_EXT[ext];
    if (!mime) return next();

    const relPath = decodeURIComponent(req.path).replace(/^\/+/, '');
    const fullPath = path.resolve(distDir, relPath);
    if (!fullPath.startsWith(distDir) || !fs.existsSync(fullPath)) return next();

    try {
        const stat = fs.statSync(fullPath);
        if (!stat.isFile()) return next();
        const etag = `W/"${stat.size.toString(16)}-${Math.floor(stat.mtimeMs).toString(16)}"`;
        res.setHeader('ETag', etag);
        if (req.path.startsWith('/assets/')) {
            res.setHeader('Cache-Control', 'public, max-age=31536000, immutable');
        } else {
            res.setHeader('Cache-Control', 'public, max-age=86400');
        }
        if (req.headers['if-none-match'] === etag) {
            return res.status(304).end();
        }
        const acceptEncoding = req.headers['accept-encoding'] || '';
        if (acceptEncoding.includes('gzip') && stat.size > 1024) {
            let entry = staticGzipCache.get(fullPath);
            if (!entry || entry.mtimeMs !== stat.mtimeMs) {
                const raw = fs.readFileSync(fullPath);
                const gz = zlib.gzipSync(raw, { level: 6 });
                entry = { mtimeMs: stat.mtimeMs, gz };
                staticGzipCache.set(fullPath, entry);
            }
            res.setHeader('Content-Type', mime);
            res.setHeader('Content-Encoding', 'gzip');
            res.setHeader('Vary', 'Accept-Encoding');
            return res.send(entry.gz);
        }
    } catch {}
    next();
});

// React uygulamasının build edilmiş halini sunar
app.use(express.static(distDir, {
    etag: true,
    lastModified: true,
    setHeaders: (res, filePath) => {
        if (filePath.endsWith('index.html')) {
            res.setHeader('Cache-Control', 'no-store, no-cache, must-revalidate, proxy-revalidate');
            res.setHeader('Pragma', 'no-cache');
            res.setHeader('Expires', '0');
        } else if (filePath.includes(`${path.sep}assets${path.sep}`)) {
            res.setHeader('Cache-Control', 'public, max-age=31536000, immutable');
        } else {
            res.setHeader('Cache-Control', 'public, max-age=86400');
        }
    }
}));

// React Router için tüm diğer istekleri index.html'e yönlendir (SPA)
app.use((req, res) => {
    res.setHeader('Cache-Control', 'no-store, no-cache, must-revalidate, proxy-revalidate');
    res.setHeader('Pragma', 'no-cache');
    res.setHeader('Expires', '0');
    res.sendFile(path.join(distDir, 'index.html'));
});

const nets = os.networkInterfaces();
let localIP = '0.0.0.0';
for (const iface of Object.values(nets)) {
    for (const net of iface) {
        if (net.family === 'IPv4' && !net.internal) { localIP = net.address; break; }
    }
    if (localIP !== '0.0.0.0') break;
}

const https = require('https');
const selfsigned = require('selfsigned');
const certPath = path.join(__dirname, 'backend', 'cert.pem');
const keyPath = path.join(__dirname, 'backend', 'key.pem');

(async () => {
    let pems;
    if (fs.existsSync(certPath) && fs.existsSync(keyPath)) {
        pems = {
            cert: fs.readFileSync(certPath, 'utf-8'),
            private: fs.readFileSync(keyPath, 'utf-8')
        };
    } else {
        console.log("Ilk kurulum: Self-Signed SSL sertifikasi uretiliyor (Bu islem bir defa yapilir, lutfen bekleyin)...");
        const attrs = [{ name: 'commonName', value: localIP }];
        pems = await selfsigned.generate(attrs, { days: 3650 });
        fs.writeFileSync(certPath, pems.cert, 'utf-8');
        fs.writeFileSync(keyPath, pems.private, 'utf-8');
    }

    const PORT = Number(process.env.PORT) || 8060;
    const server = https.createServer({ key: pems.private, cert: pems.cert }, app);
    server.requestTimeout = 600000;
    server.headersTimeout = 610000;

    // Düz HTTP ile veya geçersiz SSL ile gelen bağlantılarda sunucunun çökmesini önle
    server.on('tlsClientError', (err, socket) => {
        try { socket.destroy(); } catch (e) {}
    });

    server.on('clientError', (err, socket) => {
        try {
            if (err.code === 'ECONNRESET' || !socket.writable) return socket.destroy();
            socket.end('HTTP/1.1 400 Bad Request\r\n\r\n');
        } catch (e) {
            try { socket.destroy(); } catch (e2) {}
        }
    });

    process.on('uncaughtException', (err) => {
        console.error('[SISTEM BEKLENMEYEN HATA]', err);
    });

    process.on('unhandledRejection', (reason) => {
        console.error('[SISTEM ISLENMEYEN RED]', reason);
    });

    server.on('error', (err) => {
        if (err.code === 'EADDRINUSE') {
            console.error(`[SUNUCU HATASI] Port ${PORT} su anda baska bir uygulama tarafindan kullaniliyor!`);
        } else {
            console.error('[SUNUCU HATASI]', err);
        }
    });

    try {
        const syncRes = syncAllLinkedResenRecords();
        if (syncRes && (syncRes.updatedIstCount > 0 || syncRes.updatedEvrakCount > 0)) {
            console.log(`[ONL OTOMATİK EŞLEME] ${syncRes.updatedIstCount} istihbarat notu ve ${syncRes.updatedEvrakCount} evrak Resen Çalışmalarla otomatik bağlandı.`);
        }
    } catch (_) {}

    server.listen(PORT, '0.0.0.0', () => {
        // Taşınabilir Python OCR ortamı varsa %LOCALAPPDATA%\Python altına arka planda hazırla
        try {
            require('./backend/services/telegramChatOcr').ensureLocalPythonOcr();
        } catch (_) {}
        console.log(`\n========================================`);
        console.log(`  Sube Yonetim Sistemi - AKTIF (HTTPS)`);
        console.log(`========================================`);
        console.log(`  Bu bilgisayar : https://localhost:${PORT}`);
        console.log(`  Ag erisimi    : https://${localIP}:${PORT}`);
        console.log(`========================================`);
        console.log(`  NOT: Sisteme ilk giriste tarayicilar "Baglantiniz gizli degil" `);
        console.log(`  uyarisi verecektir. (Gelistirici>Ilerle secenegiyle gecebilirsiniz)`);
        console.log(`========================================\n`);
    });
})();



