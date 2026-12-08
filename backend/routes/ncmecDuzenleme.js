/**
 * S3 Büro Amirliği — NCMEC Düzenleme (Klasör Yeniden Adlandırma) uç noktaları
 *
 * Amaç: Seçilen ana klasör içindeki NCMEC PDF dosyalarının BİR ÜST KLASÖRÜNÜ,
 *       Excel'den eşleşen Rapor No + Adres bilgisiyle "<sıra>-<RaporNo> <ADRES>" biçiminde yeniden adlandırmak.
 *
 * Uç noktalar:
 *   GET  /api/s3/ncmec-duzenleme/klasorler → "Klasör Seç" penceresi için klasör gezgini (sürücüler / alt klasörler)
 *   POST /api/s3/ncmec-duzenleme/tara      → klasörü tarar, PDF listesini (içerik okumadan) döner
 *   GET  /api/s3/ncmec-duzenleme/pdf       → tek PDF'i (yalnızca seçili ana klasör içinden) döner
 *   POST /api/s3/ncmec-duzenleme/uygula    → klasörleri yeniden adlandırır + günlük (log) yazar
 *   GET  /api/s3/ncmec-duzenleme/gunlukler → son işlem günlüklerini listeler
 *   POST /api/s3/ncmec-duzenleme/geri-al   → bir günlüğü tamamen geri alır
 *
 * Güvenlik: Tüm yollar seçilen ana klasörün (root) içinde kalmak zorundadır; sürücü kökü ve
 * ana klasörün kendisi asla yeniden adlandırılmaz.
 */
const fs = require('fs');
const os = require('os');
const path = require('path');

const GUNLUK_KLASORU = path.join(__dirname, '..', 'ncmec_duzenleme_loglari');
const GECERSIZ_AD_KARAKTERLERI = /[\\/:*?"<>|\u0000-\u001f]/g;

function klasorAdiTemizle(ad) {
    let s = String(ad || '').replace(GECERSIZ_AD_KARAKTERLERI, ' ').replace(/\s+/g, ' ').trim();
    s = s.replace(/[. ]+$/g, '');
    if (s.length > 180) s = s.slice(0, 180).trim();
    return s;
}

function kokDogrula(rootHam) {
    if (!rootHam || typeof rootHam !== 'string' || !rootHam.trim()) {
        return { hata: 'Klasör yolu belirtilmedi.' };
    }
    const root = path.resolve(rootHam.trim());
    if (path.parse(root).root === root) {
        return { hata: 'Sürücü kök dizini seçilemez; lütfen bir alt klasör belirtin.' };
    }
    let st;
    try { st = fs.statSync(root); } catch (_) { return { hata: 'Belirtilen klasör bulunamadı: ' + root }; }
    if (!st.isDirectory()) return { hata: 'Belirtilen yol bir klasör değil: ' + root };
    return { root };
}

function kokIcindeMi(root, hedef) {
    const r = root.toLowerCase();
    const h = hedef.toLowerCase();
    return h.startsWith(r + path.sep.toLowerCase());
}

function raporNoAdaylari(metin) {
    const adaylar = [];
    const re = /(?:^|[^0-9])(\d{7,12})(?=[^0-9]|$)/g;
    let m;
    while ((m = re.exec(String(metin || ''))) !== null) {
        if (!adaylar.includes(m[1])) adaylar.push(m[1]);
    }
    return adaylar;
}

function derinlik(p) {
    return p.split(path.sep).length;
}

/**
 * Çoklu klasör yeniden adlandırma çekirdeği (iki aşamalı → sıra kayması/çakışma olmaz).
 * items: [{ from: <mutlak yol>, toName: <yeni klasör adı> }]
 * Dönüş: her öğe için { from, toName, durum: 'tamam' | 'degismedi' | 'hata', hata?, finalPath }
 */
function topluYenidenAdlandir(items) {
    const damga = Date.now().toString(36);
    const durumlar = items.map((it, i) => ({
        i,
        from: path.resolve(it.from),
        toName: it.toName,
        asilAd: path.basename(it.from),
        cur: path.resolve(it.from),
        durum: 'bekliyor',
        hata: ''
    }));

    const onEkiYenile = (eskiYol, yeniYol) => {
        for (const s of durumlar) {
            if (s.cur.toLowerCase().startsWith(eskiYol.toLowerCase() + path.sep.toLowerCase())) {
                s.cur = yeniYol + s.cur.slice(eskiYol.length);
            }
        }
    };

    // Zaten doğru adda olanları ele
    for (const s of durumlar) {
        if (s.asilAd === s.toName) s.durum = 'degismedi';
    }

    // 1. Aşama: en derindeki klasörden başlayarak geçici ada al
    const aktifler = () => durumlar.filter(s => s.durum === 'bekliyor');
    const derinSirali = (liste) => [...liste].sort((a, b) => derinlik(b.cur) - derinlik(a.cur));

    for (const s of derinSirali(aktifler())) {
        if (!fs.existsSync(s.cur)) {
            s.durum = 'hata';
            s.hata = 'Klasör bulunamadı: ' + s.cur;
            continue;
        }
        const gecici = path.join(path.dirname(s.cur), `__ncmec_gecici_${damga}_${s.i}`);
        try {
            const eski = s.cur;
            fs.renameSync(eski, gecici);
            s.cur = gecici;
            s.gecici = true;
            onEkiYenile(eski, gecici);
        } catch (err) {
            s.durum = 'hata';
            s.hata = 'Geçici ada alınamadı: ' + err.message;
        }
    }

    // 2. Aşama: geçici adlardan nihai adlara
    const geciciOlanlar = durumlar.filter(s => s.gecici && s.durum === 'bekliyor');
    for (const s of derinSirali(geciciOlanlar)) {
        const hedef = path.join(path.dirname(s.cur), s.toName);
        try {
            if (fs.existsSync(hedef)) {
                throw new Error(`"${s.toName}" adında bir klasör zaten mevcut.`);
            }
            const eski = s.cur;
            fs.renameSync(eski, hedef);
            s.cur = hedef;
            onEkiYenile(eski, hedef);
            s.durum = 'tamam';
        } catch (err) {
            s.durum = 'hata';
            s.hata = err.message;
            // Orijinal adına geri dön
            try {
                const eski = s.cur;
                const geri = path.join(path.dirname(eski), s.asilAd);
                fs.renameSync(eski, geri);
                s.cur = geri;
                onEkiYenile(eski, geri);
            } catch (_) { /* geri alınamadıysa cur geçici adda kalır; hata mesajı bunu bildirir */ }
        }
    }

    return durumlar.map(s => ({
        from: s.from,
        toName: s.toName,
        durum: s.durum,
        hata: s.hata,
        finalPath: s.cur
    }));
}

function gunlukYaz(kayit) {
    if (!fs.existsSync(GUNLUK_KLASORU)) fs.mkdirSync(GUNLUK_KLASORU, { recursive: true });
    fs.writeFileSync(path.join(GUNLUK_KLASORU, kayit.id + '.json'), JSON.stringify(kayit, null, 2), 'utf8');
}

function gunlukOku(id) {
    if (!/^[A-Za-z0-9_-]+$/.test(String(id || ''))) return null;
    const dosya = path.join(GUNLUK_KLASORU, id + '.json');
    if (!fs.existsSync(dosya)) return null;
    try { return JSON.parse(fs.readFileSync(dosya, 'utf8')); } catch (_) { return null; }
}

module.exports = function registerNcmecDuzenleme(app) {
    // ── Klasör Gezgini (Klasör Seç penceresi için) ──────────────────────────
    // path boşsa sürücüler + hızlı erişim klasörleri; doluysa o klasörün alt klasörleri döner.
    app.get('/api/s3/ncmec-duzenleme/klasorler', (req, res) => {
        try {
            const ham = String(req.query.path || '').trim();
            if (!ham) {
                const surucular = [];
                for (let c = 65; c <= 90; c++) {
                    const kok = String.fromCharCode(c) + ':\\';
                    try { fs.accessSync(kok); surucular.push({ name: kok, path: kok }); } catch (_) { /* yok */ }
                }
                const ev = os.homedir();
                const hizli = [
                    { name: 'Masaüstü', path: path.join(ev, 'Desktop') },
                    { name: 'Belgeler', path: path.join(ev, 'Documents') },
                    { name: 'İndirilenler', path: path.join(ev, 'Downloads') }
                ].filter(h => { try { return fs.statSync(h.path).isDirectory(); } catch (_) { return false; } });
                return res.json({ success: true, path: '', parent: null, klasorler: surucular, hizliErisim: hizli });
            }

            const hedef = path.resolve(ham);
            let st;
            try { st = fs.statSync(hedef); } catch (_) { return res.status(404).json({ error: 'Klasör bulunamadı: ' + hedef }); }
            if (!st.isDirectory()) return res.status(400).json({ error: 'Belirtilen yol bir klasör değil.' });

            let oge = [];
            try { oge = fs.readdirSync(hedef, { withFileTypes: true }); } catch (err) {
                return res.status(403).json({ error: 'Klasör okunamadı: ' + err.message });
            }
            const klasorler = oge
                .filter(o => o.isDirectory() && !o.name.startsWith('$') && o.name !== 'System Volume Information')
                .map(o => ({ name: o.name, path: path.join(hedef, o.name) }))
                .sort((a, b) => a.name.localeCompare(b.name, 'tr-TR', { numeric: true }));
            const ust = path.dirname(hedef);
            res.json({
                success: true,
                path: hedef,
                parent: ust === hedef ? '' : ust, // '' → sürücü listesine dön
                kokMu: path.parse(hedef).root === hedef,
                pdfSayisi: oge.filter(o => o.isFile() && o.name.toLowerCase().endsWith('.pdf')).length,
                klasorler
            });
        } catch (err) {
            res.status(500).json({ error: err.message });
        }
    });

    // ── Windows Klasör Penceresinden Seçilen Klasörün Tam Disk Yolunu Çöz ────
    // Tarayıcı <input webkitdirectory> güvenlik gereği yalnızca klasör adını ve içindeki
    // göreceli yolları verir; bu uç nokta o klasörün sunucudaki gerçek tam yolunu doğrular.
    app.post('/api/s3/ncmec-duzenleme/klasor-bul', (req, res) => {
        try {
            const klasorAdi = String(req.body?.klasorAdi || '').trim();
            if (!klasorAdi || /[\\/:*?"<>|]/.test(klasorAdi)) {
                return res.status(400).json({ error: 'Geçersiz klasör adı.' });
            }
            const ornekler = (Array.isArray(req.body?.ornekRelYollar) ? req.body.ornekRelYollar : [])
                .map(x => String(x || '').replace(/^\/+/, '').trim())
                .filter(Boolean)
                .slice(0, 5);
            const ipuclar = (Array.isArray(req.body?.ipucuYollar) ? req.body.ipucuYollar : [])
                .map(x => String(x || '').trim())
                .filter(Boolean);

            const hedefAlt = klasorAdi.toLowerCase();
            const HARIC = new Set([
                'windows', 'program files', 'program files (x86)', 'programdata',
                'appdata', '$recycle.bin', 'system volume information', 'node_modules',
                '.git', 'recovery', 'perflogs', 'msocache', 'intel', 'amd'
            ]);

            const dogrula = (adayYol) => {
                try {
                    const resolved = path.resolve(adayYol);
                    if (path.parse(resolved).root === resolved) return false;
                    if (path.basename(resolved).toLowerCase() !== hedefAlt) return false;
                    if (!fs.statSync(resolved).isDirectory()) return false;
                    for (const rel of ornekler) {
                        const tam = path.resolve(resolved, rel);
                        if (!kokIcindeMi(resolved, tam) || !fs.existsSync(tam)) return false;
                    }
                    return true;
                } catch (_) {
                    return false;
                }
            };

            const eslesenler = [];
            const ekleEslesen = (yol) => {
                const r = path.resolve(yol);
                if (!eslesenler.some(e => e.toLowerCase() === r.toLowerCase())) {
                    eslesenler.push(r);
                }
            };

            // 1. Hızlı kontrol: İpucu yollar ve son işlem günlüklerindeki klasörler / üst dizinleri
            const gunlukKokleri = [];
            try {
                if (fs.existsSync(GUNLUK_KLASORU)) {
                    for (const f of fs.readdirSync(GUNLUK_KLASORU).filter(n => n.endsWith('.json')).slice(-25)) {
                        try {
                            const j = JSON.parse(fs.readFileSync(path.join(GUNLUK_KLASORU, f), 'utf8'));
                            if (j?.root) gunlukKokleri.push(j.root);
                        } catch (_) {}
                    }
                }
            } catch (_) {}

            const oncelikliKokler = new Set();
            for (const y of [...ipuclar, ...gunlukKokleri]) {
                try {
                    const r = path.resolve(y);
                    if (dogrula(r)) {
                        ekleEslesen(r);
                        return res.json({ success: true, path: eslesenler[0], matches: eslesenler });
                    }
                    const ust = path.dirname(r);
                    if (ust && ust !== r) oncelikliKokler.add(ust);
                    oncelikliKokler.add(r);
                } catch (_) {}
            }

            for (const kok of oncelikliKokler) {
                const direkt = path.join(kok, klasorAdi);
                if (dogrula(direkt)) {
                    ekleEslesen(direkt);
                    return res.json({ success: true, path: eslesenler[0], matches: eslesenler });
                }
            }

            // 2. Genişlik öncelikli (BFS) arama: Hızlı Erişim + tüm sürücüler (en fazla 3 seviye, 2.5 sn limit)
            const baslangic = Date.now();
            const ZAMAN_LIMIT_MS = 2500;
            const kuyruk = [];
            const ziyaret = new Set();
            const kuyrugaEkle = (dir, derinlik) => {
                const r = path.resolve(dir);
                const k = r.toLowerCase();
                if (ziyaret.has(k)) return;
                ziyaret.add(k);
                kuyruk.push({ dir: r, derinlik });
            };

            const ev = os.homedir();
            for (const h of [path.join(ev, 'Desktop'), path.join(ev, 'Documents'), path.join(ev, 'Downloads')]) {
                try { if (fs.statSync(h).isDirectory()) kuyrugaEkle(h, 0); } catch (_) {}
            }
            for (const kok of oncelikliKokler) {
                try { if (fs.statSync(kok).isDirectory()) kuyrugaEkle(kok, 0); } catch (_) {}
            }
            for (let c = 65; c <= 90; c++) {
                const kok = String.fromCharCode(c) + ':\\';
                try { fs.accessSync(kok); kuyrugaEkle(kok, 0); } catch (_) {}
            }

            while (kuyruk.length > 0 && Date.now() - baslangic < ZAMAN_LIMIT_MS) {
                const { dir, derinlik } = kuyruk.shift();
                // Doğrudan bu dizin altında hedef ad var mı?
                const direkt = path.join(dir, klasorAdi);
                if (dogrula(direkt)) {
                    ekleEslesen(direkt);
                    return res.json({ success: true, path: eslesenler[0], matches: eslesenler });
                }
                if (derinlik >= 3) continue;

                let altlar = [];
                try { altlar = fs.readdirSync(dir, { withFileTypes: true }); } catch (_) { continue; }
                for (const oge of altlar) {
                    if (!oge.isDirectory()) continue;
                    const adAlt = oge.name.toLowerCase();
                    if (adAlt.startsWith('$') || adAlt.startsWith('.') || HARIC.has(adAlt)) continue;
                    kuyrugaEkle(path.join(dir, oge.name), derinlik + 1);
                }
            }

            res.json({ success: true, path: eslesenler[0] || '', matches: eslesenler });
        } catch (err) {
            res.status(500).json({ error: err.message });
        }
    });

    // ── Tarama ───────────────────────────────────────────────────────────────
    app.post('/api/s3/ncmec-duzenleme/tara', (req, res) => {
        try {
            const kontrol = kokDogrula(req.body?.folderPath);
            if (kontrol.hata) return res.status(400).json({ error: kontrol.hata });
            const { root } = kontrol;

            const pdfler = [];
            const yuru = (dir) => {
                let liste = [];
                try { liste = fs.readdirSync(dir, { withFileTypes: true }); } catch (_) { return; }
                for (const oge of liste) {
                    const tam = path.join(dir, oge.name);
                    if (oge.isDirectory()) {
                        yuru(tam);
                    } else if (oge.isFile() && oge.name.toLowerCase().endsWith('.pdf') && !oge.name.startsWith('~$')) {
                        const ustKlasor = path.dirname(tam);
                        const ustAd = path.basename(ustKlasor);
                        const kokteMi = ustKlasor.toLowerCase() === root.toLowerCase();
                        let size = 0;
                        let mtimeMs = 0;
                        try {
                            const st = fs.statSync(tam);
                            size = st.size || 0;
                            mtimeMs = Math.round(st.mtimeMs || 0);
                        } catch (_) {}
                        pdfler.push({
                            name: oge.name,
                            relativePath: path.relative(root, tam).replace(/\\/g, '/'),
                            parentRel: kokteMi ? '' : path.relative(root, ustKlasor).replace(/\\/g, '/'),
                            parentName: ustAd,
                            kokteMi,
                            size,
                            mtimeMs,
                            raporAdaylari: [
                                ...raporNoAdaylari(oge.name),
                                ...raporNoAdaylari(ustAd)
                            ].filter((v, i, a) => a.indexOf(v) === i)
                        });
                    }
                }
            };
            yuru(root);
            res.json({ success: true, root, count: pdfler.length, pdfs: pdfler });
        } catch (err) {
            console.error('ncmec-duzenleme/tara hatasi:', err);
            res.status(500).json({ error: err.message });
        }
    });

    // ── Tek PDF (metin okuma yedeği için) ───────────────────────────────────
    app.get('/api/s3/ncmec-duzenleme/pdf', (req, res) => {
        try {
            const kontrol = kokDogrula(req.query.root);
            if (kontrol.hata) return res.status(400).json({ error: kontrol.hata });
            const { root } = kontrol;
            const hedef = path.resolve(root, String(req.query.rel || ''));
            if (!kokIcindeMi(root, hedef) || !hedef.toLowerCase().endsWith('.pdf') || !fs.existsSync(hedef)) {
                return res.status(404).json({ error: 'PDF bulunamadı.' });
            }
            res.setHeader('Content-Type', 'application/pdf');
            fs.createReadStream(hedef).pipe(res);
        } catch (err) {
            res.status(500).json({ error: err.message });
        }
    });

    // ── Uygula ───────────────────────────────────────────────────────────────
    app.post('/api/s3/ncmec-duzenleme/uygula', (req, res) => {
        try {
            const kontrol = kokDogrula(req.body?.root);
            if (kontrol.hata) return res.status(400).json({ error: kontrol.hata });
            const { root } = kontrol;
            const istekler = Array.isArray(req.body?.islemler) ? req.body.islemler : [];
            if (istekler.length === 0) return res.status(400).json({ error: 'Yeniden adlandırılacak klasör yok.' });

            const sonuclar = [];
            const gecerli = [];
            for (const it of istekler) {
                const eskiRel = String(it?.eskiRel || '');
                const yeniAd = klasorAdiTemizle(it?.yeniAd);
                const from = path.resolve(root, eskiRel);
                const kayit = { eskiRel, yeniAd, durum: 'hata', hata: '' };
                if (!eskiRel || !kokIcindeMi(root, from)) {
                    kayit.hata = 'Geçersiz klasör yolu.';
                } else if (!fs.existsSync(from) || !fs.statSync(from).isDirectory()) {
                    kayit.hata = 'Klasör bulunamadı.';
                } else if (!yeniAd) {
                    kayit.hata = 'Yeni klasör adı boş.';
                } else {
                    kayit.durum = 'hazir';
                    gecerli.push({ from, toName: yeniAd, kayit });
                }
                sonuclar.push(kayit);
            }

            // Aynı klasör içinde aynı yeni ad iki kez verilmesin
            const gorulen = new Set();
            for (const g of gecerli) {
                const anahtar = (path.dirname(g.from) + path.sep + g.toName).toLowerCase();
                if (gorulen.has(anahtar)) { g.kayit.durum = 'hata'; g.kayit.hata = 'Aynı adda başka bir klasör de oluşturulacaktı.'; }
                gorulen.add(anahtar);
            }

            // Plan dışı mevcut kardeş klasörle çakışma kontrolü
            const planDisiKaynaklar = new Set(gecerli.filter(g => g.kayit.durum === 'hazir').map(g => g.from.toLowerCase()));
            for (const g of gecerli) {
                if (g.kayit.durum !== 'hazir') continue;
                const hedef = path.join(path.dirname(g.from), g.toName);
                if (hedef.toLowerCase() !== g.from.toLowerCase() && fs.existsSync(hedef) && !planDisiKaynaklar.has(hedef.toLowerCase())) {
                    g.kayit.durum = 'hata';
                    g.kayit.hata = `"${g.toName}" adında bir klasör zaten mevcut.`;
                }
            }

            const calisacak = gecerli.filter(g => g.kayit.durum === 'hazir');
            const cikti = topluYenidenAdlandir(calisacak.map(g => ({ from: g.from, toName: g.toName })));
            const islemKayitlari = [];
            cikti.forEach((c, idx) => {
                const g = calisacak[idx];
                g.kayit.durum = c.durum;
                g.kayit.hata = c.hata || '';
                g.kayit.yeniRel = path.relative(root, c.finalPath).replace(/\\/g, '/');
                if (c.durum === 'tamam') {
                    islemKayitlari.push({
                        eskiAd: path.basename(g.from),
                        yeniAd: g.toName,
                        eskiYol: g.from,
                        yeniYol: c.finalPath
                    });
                }
            });

            let logId = null;
            if (islemKayitlari.length > 0) {
                logId = 'ncmec_' + new Date().toISOString().replace(/[:.]/g, '-');
                gunlukYaz({
                    id: logId,
                    tarih: new Date().toISOString(),
                    root,
                    islemler: islemKayitlari,
                    geriAlindi: false
                });
            }

            res.json({
                success: true,
                logId,
                toplam: sonuclar.length,
                basarili: sonuclar.filter(s => s.durum === 'tamam').length,
                degismeyen: sonuclar.filter(s => s.durum === 'degismedi').length,
                hatali: sonuclar.filter(s => s.durum === 'hata').length,
                sonuclar
            });
        } catch (err) {
            console.error('ncmec-duzenleme/uygula hatasi:', err);
            res.status(500).json({ error: err.message });
        }
    });

    // ── Günlükler ────────────────────────────────────────────────────────────
    app.get('/api/s3/ncmec-duzenleme/gunlukler', (_req, res) => {
        try {
            if (!fs.existsSync(GUNLUK_KLASORU)) return res.json({ success: true, gunlukler: [] });
            const gunlukler = fs.readdirSync(GUNLUK_KLASORU)
                .filter(f => f.endsWith('.json'))
                .map(f => gunlukOku(f.replace(/\.json$/, '')))
                .filter(Boolean)
                .sort((a, b) => String(b.tarih).localeCompare(String(a.tarih)))
                .slice(0, 10)
                .map(g => ({ id: g.id, tarih: g.tarih, root: g.root, adet: g.islemler.length, geriAlindi: !!g.geriAlindi }));
            res.json({ success: true, gunlukler });
        } catch (err) {
            res.status(500).json({ error: err.message });
        }
    });

    // ── Geri Al ──────────────────────────────────────────────────────────────
    app.post('/api/s3/ncmec-duzenleme/geri-al', (req, res) => {
        try {
            const g = gunlukOku(req.body?.logId);
            if (!g) return res.status(404).json({ error: 'İşlem günlüğü bulunamadı.' });
            if (g.geriAlindi) return res.status(400).json({ error: 'Bu işlem daha önce geri alınmış.' });

            const cikti = topluYenidenAdlandir(g.islemler.map(i => ({ from: i.yeniYol, toName: i.eskiAd })));
            const hatalar = cikti.filter(c => c.durum === 'hata').map(c => `${path.basename(c.from)}: ${c.hata}`);
            const geriAlinan = cikti.filter(c => c.durum === 'tamam' || c.durum === 'degismedi').length;

            if (hatalar.length === 0) {
                g.geriAlindi = true;
                g.geriAlmaTarihi = new Date().toISOString();
                gunlukYaz(g);
            }
            res.json({ success: hatalar.length === 0, geriAlinan, hatalar });
        } catch (err) {
            console.error('ncmec-duzenleme/geri-al hatasi:', err);
            res.status(500).json({ error: err.message });
        }
    });
};
