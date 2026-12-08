/**
 * Yerel Sistem (Ollama / Local LLM) Çeviri ve Durum Uç Noktaları
 */
const express = require('express');
const { spawn, execSync } = require('child_process');
const fs = require('fs');
const os = require('os');
const path = require('path');

const KOK_DIZIN = path.resolve(__dirname, '..', '..');

function findManifestFiles(dirPath, out = []) {
  try {
    if (!fs.existsSync(dirPath)) return out;
    const entries = fs.readdirSync(dirPath, { withFileTypes: true });
    for (const entry of entries) {
      const full = path.join(dirPath, entry.name);
      if (entry.isDirectory()) {
        findManifestFiles(full, out);
      } else if (entry.isFile()) {
        out.push(full);
      }
    }
  } catch {}
  return out;
}

function hasModelManifests(dirPath) {
  try {
    const mDir = path.join(dirPath, 'manifests');
    const bDir = path.join(dirPath, 'blobs');
    if (!fs.existsSync(mDir) || !fs.existsSync(bDir)) return false;
    const manifestFiles = findManifestFiles(mDir);
    if (manifestFiles.length === 0) return false;

    // En az bir manifestin tüm blob katmanlarının diskte eksiksiz bulunduğunu doğrula
    // (Yedek PC'de yarım kopyalanmış S3/models varsa standart .ollama kurulumunu ezmemesi için)
    for (const mf of manifestFiles) {
      try {
        const raw = fs.readFileSync(mf, 'utf8');
        const parsed = JSON.parse(raw);
        const layers = Array.isArray(parsed?.layers) ? parsed.layers : [];
        if (layers.length === 0) continue;
        const allBlobsExist = layers.every((layer) => {
          const digest = String(layer?.digest || '');
          if (!digest.startsWith('sha256:')) return true;
          const blobName = digest.replace(':', '-');
          const blobPath = path.join(bDir, blobName);
          try {
            const st = fs.statSync(blobPath);
            return st.isFile() && st.size > 0;
          } catch {
            return false;
          }
        });
        if (allBlobsExist) return true;
      } catch {}
    }
    return false;
  } catch {
    return false;
  }
}

function getProjectOllamaModels() {
  const candidates = [
    path.join(KOK_DIZIN, 'S3', 'models'),
    path.join(KOK_DIZIN, 'S3', '.ollama', 'models'),
    path.join(KOK_DIZIN, 'S3', 'ollama_models'),
    path.join(KOK_DIZIN, '.ollama', 'models'),
    path.join(KOK_DIZIN, 'ollama_models')
  ];
  for (const c of candidates) {
    if (hasModelManifests(c)) return c;
  }
  // Proje/S3 dizinlerinde model manifesti yoksa boş klasörü OLLAMA_MODELS olarak atama;
  // böylece diğer bilgisayarlarda kurulu standart Ollama modelleri (.ollama/models) sorunsuz çalışır.
  return null;
}

const http = require('http');

function isThinkingModelName(name) {
  return /deepseek-r1|qwq|\br1\b/i.test(String(name || ''));
}

function pickPreferredModel(modelEntries) {
  if (!Array.isArray(modelEntries) || modelEntries.length === 0) return null;
  const normalized = modelEntries.map((m) => (typeof m === 'string' ? { name: m, size: 0 } : m));
  const nonThinking = normalized.filter((m) => !isThinkingModelName(m.name));
  const pool = nonThinking.length > 0 ? nonThinking : normalized;

  // Küçük/hızlı çeviri modellerini (özellikle qwen2.5 1.5b/3b/7b) büyük modellere tercih et
  const qwenModels = pool.filter((m) => /qwen/i.test(m.name));
  if (qwenModels.length > 0) {
    qwenModels.sort((a, b) => (a.size || Number.MAX_SAFE_INTEGER) - (b.size || Number.MAX_SAFE_INTEGER));
    return qwenModels[0].name;
  }

  const sortedBySize = [...pool].sort(
    (a, b) => (a.size || Number.MAX_SAFE_INTEGER) - (b.size || Number.MAX_SAFE_INTEGER)
  );
  return sortedBySize[0]?.name || normalized[0]?.name || null;
}

function resolveInstalledModel(requestedModel, status) {
  const models = Array.isArray(status?.models) ? status.models : [];
  if (models.length === 0) return requestedModel || 'qwen2.5:3b';

  const reqClean = String(requestedModel || '').trim();
  if (reqClean) {
    const exact = models.find((m) => m.toLowerCase() === reqClean.toLowerCase());
    if (exact) return exact;
    const reqBase = reqClean.split(':')[0].toLowerCase();
    const sameFamily = models.find((m) => m.toLowerCase().split(':')[0] === reqBase);
    if (sameFamily) return sameFamily;
  }
  return status?.preferred || models[0];
}

function findOllamaExe() {
  const homeDir = os.homedir ? os.homedir() : (process.env.USERPROFILE || '');
  const candidates = [
    path.join(KOK_DIZIN, 'S3', 'ollama', 'ollama.exe'),
    path.join(KOK_DIZIN, 'ollama', 'ollama.exe'),
    path.join(KOK_DIZIN, 'ollama_bin', 'ollama.exe'),
    process.env.LOCALAPPDATA ? path.join(process.env.LOCALAPPDATA, 'Programs', 'Ollama', 'ollama.exe') : null,
    process.env.USERPROFILE ? path.join(process.env.USERPROFILE, 'AppData', 'Local', 'Programs', 'Ollama', 'ollama.exe') : null,
    homeDir ? path.join(homeDir, 'AppData', 'Local', 'Programs', 'Ollama', 'ollama.exe') : null,
    process.env.ProgramFiles ? path.join(process.env.ProgramFiles, 'Ollama', 'ollama.exe') : null,
    process.env['ProgramFiles(x86)'] ? path.join(process.env['ProgramFiles(x86)'], 'Ollama', 'ollama.exe') : null,
    'C:\\Users\\331533\\AppData\\Local\\Programs\\Ollama\\ollama.exe',
    'ollama'
  ];
  for (const c of candidates) {
    if (!c || c === 'ollama') continue;
    try {
      if (fs.existsSync(c) && fs.statSync(c).isFile()) return c;
    } catch {}
  }
  return 'ollama';
}

function tryStartOllama(forceRestart = false) {
  try {
    if (forceRestart && process.platform === 'win32') {
      try {
        execSync('taskkill /F /IM "ollama app.exe" /T', { stdio: 'ignore' });
      } catch (_) {}
      try {
        execSync('taskkill /F /IM "ollama.exe" /T', { stdio: 'ignore' });
      } catch (_) {}
    }

    const exe = findOllamaExe();
    const projModels = getProjectOllamaModels();
    const env = { ...process.env };
    if (projModels) {
      env.OLLAMA_MODELS = projModels;
    }

    // PowerShell grup ilkesi (Group Policy) engellerine takılmamak için doğrudan Node.js spawn + windowsHide kullanılır
    const child = spawn(exe, ['serve'], {
      detached: true,
      stdio: 'ignore',
      env,
      windowsHide: true
    });
    child.on('error', (err) => {
      console.error('[AI] Ollama spawn hatası:', err.message);
    });
    child.unref();
    return true;
  } catch (e) {
    console.error('[AI] Ollama otomatik başlatılamadı:', e.message);
    return false;
  }
}

async function fetchOllamaTags(timeoutMs = 5000) {
  const tagsRes = await fetch('http://127.0.0.1:11434/api/tags', {
    signal: AbortSignal.timeout(timeoutMs)
  }).catch(() => null);
  if (!tagsRes || !tagsRes.ok) return null;
  const data = await tagsRes.json().catch(() => null);
  const rawModels = Array.isArray(data?.models) ? data.models : [];
  const modelEntries = rawModels
    .map((m) => ({ name: String(m?.name || '').trim(), size: Number(m?.size || 0) }))
    .filter((m) => Boolean(m.name));
  const models = modelEntries.map((m) => m.name);
  return { models, modelEntries };
}

// Son başarılı Ollama durumunu kısa süreli önbellekte tut (her çeviri paketinde tekrar /api/tags beklenmesin)
let cachedReadyStatus = null;
let cachedReadyAt = 0;
const STATUS_CACHE_TTL_MS = 45000;

async function ensureOllamaReady(maxWaitMs = 20000, useCache = false) {
  if (useCache && cachedReadyStatus && cachedReadyStatus.available && Date.now() - cachedReadyAt < STATUS_CACHE_TTL_MS) {
    return cachedReadyStatus;
  }

  // Yedek PC diskten model yüklerken kısa gecikmelerde çalışan servisi yanlışlıkla yeniden başlatmamak için 6 sn tanı
  let tagInfo = await fetchOllamaTags(6000);
  let models = tagInfo ? tagInfo.models : [];
  let modelEntries = tagInfo ? tagInfo.modelEntries : [];

  // Eğer Ollama hiç çalışmıyorsa VEYA çalışıyor ama 0 model görüyorsa (yanlış klasöre bakıyorsa) yeniden başlat
  const projModels = getProjectOllamaModels();
  if (!tagInfo || (models.length === 0 && projModels && hasModelManifests(projModels))) {
    const needForceRestart = Boolean(tagInfo && models.length === 0);
    tryStartOllama(needForceRestart);
    const start = Date.now();
    while (Date.now() - start < maxWaitMs) {
      await new Promise((r) => setTimeout(r, 900));
      tagInfo = await fetchOllamaTags(3000);
      if (tagInfo) {
        models = tagInfo.models;
        modelEntries = tagInfo.modelEntries;
        if (models.length > 0) break;
      }
    }
  }
  const preferred = pickPreferredModel(modelEntries);
  const result = {
    available: Boolean(tagInfo && models.length > 0),
    serviceRunning: Boolean(tagInfo),
    models,
    modelEntries,
    preferred
  };
  if (result.available) {
    cachedReadyStatus = result;
    cachedReadyAt = Date.now();
  } else {
    cachedReadyStatus = null;
  }
  return result;
}

/**
 * Akışlı (NDJSON stream: true) yerel Ollama üretim çağrısı.
 * CPU tabanlı veya düşük RAM'li yedek bilgisayarlarda ilk model yüklemesi ve yavaş token üretimi sırasında
 * sabit 30-45 sn HTTP zaman aşımına takılmayı önler; her gelen token'da hareketsizlik sayacını sıfırlar.
 */
function rawOllamaStreamGenerate(payload, { firstByteTimeoutMs = 180000, idleTokenTimeoutMs = 90000 } = {}) {
  return new Promise((resolve, reject) => {
    const bodyStr = JSON.stringify({ ...payload, stream: true });
    let settled = false;
    let timer = null;

    const clearTimer = () => {
      if (timer) {
        clearTimeout(timer);
        timer = null;
      }
    };

    const finishErr = (err) => {
      if (settled) return;
      settled = true;
      clearTimer();
      reject(err);
    };

    const finishOk = (val) => {
      if (settled) return;
      settled = true;
      clearTimer();
      resolve(val);
    };

    const armTimer = (ms, label) => {
      clearTimer();
      timer = setTimeout(() => {
        try { req.destroy(); } catch {}
        finishErr(new Error(`Zaman aşımı (${label})`));
      }, ms);
    };

    const req = http.request(
      {
        hostname: '127.0.0.1',
        port: 11434,
        path: '/api/generate',
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          'Content-Length': Buffer.byteLength(bodyStr, 'utf8')
        }
      },
      (res) => {
        const statusCode = res.statusCode || 0;
        let buffer = '';
        let fullResponse = '';
        let ollamaError = '';

        armTimer(firstByteTimeoutMs, 'model belleğe yüklenirken');

        res.setEncoding('utf8');
        res.on('data', (chunk) => {
          armTimer(idleTokenTimeoutMs, 'yanıt üretilirken');
          buffer += chunk;
          const parts = buffer.split('\n');
          buffer = parts.pop() || '';
          for (const line of parts) {
            const trimmed = line.trim();
            if (!trimmed) continue;
            try {
              const obj = JSON.parse(trimmed);
              if (obj.error) ollamaError = String(obj.error);
              if (typeof obj.response === 'string') fullResponse += obj.response;
            } catch {
              if (statusCode >= 400) ollamaError += trimmed;
            }
          }
        });

        res.on('end', () => {
          const tail = buffer.trim();
          if (tail) {
            try {
              const obj = JSON.parse(tail);
              if (obj.error) ollamaError = String(obj.error);
              if (typeof obj.response === 'string') fullResponse += obj.response;
            } catch {
              if (statusCode >= 400 && !ollamaError) ollamaError = tail;
            }
          }
          if (statusCode >= 400 || ollamaError) {
            const err = new Error(ollamaError || `Ollama HTTP ${statusCode}`);
            err.statusCode = statusCode;
            return finishErr(err);
          }
          finishOk(fullResponse);
        });

        res.on('error', (err) => finishErr(err));
      }
    );

    req.on('error', (err) => finishErr(err));
    armTimer(firstByteTimeoutMs, 'servise bağlanırken');
    req.write(bodyStr);
    req.end();
  });
}

function formatFriendlyOllamaError(err) {
  const msg = String(err?.message || err || 'Bilinmeyen hata');
  if (/more system memory|unable to allocate|out of memory|not enough memory/i.test(msg)) {
    return 'Bilgisayarda yerel çeviri servisi için yeterli boş RAM belleği yok. Açık sekmeleri veya uygulamaları kapatıp tekrar deneyin.';
  }
  if (/not found|pulling it first/i.test(msg)) {
    return 'Yerel çeviri dil paketi bu bilgisayarda bulunamadı veya eksik.';
  }
  if (/ECONNREFUSED|connect ECONNREFUSED|servise bağlanırken/i.test(msg)) {
    return 'Yerel Sistem servisine bağlanılamadı. Lütfen servisin açık olduğundan emin olun.';
  }
  if (/Zaman aşımı|timeout|aborted/i.test(msg)) {
    return `Yerel Sistem yanıt süresi aşıldı (${msg}). Lütfen birkaç saniye sonra tekrar tıklayın.`;
  }
  return msg;
}

// Eşzamanlı otomatik ve manuel çeviri isteklerinin yedek PC belleğini aynı anda yormaması için sıralı kuyruk
let ollamaGenerateQueue = Promise.resolve();
function enqueueOllamaJob(fn) {
  const next = ollamaGenerateQueue.then(fn, fn);
  ollamaGenerateQueue = next.catch(() => {});
  return next;
}

// CPU tabanlı yedek bilgisayarlar için fiziksel çekirdek dengeli iş parçacığı sayısı
const LOGICAL_CPUS = Math.max(1, (os.cpus && os.cpus().length) || 4);
const OPTIMAL_CPU_THREADS = LOGICAL_CPUS >= 8
  ? Math.min(8, Math.max(4, Math.floor(LOGICAL_CPUS * 0.75)))
  : Math.max(2, LOGICAL_CPUS);

// ─── Anlık (0 ms) Sohbet & Adli Rapor Kalıp Sözlüğü ─────────────────────
const FAST_EXACT_MAP = new Map([
  ['hi', 'Merhaba'],
  ['hello', 'Merhaba'],
  ['hey', 'Selam'],
  ['yes', 'Evet'],
  ['yeah', 'Evet'],
  ['yep', 'Evet'],
  ['no', 'Hayır'],
  ['nope', 'Hayır'],
  ['ok', 'Tamam'],
  ['okay', 'Tamam'],
  ['k', 'Tamam'],
  ['thanks', 'Teşekkürler'],
  ['thank you', 'Teşekkür ederim'],
  ['thx', 'Teşekkürler'],
  ['ty', 'Teşekkürler'],
  ['please', 'Lütfen'],
  ['pls', 'Lütfen'],
  ['plz', 'Lütfen'],
  ['sorry', 'Özür dilerim'],
  ['im sorry', 'Özür dilerim'],
  ["i'm sorry", 'Özür dilerim'],
  ['how are you', 'Nasılsın?'],
  ['how r u', 'Nasılsın?'],
  ['hru', 'Nasılsın?'],
  ['what is your name', 'Adın ne?'],
  ["what's your name", 'Adın ne?'],
  ['whats your name', 'Adın ne?'],
  ['how old are you', 'Kaç yaşındasın?'],
  ['where are you from', 'Nerelisin?'],
  ['where do you live', 'Nerede yaşıyorsun?'],
  ['are you there', 'Orada mısın?'],
  ['are you alone', 'Yalnız mısın?'],
  ['are you a girl', 'Kız mısın?'],
  ['are you a boy', 'Erkek misin?'],
  ['i love you', 'Seni seviyorum'],
  ['miss you', 'Seni özledim'],
  ['i miss you', 'Seni özledim'],
  ['good morning', 'Günaydın'],
  ['good night', 'İyi geceler'],
  ['bye', 'Hoşça kal'],
  ['goodbye', 'Hoşça kal'],
  ['see you', 'Görüşürüz'],
  ['wait', 'Bekle'],
  ['stop', 'Dur'],
  ['why', 'Neden?'],
  ['what', 'Ne?'],
  ['when', 'Ne zaman?'],
  ['where', 'Nerede?'],
  ['who are you', 'Sen kimsin?'],
  ['send pic', 'Fotoğraf gönder'],
  ['send pics', 'Fotoğraf gönder'],
  ['send photo', 'Fotoğraf gönder'],
  ['send a photo', 'Fotoğraf gönder'],
  ['send a picture', 'Fotoğraf gönder'],
  ['send me a photo', 'Bana fotoğraf gönder'],
  ['send me a picture', 'Bana fotoğraf gönder'],
  ['send me your picture', 'Bana fotoğrafını gönder'],
  ['send me your photo', 'Bana fotoğrafını gönder'],
  ['send video', 'Video gönder'],
  ['show me', 'Bana göster'],
  ['open camera', 'Kamerayı aç'],
  ['call me', 'Beni ara'],
  ['video call', 'Görüntülü arama'],
  ['add me', 'Beni ekle'],
  ['do you have whatsapp', 'WhatsApp var mı?'],
  ['do you have snapchat', 'Snapchat var mı?'],
  ['do you have instagram', 'Instagram var mı?'],
  ['do you have telegram', 'Telegram var mı?'],
  ['idk', 'Bilmiyorum'],
  ['i dont know', 'Bilmiyorum'],
  ["i don't know", 'Bilmiyorum'],
  ['idc', 'Umurumda değil'],
  ['omg', 'Aman Tanrım'],
  ['wtf', 'Ne oluyor'],
  ['yack', 'İğrenç']
]);

const FAST_REGEX_RULES = [
  [/^The\s+reported\s+content\s+was\s+reviewed\s+by\s+company\s+personnel\.?$/i, () => 'Bildirilen içerik şirket personeli tarafından incelenmiştir.'],
  [/^This\s+report\s+was\s+made\s+available\s+to\s+Turkey\s+concerning\s+the\s+suspect\s+based\s+on\s+the\s+reported\s+IP\s+address(?:es)?\.?$/i, () => "Bu rapor, bildirilen IP adresine istinaden şüpheliye ilişkin olarak Türkiye'nin kullanımına sunulmuştur."],
  [/^This\s+(?:report\s+)?has\s+been\s+made\s+available\s+to\s+Turkey\s+concerning\s+the\s+suspect\s+based\s+on\s+the\s+reported\s+IP\s+address(?:es)?\.?$/i, () => "Bu rapor, bildirilen IP adresine istinaden şüpheliye ilişkin olarak Türkiye'nin kullanımına sunulmuştur."],
  [/^This\s+(?:report\s+)?has\s+been\s+made\s+available\s+to\s+Turkey\s+based\s+on\s+the\s+reported\s+IP\s+address(?:es)?\.?$/i, () => "Bu rapor, bildirilen IP adresine istinaden Türkiye'nin kullanımına sunulmuştur."],
  [/^I\s+have\s+made\s+this\s+available\s+(?:for|to)\s+Turkey\s+based\s+on\s+the\s+suspect(?:['’]?s\s+IP\s+address)?\.?$/i, () => "Şüpheliye istinaden Türkiye'nin kullanımına sunulmuştur."],
  [/^(?:The\s+)?account\s+appears\s+to\s+be\s+located\s+in\s+Turkey\s+based\s+on\s+(?:recent\s+)?IP\s+(?:login\s+)?activity\.?$/i, () => "IP erişim hareketlerine göre hesabın Türkiye'de bulunduğu değerlendirilmektedir."],
  [/^(?:The\s+)?reported\s+account\s+was\s+(?:disabled|terminated|banned|suspended)\.?$/i, () => 'Bildirilen hesap kapatılmış / askıya alınmıştır.'],
  [/^No\s+additional\s+information\s+(?:was\s+)?provided\.?$/i, () => 'Ek bilgi sağlanmamıştır.'],
  [/^let\s+it\s+rip\.?$/i, () => 'Koyver gitsin / Başlasın bakalım']
];

const REFUSAL_RE = /^(?:I\s+cannot|I\s+can['’]?t|I\s+am\s+unable|I['’]?m\s+unable|I['’]?m\s+sorry|Sorry\b|As\s+an\s+AI|Üzgünüm|Yardımcı\s+olamam|Bu\s+(?:içeriği|metni)\s+çeviremem|Çeviri\s+yapamam)/i;

// Yerel küçük dil modellerinin yasal/adli rapor terimlerini yanlışlıkla güvenlik reddine ("I cannot...")
// düşürmesini önlemek için adli terimleri nötr kodlarla maskeleyip çeviri sonrasında kurumsal karşılıklarıyla açar.
const FORENSIC_MASK_RULES = [
  [/\bapparent\s+child\s+[a-z]+(?:\s+[a-z]+){0,2}(?:\s*\([A-Z]{2,6}\))?/gi, 'görünürde suça konu materyal'],
  [/\bchild\s+[a-z]+\s+(?:abuse|exploitation)\s+(?:material|imagery)(?:\s*\([A-Z]{2,6}\))?/gi, 'çocuk istismarı materyali'],
  [/\bchild\s+(?:exploitation|abuse)\s+(?:imagery|material)(?:\s*\([A-Z]{2,6}\))?/gi, 'çocuk istismarı materyali'],
  [/\bSection\s+2258A\s+of\s+Title\s+18\b/gi, 'ABD Kanunları Başlık 18 Bölüm 2258A'],
  [/\b18\s+U\.?S\.?C\.?\s*(?:§\s*)?225[0-9A-Za-z]+\b/gi, 'ABD Kanunları Başlık 18 ilgili maddesi'],
  [/\bCSAM\b/g, 'suça konu materyal (CSAM)'],
  [/\bCSEAI?\b/g, 'suça konu istismar içeriği'],
  [/\bCEI\b/g, 'suça konu görüntü (CEI)'],
  [/\bsextortion\b/gi, 'şantaj (sextortion)'],
  [/\bonline\s+enticement\b/gi, 'çevrimiçi cezbetme'],
  [/\bviolating\s+portion\b/gi, 'ihlal oluşturan bölüm']
];

function maskForensicTermsForLlm(text) {
  let masked = String(text || '');
  const tokens = [];
  for (const [re, trPhrase] of FORENSIC_MASK_RULES) {
    masked = masked.replace(re, () => {
      const idx = tokens.length + 1;
      const code = `XKOD${idx}X`;
      tokens.push({ code, idx, trPhrase });
      return code;
    });
  }
  return { masked, tokens };
}

function unmaskForensicTermsFromLlm(trText, tokens) {
  let out = String(trText || '');
  if (!Array.isArray(tokens) || tokens.length === 0) return out;
  for (const { idx, trPhrase } of tokens) {
    const tokenRe = new RegExp(`(?:\\[\\s*)?xkod[_\\s-]*${idx}[_\\s-]*x(?:\\s*\\])?`, 'gi');
    out = out.replace(tokenRe, (match, offset, fullStr) => {
      const prevCh = offset > 0 ? fullStr[offset - 1] : '';
      const nextCh = offset + match.length < fullStr.length ? fullStr[offset + match.length] : '';
      const lead = prevCh && /[a-zA-Z0-9çğıöşüÇĞİÖŞÜ]/.test(prevCh) ? ' ' : '';
      const trail = nextCh && /[a-zA-Z0-9çğıöşüÇĞİÖŞÜ]/.test(nextCh) ? ' ' : '';
      return `${lead}${trPhrase}${trail}`;
    });
  }
  return out.replace(/[ \t]{2,}/g, ' ').trim();
}

const ASCII_TR_WORDS_RE = /\b(selam|slm|merhaba|mrb|nasilsin|naber|nbr|nerdesin|neredesin|nerelisin|kac|yasindasin|fotograf|resim|konusalim|tanisalim|kanka|knk|kardes|askim|canim|tatlim|olur|olmaz|tamam|tmm|peki|hayir|aynen|bence|simdi|sonra|yarin|bugun|guzel|cok|biraz|neden|niye|kimsin|benim|senin|bana|sana|onlar|hadi|lutfen|tesekkur|tesekkurler|sagol|eyvallah|eyv|vallahi|valla|harbi|evet|yok|var|gel|git|bak|yazma|bekle|atsana|gonder|numara|telefon|okul)\b/i;
const EN_CORE_WORDS_RE = /\b(the|and|with|this|that|what|where|when|why|who|how|you|your|are|was|were|for|from|not|have|has|had|been|will|would|can|could|should|please|send|waiting|picture|photo|report|reported|account|content|uploaded|suspect|victim|minor|user|person|company|reviewed|because|appears|based|available|concerning|information|located)\b/i;

function normalizeCacheKey(text) {
  return String(text || '').trim().replace(/\s+/g, ' ');
}

function isNonTranslatableOrAlreadyTurkish(text) {
  const s = String(text || '').trim();
  if (!s) return true;
  // Sadece URL, e-posta, kullanıcı adı (@...), sayı/tarih/IP/MD5 veya sembol ise modele gönderme
  const stripped = s
    .replace(/https?:\/\/\S+/gi, '')
    .replace(/www\.\S+/gi, '')
    .replace(/\S+@\S+\.\S+/g, '')
    .replace(/@[a-zA-Z0-9_.-]+/g, '')
    .replace(/\b[a-f0-9]{32,64}\b/gi, '')
    .trim();
  if (!stripped || !/[a-zA-Z]{2,}/.test(stripped)) return true;

  // Türkçe karakter veya Türkçe sohbet kelimesi var ve belirgin İngilizce kelime yoksa zaten Türkçedir
  const hasTrChars = /[çğıöşüÇĞİÖŞÜ]/.test(stripped);
  const hasAsciiTr = ASCII_TR_WORDS_RE.test(stripped);
  const hasEnWords = EN_CORE_WORDS_RE.test(stripped);
  if ((hasTrChars || hasAsciiTr) && !hasEnWords) return true;
  return false;
}

function tryFastRuleTranslate(text) {
  const clean = normalizeCacheKey(text);
  if (!clean) return '';
  if (isNonTranslatableOrAlreadyTurkish(clean)) return clean;

  const lowerKey = clean.toLowerCase().replace(/[.!?]+$/g, '').trim();
  if (FAST_EXACT_MAP.has(lowerKey)) {
    const trailing = (clean.match(/([.!?]+)$/) || [])[1] || '';
    const base = FAST_EXACT_MAP.get(lowerKey);
    if (trailing && !/[.!?]$/.test(base)) return base + trailing;
    return base;
  }

  for (const [re, fn] of FAST_REGEX_RULES) {
    const m = clean.match(re);
    if (m) return fn(m);
  }
  return null;
}

function isTruncatedTranslation(source, translated) {
  const src = normalizeCacheKey(source);
  const tr = normalizeCacheKey(translated);
  if (!src || !tr) return true;
  if (src.length >= 85 && tr.length < Math.floor(src.length * 0.48)) {
    return true;
  }
  return false;
}

const MAX_CACHE_ENTRIES = 4000;
const memoryTranslationCache = new Map();

function createPersistentCacheAdapter(store) {
  let saveTimer = null;
  let loaded = false;

  const ensureLoaded = () => {
    if (loaded) return;
    loaded = true;
    if (!store || typeof store.getValue !== 'function') return;
    try {
      const saved = store.getValue('ai_translation_cache');
      if (saved && typeof saved === 'object' && !Array.isArray(saved)) {
        for (const [k, v] of Object.entries(saved)) {
          if (k && typeof v === 'string' && v && !REFUSAL_RE.test(v) && !isTruncatedTranslation(k, v)) {
            memoryTranslationCache.set(k, v);
          }
        }
      }
    } catch {}
  };

  const scheduleFlush = () => {
    if (!store || typeof store.setValue !== 'function') return;
    if (saveTimer) return;
    saveTimer = setTimeout(() => {
      saveTimer = null;
      try {
        const obj = {};
        for (const [k, v] of memoryTranslationCache.entries()) {
          obj[k] = v;
        }
        store.setValue('ai_translation_cache', obj);
      } catch {}
    }, 1500);
    if (saveTimer.unref) saveTimer.unref();
  };

  return {
    get(rawText) {
      ensureLoaded();
      const key = normalizeCacheKey(rawText).toLowerCase();
      const val = memoryTranslationCache.get(key) || null;
      if (!val) return null;
      if (REFUSAL_RE.test(val) || val.trim().toLowerCase() === key || isTruncatedTranslation(key, val)) {
        memoryTranslationCache.delete(key);
        scheduleFlush();
        return null;
      }
      return val;
    },
    set(rawText, translated) {
      ensureLoaded();
      const key = normalizeCacheKey(rawText).toLowerCase();
      const val = String(translated || '').trim();
      if (!key || !val || key === val.toLowerCase() || REFUSAL_RE.test(val) || isTruncatedTranslation(key, val)) return;
      if (memoryTranslationCache.has(key)) memoryTranslationCache.delete(key);
      memoryTranslationCache.set(key, val);
      if (memoryTranslationCache.size > MAX_CACHE_ENTRIES) {
        const oldestKey = memoryTranslationCache.keys().next().value;
        if (oldestKey !== undefined) memoryTranslationCache.delete(oldestKey);
      }
      scheduleFlush();
    }
  };
}

async function callOllamaGenerate(prompt, chosenModel, status, inputCharLen = 200) {
  return enqueueOllamaJob(async () => {
    // Kısa girdi için küçük num_ctx ve dinamik num_predict CPU üzerinde 2-3x hız kazandırır
    const dynamicPredict = Math.min(640, Math.max(56, Math.ceil(inputCharLen * 1.45)));
    const dynamicCtx = inputCharLen < 450 ? 1024 : 2048;

    const baseOptions = {
      temperature: 0.1,
      num_ctx: dynamicCtx,
      num_predict: dynamicPredict,
      num_batch: 256,
      num_thread: OPTIMAL_CPU_THREADS
    };
    const basePayload = {
      model: chosenModel,
      prompt,
      keep_alive: '30m',
      options: baseOptions
    };
    if (isThinkingModelName(chosenModel)) {
      basePayload.think = false;
    }

    try {
      return await rawOllamaStreamGenerate(basePayload);
    } catch (firstErr) {
      const errMsg = String(firstErr?.message || '');

      // Eski Ollama sürümü 'think' parametresini tanımıyorsa kaldırıp tekrar dene
      if (basePayload.think !== undefined && /think|unknown|invalid/i.test(errMsg)) {
        const retryNoThink = { ...basePayload };
        delete retryNoThink.think;
        try {
          return await rawOllamaStreamGenerate(retryNoThink);
        } catch (e2) {
          firstErr = e2;
        }
      }

      const msg2 = String(firstErr?.message || '');

      // Bağlantı koptuysa önbelleği temizleyip servisi yeniden uyandır ve dene
      if (/ECONNREFUSED|ECONNRESET|socket hang up|EOF/i.test(msg2)) {
        cachedReadyStatus = null;
        const refreshed = await ensureOllamaReady(20000, false);
        const fallbackModel = resolveInstalledModel(chosenModel, refreshed);
        try {
          return await rawOllamaStreamGenerate({
            model: fallbackModel,
            prompt,
            keep_alive: '30m',
            options: { temperature: 0.1, num_ctx: 1024, num_predict: dynamicPredict, num_gpu: 0, num_thread: OPTIMAL_CPU_THREADS }
          });
        } catch (e3) {
          throw new Error(formatFriendlyOllamaError(e3, fallbackModel));
        }
      }

      // Bellek yetersizliği / GPU sürücü hatası / runner çökmesi durumunda:
      // Varsa daha küçük boyuttaki kurulu modele geç ve saf CPU + düşük bellek (num_gpu: 0, num_ctx: 1024) ile dene
      if (/more system memory|unable to allocate|terminated|runner|CUDA|ROCm|Vulkan|GGML|status 2|HTTP 500/i.test(msg2)) {
        const entries = Array.isArray(status?.modelEntries) ? status.modelEntries : [];
        const smaller = [...entries]
          .filter((m) => m.name && m.name !== chosenModel)
          .sort((a, b) => (a.size || Number.MAX_SAFE_INTEGER) - (b.size || Number.MAX_SAFE_INTEGER))[0];
        const safeModel = smaller?.name || chosenModel;
        console.warn(`[AI] Güvenli CPU/Düşük RAM moduna geçiliyor (Model: ${safeModel}) — İlk hata: ${msg2}`);
        try {
          return await rawOllamaStreamGenerate({
            model: safeModel,
            prompt,
            keep_alive: '30m',
            options: { temperature: 0.1, num_ctx: 1024, num_predict: dynamicPredict, num_gpu: 0, num_thread: OPTIMAL_CPU_THREADS }
          });
        } catch (e4) {
          throw new Error(formatFriendlyOllamaError(e4, safeModel));
        }
      }

      throw new Error(formatFriendlyOllamaError(firstErr, chosenModel));
    }
  });
}

function cleanModelOutput(raw) {
  let out = String(raw || '').replace(/<think>[\s\S]*?<\/think>/gi, '').trim();
  out = out.replace(/^[\"'«»“”]+|[\"'«»“”]+$/g, '').trim();
  return out;
}

function parseNumberedTranslations(rawResponse, expectedCount) {
  const resultMap = new Map();
  const lines = String(rawResponse || '').split(/\r?\n/);
  let currentIdx = -1;
  for (const rawLine of lines) {
    const line = rawLine.trim();
    if (!line) continue;
    const m = line.match(/^(\d+)[\.\)\-:]\s*(.+)/);
    if (m) {
      const num = parseInt(m[1], 10) - 1;
      const val = m[2].trim();
      if ( num >= 0 && num < expectedCount ) {
        currentIdx = num;
        if (!REFUSAL_RE.test(val)) {
          resultMap.set(num, val);
        }
      } else {
        currentIdx = -1;
      }
    } else if (currentIdx >= 0 && resultMap.has(currentIdx)) {
      // Çok satırlı çeviri devam satırını mevcut maddeye ekle
      resultMap.set(currentIdx, `${resultMap.get(currentIdx)} ${line}`.trim());
    }
  }
  return resultMap;
}

function aiRoutes(opts = {}) {
  const router = express.Router();
  const translationCache = createPersistentCacheAdapter(opts?.store || null);

  router.get('/api/ai/status', async (req, res) => {
    const autoStart = req.query.autostart === '1' || req.query.autostart === 'true';
    try {
      if (autoStart) {
        const status = await ensureOllamaReady(20000, false);
        return res.json({ available: status.available, models: status.models, preferred: status.preferred });
      }
      const tagInfo = await fetchOllamaTags(5000);
      if (!tagInfo) {
        cachedReadyStatus = null;
        return res.json({ available: false, models: [], preferred: null });
      }
      const preferred = pickPreferredModel(tagInfo.modelEntries);
      const available = tagInfo.models.length > 0;
      if (available) {
        cachedReadyStatus = { available: true, serviceRunning: true, models: tagInfo.models, modelEntries: tagInfo.modelEntries, preferred };
        cachedReadyAt = Date.now();
      }
      res.json({ available, models: tagInfo.models, preferred });
    } catch {
      res.json({ available: false, models: [], preferred: null });
    }
  });

  router.post('/api/ai/start', async (req, res) => {
    try {
      const status = await ensureOllamaReady(25000, false);
      if (status.available) {
        return res.json({ success: true, available: true, models: status.models, preferred: status.preferred });
      }
      res.json({
        success: false,
        available: false,
        message: 'Yerel Sistem servisi veya dil dosyaları bulunamadı. Lütfen yerel sistem kurulumunun mevcut olduğundan emin olun.'
      });
    } catch (e) {
      res.status(500).json({ success: false, error: e.message });
    }
  });

  router.post('/api/ai/translate', async (req, res) => {
    // Yedek PC / CPU üzerinde uzun sürebilecek çevirilerde HTTP soketinin erken kapanmasını engelle
    req.setTimeout(300000);
    res.setTimeout(300000);

    try {
      const { text, texts, model } = req.body || {};
      const isBatch = Array.isArray(texts);
      const rawList = isBatch ? texts : [text];
      const toProcess = rawList.map((t) => String(t || '').trim()).filter(Boolean);

      if (toProcess.length === 0) {
        return res.json({ success: true, result: isBatch ? [] : '' });
      }

      // 0. Önce anlık sözlük / Türkçe elemesi / kalıcı SQLite önbelleğinden 0 ms'de çöz!
      const uniqueMap = new Map();
      const pendingForLlm = [];
      for (const item of toProcess) {
        if (uniqueMap.has(item)) continue;
        const fastHit = tryFastRuleTranslate(item);
        if (fastHit !== null) {
          uniqueMap.set(item, fastHit);
          continue;
        }
        const cachedHit = translationCache.get(item);
        if (cachedHit) {
          uniqueMap.set(item, cachedHit);
          continue;
        }
        uniqueMap.set(item, '');
        pendingForLlm.push(item);
      }

      // Tüm maddeler sözlükten veya önbellekten çözüldüyse Ollama'yı hiç yormadan anında dön!
      if (pendingForLlm.length === 0) {
        const instantResults = toProcess.map((t) => uniqueMap.get(t) || t);
        const changedFlags = toProcess.map((t, idx) => instantResults[idx].trim().toLowerCase() !== t.trim().toLowerCase());
        return res.json({
          success: true,
          cached: true,
          model: cachedReadyStatus?.preferred || model || 'yerel-onbellek',
          result: isBatch ? instantResults : instantResults[0],
          changedFlags,
          translatedCount: changedFlags.filter(Boolean).length
        });
      }

      const status = await ensureOllamaReady(25000, true);
      if (!status.available) {
        return res.status(503).json({
          success: false,
          error: status.serviceRunning
            ? 'Yerel Sistem servisi çalışıyor ancak dil dosyaları bulunamadı.'
            : 'Yerel Sistem servisi başlatılamadı veya yanıt vermiyor.'
        });
      }

      // Eğer bilgisayarda daha küçük/hızlı bir model (preferred) varsa ve istemci varsayılan göndermişse hızlı olanı seç
      const chosenModel = resolveInstalledModel(status.preferred || model, status);
      const hasCjk = (s) => /[\u4e00-\u9fff\u3040-\u30ff\uac00-\ud7af]/.test(String(s || ''));

      const translateMaskedOnce = async (singleItem, allowThrow = false) => {
        const { masked, tokens } = maskForensicTermsForLlm(singleItem);
        try {
          const singlePrompt =
            'Translate this official compliance/report text into formal Turkish (Latin alphabet only, preserve any XKOD tokens as-is, output ONLY the Turkish translation):\n' +
            masked;
          const raw = await callOllamaGenerate(singlePrompt, chosenModel, status, masked.length);
          const cleaned = cleanModelOutput(raw).replace(/[\u4e00-\u9fff\u3040-\u30ff\uac00-\ud7af]+/g, '').trim();
          if (cleaned && !REFUSAL_RE.test(cleaned)) {
            const unmasked = unmaskForensicTermsFromLlm(cleaned, tokens).trim();
            if (
              unmasked &&
              !REFUSAL_RE.test(unmasked) &&
              unmasked.toLowerCase() !== singleItem.toLowerCase() &&
              !isTruncatedTranslation(singleItem, unmasked)
            ) {
              return unmasked;
            }
          }
        } catch (err) {
          if (allowThrow) throw err;
        }
        return null;
      };

      const singleTranslate = async (singleItem, allowThrow = false) => {
        const directOut = await translateMaskedOnce(singleItem, allowThrow);
        if (directOut) {
          translationCache.set(singleItem, directOut);
          return directOut;
        }

        // Çok cümleli bir metin model tarafından reddedildiyse, yarım bırakıldıysa veya çevrilemediyse cümlelere bölerek tek tek çevir
        const sentences = String(singleItem || '')
          .split(/(?<=[.!?])\s+|\s+(?=(?:The\s+(?:account|reported|user)\b|IP\s+address\s+data\b))/)
          .map((s) => s.trim())
          .filter(Boolean);
        if (sentences.length > 1) {
          const translatedParts = [];
          let anyChanged = false;
          for (const sent of sentences) {
            const fastSent = tryFastRuleTranslate(sent);
            if (fastSent !== null && fastSent.toLowerCase() !== sent.toLowerCase()) {
              translatedParts.push(fastSent);
              anyChanged = true;
              continue;
            }
            const cachedSent = translationCache.get(sent);
            if (cachedSent) {
              translatedParts.push(cachedSent);
              anyChanged = true;
              continue;
            }
            const trSent = await translateMaskedOnce(sent, false);
            if (trSent) {
              translationCache.set(sent, trSent);
              translatedParts.push(trSent);
              anyChanged = true;
            } else {
              const { masked, tokens } = maskForensicTermsForLlm(sent);
              translatedParts.push(tokens.length > 0 ? unmaskForensicTermsFromLlm(masked, tokens) : sent);
            }
          }
          if (anyChanged) {
            const joinedOut = translatedParts.join(' ').trim();
            translationCache.set(singleItem, joinedOut);
            return joinedOut;
          }
        }

        return singleItem;
      };

      // 1. Tek bir bekleyen metin varsa doğrudan çevir:
      if (pendingForLlm.length === 1) {
        const onlyItem = pendingForLlm[0];
        const trOne = await singleTranslate(onlyItem, true);
        uniqueMap.set(onlyItem, trOne);
        const outResults = toProcess.map((t) => uniqueMap.get(t) || t);
        const changedFlags = toProcess.map((t, idx) => outResults[idx].trim().toLowerCase() !== t.trim().toLowerCase());
        return res.json({
          success: true,
          model: chosenModel,
          result: isBatch ? outResults : outResults[0],
          changedFlags,
          translatedCount: changedFlags.filter(Boolean).length
        });
      }

      // 2. Birden fazla bekleyen metin için 8'erli paketler (adli terim maskelemeli)
      const CHUNK_SIZE = 8;
      for (let start = 0; start < pendingForLlm.length; start += CHUNK_SIZE) {
        const chunk = pendingForLlm.slice(start, start + CHUNK_SIZE);

        if (chunk.length === 1) {
          const trOne = await singleTranslate(chunk[0], start === 0);
          uniqueMap.set(chunk[0], trOne);
          continue;
        }

        const maskedChunk = chunk.map((t) => maskForensicTermsForLlm(t));
        const joinedItems = maskedChunk.map((m, i) => `${i + 1}. ${m.masked}`).join('\n');
        const batchPrompt =
          'Translate each numbered English line into natural Turkish (Latin alphabet only, keep exact numbering and any XKOD tokens, output ONLY translations):\n' +
          joinedItems;

        const genRaw = await callOllamaGenerate(batchPrompt, chosenModel, status, joinedItems.length);
        const parsedMap = parseNumberedTranslations(cleanModelOutput(genRaw), chunk.length);
        parsedMap.forEach((trVal, idx) => {
          const cleaned = cleanModelOutput(trVal).replace(/[\u4e00-\u9fff\u3040-\u30ff\uac00-\ud7af]+/g, '').trim();
          if (cleaned && !REFUSAL_RE.test(cleaned)) {
            const unmasked = unmaskForensicTermsFromLlm(cleaned, maskedChunk[idx].tokens).trim();
            if (unmasked && unmasked.toLowerCase() !== chunk[idx].toLowerCase()) {
              uniqueMap.set(chunk[idx], unmasked);
              translationCache.set(chunk[idx], unmasked);
            }
          }
        });

        // Yalnızca numarası eksik kalmış veya gerçekten İngilizce cümle olup çevrilmemiş satırları telafi et
        for (const item of chunk) {
          const curVal = uniqueMap.get(item);
          const needsRetry =
            !curVal ||
            hasCjk(curVal) ||
            REFUSAL_RE.test(curVal) ||
            (curVal.toLowerCase() === item.toLowerCase() && EN_CORE_WORDS_RE.test(item));
          if (needsRetry) {
            const retried = await singleTranslate(item, false);
            if (retried) uniqueMap.set(item, retried);
          }
        }
      }

      const finalResults = toProcess.map((t) => uniqueMap.get(t) || t);
      const changedFlags = toProcess.map((t, idx) => finalResults[idx].trim().toLowerCase() !== t.trim().toLowerCase());
      res.json({
        success: true,
        model: chosenModel,
        result: isBatch ? finalResults : finalResults[0],
        changedFlags,
        translatedCount: changedFlags.filter(Boolean).length
      });
    } catch (err) {
      console.error('[AI Çeviri Hatası]', err);
      res.status(500).json({ success: false, error: err.message || 'Çeviri işlemi tamamlanamadı.' });
    }
  });

  return router;
}

aiRoutes.findOllamaExe = findOllamaExe;
aiRoutes.tryStartOllama = tryStartOllama;
aiRoutes.ensureOllamaReady = ensureOllamaReady;

module.exports = aiRoutes;
