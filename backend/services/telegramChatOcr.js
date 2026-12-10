/**
 * S3 Büro Amirliği — Dış Çekim Telefon Ekranı & Telegram Sohbet / Profil OCR Motoru
 * Birincil Motor: %100 Çevrimdışı RapidOCR (PP-OCRv6 ONNX) + Microsoft Windows Türkçe OCR (winocr)
 * Yedek Motor: Yerel Tesseract v7 + @napi-rs/canvas görüntü işleme
 */
const fs = require('fs');
const os = require('os');
const path = require('path');
const { spawn } = require('child_process');
const readline = require('readline');
const { createCanvas, loadImage } = require('@napi-rs/canvas');
const tesseract = require('tesseract.js');

const LANG_PATH = path.resolve(__dirname, '../../frontend/public/tesseract');
const HAS_RAW_TRAINEDDATA = fs.existsSync(path.join(LANG_PATH, 'tur.traineddata'));
const MODERN_WORKER_SCRIPT = path.resolve(__dirname, 'modernOcrWorker.py');

// ─── Kalıcı Python Modern OCR Köprüsü (RapidOCR + Windows Türkçe OCR) ────────
let modernBridge = null;
let modernBridgeInitPromise = null;
let modernBridgeUnavailableUntil = 0;
let modernReqSeq = 1;
let lastModernOcrError = '';
let lastModernPyExe = '';
// 0 = RapidOCR + Bellek-Güvenli WinRT OCR, 1 = Sadece RapidOCR (--no-winocr), 2 = Tek-Thread Güvenli RapidOCR (--no-winocr --safe-threads)
let modernWorkerMode = 0;

let ensureLocalPythonPromise = null;

/**
 * Proje içindeki taşınabilir backend/python_ocr klasörünü, Windows Grup İlkesinin
 * izin verdiği %LOCALAPPDATA%\Python\pythoncore-3.14-64 konumuna otomatik senkronize eder.
 */
function ensureLocalPythonOcr() {
  if (ensureLocalPythonPromise) return ensureLocalPythonPromise;

  ensureLocalPythonPromise = new Promise((resolve) => {
    try {
      const srcDir = path.resolve(__dirname, '../python_ocr');
      if (!fs.existsSync(path.join(srcDir, 'python.exe'))) {
        return resolve(false);
      }
      const localApp = process.env.LOCALAPPDATA || path.join(os.homedir(), 'AppData', 'Local');
      if (!localApp) return resolve(false);

      const dstDir = path.join(localApp, 'Python', 'pythoncore-3.14-64');
      const dstExe = path.join(dstDir, 'python.exe');
      const dstMsvcp = path.join(dstDir, 'msvcp140.dll');
      const dstModel = path.join(dstDir, 'Lib', 'site-packages', 'rapidocr', 'models', 'PP-OCRv6_rec_small.onnx');
      const dstOrt = path.join(dstDir, 'Lib', 'site-packages', 'onnxruntime');
      // VC++ runtime dosyaları (vcruntime140 / msvcp140) kaynak ile hedefte aynı boyutta olmalı;
      // eski/yeni sürüm karışırsa Python "heap corruption" (0xC0000374) ile çöker.
      let runtimeMatches = true;
      for (const dllName of ['vcruntime140.dll', 'vcruntime140_1.dll', 'msvcp140.dll']) {
        try {
          const s = fs.statSync(path.join(srcDir, dllName));
          const d = fs.statSync(path.join(dstDir, dllName));
          if (s.size !== d.size) runtimeMatches = false;
        } catch {
          runtimeMatches = false;
        }
      }
      if (runtimeMatches && fs.existsSync(dstExe) && fs.existsSync(dstMsvcp) && fs.existsSync(dstModel) && fs.existsSync(dstOrt)) {
        return resolve(true);
      }

      fs.mkdirSync(path.dirname(dstDir), { recursive: true });
      const proc = spawn(
        'robocopy',
        [srcDir, dstDir, '/E', '/IS', '/IT', '/NFL', '/NDL', '/NJH', '/NJS', '/nc', '/ns', '/np'],
        { windowsHide: true, stdio: 'ignore' }
      );
      proc.on('close', () => {
        ensureLocalPythonPromise = null;
        resolve(fs.existsSync(dstExe) && fs.existsSync(dstModel));
      });
      proc.on('error', () => {
        ensureLocalPythonPromise = null;
        resolve(false);
      });
    } catch {
      ensureLocalPythonPromise = null;
      resolve(false);
    }
  });

  return ensureLocalPythonPromise;
}

function resolvePythonExecutable() {
  const candidates = [];
  if (process.env.PYTHON_PATH) candidates.push(process.env.PYTHON_PATH);
  const localApp = process.env.LOCALAPPDATA || path.join(os.homedir(), 'AppData', 'Local');
  if (localApp) {
    candidates.push(path.join(localApp, 'Python', 'pythoncore-3.14-64', 'python.exe'));
    candidates.push(path.join(localApp, 'Python', 'bin', 'python.exe'));
    for (const root of [path.join(localApp, 'Python'), path.join(localApp, 'Programs', 'Python')]) {
      try {
        if (fs.existsSync(root)) {
          for (const entry of fs.readdirSync(root)) {
            if (/^python/i.test(entry)) {
              candidates.push(path.join(root, entry, 'python.exe'));
            }
          }
        }
      } catch {}
    }
  }
  candidates.push('C:\\Users\\331533\\AppData\\Local\\Python\\bin\\python.exe');
  // Grup ilkesi engeli olmayan ortamlar için son yedek
  candidates.push(path.resolve(__dirname, '../python_ocr/python.exe'));
  candidates.push(path.resolve(__dirname, '../../python_ocr/python.exe'));

  for (const c of candidates) {
    try {
      if (c && fs.existsSync(c)) return c;
    } catch {}
  }
  return 'python';
}

async function getModernOcrBridge() {
  if (modernBridge && modernBridge.alive) return modernBridge;
  if (Date.now() < modernBridgeUnavailableUntil) return null;
  if (modernBridgeInitPromise) return modernBridgeInitPromise;
  if (!fs.existsSync(MODERN_WORKER_SCRIPT)) {
    modernBridgeUnavailableUntil = Date.now() + 60_000;
    return null;
  }

  await ensureLocalPythonOcr();

  modernBridgeInitPromise = new Promise((resolve) => {
    const pyExe = resolvePythonExecutable();
    lastModernPyExe = pyExe;
    let settled = false;
    let proc = null;
    let stderrBuf = '';

    try {
      const workerArgs = ['-u', MODERN_WORKER_SCRIPT];
      if (modernWorkerMode >= 1) workerArgs.push('--no-winocr');
      if (modernWorkerMode >= 2) workerArgs.push('--safe-threads');
      proc = spawn(pyExe, workerArgs, {
        stdio: ['pipe', 'pipe', 'pipe'],
        windowsHide: true,
      });
    } catch (err) {
      lastModernOcrError = err?.message || 'Python OCR başlatılamadı';
      console.error('[ModernOCR spawn hatası]:', pyExe, lastModernOcrError);
      modernBridgeUnavailableUntil = Date.now() + 60_000;
      modernBridgeInitPromise = null;
      return resolve(null);
    }

    if (proc.stderr) {
      proc.stderr.on('data', (chunk) => {
        const s = String(chunk || '').trim();
        if (s) {
          stderrBuf = (stderrBuf + '\n' + s).slice(-800);
          lastModernOcrError = stderrBuf.trim();
        }
      });
    }

    const pending = new Map();
    const bridge = {
      proc,
      alive: false,
      request(payload, timeoutMs = 25000) {
        return new Promise((resReq, rejReq) => {
          if (!bridge.alive || !proc.stdin.writable) {
            return rejReq(new Error('Modern OCR işçisi aktif değil'));
          }
          const id = modernReqSeq++;
          const timer = setTimeout(() => {
            pending.delete(id);
            rejReq(new Error('Modern OCR zaman aşımı'));
          }, timeoutMs);
          pending.set(id, { resolve: resReq, reject: rejReq, timer });
          proc.stdin.write(JSON.stringify({ ...payload, id }) + '\n');
        });
      },
    };

    const startupTimer = setTimeout(() => {
      if (!settled) {
        settled = true;
        lastModernOcrError = lastModernOcrError || 'Modern OCR başlatma zaman aşımı (45 sn)';
        console.error('[ModernOCR timeout]:', lastModernPyExe, lastModernOcrError);
        try { proc.kill(); } catch {}
        modernBridgeUnavailableUntil = Date.now() + 30_000;
        modernBridgeInitPromise = null;
        resolve(null);
      }
    }, 45000);

    const rl = readline.createInterface({ input: proc.stdout, crlfDelay: Infinity });
    rl.on('line', (line) => {
      const trimmed = String(line || '').trim();
      if (!trimmed || !trimmed.startsWith('{')) return;
      let msg;
      try {
        msg = JSON.parse(trimmed);
      } catch {
        return;
      }
      if (msg.ready && !settled) {
        settled = true;
        clearTimeout(startupTimer);
        bridge.alive = true;
        modernBridge = bridge;
        modernBridgeInitPromise = null;
        resolve(bridge);
        return;
      }
      if (msg.id != null && pending.has(msg.id)) {
        const entry = pending.get(msg.id);
        pending.delete(msg.id);
        clearTimeout(entry.timer);
        if (msg.ok) entry.resolve(msg);
        else entry.reject(new Error(msg.error || 'Modern OCR hatası'));
      }
    });

    const cleanup = (errOrCode) => {
      if (errOrCode && typeof errOrCode === 'object' && errOrCode.message) {
        lastModernOcrError = errOrCode.message;
        console.error('[ModernOCR process hatası]:', lastModernPyExe, errOrCode.message);
      } else if (typeof errOrCode === 'number' && errOrCode !== 0 && !lastModernOcrError) {
        lastModernOcrError = `Python OCR çıkış kodu: ${errOrCode}`;
      }
      bridge.alive = false;
      if (modernBridge === bridge) modernBridge = null;
      for (const [, entry] of pending.entries()) {
        clearTimeout(entry.timer);
        entry.reject(new Error('Modern OCR süreci kapandı'));
      }
      pending.clear();
      if (!settled) {
        settled = true;
        clearTimeout(startupTimer);
        modernBridgeUnavailableUntil = Date.now() + 30_000;
        modernBridgeInitPromise = null;
        resolve(null);
      }
    };

    proc.on('error', cleanup);
    proc.on('close', cleanup);
  });

  return modernBridgeInitPromise;
}

process.on('exit', () => {
  if (modernBridge && modernBridge.proc) {
    try { modernBridge.proc.kill(); } catch {}
  }
});

async function runModernOcrCanvas(screenCanvas, isChat = true) {
  let pngBase64 = null;
  for (let attempt = 0; attempt < 3; attempt++) {
    const bridge = await getModernOcrBridge();
    if (!bridge) {
      if (modernWorkerMode < 2) {
        modernWorkerMode++;
        modernBridgeUnavailableUntil = 0;
        continue;
      }
      return null;
    }
    try {
      if (!pngBase64) {
        pngBase64 = screenCanvas.toBuffer('image/png').toString('base64');
      }
      return await bridge.request({
        imageBase64: pngBase64,
        isChat,
      });
    } catch (err) {
      // Süreç native çökme (örn. eski Windows'ta 0xC0000374) yaşadıysa bir üst güvenli moda geçip aynı görseli anında tekrar oku
      if (!bridge.alive && modernWorkerMode < 2) {
        console.warn(`[ModernOCR] Mod ${modernWorkerMode} çöktü (${lastModernOcrError || err?.message}), Mod ${modernWorkerMode + 1} ile yeniden deneniyor...`);
        modernWorkerMode++;
        modernBridgeUnavailableUntil = 0;
        shutdownModernOcrBridge();
        continue;
      }
      return null;
    }
  }
  return null;
}

let sharedWorkerPromise = null;
let workerQueue = Promise.resolve();

async function getOcrWorker() {
  if (!sharedWorkerPromise) {
    sharedWorkerPromise = (async () => {
      const w = await tesseract.createWorker('tur', 1, {
        langPath: LANG_PATH,
        gzip: !HAS_RAW_TRAINEDDATA,
        logger: () => {},
      });
      await w.setParameters({
        preserve_interword_spaces: '1',
      });
      return w;
    })().catch((err) => {
      sharedWorkerPromise = null;
      throw err;
    });
  }
  return sharedWorkerPromise;
}

function withWorkerLock(fn) {
  const next = workerQueue.then(() => fn());
  workerQueue = next.catch(() => {});
  return next;
}

// ─── 1. Dış Çekim Telefon Ekranı Sınır Tespiti ve Perspektif Düzeltme ───────
function fitLine(pts) {
  const n = pts.length;
  if (n < 2) return null;
  let sy = 0, sx = 0, sxy = 0, syy = 0;
  for (const p of pts) {
    sy += p.y;
    sx += p.x;
    sxy += p.x * p.y;
    syy += p.y * p.y;
  }
  const denom = n * syy - sy * sy;
  if (Math.abs(denom) < 1e-6) return { slope: 0, intercept: sx / n };
  const slope = (n * sxy - sx * sy) / denom;
  const intercept = (sx - slope * sy) / n;
  return { slope, intercept };
}

function rotateCanvas(srcCanvas, deg) {
  const cleanDeg = ((Number(deg) || 0) % 360 + 360) % 360;
  const w = srcCanvas.width;
  const h = srcCanvas.height;
  const swap = cleanDeg === 90 || cleanDeg === 270;
  const out = createCanvas(swap ? h : w, swap ? w : h);
  const ctx = out.getContext('2d');
  ctx.translate(out.width / 2, out.height / 2);
  ctx.rotate((cleanDeg * Math.PI) / 180);
  ctx.drawImage(srcCanvas, -w / 2, -h / 2);
  return out;
}

function flipScreenObject180(srcObj, newRotationDeg) {
  const flippedCanvas = rotateCanvas(srcObj.canvas, 180);
  const flippedCtx = flippedCanvas.getContext('2d');
  const flippedData = flippedCtx.getImageData(0, 0, flippedCanvas.width, flippedCanvas.height).data;
  return {
    ...srcObj,
    canvas: flippedCanvas,
    ctx: flippedCtx,
    data: flippedData,
    width: flippedCanvas.width,
    height: flippedCanvas.height,
    rotationDeg: newRotationDeg,
  };
}

function tryRectifyVerticalPhone(srcCanvas) {
  const W = srcCanvas.width;
  const H = srcCanvas.height;
  const ctx0 = srcCanvas.getContext('2d');
  const fullData = ctx0.getImageData(0, 0, W, H).data;

  // Sol ve sağ kenarların parlak kağıt olup olmadığını kontrol et (screenshot vs dış çekim telefon fotoğrafı ayrımı)
  let borderBright = 0, borderSamples = 0;
  for (let y = Math.floor(H * 0.2); y < Math.floor(H * 0.8); y += 8) {
    for (const x of [Math.floor(W * 0.03), Math.floor(W * 0.97)]) {
      const idx = (y * W + x) * 4;
      const lum = 0.299 * fullData[idx] + 0.587 * fullData[idx + 1] + 0.114 * fullData[idx + 2];
      borderSamples++;
      if (lum > 115) borderBright++;
    }
  }

  const validL = [];
  const validR = [];
  if (borderSamples > 0 && borderBright / borderSamples >= 0.45) {
    const maxBezelStep = Math.max(8, Math.round(W * 0.022));
    for (let y = Math.floor(H * 0.14); y < Math.floor(H * 0.84); y += 3) {
      let lx = -1, rx = -1;

      // 1) Önce dış beyaz kağıttan (Emniyet logosunun içinden: 0.125*W ve 0.875*W) İÇERİ doğru tara
      //    (Böylece telefon ekranı içindeki koyu video/fotoğraf önizlemeleri çerçeve sanılmaz!)
      const startL = Math.floor(W * 0.125);
      const startR = Math.floor(W * 0.875);
      const lumStartL = 0.299 * fullData[(y * W + startL) * 4] + 0.587 * fullData[(y * W + startL) * 4 + 1] + 0.114 * fullData[(y * W + startL) * 4 + 2];
      const lumStartR = 0.299 * fullData[(y * W + startR) * 4] + 0.587 * fullData[(y * W + startR) * 4 + 1] + 0.114 * fullData[(y * W + startR) * 4 + 2];

      if (lumStartL > 115) {
        for (let x = startL; x < Math.floor(W * 0.46); x++) {
          const idx = (y * W + x) * 4;
          const lum = 0.299 * fullData[idx] + 0.587 * fullData[idx + 1] + 0.114 * fullData[idx + 2];
          if (lum < 76) {
            let darkRun = 0;
            for (let k = 0; k < 10 && x + k < W; k++) {
              const i2 = (y * W + (x + k)) * 4;
              if (0.299 * fullData[i2] + 0.587 * fullData[i2 + 1] + 0.114 * fullData[i2 + 2] < 84) darkRun++;
            }
            if (darkRun >= 7) {
              // Siyah dış çerçeveden iç ekran camına yürü
              let inner = x + 4;
              while (inner < x + maxBezelStep && inner < W - 1) {
                const ii = (y * W + inner) * 4;
                if (0.299 * fullData[ii] + 0.587 * fullData[ii + 1] + 0.114 * fullData[ii + 2] >= 78) break;
                inner++;
              }
              lx = inner;
              break;
            }
          }
        }
      }

      if (lumStartR > 115) {
        for (let x = startR; x > Math.floor(W * 0.54); x--) {
          const idx = (y * W + x) * 4;
          const lum = 0.299 * fullData[idx] + 0.587 * fullData[idx + 1] + 0.114 * fullData[idx + 2];
          if (lum < 76) {
            let darkRun = 0;
            for (let k = 0; k < 10 && x - k >= 0; k++) {
              const i2 = (y * W + (x - k)) * 4;
              if (0.299 * fullData[i2] + 0.587 * fullData[i2 + 1] + 0.114 * fullData[i2 + 2] < 84) darkRun++;
            }
            if (darkRun >= 7) {
              let inner = x - 4;
              while (inner > x - maxBezelStep && inner > 1) {
                const ii = (y * W + inner) * 4;
                if (0.299 * fullData[ii] + 0.587 * fullData[ii + 1] + 0.114 * fullData[ii + 2] >= 78) break;
                inner--;
              }
              rx = inner;
              break;
            }
          }
        }
      }

      // 2) Yedek: telefon kadraja çok yakın çekilmişse merkezden dışa tara
      const cx = Math.floor(W * 0.48);
      if (lx < 0) {
        for (let x = cx; x > Math.floor(W * 0.06); x--) {
          const idx = (y * W + x) * 4;
          const lum = 0.299 * fullData[idx] + 0.587 * fullData[idx + 1] + 0.114 * fullData[idx + 2];
          if (lum < 72) {
            let darkRun = 0;
            for (let k = 0; k < 10 && x - k >= 0; k++) {
              const i2 = (y * W + (x - k)) * 4;
              if (0.299 * fullData[i2] + 0.587 * fullData[i2 + 1] + 0.114 * fullData[i2 + 2] < 80) darkRun++;
            }
            if (darkRun >= 7) {
              lx = x + 3;
              break;
            }
          }
        }
      }
      if (rx < 0) {
        for (let x = cx; x < Math.floor(W * 0.94); x++) {
          const idx = (y * W + x) * 4;
          const lum = 0.299 * fullData[idx] + 0.587 * fullData[idx + 1] + 0.114 * fullData[idx + 2];
          if (lum < 72) {
            let darkRun = 0;
            for (let k = 0; k < 10 && x + k < W; k++) {
              const i2 = (y * W + (x + k)) * 4;
              if (0.299 * fullData[i2] + 0.587 * fullData[i2 + 1] + 0.114 * fullData[i2 + 2] < 80) darkRun++;
            }
            if (darkRun >= 7) {
              rx = x - 3;
              break;
            }
          }
        }
      }

      if (lx > W * 0.10 && rx < W * 0.90 && rx - lx > W * 0.20 && rx - lx < W * 0.78) {
        validL.push({ y, x: lx });
        validR.push({ y, x: rx });
      }
    }
  }

  if (validL.length >= 12 && validR.length >= 12) {
    const medL = [...validL].map((p) => p.x).sort((a, b) => a - b)[Math.floor(validL.length / 2)];
    const medR = [...validR].map((p) => p.x).sort((a, b) => a - b)[Math.floor(validR.length / 2)];
    const cleanL = validL.filter((p) => Math.abs(p.x - medL) < W * 0.06);
    const cleanR = validR.filter((p) => Math.abs(p.x - medR) < W * 0.06);
    const lineL = fitLine(cleanL.length >= 6 ? cleanL : validL);
    const lineR = fitLine(cleanR.length >= 6 ? cleanR : validR);

    if (lineL && lineR && Math.abs(lineL.slope) < 0.15 && Math.abs(lineR.slope) < 0.15) {
      const usedPts = cleanL.length >= 6 ? cleanL : validL;
      const minSideY = usedPts.reduce((acc, p) => Math.min(acc, p.y), H);
      const maxSideY = usedPts.reduce((acc, p) => Math.max(acc, p.y), 0);

      // Satırın ekran genişliği boyunca (%82+) koyu telefon çerçevesi olup olmadığını ölçer.
      // (Böylece sohbet içindeki tek taraflı koyu fotoğraf/video kareleri telefonun üst/alt çerçevesi sanılmaz!)
      const isBezelRowAt = (y) => {
        const lxAt = Math.max(0, Math.floor(lineL.slope * y + lineL.intercept));
        const rxAt = Math.min(W - 1, Math.ceil(lineR.slope * y + lineR.intercept));
        const span = rxAt - lxAt;
        if (span < 40) return false;
        const xStart = lxAt + Math.floor(span * 0.08);
        const xEnd = rxAt - Math.floor(span * 0.08);
        const step = Math.max(2, Math.floor((xEnd - xStart) / 24));
        let darkCnt = 0;
        let totalCnt = 0;
        let lumSum = 0;
        for (let xx = xStart; xx <= xEnd; xx += step) {
          const idx = (y * W + xx) * 4;
          const lum = 0.299 * fullData[idx] + 0.587 * fullData[idx + 1] + 0.114 * fullData[idx + 2];
          lumSum += lum;
          totalCnt++;
          if (lum < 74) darkCnt++;
        }
        return totalCnt > 0 && darkCnt / totalCnt >= 0.82 && lumSum / totalCnt < 64;
      };

      // Üst ekran sınırı (sy0): üstten aşağıya kağıt -> üst siyah çerçeve -> aydınlık ekran geçişini bul
      let sy0 = 0;
      const topSearchMax = Math.min(minSideY, Math.floor(H * 0.28));
      let seenTopBezel = false;
      for (let y = 0; y < topSearchMax; y++) {
        if (isBezelRowAt(y)) {
          seenTopBezel = true;
          sy0 = y + 2;
        } else if (seenTopBezel) {
          if (y + 3 < topSearchMax && !isBezelRowAt(y + 2) && !isBezelRowAt(y + 3)) {
            sy0 = y;
            break;
          }
        }
      }

      // Alt ekran sınırı (ey): AŞAĞIDAN YUKARIYA kağıt -> alt siyah çerçeve -> aydınlık ekran geçişini bul!
      let ey = H - 1;
      const bottomSearchMin = Math.max(Math.floor(H * 0.72), maxSideY - Math.round(H * 0.04));
      let seenBottomBezel = false;
      for (let y = H - 2; y >= bottomSearchMin; y--) {
        if (isBezelRowAt(y)) {
          seenBottomBezel = true;
          ey = y - 2;
        } else if (seenBottomBezel) {
          if (y - 3 >= bottomSearchMin && !isBezelRowAt(y - 2) && !isBezelRowAt(y - 3)) {
            ey = y;
            break;
          }
        }
      }

      const midY = (sy0 + ey) / 2;
      const rawScreenW = Math.max(80, (lineR.slope * midY + lineR.intercept) - (lineL.slope * midY + lineL.intercept));
      const rawScreenH = Math.max(120, ey - sy0);
      // Yüksek çözünürlüklü ekran doğrultma (eski sabit 440px küçültmesi harfleri ve ":" işaretini bulandırıyordu)
      const sw = Math.max(920, Math.min(1320, Math.round(rawScreenW * 1.35)));
      const sh = Math.max(420, Math.round(rawScreenH * (sw / rawScreenW)));

      const sc = createCanvas(sw, sh);
      const sctx = sc.getContext('2d');
      const simg = sctx.createImageData(sw, sh);
      const sdata = simg.data;

      // Bilinear enterpolasyon ile pürüzsüz ekran doğrultma (küçük/sıkıştırılmış Word görsellerinde harfleri keskinleştirir)
      for (let y = 0; y < sh; y++) {
        const fy = Math.min(H - 1.001, Math.max(0, sy0 + (y / sh) * rawScreenH));
        const y0 = Math.floor(fy);
        const y1 = Math.min(H - 1, y0 + 1);
        const wy = fy - y0;
        const lx = lineL.slope * fy + lineL.intercept;
        const rx = lineR.slope * fy + lineR.intercept;
        for (let x = 0; x < sw; x++) {
          const fx = Math.min(W - 1.001, Math.max(0, lx + (x / sw) * (rx - lx)));
          const x0 = Math.floor(fx);
          const x1 = Math.min(W - 1, x0 + 1);
          const wx = fx - x0;

          const i00 = (y0 * W + x0) * 4;
          const i10 = (y0 * W + x1) * 4;
          const i01 = (y1 * W + x0) * 4;
          const i11 = (y1 * W + x1) * 4;
          const w00 = (1 - wx) * (1 - wy);
          const w10 = wx * (1 - wy);
          const w01 = (1 - wx) * wy;
          const w11 = wx * wy;

          const dIdx = (y * sw + x) * 4;
          sdata[dIdx] = Math.round(fullData[i00] * w00 + fullData[i10] * w10 + fullData[i01] * w01 + fullData[i11] * w11);
          sdata[dIdx + 1] = Math.round(fullData[i00 + 1] * w00 + fullData[i10 + 1] * w10 + fullData[i01 + 1] * w01 + fullData[i11 + 1] * w11);
          sdata[dIdx + 2] = Math.round(fullData[i00 + 2] * w00 + fullData[i10 + 2] * w10 + fullData[i01 + 2] * w01 + fullData[i11 + 2] * w11);
          sdata[dIdx + 3] = 255;
        }
      }
      sctx.putImageData(simg, 0, 0);
      applyGentleUnsharp(sctx, sw, sh, 0.22);
      const sharpData = sctx.getImageData(0, 0, sw, sh).data;
      return {
        canvas: sc,
        ctx: sctx,
        data: sharpData,
        width: sw,
        height: sh,
        isPhonePhoto: true,
        aspect: rawScreenH / rawScreenW,
        bezelSpanRatio: (maxSideY - minSideY) / Math.max(1, H),
      };
    }
  }

  return {
    canvas: srcCanvas,
    ctx: ctx0,
    data: fullData,
    width: W,
    height: H,
    isPhonePhoto: false,
    aspect: H / Math.max(1, W),
    bezelSpanRatio: 0,
  };
}

function applyGentleUnsharp(ctx, w, h, amount = 0.28) {
  const id = ctx.getImageData(0, 0, w, h);
  const d = id.data;
  const src = new Uint8ClampedArray(d);
  for (let y = 1; y < h - 1; y++) {
    for (let x = 1; x < w - 1; x++) {
      for (let c = 0; c < 3; c++) {
        const i = (y * w + x) * 4 + c;
        const lap =
          5 * src[i] -
          src[((y - 1) * w + x) * 4 + c] -
          src[((y + 1) * w + x) * 4 + c] -
          src[(y * w + (x - 1)) * 4 + c] -
          src[(y * w + (x + 1)) * 4 + c];
        d[i] = Math.max(0, Math.min(255, Math.round(src[i] * (1 - amount) + lap * amount)));
      }
    }
  }
  ctx.putImageData(id, 0, 0);
}

function detectAndRectifyPhoneScreen(img) {
  const rawW = img.width;
  const rawH = img.height;
  // Düşük çözünürlüklü (ör. 640x480 Word içi) görsellerin önce çözünürlüğünü 2x yükseltip hafifçe keskinleştir
  const preScale = rawW < 1350 ? 2 : 1;
  const W = rawW * preScale;
  const H = rawH * preScale;
  const c0 = createCanvas(W, H);
  const ctx0 = c0.getContext('2d');
  ctx0.imageSmoothingEnabled = true;
  ctx0.imageSmoothingQuality = 'high';
  ctx0.drawImage(img, 0, 0, W, H);
  if (preScale > 1) {
    applyGentleUnsharp(ctx0, W, H, 0.25);
  }

  const upright = tryRectifyVerticalPhone(c0);
  upright.rotationDeg = 0;
  const c90 = rotateCanvas(c0, 90);
  const res90 = tryRectifyVerticalPhone(c90);
  res90.rotationDeg = 90;

  // Eğer dikey taramada telefon bulunamadıysa VEYA 90° döndürülmüş halde dikey çerçeve uzunluğu belirgin şekilde daha uzunsa (yan çekim telefon!)
  const isSideways =
    (!upright.isPhonePhoto || upright.aspect < 1.25 || (res90.isPhonePhoto && res90.bezelSpanRatio > upright.bezelSpanRatio * 1.15)) &&
    res90.isPhonePhoto &&
    res90.aspect >= 1.25;

  if (isSideways) {
    const c270 = rotateCanvas(c0, 270);
    const res270 = tryRectifyVerticalPhone(c270);
    res270.rotationDeg = 270;
    // res270 çerçeve gölgesi nedeniyle isPhonePhoto kaçırsa bile res90 ekranının 180° çevrilmiş ikizini mutlaka aday yap
    const alt270 =
      res270.isPhonePhoto && res270.aspect >= 1.2
        ? res270
        : flipScreenObject180(res90, 270);
    return {
      primary: res90,
      rotatedCandidates: [res90, alt270],
    };
  }

  return { primary: upright, rotatedCandidates: null };
}

// ─── 2. Metin Temizleme & Türkçe Telegram OCR Düzeltmeleri ──────────────────
function cleanBubbleText(raw) {
  if (!raw) return '';
  let t = String(raw)
    .replace(/[\r\n]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();

  // Baş ve sondaki OCR çerçeve gürültü karakterlerini temizle
  t = t
    .replace(/^[\s|¦!«»"“”‘’'`.,:;~—–\-_()[\]{}<>]+/, '')
    .replace(/[\s|¦«»"“”‘’'`,:;~—–\-_()[\]{}<>]+$/, '')
    .trim();

  // Sonda saat kalıntısı kaldıysa ayıkla (örn: "Göreyim seni 03:40" veya "Hip 03 40" veya "Canım 0348")
  let extractedTime = '';
  const timeMatch = t.match(/\b([01]?\d|2[0-3])[:.\s]([0-5]\d)\s*[vV✓✔/\\|]*$/);
  if (timeMatch) {
    extractedTime = `${timeMatch[1].padStart(2, '0')}:${timeMatch[2]}`;
    t = t.slice(0, timeMatch.index).trim();
  }

  // Bilinen sık dış çekim OCR harf kaymaları (yalnızca güvenli tam kelime eşleşmeleri; Türkçe İ/Ş için \b yerine boşluk sınırı)
  t = t
    .replace(/(^|\s)[İI1l]7\s+s[öeo]n(?=\s|$)/gi, '$117 sen')
    .replace(/(^|\s)(\d{2})\s+s[öo]n(?=\s|$)/gi, '$1$2 sen')
    .replace(/(^|\s)S[öo]n(?=\s|$|[.,!?])/g, '$1Sen')
    .replace(/(^|\s)H[İI]P(?=\s|$)/g, '$1Hıp')
    .replace(/(^|\s)Hip(?=\s|$)/g, '$1Hıp')
    .replace(/(^|\s)Alat(?=\s|$)/g, '$1Alet')
    .replace(/(^|\s)Gör\s*oeyim(?=\s|$)/gi, '$1Göreyim')
    .replace(/(^|\s)Canim(?=\s|$)/g, '$1Canım')
    .replace(/Ş[aı]r[ıi]ch[ıi]\s+[Oo]lmaz/gi, 'Şimdi olmaz')
    .replace(/Ş[iı]rndi/gi, 'Şimdi')
    // Telegram dış çekiminde sık görülen klasik OCR harf karışmaları (b↔D, e↔o, e↔ö) — yalnızca tam kelime
    .replace(/(^|\s)[CÇV]?A[DB][İI]L?(?=\s|$|[.,!?])/g, '$1Abi')
    .replace(/(^|\s)Ef[oö]nd[iı]m(?=\s|$|[.,!?])/g, '$1Efendim')
    .replace(/(^|\s)V[iİı]d[lI]?[oö0]{2}(?=\s|$|[.,!?])/g, '$1Video')
    .replace(/(^|\s)[İIi]yi\s+S[OÖE]N(?=\s|$|[.,!?])/gi, '$1İyi sen')
    .replace(/(^|\s)g[oö]celer(?=\s|$|[.,!?])/g, '$1geceler')
    .replace(/(^|\s)[İIiT][lIi]?[bB]ende(?=\s|$|[.,!?])/g, '$1İi bende')
    .replace(/\b([01]\d|2[0-3])[0-5]\d{1,2}$/, '')
    .replace(/\s+(?:vi|vv|v)$/i, '')
    .replace(/^(\d{1,3})\s+[1l|]$/, '$1')
    .replace(/[\s|¦,»«—–\-]+$/, '')
    .replace(/^['"`‘’“”|¦]+\s*/, '')
    .trim();

  return { text: t, time: extractedTime };
}

function normalizeTelegramHandle(line) {
  if (!line) return '';
  let s = line.trim();
  // Örn: "#GEmreyzolli", "vpoyraz2207", "@poyraz2267", "(dpoyraz2267"
  const atMatch = s.match(/@([A-Za-z0-9_]{3,32})/);
  if (atMatch) return `@${atMatch[1]}`;
  // "kullanıcı adı" satırının hemen altındaki satır genelde @ ile başlar ama OCR @ işaretini #, v, ©, G, (d okuyabilir
  const token = s.split(/\s+/)[0] || '';
  const cleaned = token.replace(/^(?:#G|#[Gg@]?|[vV©®(d0O)\]}])(?=[A-Za-z0-9_]{4,32}$)/, '');
  if (/^[A-Za-z][A-Za-z0-9_]{3,31}$/.test(cleaned)) {
    return `@${cleaned}`;
  }
  return '';
}

// ─── 3. Ekran Türü Tespiti (Yeşil/Desenli Telegram Sohbet Duvar Kağıdı Oranı) ─
function detectChatWallpaperPresence(sdata, sw, sh) {
  // Oda ışığı sarımtırak olduğunda düz beyaz ekran R > G > B olur; Telegram sohbet duvar kağıdında ise G belirgin yüksek ve B düşüktür (G >= R - 14 && G - B >= 34)
  let greenWallPixels = 0;
  let total = 0;
  for (let y = Math.floor(sh * 0.25); y < Math.floor(sh * 0.82); y += 4) {
    for (let x = Math.floor(sw * 0.18); x < Math.floor(sw * 0.82); x += 4) {
      const idx = (y * sw + x) * 4;
      const r = sdata[idx], g = sdata[idx + 1], b = sdata[idx + 2];
      total++;
      if (g >= r - 14 && g - b >= 34 && g < 210 && g > 95) {
        greenWallPixels++;
      }
    }
  }
  return total > 0 ? greenWallPixels / total : 0;
}

// ─── 4. Tam Ekran Satır OCR (Profil / Cihaz Hakkında / Kendi Hesabı İçin) ───
async function runFullScreenLineOcr(worker, screenCanvas, sw, sh) {
  const scale = sw < 600 ? 2.3 : 1.5;
  const cw = Math.round(sw * scale);
  const ch = Math.round(sh * scale);
  const up = createCanvas(cw, ch);
  const uctx = up.getContext('2d');
  uctx.drawImage(screenCanvas, 0, 0, cw, ch);

  const id = uctx.getImageData(0, 0, cw, ch);
  const d = id.data;
  const factor = 1.35;
  const intercept = 128 * (1 - factor);
  for (let i = 0; i < d.length; i += 4) {
    const g = 0.299 * d[i] + 0.587 * d[i + 1] + 0.114 * d[i + 2];
    const v = Math.max(0, Math.min(255, g * factor + intercept));
    d[i] = d[i + 1] = d[i + 2] = v;
  }
  uctx.putImageData(id, 0, 0);

  await worker.setParameters({ tessedit_pageseg_mode: '6', preserve_interword_spaces: '1' });
  const res = await worker.recognize(up.toBuffer('image/png'), {}, { blocks: true });

  const lines = [];
  for (const blk of res.data.blocks || []) {
    for (const para of blk.paragraphs || []) {
      for (const ln of para.lines || []) {
        const text = String(ln.text || '').replace(/\s+/g, ' ').trim();
        if (!text) continue;
        lines.push({
          text,
          x0: ln.bbox.x0 / cw,
          x1: ln.bbox.x1 / cw,
          y0: ln.bbox.y0 / ch,
          y1: ln.bbox.y1 / ch,
          confidence: Math.round(ln.confidence || 0),
        });
      }
    }
  }
  lines.sort((a, b) => a.y0 - b.y0);
  return { lines, fullText: lines.map((l) => l.text).join('\n') };
}

// ─── 5. Telegram Sohbet Balon Ayrıştırma Motoru ─────────────────────────────
async function extractTelegramChatMessages(worker, screenObj, fullTextHint = '') {
  const { canvas: sc, data: sdata, width: sw, height: sh } = screenObj;

  // A) Üst başlıktan konuşulan kişinin adını oku (y: 0..0.052 -> isim satırı, alt durum satırını dışarıda bırak)
  let peerName = '';
  try {
    const hx = Math.floor(sw * 0.20);
    const hy = 0;
    const hw = Math.floor(sw * 0.60);
    const hh = Math.max(22, Math.floor(sh * 0.052));
    const hc = createCanvas(hw * 3, hh * 3);
    const hctx = hc.getContext('2d');
    hctx.fillStyle = '#ffffff';
    hctx.fillRect(0, 0, hc.width, hc.height);
    hctx.drawImage(sc, hx, hy, hw, hh, 0, 0, hc.width, hc.height);

    const hid = hctx.getImageData(0, 0, hc.width, hc.height);
    const hd = hid.data;
    for (let i = 0; i < hd.length; i += 4) {
      const lum = 0.299 * hd[i] + 0.587 * hd[i + 1] + 0.114 * hd[i + 2];
      const v = Math.max(0, Math.min(255, (lum - 125) * 1.6 + 135));
      hd[i] = hd[i + 1] = hd[i + 2] = v;
    }
    hctx.putImageData(hid, 0, 0);

    await worker.setParameters({ tessedit_pageseg_mode: '6', preserve_interword_spaces: '1' });
    const hRes = await worker.recognize(hc.toBuffer('image/png'), {}, { blocks: true });
    const hLines = [];
    for (const blk of hRes.data.blocks || []) {
      for (const p of blk.paragraphs || []) {
        for (const l of p.lines || []) {
          const t = l.text.replace(/\s+/g, ' ').trim();
          if (t) hLines.push(t);
        }
      }
    }
    if (hLines.length > 0) {
      // İlk anlamlı satır konuşulan kişinin adıdır ("son görülme", "çevrimiçi", "ağ bekleniyor" hariç)
      for (const cand of hLines) {
        if (!/görülme|bekleniyor|çevrimiçi|yazıyor/i.test(cand)) {
          const cleaned = cand
            .replace(/^[^A-Za-zÇĞİÖŞÜçğıöşü0-9@+]+/, '')
            .replace(/^(?:[A-Z]{1,2}\.|[A-Z]\))\s+/, '')
            .replace(/[^A-Za-zÇĞİÖŞÜçğıöşü0-9_. ]+$/, '')
            .trim();
          if (cleaned.length >= 2 && /[A-Za-zÇĞİÖŞÜçğıöşü]{2,}/.test(cleaned)) {
            peerName = cleaned;
            break;
          }
        }
      }
    }
  } catch {}

  // B) Orta Duvar Kağıdı Koridorundan (0.24..0.76*sw) Satır Bazlı Arka Plan Parlaklığı
  const rowBgLum = new Float32Array(sh);
  for (let y = 0; y < sh; y++) {
    const vals = [];
    const y0 = Math.max(0, y - 28);
    const y1 = Math.min(sh - 1, y + 28);
    for (let yy = y0; yy <= y1; yy += 4) {
      for (let xx = Math.floor(sw * 0.24); xx < Math.floor(sw * 0.76); xx += 5) {
        const idx = (yy * sw + xx) * 4;
        vals.push(0.299 * sdata[idx] + 0.587 * sdata[idx + 1] + 0.114 * sdata[idx + 2]);
      }
    }
    vals.sort((a, b) => a - b);
    rowBgLum[y] = vals[Math.floor(vals.length * 0.38)] || 150;
  }
  const getLocalBg = (_x, y) => rowBgLum[y];

  // Üstte "Kullanıcıyı Engelle / Kişilere Ekle" tam genişlikli hap barı (sol kenardan sağ kenara simetrik uzanan) varsa sohbet balonlarını %25'ten başlat; uzun sağ mesaj balonuyla (x0 > 0.12*sw) karıştırma!
  let hasWideTopBar = /kullan[ıi]c[ıi]y[ıi]\s*eng|kişilere\s*ekle|resmi\s*bir\s*hesap|ortak\s*grup/i.test(fullTextHint);
  if (!hasWideTopBar) {
    for (let y = Math.floor(sh * 0.068); y < Math.floor(sh * 0.115); y++) {
      let brightL = 0;
      let brightR = 0;
      let brightTotal = 0;
      for (let x = Math.floor(sw * 0.04); x < Math.floor(sw * 0.96); x++) {
        const idx = (y * sw + x) * 4;
        const r = sdata[idx], g = sdata[idx + 1], b = sdata[idx + 2];
        const lum = 0.299 * r + 0.587 * g + 0.114 * b;
        // Gerçek "Kullanıcıyı Engelle | Kişilere Ekle" barı nötr beyazımsıdır (g - b < 22 ve lum > 168)
        if (lum > Math.max(getLocalBg(x, y) + 24, 168) && g - b < 22) {
          brightTotal++;
          if (x < sw * 0.14) brightL++;
          if (x > sw * 0.86) brightR++;
        }
      }
      if (brightTotal > sw * 0.78 && brightL >= 20 && brightR >= 20) {
        hasWideTopBar = true;
        break;
      }
    }
  }
  const yStart = Math.floor(sh * (hasWideTopBar ? 0.245 : 0.048));
  const yEnd = Math.floor(sh * 0.892); // Alt "Mesaj yazın" çubuğu hariç

  // Maske: duvar kağıdının parlama gradyanını (lum 110..150) dışarıda bırakmak için eşik en az 152 (veya bg + 22)
  const mask = new Uint8Array(sw * sh);
  for (let y = yStart; y < yEnd; y++) {
    const bg = rowBgLum[y];
    const minBubbleLum = Math.max(bg + 22, 152);
    const minXMargin = screenObj.isPhonePhoto ? 2 : 10;
    const maxXMargin = screenObj.isPhonePhoto ? sw - 2 : sw - 10;
    for (let x = minXMargin; x < maxXMargin; x++) {
      const idx = (y * sw + x) * 4;
      const r = sdata[idx], g = sdata[idx + 1], b = sdata[idx + 2];
      const lum = 0.299 * r + 0.587 * g + 0.114 * b;
      if (lum > minBubbleLum || (x < sw * 0.75 && g - b < 16 && lum > 158)) {
        mask[y * sw + x] = 1;
      }
    }
  }

  // Satır içi harf/emoji boşluklarını (<= 44px) kapat (en üst başlık bandında 14px ile sınırla ki "Sonra" balonu "Bayo Alex" başlığıyla birleşmesin)
  const filled = new Uint8Array(mask);
  for (let y = yStart; y < yEnd; y++) {
    const maxBridge = y < sh * 0.075 ? 14 : 44;
    let lastX = -100;
    for (let x = 0; x < sw; x++) {
      if (mask[y * sw + x]) {
        if (x - lastX > 1 && x - lastX <= maxBridge) {
          for (let fx = lastX + 1; fx < x; fx++) filled[y * sw + fx] = 1;
        }
        lastX = x;
      }
    }
    let rs = -1;
    for (let x = 0; x <= sw; x++) {
      if (x < sw && filled[y * sw + x]) {
        if (rs === -1) rs = x;
      } else if (rs !== -1) {
        if (x - rs < 24) {
          for (let fx = rs; fx < x; fx++) filled[y * sw + fx] = 0;
        }
        rs = -1;
      }
    }
  }

  // Her satırdaki segmentleri (x0..x1) DOĞRUDAN sol veya sağ balon listesine ayır (karşılıklı taşmayı engeller!)
  const leftSegsByY = new Array(sh).fill(null);
  const rightSegsByY = new Array(sh).fill(null);
  for (let y = yStart; y < yEnd; y++) {
    let rs = -1;
    for (let x = 0; x <= sw; x++) {
      if (x < sw && filled[y * sw + x]) {
        if (rs === -1) rs = x;
      } else if (rs !== -1) {
        const x0 = rs;
        const x1 = x - 1;
        // Yalnızca en üstteki yüzen yuvarlak başlık ("Bayo Alex", y < 0.045) ise atla
        if (y < sh * 0.045 && x1 - x0 > sw * 0.65) {
          rs = -1;
          continue;
        }
        if (x0 < sw * 0.15 && x1 < sw * 0.86) {
          leftSegsByY[y] = [x0, x1];
        } else if (x1 > sw * 0.85 && x0 > sw * 0.15) {
          rightSegsByY[y] = [x0, x1];
        }
        rs = -1;
      }
    }
  }

  // Satır içindeki koyu harfler yüzünden 1-2 satır kesintiye uğrayan balonları dikeyde birleştir (balonlar arası en az 4-6px boşluk vardır)
  for (const arr of [leftSegsByY, rightSegsByY]) {
    for (let y = yStart + 1; y < yEnd - 2; y++) {
      if (!arr[y]) {
        if (arr[y - 1] && arr[y + 1]) {
          arr[y] = [Math.min(arr[y - 1][0], arr[y + 1][0]), Math.max(arr[y - 1][1], arr[y + 1][1])];
        } else if (arr[y - 1] && !arr[y + 1] && arr[y + 2]) {
          arr[y] = [Math.min(arr[y - 1][0], arr[y + 2][0]), Math.max(arr[y - 1][1], arr[y + 2][1])];
        }
      }
    }
  }

  function extractSideBubbles(segsByY, sideName) {
    const bubbles = [];
    let inB = false, bStart = 0;
    for (let y = yStart; y <= yEnd; y++) {
      const s = y < yEnd ? segsByY[y] : null;
      if (s) {
        if (!inB) {
          inB = true;
          bStart = y;
        }
      } else if (inB) {
        if (y - bStart >= 16) {
          const stack = [[bStart, y - 1]];
          while (stack.length) {
            const [s0, s1] = stack.shift();
            if (s1 - s0 < 16) continue;
            if (s1 - s0 > 54) {
              let minW = 99999, minY = -1, maxW = 0;
              for (let yy = s0; yy <= s1; yy++) {
                const w = segsByY[yy] ? segsByY[yy][1] - segsByY[yy][0] : 0;
                if (w > maxW) maxW = w;
              }
              for (let yy = s0 + 18; yy <= s1 - 18; yy++) {
                const w = segsByY[yy] ? segsByY[yy][1] - segsByY[yy][0] : 0;
                if (w < minW) {
                  minW = w;
                  minY = yy;
                }
              }
              if (minY !== -1 && minW < maxW * 0.72) {
                stack.unshift([minY + 1, s1]);
                stack.unshift([s0, minY - 1]);
                continue;
              }
            }

            let x0 = sw, x1 = 0;
            for (let yy = s0; yy <= s1; yy++) {
              if (segsByY[yy]) {
                if (segsByY[yy][0] < x0) x0 = segsByY[yy][0];
                if (segsByY[yy][1] > x1) x1 = segsByY[yy][1];
              }
            }
            if (x1 - x0 >= 22) {
              bubbles.push({
                side: sideName,
                x: x0,
                y: s0,
                w: x1 - x0 + 1,
                h: s1 - s0 + 1,
              });
            }
          }
        }
        inB = false;
      }
    }
    return bubbles;
  }

  const rawBubbles = [
    ...extractSideBubbles(leftSegsByY, 'left'),
    ...extractSideBubbles(rightSegsByY, 'right'),
  ].sort((a, b) => a.y - b.y);

  // Ortadaki koyu sistem haplarını ("14 Kasım", "4 Aralık", "Süresi geçmiş fotoğraf") da kontrol et
  const coveredY = new Uint8Array(sh);
  for (const b of rawBubbles) {
    for (let y = Math.max(0, b.y - 3); y < Math.min(sh, b.y + b.h + 3); y++) coveredY[y] = 1;
  }
  let gapStart = -1;
  for (let y = Math.floor(sh * 0.18); y < Math.floor(sh * 0.86); y++) {
    if (!coveredY[y]) {
      if (gapStart === -1) gapStart = y;
    } else if (gapStart !== -1) {
      const gh = y - gapStart;
      if (gh >= 18 && gh <= 65) {
        // Bu aralıkta ortada koyu hap içinde açık/beyaz harf var mı kontrol et
        let whiteTextPx = 0;
        const bg = getLocalBg(Math.floor(sw * 0.5), Math.floor((gapStart + y) / 2));
        for (let yy = gapStart + 2; yy < y - 2; yy++) {
          for (let xx = Math.floor(sw * 0.25); xx < Math.floor(sw * 0.75); xx++) {
            const idx = (yy * sw + xx) * 4;
            const r = sdata[idx], g = sdata[idx + 1], bl = sdata[idx + 2];
            const lum = 0.299 * r + 0.587 * g + 0.114 * bl;
            if (lum > bg + 16 && g - bl < 26) whiteTextPx++;
          }
        }
        if (whiteTextPx >= 25) {
          rawBubbles.push({
            side: 'system',
            x: Math.floor(sw * 0.20),
            y: gapStart,
            w: Math.floor(sw * 0.60),
            h: gh,
          });
        }
      }
      gapStart = -1;
    }
  }
  rawBubbles.sort((a, b) => a.y - b.y);

  const messages = [];
  for (const b of rawBubbles) {
    if (b.side === 'system') {
      // Koyu hap üzerinde açık renk yazı
      const scale = 3.0;
      const pad = 14;
      const rc = createCanvas(b.w, b.h);
      const rctx = rc.getContext('2d');
      const rimg = rctx.createImageData(b.w, b.h);
      const rd = rimg.data;
      const bg = getLocalBg(Math.floor(sw * 0.5), Math.min(sh - 1, Math.floor(b.y + b.h / 2)));
      for (let yy = 0; yy < b.h; yy++) {
        for (let xx = 0; xx < b.w; xx++) {
          const sIdx = ((b.y + yy) * sw + (b.x + xx)) * 4;
          const dIdx = (yy * b.w + xx) * 4;
          const r = sdata[sIdx], g = sdata[sIdx + 1], bl = sdata[sIdx + 2];
          const lum = 0.299 * r + 0.587 * g + 0.114 * bl;
          const isWhite = lum > bg + 10 && g - bl < 30;
          const v = isWhite ? Math.max(0, Math.min(255, 255 - (lum - bg) * 4.2)) : 255;
          rd[dIdx] = rd[dIdx + 1] = rd[dIdx + 2] = Math.round(v);
          rd[dIdx + 3] = 255;
        }
      }
      rctx.putImageData(rimg, 0, 0);
      const up = createCanvas(Math.round(b.w * scale) + pad * 2, Math.round(b.h * scale) + pad * 2);
      const uctx = up.getContext('2d');
      uctx.fillStyle = '#ffffff';
      uctx.fillRect(0, 0, up.width, up.height);
      uctx.drawImage(rc, 0, 0, b.w, b.h, pad, pad, Math.round(b.w * scale), Math.round(b.h * scale));

      await worker.setParameters({ tessedit_pageseg_mode: '7', preserve_interword_spaces: '1' });
      const { data: { text } } = await worker.recognize(up.toBuffer('image/png'));
      const cleanSys = String(text || '').replace(/\s+/g, ' ').trim();
      if (/süresi\s*geç|fotoğraf|video|kasım|aralık|ocak|şubat|mart|nisan|mayıs|haziran|temmuz|ağustos|eylül|ekim/i.test(cleanSys)) {
        const normalizedSys = /süresi|geçmiş|foto/i.test(cleanSys) && /foto/i.test(cleanSys)
          ? 'Süresi geçmiş fotoğraf'
          : cleanSys;
        messages.push({
          side: 'system',
          time: '',
          text: normalizedSys,
          yRatio: +(b.y / sh).toFixed(3),
        });
      }
      continue;
    }

    // Normal Sol veya Sağ Mesaj Balonu
    const bLums = [];
    for (let yy = b.y; yy < b.y + b.h; yy++) {
      for (let xx = b.x; xx < b.x + b.w; xx++) {
        if (filled[yy * sw + xx]) {
          const idx = (yy * sw + xx) * 4;
          bLums.push(0.299 * sdata[idx] + 0.587 * sdata[idx + 1] + 0.114 * sdata[idx + 2]);
        }
      }
    }
    if (bLums.length < 20) continue;
    bLums.sort((a, c) => a - c);
    const bubbleBg = bLums[Math.floor(bLums.length * 0.78)] || 200;
    const darkestPx = bLums[Math.min(5, bLums.length - 1)] ?? 255;
    // İçinde hiç koyu yazı pikseli olmayan boş sarı duvar kağıdı lekelerini ele
    if (darkestPx > bubbleBg * 0.64) continue;
    // Balon içinde gerçekten koyu harf pikseli var mı kontrol et ("P", "24" gibi kısa mesajları korur, flaş parlamalarını eler)
    let darkCharPx = 0;
    for (let yy = b.y + 3; yy < b.y + b.h - 3; yy++) {
      for (let xx = b.x + 4; xx < b.x + b.w - 4; xx++) {
        const idx = (yy * sw + xx) * 4;
        const lum = 0.299 * sdata[idx] + 0.587 * sdata[idx + 1] + 0.114 * sdata[idx + 2];
        if (lum < bubbleBg * 0.64) darkCharPx++;
      }
    }
    const boxArea = Math.max(1, (b.w - 8) * (b.h - 6));
    if (darkCharPx < 7 || darkCharPx / boxArea < 0.008) continue;
    // Sohbet içindeki büyük karanlık video/fotoğraf önizlemelerini yazı diye OCR'lama
    if (b.h > 85 && darkCharPx / boxArea > 0.34) {
      messages.push({
        side: b.side,
        time: '',
        text: '[Medya / Video / Fotoğraf]',
        yRatio: +(b.y / sh).toFixed(3),
      });
      continue;
    }

    // 1) Küçük saat damgalarını okumaya çalışmak yerine doğrudan temizle (mesaj metnini bozmasını önler)
    const bubbleTime = '';

    // 2) Balon tuvalini oluştur:
    //    a) Dış kenara değen koyu çerçeve yayını BFS flood-fill ile sil.
    //    b) Sağ alt köşedeki küçük saat+tik bloğunu (0.28*h'den aşağı) tamamen beyazlat.
    const rc = createCanvas(b.w, b.h);
    const rctx = rc.getContext('2d');
    const rimg = rctx.createImageData(b.w, b.h);
    const rd = rimg.data;

    for (let yy = 0; yy < b.h; yy++) {
      for (let xx = 0; xx < b.w; xx++) {
        const sy = b.y + yy;
        const sx2 = b.x + xx;
        const dIdx = (yy * b.w + xx) * 4;
        const sIdx = (sy * sw + sx2) * 4;
        const lum = 0.299 * sdata[sIdx] + 0.587 * sdata[sIdx + 1] + 0.114 * sdata[sIdx + 2];
        if (lum > bubbleBg * 0.90) {
          rd[dIdx] = rd[dIdx + 1] = rd[dIdx + 2] = 255;
        } else {
          const norm = Math.min(255, Math.max(0, ((lum / bubbleBg) - 0.30) / (0.90 - 0.30) * 255));
          rd[dIdx] = rd[dIdx + 1] = rd[dIdx + 2] = Math.round(norm);
        }
        rd[dIdx + 3] = 255;
      }
    }

    // a) Dış kenara değen koyu çerçeve/köşe yaylarını BFS flood-fill ile temizle (içerideki harflere asla dokunmaz!)
    const visitedEdge = new Uint8Array(b.w * b.h);
    const edgeQueue = [];
    for (let yy = 0; yy < b.h; yy++) {
      for (let xx = 0; xx < b.w; xx++) {
        if (xx <= 2 || xx >= b.w - 3 || yy <= 1 || yy >= b.h - 2) {
          const p = yy * b.w + xx;
          if (rd[p * 4] < 245) {
            visitedEdge[p] = 1;
            edgeQueue.push([xx, yy]);
          }
        }
      }
    }
    while (edgeQueue.length > 0) {
      const [cx, cy] = edgeQueue.pop();
      const cIdx = (cy * b.w + cx) * 4;
      rd[cIdx] = rd[cIdx + 1] = rd[cIdx + 2] = 255;
      // Çerçeve yayını sadece sol/sağ dış 5px ve üst/alt dış 2px bandında takip et ki harflerin içine yürümesin
      for (const [nx, ny] of [[cx - 1, cy], [cx + 1, cy], [cx, cy - 1], [cx, cy + 1]]) {
        if (nx >= 0 && nx < b.w && ny >= 0 && ny < b.h) {
          const inPerimeterBand = nx < 5 || nx >= b.w - 5 || ny < 2 || ny >= b.h - 2;
          const np = ny * b.w + nx;
          if (inPerimeterBand && !visitedEdge[np] && rd[np * 4] < 225) {
            visitedEdge[np] = 1;
            edgeQueue.push([nx, ny]);
          }
        }
      }
    }

    // b) Sağ alt saat+tik temizliği: saat rakamları balonun alt yarısında (~0.45..0.85*h) durur; üst bantta (0.14..0.38*h) mesaj harfi gövdesi gördüğü anda durur
    if (b.w >= 68 && b.h <= 48) {
      const maxStampW = b.side === 'right' ? Math.min(54, Math.floor(b.w * 0.44)) : Math.min(42, Math.floor(b.w * 0.38));
      const yUpper0 = Math.max(2, Math.floor(b.h * 0.14));
      const yUpper1 = Math.max(yUpper0 + 2, Math.floor(b.h * 0.38));
      let stampStartX = b.w;
      for (let xx = b.w - 10; xx >= b.w - maxStampW; xx--) {
        let msgDarkPx = 0;
        for (let yy = yUpper0; yy <= yUpper1; yy++) {
          if (rd[(yy * b.w + xx) * 4] < 120) msgDarkPx++;
        }
        if (msgDarkPx >= 2) {
          stampStartX = Math.min(b.w, xx + 3);
          break;
        }
        stampStartX = xx;
      }
      const yClearStart = Math.floor(b.h * 0.38);
      for (let yy = yClearStart; yy < b.h; yy++) {
        for (let xx = stampStartX; xx < b.w; xx++) {
          const dIdx = (yy * b.w + xx) * 4;
          rd[dIdx] = rd[dIdx + 1] = rd[dIdx + 2] = 255;
        }
      }
    }

    rctx.putImageData(rimg, 0, 0);

    const scale = 3.2;
    const pad = 18;
    const up = createCanvas(Math.round(b.w * scale) + pad * 2, Math.round(b.h * scale) + pad * 2);
    const uctx = up.getContext('2d');
    uctx.fillStyle = '#ffffff';
    uctx.fillRect(0, 0, up.width, up.height);
    uctx.drawImage(rc, 0, 0, b.w, b.h, pad, pad, Math.round(b.w * scale), Math.round(b.h * scale));

    await worker.setParameters({ tessedit_pageseg_mode: b.h > 48 ? '6' : '7', preserve_interword_spaces: '1' });
    const res = await worker.recognize(up.toBuffer('image/png'), {}, { blocks: true });

    const subLines = [];
    for (const blk of res.data.blocks || []) {
      for (const p of blk.paragraphs || []) {
        for (const l of p.lines || []) {
          if ((l.confidence || 0) < 25 && /[—_~=|]{2,}/.test(l.text || '')) continue;
          // Kelime güven skoruna göre baştaki/sondaki gürültü kelimelerini at (sayıları asla silme!)
          let words = (l.words || []).map((w) => ({
            text: String(w.text || '').trim(),
            conf: Number(w.confidence || 0),
            x0: w.bbox ? w.bbox.x0 : 0,
          })).filter((w) => w.text);
          const isNoise = (w) => {
            const letters = w.text.replace(/[^A-Za-zÇĞİÖŞÜçğıöşü0-9]/g, '');
            if (!letters) return true;
            if (/\d/.test(letters)) return false; // 17, 24 gibi yaş/sayı ifadelerini asla gürültü sayma!
            const pureWord = /^[A-Za-zÇĞİÖŞÜçğıöşü]{3,}[.,!?]?$/.test(w.text);
            if (pureWord) return false; // 3+ harfli gerçek kelimeleri asla atma
            if (letters.length <= 2 && w.conf < 70) return true;
            if (/[^A-Za-zÇĞİÖŞÜçğıöşü0-9.,!?']/.test(w.text) && w.conf < 60) return true;
            return false;
          };
          while (words.length > 1 && isNoise(words[words.length - 1])) words.pop();
          while (words.length > 1 && isNoise(words[0])) words.shift();
          const lineText = words.length > 0 ? words.map((w) => w.text).join(' ') : l.text;

          const cleaned = cleanBubbleText(lineText);
          if (cleaned && cleaned.text && /[A-Za-zÇĞİÖŞÜçğıöşü0-9?]/.test(cleaned.text)) {
            subLines.push({
              text: cleaned.text,
              time: cleaned.time || bubbleTime,
              yOffset: l.bbox.y0 / up.height,
            });
          }
        }
      }
    }

    // Tek harfli sağ/sol kenar gürültülerini ("D", "E", "r") atla ("P", "?" gibi gerçek kısa mesajları koru)
    const isTinyEdgeGarbage =
      messages.length > 0 &&
      subLines.length === 1 &&
      b.w < 46 &&
      /^[A-Za-zÇĞİÖŞÜçğıöşü]{1,2}$/.test(subLines[0].text) &&
      !/^(?:p|ok|he|ha|ya|ne|at|al|ev|iş|su|el|ay|ak|ar|ol|et|it|aç|iç|üç|on|az|ek|en|es|ey|il|in|is|iz|od|of|oh|oy|öç|ön|öz|un|ün|üs|üz)$/i.test(subLines[0].text);
    if (isTinyEdgeGarbage) continue;

    for (let idx = 0; idx < subLines.length; idx++) {
      const sl = subLines[idx];
      messages.push({
        side: b.side,
        time: idx === subLines.length - 1 ? (sl.time || bubbleTime) : (sl.time || ''),
        text: sl.text,
        yRatio: +((b.y + sl.yOffset * b.h) / sh).toFixed(3),
      });
    }
  }

  return { peerName, messages };
}

// ─── 6. Profil / Kendi Hesabı / Cihaz Hakkında Ayrıştırıcı ──────────────────
function classifyAndParseNonChatScreen(lines, fullText) {
  const joined = fullText.toLocaleLowerCase('tr-TR');

  // A) Cihaz Hakkında Ekranı (iOS/Android Ayarlar -> Hakkında / IMEI / 15 haneli IMEI numarası)
  if (
    (/model\s*ad[ıi]|seri\s*numaras[ıi]|ios\s*sürümü|imei|modem\s*firmware|operatör\s*kilidi|sertifika\s*güven|kapasite\s+\d+\s*gb/i.test(joined)) &&
    !/kullanıcıy[ıi]\s*eng|kişilere\s*ekle/i.test(joined)
  ) {
    const info = {};
    for (const l of lines) {
      if (/imei|\b35[\s\d]{12,17}\b/i.test(l.text)) info.imei = (info.imei ? `${info.imei} / ` : '') + l.text;
      if (/model/i.test(l.text)) info.model = l.text;
      if (/seri\s*numaras/i.test(l.text)) info.serial = l.text;
    }
    return {
      screenType: 'device_info',
      deviceInfo: info,
    };
  }

  // B) Şüphelinin Kendi Telegram Ayarlar Ekranı ("Profil Fotoğrafı Ayarla", "Kayıtlı Mesajlar", "Sohbet Klasörleri")
  if (
    /profil\s*foto|profi.*foto.*ayar|kay[ıi]tl[ıi]?\s*mesajlar|sohbet\s*klas[öo]rleri|veri\s*ve\s*depolama|gizli?lik\s*ve\s*g[üu]venlik/i.test(joined)
  ) {
    let phone = '';
    let username = '';
    let displayName = '';
    for (const l of lines) {
      if (l.y0 > 0.38) continue;
      const pm = l.text.match(/(\+?\s*90[\s\d]{10,15}|\b905\d{9}\b)/);
      if (pm && !phone) {
        const digits = pm[1].replace(/\D/g, '');
        if (digits.length === 12 && digits.startsWith('90')) {
          phone = `+90 ${digits.slice(2, 5)} ${digits.slice(5, 8)} ${digits.slice(8, 10)} ${digits.slice(10, 12)}`;
        } else {
          phone = pm[1].replace(/\s+/g, ' ').trim();
        }
      }
      const um = l.text.match(/@([A-Za-z0-9_]{3,32})/);
      if (um && !username) {
        username = `@${um[1]}`;
      } else if (pm && !username) {
        // Örn: "905405356316·sex_123457" (@ işareti silik çıkmışsa nokta/orta nokta sonrasını al)
        const bulletHandle = l.text.match(/[•·*]\s*@?([A-Za-z][A-Za-z0-9_]{3,31})/);
        if (bulletHandle) username = `@${bulletHandle[1]}`;
      }
      if (
        !pm &&
        !um &&
        l.y0 > 0.08 &&
        l.y0 < 0.22 &&
        (l.confidence || 0) >= 72 &&
        !/d[üu]zenle|düzerie|profil/i.test(l.text) &&
        /^[A-Za-zÇĞİÖŞÜçğıöşü\s.]{2,32}$/.test(l.text.trim())
      ) {
        displayName = l.text.trim();
      }
    }
    return {
      screenType: 'telegram_own_account',
      ownAccount: {
        displayName,
        phone,
        username,
      },
    };
  }

  // C) Karşı Taraf Telegram Profil Kartı ("kullanıcı adı", "Kişilere Ekle", "Kullanıcıyı Engelle", "son görülme")
  if (
    /kullan[ıi]c[ıi]\s*[aoe]d|kullanct\s*ed|ki[şs]ilere\s*ekle|kullan[ıi]c[ıi]y[ıi]\s*eng/i.test(joined) ||
    /son\s*g[öo].{1,2}[üu]lme/i.test(joined)
  ) {
    let displayName = '';
    let username = '';
    let bioLines = [];
    let groups = [];

    let mode = 'header';
    for (let i = 0; i < lines.length; i++) {
      const t = lines[i].text;
      const low = t.toLocaleLowerCase('tr-TR');

      if (/son\s*g[öo].{1,2}[üu]lme|çevrimiçi/i.test(low)) {
        if (!displayName && i > 0) {
          const prev = lines[i - 1].text.replace(/^[^A-Za-zÇĞİÖŞÜçğıöşü0-9]+/, '').trim();
          if (prev.length >= 2 && !/^[A-ZÇĞİÖŞÜ]{1,2}$/.test(prev)) displayName = prev;
        }
        mode = 'actions';
        continue;
      }

      if (/kullan[ıi]c[ıi]\s*[aoe]d|kullanct\s*ed/i.test(low)) {
        mode = 'username';
        continue;
      }
      if (mode === 'username') {
        const h = normalizeTelegramHandle(t);
        if (h) username = h;
        mode = 'after_username';
        continue;
      }

      if (/\bhakk[ıi]nda\b/i.test(low)) {
        mode = 'bio';
        continue;
      }
      if (/ki[şs]ilere\s*ekle|kullan[ıi]c[ıi]y[ıi]\s*eng/i.test(low)) {
        mode = 'after_block';
        continue;
      }
      if (/\bgruplar\b|create\s*group\s*with/i.test(low)) {
        mode = 'groups';
        continue;
      }
      if (/yay[ıi]nlar|hediyeler|medya|ba[ğg]lant[ıi]lar|kayıtl/i.test(low)) {
        mode = 'media_tabs';
        break;
      }

      if (mode === 'bio') {
        bioLines.push(t);
      } else if (mode === 'groups') {
        if (!/create\s*group/i.test(low) && lines[i].y0 < 0.88) {
          const cleanGrp = t
            .replace(/^[^A-Za-zÇĞİÖŞÜçğıöşü0-9@+]{1,5}\s*/, '')
            .replace(/^[A-Za-z0-9]{1,2}\s+(?=[A-ZÇĞİÖŞÜ]{2,}\s)/, '')
            .trim();
          if (cleanGrp.length >= 3 && /[A-Za-zÇĞİÖŞÜçğıöşü]{2,}/.test(cleanGrp)) groups.push(cleanGrp);
        }
      }
    }

    // Yedek: displayName hala bulunamadıysa y in [0.09..0.20] arasındaki 2+ harfli satırı al (2 harfli avatar baş harfini atla)
    if (!displayName) {
      const cand = lines.find(
        (l) => l.y0 >= 0.09 && l.y0 <= 0.20 && l.confidence >= 60 && l.text.length >= 3 && !/^[A-ZÇĞİÖŞÜ]{2}$/.test(l.text.trim())
      );
      if (cand) displayName = cand.text;
    }
    // Yedek: herhangi bir satırda @kullanici varsa yakala
    if (!username) {
      for (const l of lines) {
        const m = l.text.match(/@([A-Za-z0-9_]{3,32})/);
        if (m) {
          username = `@${m[1]}`;
          break;
        }
      }
    }

    return {
      screenType: 'telegram_profile',
      profile: {
        displayName,
        username,
        bio: bioLines.join(' ').trim(),
        groups,
      },
    };
  }

  // D) UFED / Oxygen Forensic Tablosu veya Genel Görsel Metni
  return {
    screenType: 'general_text',
  };
}

// ─── 6B. Modern OCR (RapidOCR PP-OCRv6 + Windows Türkçe OCR) Sohbet Ayrıştırıcı ─
const MONTH_NORMALIZE = [
  [/^ocak|oeak$/i, 'Ocak'],
  [/^[şs]ubat$/i, 'Şubat'],
  [/^mart$/i, 'Mart'],
  [/^nisan$/i, 'Nisan'],
  [/^may[ıi]s$/i, 'Mayıs'],
  [/^haziran$/i, 'Haziran'],
  [/^temmuz$/i, 'Temmuz'],
  [/^a[ğg]ustos$/i, 'Ağustos'],
  [/^eyl[üu]l|ey[lI1i]$/i, 'Eylül'],
  [/^ekim$/i, 'Ekim'],
  [/^kas[ıi]m|kaum$/i, 'Kasım'],
  [/^aral[ıi]k$/i, 'Aralık'],
];

function cleanModernBubbleText(raw) {
  if (!raw) return '';
  let t = String(raw)
    .replace(/\s+/g, ' ')
    .replace(/^[\s|¦«»"“”‘’'`~—–]+/, '')
    .replace(/[\s|¦«»"“”‘’'`~—–]+$/, '')
    // Balon sol kavisinin "(" olarak okunup ilk büyük harfi ayırması: "(G örüntülü" -> "Görüntülü"
    .replace(/^\(\s*([A-ZÇĞİÖŞÜ])\s+([a-zçğıöşü]{2,})/, '$1$2')
    .replace(/^\(([A-Za-zÇĞİÖŞÜçğıöşü]{3,})/, '$1')
    // Sağ balon sonundaki yeşil çift okundu tikinin (✓✓) "ç," veya "v," olarak kalması
    .replace(/\s+[çc✓✔vV][,.]$/, '')
    .trim();

  // Yalnızca dış çekim kamerasında nokta/çizgi bulanıklığından kaynaklanan kesin temizlik ve Türkçe harf düzeltmeleri
  t = t
    // Sonda kalmış OCR saat/okundu tiki kalıntıları ("Efendim Q1:50", "At 02 17", "Sonra D1:53") — önünde en az bir kelime varsa sil!
    .replace(/^(.+?[A-Za-zÇĞİÖŞÜçğıöşü?])\s+(?:[012QDOoCG][0-9lIi]\s*[:./-]\s*[0-5oO][0-9oO]|[0QDOo]\d\s+[0-5]\d)[\s✓✔vV/,.'"-]*$/, '$1')
    // Telegram dikey yanıt (reply) çizgisinin "|" satır başında tek başına kalması veya "Video gat seri" yapışması
    .replace(/^[|I]\s+(?=[A-ZÇĞİÖŞÜ])/, '')
    .replace(/\bVideo\s+gat\s+seri\b/gi, 'Video at seri')
    .replace(/\balsun\b/gi, 'olsun')
    .replace(/^Abl$/g, 'Abi')
    .replace(/(^|\s)Hip(?=\s|$)/g, '$1Hıp')
    .replace(/(^|\s)Şimndi(?=\s|$)/gi, '$1Şimdi')
    .replace(/(^|\s)Canim(?=\s|$)/g, '$1Canım')
    .replace(/^li\s+bende$/i, 'İi bende')
    .replace(/(^|\s)Yas\s+ka[çcs](?=\s|$|[?])/gi, '$1Yaş kaç')
    .trim();

  return t;
}

function measureBandLum(sdata, sw, sh, xRatio0, xRatio1, yRatio0, yRatio1) {
  const x0 = Math.max(0, Math.floor(sw * xRatio0));
  const x1 = Math.min(sw - 1, Math.ceil(sw * xRatio1));
  const y0 = Math.max(0, Math.floor(sh * yRatio0));
  const y1 = Math.min(sh - 1, Math.ceil(sh * yRatio1));
  let sum = 0, cnt = 0;
  for (let y = y0; y <= y1; y += 2) {
    for (let x = x0; x <= x1; x += 2) {
      const idx = (y * sw + x) * 4;
      sum += 0.299 * sdata[idx] + 0.587 * sdata[idx + 1] + 0.114 * sdata[idx + 2];
      cnt++;
    }
  }
  return cnt > 0 ? sum / cnt : 128;
}

function hasContinuousBubbleBetween(sdata, sw, sh, side, prevY1, currY0) {
  const y0 = Math.max(0, Math.floor(prevY1 * sh));
  const y1 = Math.min(sh - 1, Math.ceil(currY0 * sh));
  if (y1 <= y0) return true;
  const x0 = side === 'left' ? Math.floor(sw * 0.06) : Math.floor(sw * 0.72);
  const x1 = side === 'left' ? Math.floor(sw * 0.24) : Math.floor(sw * 0.92);
  const refY = Math.max(0, y0 - Math.max(4, Math.round(sh * 0.005)));
  let refSum = 0, refCnt = 0;
  for (let x = x0; x <= x1; x += 3) {
    const idx = (refY * sw + x) * 4;
    refSum += 0.299 * sdata[idx] + 0.587 * sdata[idx + 1] + 0.114 * sdata[idx + 2];
    refCnt++;
  }
  const refLum = refCnt > 0 ? refSum / refCnt : 190;
  for (let y = y0; y <= y1; y++) {
    let rowSum = 0, rowCnt = 0;
    for (let x = x0; x <= x1; x += 3) {
      const idx = (y * sw + x) * 4;
      rowSum += 0.299 * sdata[idx] + 0.587 * sdata[idx + 1] + 0.114 * sdata[idx + 2];
      rowCnt++;
    }
    const rowLum = rowCnt > 0 ? rowSum / rowCnt : 0;
    if (rowLum < refLum - 16 || rowLum < 145) return false;
  }
  return true;
}

const MEDIA_BADGE_OR_WATERMARK_RE =
  /^(?:\d{1,4}\s*[.,:]\s*\d{1,3}\s*(?:mb|kb|gb|nd|nb|md|sn|s)?|\d{1,3}\s*(?:mb|kb|gb)|hd|sd|gif|share|play)$/i;
const WATERMARK_DOMAIN_RE = /\b(?:bandicam|capcut|inshot|kinemaster|vivavideo|screen\s*recorder)\b/i;
const FORWARDED_HEADER_RE = /(?:[şs]uradan\s*[ıi1l]let|[ıi1l]let[ıi1l]ld[ıi1l]|forwarded\s*from|\bnadn\s+[a-zçğıöşü]{2,})/i;

function computeScreenMeanLum(sdata, sw, sh) {
  let sum = 0;
  let cnt = 0;
  const yStart = Math.floor(sh * 0.08);
  const yEnd = Math.floor(sh * 0.88);
  for (let y = yStart; y < yEnd; y += 6) {
    for (let x = 8; x < sw - 8; x += 6) {
      const idx = (y * sw + x) * 4;
      sum += 0.299 * sdata[idx] + 0.587 * sdata[idx + 1] + 0.114 * sdata[idx + 2];
      cnt++;
    }
  }
  return cnt > 0 ? sum / cnt : 140;
}

function isTelegramLightBubblePixel(r, g, b, lum) {
  // 1) Sol beyaz balon (nötr açık beyaz/gri — dış çekim gölgesi dahil)
  const isWhiteBubble =
    lum >= 172 &&
    Math.abs(r - g) <= 24 &&
    Math.abs(g - b) <= 28 &&
    Math.abs(r - b) <= 30;
  if (isWhiteBubble) return true;
  // 2) Sağ açık pastel yeşil balon
  const isGreenBubble =
    lum >= 166 &&
    g >= r - 6 &&
    g >= b + 7 &&
    r >= b - 10 &&
    g - b <= 76;
  return isGreenBubble;
}

/**
 * Kutunun hemen dışındaki çerçeve halkasını (outer ring) ve iç kontrast yönünü inceleyerek
 * gerçek bir Telegram metin balonu mu yoksa fotoğraf/video içi yazı mı olduğunu tespit eder.
 * (Siyah videodaki kalın beyaz yazıların iç kutusu parlak olsa da dış halkası siyahtır -> kesin elenir!)
 */
function isInsideMediaThumbnail(sdata, sw, sh, box, isLightTheme) {
  const ix0 = Math.max(0, Math.floor(box.x0 * sw));
  const ix1 = Math.min(sw - 1, Math.ceil(box.x1 * sw));
  const iy0 = Math.max(0, Math.floor(box.y0 * sh));
  const iy1 = Math.min(sh - 1, Math.ceil(box.y1 * sh));
  if (ix1 <= ix0 || iy1 <= iy0) return false;

  const marginX = Math.max(6, Math.round(sw * 0.011));
  const marginY = Math.max(4, Math.round(sh * 0.0045));
  const ox0 = Math.max(0, ix0 - marginX);
  const ox1 = Math.min(sw - 1, ix1 + marginX);
  const oy0 = Math.max(0, iy0 - marginY);
  const oy1 = Math.min(sh - 1, iy1 + marginY);

  const ringLums = [];
  let bubbleMatchCnt = 0;
  let ringTotal = 0;
  const rStepX = Math.max(1, Math.floor((ox1 - ox0) / 24));
  const rStepY = Math.max(1, Math.floor((oy1 - oy0) / 14));

  for (let y = oy0; y <= oy1; y += rStepY) {
    for (let x = ox0; x <= ox1; x += rStepX) {
      // İç yazı kutusunun kendisini atla; sadece harflerin dışındaki balon dolgu halkasını ölç
      if (x >= ix0 && x <= ix1 && y >= iy0 && y <= iy1) continue;
      const idx = (y * sw + x) * 4;
      const r = sdata[idx];
      const g = sdata[idx + 1];
      const b = sdata[idx + 2];
      const lum = 0.299 * r + 0.587 * g + 0.114 * b;
      ringLums.push(lum);
      ringTotal++;
      if (isTelegramLightBubblePixel(r, g, b, lum)) {
        bubbleMatchCnt++;
      }
    }
  }

  const innerLums = [];
  const iStepX = Math.max(1, Math.floor((ix1 - ix0) / 20));
  const iStepY = Math.max(1, Math.floor((iy1 - iy0) / 10));
  for (let y = iy0; y <= iy1; y += iStepY) {
    for (let x = ix0; x <= ix1; x += iStepX) {
      const idx = (y * sw + x) * 4;
      const lum = 0.299 * sdata[idx] + 0.587 * sdata[idx + 1] + 0.114 * sdata[idx + 2];
      innerLums.push(lum);
    }
  }

  if (ringTotal < 8 || innerLums.length < 6) return false;

  ringLums.sort((a, b) => a - b);
  innerLums.sort((a, b) => a - b);

  // Halkanın %60'ıncı yüzdeliği (balon kenarı duvar kağıdına taşsa bile balon içi parlaklığı temsil eder)
  const ringBgLum = ringLums[Math.min(ringLums.length - 1, Math.floor(ringLums.length * 0.60))];
  const innerDarkLum = innerLums[Math.floor(innerLums.length * 0.15)];
  const innerBrightLum = innerLums[Math.min(innerLums.length - 1, Math.floor(innerLums.length * 0.88))];
  const bubbleColorRatio = bubbleMatchCnt / ringTotal;

  if (isLightTheme) {
    // 1) Dış halka koyuysa (siyah videodaki beyaz "HAS" yazısı veya siyah kapsüldeki beyaz video süresi) kesin medyadır
    if (ringBgLum < 162) {
      return true;
    }
    // 2) Ters kontrast: İç yazı pikselleri dış halkadan belirgin şekilde daha parlaksa (koyu resim üstü beyaz yazı)
    if (innerBrightLum > ringBgLum + 24 && ringBgLum < 195) {
      return true;
    }
    // 3) Dış halkada beyaz veya açık yeşil Telegram balon rengi oranı çok düşükse (ten rengi/renkli fotoğraf yüzeyi)
    if (bubbleColorRatio < 0.36) {
      return true;
    }
    // 4) Gerçek metin balonunda koyu mürekkep harfler bulunur (arka plan ile koyu harf arasında kontrast olmalı)
    if (ringBgLum - innerDarkLum < 14) {
      return true;
    }
  }

  return false;
}

/**
 * Bir kutunun ("Şuradan iletildi / İsim" başlığının) hemen altında doğrudan fotoğraf veya video karesi
 * başlayıp başlamadığını tespit eder.
 */
function hasAttachedMediaBlockBelow(sdata, sw, sh, box) {
  const yStart = Math.min(sh - 1, Math.floor((box.y1 + 0.010) * sh));
  const yEnd = Math.min(sh - 1, Math.floor((box.y1 + 0.085) * sh));
  if (yEnd - yStart < 10) return false;

  const isLeftCol = (box.x0 + box.x1) * 0.5 < 0.5;
  const xStart = Math.floor(sw * (isLeftCol ? 0.06 : 0.56));
  const xEnd = Math.floor(sw * (isLeftCol ? 0.42 : 0.94));
  if (xEnd <= xStart) return false;

  let mediaPixels = 0;
  let bubblePixels = 0;
  let total = 0;
  const stepX = Math.max(2, Math.floor((xEnd - xStart) / 18));
  const stepY = Math.max(2, Math.floor((yEnd - yStart) / 14));

  for (let y = yStart; y <= yEnd; y += stepY) {
    for (let x = xStart; x <= xEnd; x += stepX) {
      const idx = (y * sw + x) * 4;
      const r = sdata[idx];
      const g = sdata[idx + 1];
      const b = sdata[idx + 2];
      const lum = 0.299 * r + 0.587 * g + 0.114 * b;
      total++;
      if (isTelegramLightBubblePixel(r, g, b, lum)) {
        bubblePixels++;
      } else if (lum < 138 || (r - b > 34 && r - g > 10) || (b - g > 24 && b - r > 24)) {
        // Koyu video, sıcak ten rengi/oda fotoğrafı veya mavi fotoğraf karesi
        mediaPixels++;
      }
    }
  }

  return total > 0 && mediaPixels / total >= 0.42 && bubblePixels / total < 0.25;
}

function extractTelegramChatWithModernOcr(screenObj, modernRes) {
  const { data: sdata, width: sw, height: sh } = screenObj;
  const boxes = Array.isArray(modernRes?.boxes) ? modernRes.boxes : [];
  const screenMeanLum = computeScreenMeanLum(sdata, sw, sh);
  const isLightTheme = screenMeanLum > 95;

  // 1) Üst Başlıktan Karşı Taraf Adı (y0 < 0.048, yatayda ortalı; video boyutu rozetlerini ve avatar harfini dışlar!)
  let peerName = '';
  const headerCandidates = boxes.filter((b) => {
    if (b.y0 >= 0.048 || b.x0 < 0.24 || b.x1 > 0.78 || !b.rawText) return false;
    const midX = (b.x0 + b.x1) * 0.5;
    if (midX < 0.34 || midX > 0.66) return false;
    if (/son\s*g[öo]|yak[ıi]nlarda|beklen|beken|bakon|çevrimiçi|yaz[ıi]yor|\d+\s*üye|\d+\s*abone/i.test(b.rawText)) {
      return false;
    }
    if (isInsideMediaThumbnail(sdata, sw, sh, b, isLightTheme)) return false;
    return true;
  });
  headerCandidates.sort((a, b) => a.y0 - b.y0);
  for (const hc of headerCandidates) {
    const cleaned = String(hc.rawText || '')
      .replace(/^[^A-Za-zÇĞİÖŞÜçğıöşü0-9@+]+/, '')
      .replace(/[^A-Za-zÇĞİÖŞÜçğıöşü0-9_. ]+$/, '')
      .trim();
    if (
      cleaned.length >= 2 &&
      /[A-Za-zÇĞİÖŞÜçğıöşü]{2,}/.test(cleaned) &&
      !MEDIA_BADGE_OR_WATERMARK_RE.test(cleaned) &&
      !/^\d+[.,:]\d+/.test(cleaned)
    ) {
      peerName = cleaned;
      break;
    }
  }

  // 2) Üstte "Kullanıcıyı Engelle | Kişilere Ekle" kişi bilgi kartı varsa sohbet başlangıç sınırını kartın altına indir
  let chatMinY = 0.048;
  const hasTopActionCard = boxes.some(
    (b) => b.y0 < 0.14 && /engel[li1]e|ki[şsg]ilere\s*ekle|ortak\s*grup/i.test(b.rawText || '')
  );
  if (hasTopActionCard) {
    for (const b of boxes) {
      if (b.y0 >= 0.24) break;
      const rt = String(b.rawText || '');
      const isDatePill = /^\d{1,2}\s*(?:ocak|oeak|şubat|mart|nisan|may[ıi]s|haziran|temmuz|ağustos|eyl[üu]l|ey[lI1i]|ekim|kas[ıi]m|kaum|aral[ıi]k)$/i.test(rt.trim());
      if (isDatePill && b.y0 >= 0.20) continue;
      if (
        /engel[li1]e|ekle|ortak|gr[uo]p|hesap|kat[ıi]ld|g[üu]n\s*[öo]nce|gln|ocak|oeak|deah|şubat|mart|nisan|may[ıi]s|haziran|temmuz|ağustos|eyl[üu]l|ekim|kas[ıi]m|aral[ıi]k/i.test(rt) ||
        (b.y0 < 0.22 && b.x0 > 0.24 && b.x1 < 0.78)
      ) {
        chatMinY = Math.max(chatMinY, b.y1 + 0.006);
      }
    }
  }

  // 3) Alt "Mesaj yazın" giriş çubuğu ve sonrasını hariç tut (giriş çubuğunun hemen üstündeki son balonu kesme)
  const inputBox = boxes.find((b) => b.y0 >= 0.84 && /mesaj\s*yaz/i.test(b.rawText || ''));
  const chatMaxY = inputBox ? inputBox.y0 - 0.006 : 0.928;

  const rawMsgs = [];
  let lastForwardHeader = null;

  for (const b of boxes) {
    if (b.y0 < chatMinY || b.y0 >= chatMaxY) continue;
    // Başlık altındaki "ağ bekleniyor.." / "son görülme" alt satırı bazen 0.048..0.055'e sarkabilir
    if (b.y0 < 0.058 && /beklen|beken|bakon|son\s*g[öo]|çevrimiçi/i.test(b.rawText || '')) continue;

    const rawT = String(b.rawText || '').trim();
    const midX = (b.x0 + b.x1) * 0.5;
    const isCentered = b.x0 >= 0.20 && b.x1 <= 0.80 && Math.abs(midX - 0.50) <= 0.14;

    // A) Ortadaki Sistem Hapları ("Süresi geçmiş fotoğraf", "27 Eylül", "14 Kasım")
    if (isCentered) {
      if (/fotograt|fotoral|fotoraf|(?:s[üuli]r|ge[çcp]|gnçm).*(?:foto|video)/i.test(rawT)) {
        rawMsgs.push({
          side: 'system',
          time: '',
          text: /video/i.test(rawT) ? 'Süresi geçmiş video' : 'Süresi geçmiş fotoğraf',
          x0: b.x0,
          x1: b.x1,
          y0: b.y0,
          y1: b.y1,
          yRatio: +b.y0.toFixed(3),
        });
        continue;
      }
      const dm = String(b.text || rawT)
        .trim()
        .match(/^(\d{1,2})\s*(ocak|oeak|[şs]ubat|mart|nisan|may[ıi]s|haziran|temmuz|a[ğg]ustos|eyl[üu]l|ey[lI1i]|ekim|kas[ıi]m|kaum|aral[ıi]k)$/i);
      if (dm) {
        let monthLabel = dm[2];
        for (const [reM, normM] of MONTH_NORMALIZE) {
          if (reM.test(dm[2])) {
            monthLabel = normM;
            break;
          }
        }
        rawMsgs.push({
          side: 'system',
          time: '',
          text: `${dm[1]} ${monthLabel}`,
          x0: b.x0,
          x1: b.x1,
          y0: b.y0,
          y1: b.y1,
          yRatio: +b.y0.toFixed(3),
        });
        continue;
      }
    }

    const txt = cleanModernBubbleText(b.text);
    if (!txt || !/[A-Za-zÇĞİÖŞÜçğıöşü0-9?]/.test(txt)) continue;

    // İletilen fotoğraf/videonun üstündeki "Şuradan iletildi / İsim" başlık şeridini atla
    if (FORWARDED_HEADER_RE.test(txt) || FORWARDED_HEADER_RE.test(rawT)) {
      lastForwardHeader = { y1: b.y1, x0: b.x0 };
      continue;
    }
    if (
      lastForwardHeader &&
      b.y0 >= lastForwardHeader.y1 - 0.006 &&
      b.y0 - lastForwardHeader.y1 < 0.034 &&
      Math.abs(b.x0 - lastForwardHeader.x0) < 0.10 &&
      hasAttachedMediaBlockBelow(sdata, sw, sh, b)
    ) {
      continue;
    }

    // Mesaj içinde gönderilmiş fotoğraf/video karelerinin üzerindeki süre/boyut rozetlerini, filigranları ve resim içi yazıları atla
    if (MEDIA_BADGE_OR_WATERMARK_RE.test(txt.trim()) || WATERMARK_DOMAIN_RE.test(txt)) {
      continue;
    }
    if (isInsideMediaThumbnail(sdata, sw, sh, b, isLightTheme)) {
      continue;
    }

    // Alt giriş çubuğu ("Mesaj yazın" soluk okunduğunda kalabilecek tek harf/ikon kalıntıları) ve kaydırma okunu atla
    if (b.y0 > 0.905 && (txt.length <= 2 || /mesaj|yaz[ıi]n/i.test(txt))) {
      continue;
    }
    // Sağ alt köşedeki aşağı kaydırma oku ("v", "⌄", "0") gürültüsünü atla ("Ne", "?" gibi gerçek mesajları koru)
    if (b.y0 > 0.80 && b.x0 > 0.83 && txt.length <= 2 && !/^(?:ne|ok|he|ha|ya|at|al|\?|\d{2})$/i.test(txt)) {
      continue;
    }

    // B) Sol (Karşı Taraf) vs. Sağ (İncelenen Cihaz) Balon Yönü Tespiti
    let side = 'left';
    if (b.x0 < 0.16 && b.x1 < 0.84) {
      side = 'left';
    } else if (b.x1 > 0.78 && b.x0 > 0.14) {
      side = 'right';
    } else {
      const leftLum = measureBandLum(sdata, sw, sh, 0.03, 0.11, b.y0, b.y1);
      const rightLum = measureBandLum(sdata, sw, sh, 0.88, 0.96, b.y0, b.y1);
      if (rightLum > leftLum + 10) side = 'right';
      else if (leftLum > rightLum + 10) side = 'left';
      else side = midX >= 0.48 ? 'right' : 'left';
    }

    rawMsgs.push({
      side,
      time: '',
      text: txt,
      x0: b.x0,
      x1: b.x1,
      y0: b.y0,
      y1: b.y1,
      yRatio: +b.y0.toFixed(3),
    });
  }

  // 4) Aynı balon içindeki çok satırlı mesajları / aynı satır parçalarını birleştir (arada duvar kağıdı boşluğu olan ayrı balonlara ASLA dokunma!)
  const merged = [];
  for (const m of rawMsgs) {
    const prev = merged[merged.length - 1];
    if (prev && prev.side === m.side && m.side !== 'system') {
      const sameHorizontalLine = Math.abs(m.y0 - prev.y0) < 0.010;
      const tightSameBubble =
        m.y0 >= prev.y1 - 0.004 &&
        m.y0 - prev.y1 < 0.013 &&
        hasContinuousBubbleBetween(sdata, sw, sh, m.side, prev.y1, m.y0);
      if (sameHorizontalLine || tightSameBubble) {
        prev.text = `${prev.text} ${m.text}`.replace(/\s+/g, ' ').trim();
        prev.x0 = Math.min(prev.x0, m.x0);
        prev.x1 = Math.max(prev.x1, m.x1);
        prev.y1 = Math.max(prev.y1, m.y1);
        continue;
      }
    }
    merged.push(m);
  }

  const messages = merged
    .map(({ side, time, text, yRatio }) => ({ side, time, text: cleanModernBubbleText(text), yRatio }))
    .filter((m) => Boolean(m.text));
  return { peerName, messages };
}

function modernResToLines(modernRes) {
  const boxes = Array.isArray(modernRes?.boxes) ? modernRes.boxes : [];
  const lines = boxes
    .filter((b) => b.rawText)
    .map((b) => ({
      text: b.rawText,
      x0: b.x0,
      x1: b.x1,
      y0: b.y0,
      y1: b.y1,
      confidence: Math.round((b.score || 0.85) * 100),
    }));
  lines.sort((a, b) => a.y0 - b.y0 || a.x0 - b.x0);
  return {
    lines,
    fullText: lines.map((l) => l.text).join('\n'),
  };
}

function scoreOrientationLines(ocrObj, modernRes = null) {
  const lines = ocrObj?.lines || [];
  const txt = ocrObj?.fullText || '';
  const hintBonus =
    /mesaj\s*yaz|son\s*g[öo]|beklen|kullan[ıi]c[ıi]|hakk[ıi]nda|kapasite|kullan[ıi]labilir|profilim|gruplar|imei|ki[şs]ilere\s*ekle|[çc]evrimi[çc]i/i.test(
      txt
    )
      ? 450
      : 0;

  let uiPosScore = 0;
  let highConfScore = 0;
  let wordBonus = 0;
  let totalChars = 0;

  for (const l of lines) {
    const lineStr = String(l.text || '');
    const conf = typeof l.confidence === 'number' ? l.confidence : 80;
    const weight = conf >= 82 ? 1.4 : conf >= 68 ? 0.8 : 0.15;
    const words = lineStr.split(/\s+/).filter((w) => /^[A-Za-zÇĞİÖŞÜçğıöşü]{3,}$/.test(w));
    wordBonus += Math.round(words.length * 18 * weight);
    const alnumLen = lineStr.replace(/[^A-Za-zÇĞİÖŞÜçğıöşü0-9]/g, '').length;
    totalChars += Math.round(alnumLen * weight);
    if (conf >= 84 && words.length > 0) {
      highConfScore += words.length * 22;
    }

    // Ekran anatomisi kontrolü: üstte olması gereken başlıklar altta çıkarsa (veya "Mesaj yazın" üstte çıkarsa) baş aşağıdır!
    const yMid = typeof l.y0 === 'number' && typeof l.y1 === 'number' ? (l.y0 + l.y1) * 0.5 : 0.5;
    if (/mesaj\s*yaz/i.test(lineStr)) {
      uiPosScore += yMid > 0.65 ? 380 : yMid < 0.35 ? -500 : 0;
    }
    if (/son\s*g[öo]r[üu]lme|[çc]evrimi[çc]i|^hakk[ıi]nda$/i.test(lineStr.trim())) {
      uiPosScore += yMid < 0.35 ? 350 : yMid > 0.68 ? -450 : 0;
    }
  }

  let winOcrBonus = 0;
  if (modernRes && Array.isArray(modernRes.boxes)) {
    for (const b of modernRes.boxes) {
      const wt = String(b.winText || '').trim();
      if (wt.length >= 3 && /[A-Za-zÇĞİÖŞÜçğıöşü]{3,}/.test(wt)) {
        winOcrBonus += 28;
      }
    }
  }

  return hintBonus + uiPosScore + highConfScore + wordBonus + totalChars + winOcrBonus;
}

function shouldCheck180Flip(ocrObj) {
  const lines = ocrObj?.lines || [];
  if (lines.length === 0) return true;
  const avgConf = lines.reduce((s, l) => s + (typeof l.confidence === 'number' ? l.confidence : 80), 0) / lines.length;
  if (avgConf < 78) return true;
  for (const l of lines) {
    const lineStr = String(l.text || '');
    const yMid = typeof l.y0 === 'number' && typeof l.y1 === 'number' ? (l.y0 + l.y1) * 0.5 : 0.5;
    if (/mesaj\s*yaz/i.test(lineStr) && yMid < 0.35) return true;
    if (/son\s*g[öo]r[üu]lme|^hakk[ıi]nda$/i.test(lineStr.trim()) && yMid > 0.68) return true;
  }
  const cleanWords = lines.reduce(
    (s, l) => s + String(l.text || '').split(/\s+/).filter((w) => /^[A-Za-zÇĞİÖŞÜçğıöşü]{3,}$/.test(w)).length,
    0
  );
  return cleanWords <= 1;
}

// ─── 7. Ana Giriş Noktası: Tekil Görsel Analizi ─────────────────────────────
async function analyzeEvidenceImage(imageBuffer) {
  const img = await loadImage(imageBuffer);
  const { primary, rotatedCandidates } = detectAndRectifyPhoneScreen(img);

  return withWorkerLock(async () => {
    // A) BİRİNCİL MOTOR: Kalıcı Modern OCR (RapidOCR PP-OCRv6 + Microsoft Windows Türkçe OCR)
    let screenObj = primary;
    let modernRes = await runModernOcrCanvas(screenObj.canvas, true);

    if (modernRes && modernRes.ok) {
      let fullOcr = modernResToLines(modernRes);

      if (rotatedCandidates && rotatedCandidates.length === 2) {
        const altModern = await runModernOcrCanvas(rotatedCandidates[1].canvas, true);
        if (altModern && altModern.ok) {
          const altFull = modernResToLines(altModern);
          if (scoreOrientationLines(altFull, altModern) > scoreOrientationLines(fullOcr, modernRes)) {
            screenObj = rotatedCandidates[1];
            modernRes = altModern;
            fullOcr = altFull;
          }
        }
      } else if (shouldCheck180Flip(fullOcr)) {
        const cand180 = flipScreenObject180(screenObj, ((screenObj.rotationDeg || 0) + 180) % 360);
        const altModern = await runModernOcrCanvas(cand180.canvas, true);
        if (altModern && altModern.ok) {
          const altFull = modernResToLines(altModern);
          if (scoreOrientationLines(altFull, altModern) > scoreOrientationLines(fullOcr, modernRes) + 25) {
            screenObj = cand180;
            modernRes = altModern;
            fullOcr = altFull;
          }
        }
      }

      const wallpaperScore = detectChatWallpaperPresence(screenObj.data, screenObj.width, screenObj.height);
      const parsed = classifyAndParseNonChatScreen(fullOcr.lines, fullOcr.fullText);
      const hasChatInputHint = /mesaj\s*yaz|s[üuli]r.{0,6}ge[çcp]|fotograt|fotoral/i.test(fullOcr.fullText);

      const isLikelyChat =
        parsed.screenType !== 'device_info' &&
        parsed.screenType !== 'telegram_own_account' &&
        (wallpaperScore >= 0.14 || hasChatInputHint) &&
        !(parsed.screenType === 'telegram_profile' && wallpaperScore < 0.14);

      const engineLabel = modernRes.winocrLang
        ? `rapidocr+winocr(${modernRes.winocrLang})`
        : 'rapidocr-only';

      if (isLikelyChat) {
        const chatRes = extractTelegramChatWithModernOcr(screenObj, modernRes);
        if (chatRes.messages.length >= 1 || wallpaperScore >= 0.20 || hasChatInputHint) {
          return {
            screenType: 'telegram_chat',
            ocrEngine: engineLabel,
            rotationDeg: screenObj.rotationDeg || 0,
            isPhonePhoto: screenObj.isPhonePhoto,
            wallpaperScore: +wallpaperScore.toFixed(2),
            peerName: chatRes.peerName,
            messages: chatRes.messages,
            rawText: chatRes.messages
              .map(
                (m) =>
                  `[${m.side === 'right' ? 'CİHAZ' : m.side === 'left' ? chatRes.peerName || 'KARŞI' : 'SİSTEM'}${m.time ? ' ' + m.time : ''}] ${m.text}`
              )
              .join('\n'),
          };
        }
      }

      return {
        ...parsed,
        ocrEngine: engineLabel,
        rotationDeg: screenObj.rotationDeg || 0,
        isPhonePhoto: screenObj.isPhonePhoto,
        wallpaperScore: +wallpaperScore.toFixed(2),
        lines: fullOcr.lines,
        rawText: fullOcr.fullText,
        messages: [],
      };
    }

    // B) YEDEK MOTOR: Yerel Tesseract.js (yalnızca Python ortamı bulunmayan bilgisayarlar için)
    const worker = await getOcrWorker();
    let fullOcr = await runFullScreenLineOcr(worker, screenObj.canvas, screenObj.width, screenObj.height);

    if (rotatedCandidates && rotatedCandidates.length === 2) {
      const altOcr = await runFullScreenLineOcr(
        worker,
        rotatedCandidates[1].canvas,
        rotatedCandidates[1].width,
        rotatedCandidates[1].height
      );
      if (scoreOrientationLines(altOcr) > scoreOrientationLines(fullOcr)) {
        screenObj = rotatedCandidates[1];
        fullOcr = altOcr;
      }
    }

    const wallpaperScore = detectChatWallpaperPresence(screenObj.data, screenObj.width, screenObj.height);
    const parsed = classifyAndParseNonChatScreen(fullOcr.lines, fullOcr.fullText);
    const hasChatInputHint = /mesaj\s*yaz|süresi\s*geçmiş/i.test(fullOcr.fullText);

    const isLikelyChat =
      parsed.screenType !== 'device_info' &&
      parsed.screenType !== 'telegram_own_account' &&
      (wallpaperScore >= 0.16 || hasChatInputHint) &&
      !(parsed.screenType === 'telegram_profile' && wallpaperScore < 0.16);

    if (isLikelyChat) {
      const chatRes = await extractTelegramChatMessages(worker, screenObj, fullOcr.fullText);
      if (chatRes.messages.length >= 2) {
        return {
          screenType: 'telegram_chat',
          ocrEngine: 'tesseract-fallback',
          ocrError: lastModernOcrError || undefined,
          pythonExe: lastModernPyExe || undefined,
          rotationDeg: screenObj.rotationDeg || 0,
          isPhonePhoto: screenObj.isPhonePhoto,
          wallpaperScore: +wallpaperScore.toFixed(2),
          peerName: chatRes.peerName,
          messages: chatRes.messages,
          rawText: chatRes.messages
            .map((m) => `[${m.side === 'right' ? 'CİHAZ' : m.side === 'left' ? (chatRes.peerName || 'KARŞI') : 'SİSTEM'}${m.time ? ' ' + m.time : ''}] ${m.text}`)
            .join('\n'),
        };
      }
    }

    return {
      ...parsed,
      ocrEngine: 'tesseract-fallback',
      ocrError: lastModernOcrError || undefined,
      pythonExe: lastModernPyExe || undefined,
      rotationDeg: screenObj.rotationDeg || 0,
      isPhonePhoto: screenObj.isPhonePhoto,
      wallpaperScore: +wallpaperScore.toFixed(2),
      lines: fullOcr.lines,
      rawText: fullOcr.fullText,
      messages: [],
    };
  });
}

/**
 * Python OCR bileşenlerini ayrı süreçlerde tek tek dener; hangisinin çöktüğünü raporlar.
 * (Kök neden tespiti için: tarayıcıdan /api/s3/inceleme-analiz/ocr-teshis adresi açılır.)
 */
async function diagnoseModernOcr() {
  const pyExe = resolvePythonExecutable();
  const stages = [
    ['python', 'import sys; print(sys.version)'],
    ['numpy', 'import numpy; print(numpy.__version__)'],
    ['PIL', 'import PIL; print(PIL.__version__)'],
    ['onnxruntime', 'import onnxruntime as o; print(o.__version__)'],
    ['pyclipper', 'import pyclipper; print("ok")'],
    ['shapely', 'import shapely; print(shapely.__version__)'],
    ['cv2', 'import cv2; print(cv2.__version__)'],
    ['rapidocr', 'import rapidocr; print("ok")'],
    ['winocr', 'import winocr; print("ok")'],
    ['RapidOCR() başlatma', 'from rapidocr import RapidOCR; RapidOCR(); print("ok")'],
    [
      'RapidOCR canlı görüntü okuma',
      'from PIL import Image, ImageDraw; from rapidocr import RapidOCR; img = Image.new("RGB",(240,70),(255,255,255)); d = ImageDraw.Draw(img); d.text((16,20),"Merhaba Video 123",fill=(0,0,0)); r = RapidOCR()(img); print(list(r.txts) if r and r.txts else "empty")',
    ],
    [
      'modernOcrWorker canlı görüntü testi',
      `import sys, io, base64; sys.path.insert(0, ${JSON.stringify(__dirname)}); from PIL import Image, ImageDraw; import modernOcrWorker as w; img = Image.new("RGB",(240,70),(255,255,255)); d = ImageDraw.Draw(img); d.text((16,20),"Merhaba Video 123",fill=(0,0,0)); b = io.BytesIO(); img.save(b,"PNG"); eng = w.RapidOCR(); res = w.process_request(eng, {"imageBase64": base64.b64encode(b.getvalue()).decode(), "isChat": True}); print("ok", res.get("winocrLang"), [x.get("text") for x in res.get("boxes",[])])`,
    ],
  ];
  const out = {
    pythonExe: pyExe,
    pythonExists: fs.existsSync(pyExe),
    activeWorkerMode: modernWorkerMode,
    lastModernOcrError: lastModernOcrError || null,
    cpu: (os.cpus()[0] || {}).model || '',
    osRelease: os.release(),
    stages: [],
  };
  const dllNames = ['vcruntime140.dll', 'vcruntime140_1.dll', 'msvcp140.dll'];
  out.dllSizes = {};
  for (const n of dllNames) {
    const dir = path.dirname(pyExe);
    try { out.dllSizes[n] = fs.statSync(path.join(dir, n)).size; } catch { out.dllSizes[n] = null; }
  }

  for (const [name, code] of stages) {
    const r = await new Promise((resolve) => {
      let so = '';
      let se = '';
      let done = false;
      let p;
      try {
        p = spawn(pyExe, ['-s', '-c', code], { windowsHide: true, stdio: ['ignore', 'pipe', 'pipe'] });
      } catch (e) {
        return resolve({ name, ok: false, code: null, err: e.message });
      }
      const t = setTimeout(() => {
        if (!done) { done = true; try { p.kill(); } catch {} resolve({ name, ok: false, code: 'timeout', err: 'Zaman aşımı (90 sn)' }); }
      }, 90000);
      p.stdout.on('data', (c) => { so += c; });
      p.stderr.on('data', (c) => { se += c; });
      p.on('error', (e) => { if (!done) { done = true; clearTimeout(t); resolve({ name, ok: false, code: null, err: e.message }); } });
      p.on('close', (c) => {
        if (done) return;
        done = true;
        clearTimeout(t);
        resolve({ name, ok: c === 0, code: c, out: so.trim().slice(0, 200), err: se.trim().slice(-400) });
      });
    });
    out.stages.push(r);
  }
  const firstFail = out.stages.find((s) => !s.ok);
  out.sonuc = firstFail
    ? `İLK BAŞARISIZ ADIM: ${firstFail.name} (çıkış kodu: ${firstFail.code})`
    : 'Tüm adımlar başarılı';
  return out;
}

function shutdownModernOcrBridge() {
  try {
    if (modernBridge && modernBridge.proc) {
      modernBridge.alive = false;
      modernBridge.proc.kill();
    }
  } catch {}
  modernBridge = null;
  modernBridgeInitPromise = null;
}

module.exports = {
  analyzeEvidenceImage,
  shutdownModernOcrBridge,
  ensureLocalPythonOcr,
  diagnoseModernOcr,
};
