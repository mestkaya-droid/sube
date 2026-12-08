const { createCanvas } = require('@napi-rs/canvas');
const tesseract = require('tesseract.js');
// pdfjsLib will be imported dynamically
const path = require('path');

const LANG_PATH = path.resolve(__dirname, '../frontend/public/tesseract');
const LANG = 'tur';

function toGrayscale(data) {
  let total = 0;
  for (let i = 0; i < data.length; i += 4) {
    const g = Math.round(0.299 * data[i] + 0.587 * data[i + 1] + 0.114 * data[i + 2]);
    data[i] = data[i + 1] = data[i + 2] = g;
    total += g;
  }
  return total / (data.length / 4);
}

function invertColors(data) {
  for (let i = 0; i < data.length; i += 4) {
    data[i] = 255 - data[i];
    data[i + 1] = 255 - data[i + 1];
    data[i + 2] = 255 - data[i + 2];
  }
}

function boostContrast(data, factor) {
  const intercept = 128 * (1 - factor);
  for (let i = 0; i < data.length; i += 4) {
    data[i] = Math.max(0, Math.min(255, data[i] * factor + intercept));
    data[i + 1] = Math.max(0, Math.min(255, data[i + 1] * factor + intercept));
    data[i + 2] = Math.max(0, Math.min(255, data[i + 2] * factor + intercept));
  }
}

function otsuBinarize(data) {
  const hist = new Array(256).fill(0);
  for (let i = 0; i < data.length; i += 4) hist[data[i]]++;
  const total = data.length / 4;
  let sum = 0;
  for (let i = 0; i < 256; i++) sum += i * hist[i];
  let sumB = 0, wB = 0, maxVar = 0, threshold = 128;
  for (let i = 0; i < 256; i++) {
    wB += hist[i];
    if (!wB) continue;
    const wF = total - wB;
    if (!wF) break;
    sumB += i * hist[i];
    const mB = sumB / wB;
    const mF = (sum - sumB) / wF;
    const v = wB * wF * (mB - mF) * (mB - mF);
    if (v > maxVar) { maxVar = v; threshold = i; }
  }
  for (let i = 0; i < data.length; i += 4) {
    const v = data[i] >= threshold ? 255 : 0;
    data[i] = data[i + 1] = data[i + 2] = v;
  }
}

function sharpenData(data, width, height) {
  const src = Buffer.from(data);
  const k = [0, -1, 0, -1, 5, -1, 0, -1, 0];
  for (let y = 1; y < height - 1; y++) {
    for (let x = 1; x < width - 1; x++) {
      for (let c = 0; c < 3; c++) {
        let v = 0;
        for (let ky = -1; ky <= 1; ky++)
          for (let kx = -1; kx <= 1; kx++)
            v += src[((y + ky) * width + (x + kx)) * 4 + c] * k[(ky + 1) * 3 + (kx + 1)];
        data[(y * width + x) * 4 + c] = Math.max(0, Math.min(255, v));
      }
    }
  }
}

function qualityScore(text) {
  const words = text.split(/\s+/).filter(w => w.length > 1);
  if (!words.length) return 0;
  const vowels = /[aeıioöuüAEIİOÖUÜ]/;
  return words.filter(w => w.length >= 3 && vowels.test(w)).length / words.length;
}

async function ocrPageBestOf(worker, pdfPage, scale) {
  const vp = pdfPage.getViewport({ scale });
  const W = Math.floor(vp.width);
  const H = Math.floor(vp.height);
  const canvas = createCanvas(W, H);
  const ctx = canvas.getContext('2d');
  
  await pdfPage.render({ canvasContext: ctx, viewport: vp }).promise;

  const orig = ctx.getImageData(0, 0, W, H);

  const strategies = [
    () => {
      const d = Buffer.from(orig.data);
      const avg = toGrayscale(d);
      if (avg < 140) invertColors(d);
      boostContrast(d, 1.8);
      otsuBinarize(d);
      sharpenData(d, W, H);
      return d;
    },
    () => {
      const d = Buffer.from(orig.data);
      toGrayscale(d);
      invertColors(d);
      boostContrast(d, 2.0);
      otsuBinarize(d);
      sharpenData(d, W, H);
      return d;
    },
    () => {
      const d = Buffer.from(orig.data);
      const avg = toGrayscale(d);
      if (avg < 140) invertColors(d);
      boostContrast(d, 2.5);
      sharpenData(d, W, H);
      return d;
    },
    () => {
      const d = Buffer.from(orig.data);
      boostContrast(d, 1.3);
      return d;
    },
    () => {
      // RAW (hiç filtre yok, Tesseract'ın kendi binarizasyonuna bırak)
      return Buffer.from(orig.data);
    },
  ];

  let bestText = '';
  let bestScore = -1;

  for (let si = 0; si < strategies.length; si++) {
    try {
      const processed = strategies[si]();
      const c2 = createCanvas(W, H);
      const c2ctx = c2.getContext('2d');
      const imgData = c2ctx.createImageData(W, H);
      
      for (let i = 0; i < processed.length; i++) {
        imgData.data[i] = processed[i];
      }
      c2ctx.putImageData(imgData, 0, 0);
      
      const buf = c2.toBuffer('image/png');
      const { data: { text } } = await worker.recognize(buf);
      
      const score = qualityScore(text);
      const combined = score + (text.replace(/\s/g, '').length > 50 ? 0.2 : 0);
      
      if (combined > bestScore) {
        bestScore = combined;
        bestText = text;
      }
      
      if (score >= 0.4 && text.replace(/\s/g, '').length >= 60) break;
    } catch (e) {
      console.error('Strateji', si + 1, 'hata:', e.message);
    }
  }

  return bestText;
}

async function processPdfOcr(pdfBuffer, onProgress) {
  onProgress?.('PDF yükleniyor...');
  const pdfjsLib = await import('pdfjs-dist/legacy/build/pdf.mjs');
  const pdf = await pdfjsLib.getDocument({ data: new Uint8Array(pdfBuffer) }).promise;
  const numPages = pdf.numPages;
  onProgress?.(`PDF yüklendi: ${numPages} sayfa. Motor başlatılıyor...`);

  const worker = await tesseract.createWorker(LANG, 1, {
    langPath: LANG_PATH,
    gzip: false,
    logger: m => { }
  });

  await worker.setParameters({
    tessedit_pageseg_mode: '3',
    preserve_interword_spaces: '1',
  });

  const pages = [];
  try {
    for (let i = 1; i <= numPages; i++) {
      onProgress?.(`OCR: Sayfa ${i}/${numPages} işleniyor...`);
      const pdfPage = await pdf.getPage(i);
      const text = await ocrPageBestOf(worker, pdfPage, 3.5);
      pages.push(text);
    }
  } finally {
    await worker.terminate();
  }

  onProgress?.('OCR tamamlandı.');
  return pages.join('\n\n');
}

module.exports = { processPdfOcr };
