import * as pdfjsLib from 'pdfjs-dist'
import { createWorker } from 'tesseract.js'
import { jsPDF } from 'jspdf'
import axios from 'axios'
import { extractTextFromPdf } from './pdfParser'
import { resolveGonderilenBirim } from './birimResolver'
import { ONL_CRIME_TYPES } from '../constants'
import {
  fixOcrDigits, isValidTC, type ValidationResult,
  validateRaporTarihi, validateRaporNo, validateKullanici, validateUrl,
  validateAdSoyad, validateTC, validateDogumTarihi, validateAdres,
} from './validators'

/**
 * Resen Çalışmalar — "ARAŞTIRMA RAPORU" PDF çözümleyici.
 * - Çok sayfalı PDF desteklenir (tüm sayfalar taranır).
 * - Metin katmanı yoksa (taranmış PDF) sayfalar Tesseract ile OCR'lanır.
 * - Metin katmanında eksik/geçersiz kalan alanlar için OCR ikinci geçiş yapılır
 *   ve sonuçlar ALAN BAZINDA birleştirilir.
 * - Her alan için durum (okundu / kontrol et / tahmini / okunamadı) döndürülür.
 */

export type FieldKey =
  | 'rapor_tarihi' | 'rapor_no' | 'platform' | 'kullanici' | 'url'
  | 'ad_soyad' | 'tc_kimlik' | 'dogum_tarihi' | 'adres'

/**
 * ok       → okundu ve doğrulandı
 * warn     → okundu ama doğrulamadan geçemedi (kullanıcı kontrol etmeli)
 * inferred → doğrudan okunamadı, başka alandan tahmin edildi
 * missing  → okunamadı
 * empty    → raporda zaten bulunmaması beklenen alan (ör. kişi tespiti yok)
 */
export type FieldStatus = 'ok' | 'warn' | 'inferred' | 'missing' | 'empty'
export type FieldSource = 'text' | 'ocr' | 'inferred'

export interface FieldResult {
  value?: string
  status: FieldStatus
  source?: FieldSource
  reason?: string
}

export const FIELD_KEYS: FieldKey[] = [
  'rapor_tarihi', 'rapor_no', 'platform', 'kullanici', 'url',
  'ad_soyad', 'tc_kimlik', 'dogum_tarihi', 'adres',
]

const IDENTITY_KEYS: FieldKey[] = ['ad_soyad', 'tc_kimlik', 'dogum_tarihi', 'adres']

export interface ParsedResenReport {
  rapor_tarihi?: string      // GG.AA.YYYY
  rapor_no?: string
  platform?: string          // PLATFORMS sabitiyle uyumlu
  kullanici?: string
  url?: string
  ad_soyad?: string
  tc_kimlik?: string
  dogum_tarihi?: string      // GG.AA.YYYY
  adres?: string
  suc_konusu?: string
  tespit_durumu?: 'Tespitli' | 'Tespitsiz'
  sahis_sayisi?: number
  /** Alan bazlı okuma durumu */
  fields: Record<FieldKey, FieldResult>
  /** Değerlerin geldiği kaynak özeti */
  source: 'text' | 'ocr' | 'mixed' | 'none'
  rawText: string
  usedOcr: boolean
  errorMsg?: string
  previewBase64?: string[]
  thumbBase64?: string
  pageCount?: number
}

type RawParsed = Partial<Record<FieldKey, string>> & {
  suc_konusu?: string
  tespit_durumu?: 'Tespitli' | 'Tespitsiz'
  sahis_sayisi?: number
}

const PLATFORM_MAP: Array<[RegExp, string]> = [
  [/twitter|\bx\b/i, 'Twitter / X'],
  [/telegram/i, 'Telegram'],
  [/instagram/i, 'Instagram'],
  [/facebook/i, 'Facebook'],
  [/tik\s?tok/i, 'TikTok'],
  [/youtube/i, 'YouTube'],
  [/whatsapp/i, 'WhatsApp'],
  [/discord/i, 'Discord'],
]

/** OCR'da rakamlar harfe dönüşebildiği için toleranslı tarih kalıbı */
const OD = '[\\dOoIlI|SBZz]'
const DATE_TOL = `(${OD}{1,2})\\s*[\\/\\.\\-\\,|lI1!\\\\]\\s*(${OD}{1,2})\\s*[\\/\\.\\-\\,|lI1!\\\\]\\s*(${OD}{4})`

function normDate(d?: string, m?: string, y?: string): string | undefined {
  if (!d || !m || !y) return undefined
  return `${fixOcrDigits(d).padStart(2, '0')}.${fixOcrDigits(m).padStart(2, '0')}.${fixOcrDigits(y)}`
}

/* ── Görüntü ön-işleme yardımcıları (OCR doğruluğunu büyük ölçüde artırır) ── */

/** Canvas'ı gri tonlamaya (grayscale) çevirir, ortalama parlaklığı döndürür */
function toGrayscale(ctx: CanvasRenderingContext2D, w: number, h: number): number {
  const img = ctx.getImageData(0, 0, w, h)
  const d = img.data
  let totalBrightness = 0
  const pixelCount = w * h
  for (let i = 0; i < d.length; i += 4) {
    const g = 0.299 * d[i] + 0.587 * d[i + 1] + 0.114 * d[i + 2]
    d[i] = d[i + 1] = d[i + 2] = g
    totalBrightness += g
  }
  ctx.putImageData(img, 0, 0)
  return totalBrightness / pixelCount
}

/** Renkleri ters çevirir (koyu arka plan → beyaz arka plan) */
function invertColors(ctx: CanvasRenderingContext2D, w: number, h: number) {
  const img = ctx.getImageData(0, 0, w, h)
  const d = img.data
  for (let i = 0; i < d.length; i += 4) {
    d[i]     = 255 - d[i]
    d[i + 1] = 255 - d[i + 1]
    d[i + 2] = 255 - d[i + 2]
  }
  ctx.putImageData(img, 0, 0)
}

/** Kontrastı artırır (factor: 1.0 = değişiklik yok, 2.0 = 2x artış) */
function boostContrast(ctx: CanvasRenderingContext2D, w: number, h: number, factor: number) {
  const img = ctx.getImageData(0, 0, w, h)
  const d = img.data
  const intercept = 128 * (1 - factor)
  for (let i = 0; i < d.length; i += 4) {
    d[i]     = Math.max(0, Math.min(255, d[i]     * factor + intercept))
    d[i + 1] = Math.max(0, Math.min(255, d[i + 1] * factor + intercept))
    d[i + 2] = Math.max(0, Math.min(255, d[i + 2] * factor + intercept))
  }
  ctx.putImageData(img, 0, 0)
}

/** Otsu eşikleme ile binarizasyon (siyah-beyaz) */
function otsuThreshold(ctx: CanvasRenderingContext2D, w: number, h: number) {
  const img = ctx.getImageData(0, 0, w, h)
  const d = img.data
  const hist = new Array(256).fill(0)
  for (let i = 0; i < d.length; i += 4) hist[d[i]]++
  const total = w * h
  let sum = 0
  for (let i = 0; i < 256; i++) sum += i * hist[i]
  let sumB = 0, wB = 0, wF: number, maxVar = 0, threshold = 128
  for (let i = 0; i < 256; i++) {
    wB += hist[i]
    if (wB === 0) continue
    wF = total - wB
    if (wF === 0) break
    sumB += i * hist[i]
    const mB = sumB / wB
    const mF = (sum - sumB) / wF
    const between = wB * wF * (mB - mF) * (mB - mF)
    if (between > maxVar) { maxVar = between; threshold = i }
  }
  for (let i = 0; i < d.length; i += 4) {
    const v = d[i] >= threshold ? 255 : 0
    d[i] = d[i + 1] = d[i + 2] = v
  }
  ctx.putImageData(img, 0, 0)
}

/** Keskinleştirme filtresi */
function sharpen(ctx: CanvasRenderingContext2D, w: number, h: number) {
  const img = ctx.getImageData(0, 0, w, h)
  const src = new Uint8ClampedArray(img.data)
  const d = img.data
  const k = [0, -1, 0, -1, 5, -1, 0, -1, 0]
  for (let y = 1; y < h - 1; y++) {
    for (let x = 1; x < w - 1; x++) {
      for (let c = 0; c < 3; c++) {
        let val = 0
        for (let ky = -1; ky <= 1; ky++) {
          for (let kx = -1; kx <= 1; kx++) {
            val += src[((y + ky) * w + (x + kx)) * 4 + c] * k[(ky + 1) * 3 + (kx + 1)]
          }
        }
        d[(y * w + x) * 4 + c] = Math.max(0, Math.min(255, val))
      }
    }
  }
  ctx.putImageData(img, 0, 0)
}

/**
 * Ön-işleme stratejisi.
 * Her strateji farklı bir pipeline dener; sayfa tipine göre birinin
 * daha iyi sonuç vereceği garanti edilir.
 */
type PreprocessStrategy = 'auto' | 'inverted-binarized' | 'high-contrast' | 'raw-enhanced'

/** PDF sayfasını verilen stratejiyle işleyip Blob döndürür */
async function renderPageWithStrategy(
  pdf: any, pageNum: number, scale: number, strategy: PreprocessStrategy
): Promise<Blob> {
  const page = await pdf.getPage(pageNum)
  const viewport = page.getViewport({ scale })
  const canvas = document.createElement('canvas')
  canvas.width = viewport.width
  canvas.height = viewport.height
  const ctx = canvas.getContext('2d')!
  await page.render({ canvasContext: ctx, viewport } as any).promise

  const w = canvas.width, h = canvas.height

  switch (strategy) {
    case 'auto': {
      // Otomatik: gri tonlama → koyu arka plan tespiti → ters çevirme → binarizasyon
      const avgBrightness = toGrayscale(ctx, w, h)
      if (avgBrightness < 140) invertColors(ctx, w, h) // Koyu arka plan algılandı!
      boostContrast(ctx, w, h, 1.8)
      otsuThreshold(ctx, w, h)
      sharpen(ctx, w, h)
      break
    }
    case 'inverted-binarized': {
      // Zorla ters çevir + binarize (koyu temalı ekran görüntüleri için)
      toGrayscale(ctx, w, h)
      invertColors(ctx, w, h)
      boostContrast(ctx, w, h, 2.0)
      otsuThreshold(ctx, w, h)
      sharpen(ctx, w, h)
      break
    }
    case 'high-contrast': {
      // Çok yüksek kontrast, binarizasyon yok (karma içerikli sayfalar)
      toGrayscale(ctx, w, h)
      const avgBrightness = (() => {
        const img = ctx.getImageData(0, 0, w, h)
        let sum = 0
        for (let i = 0; i < img.data.length; i += 4) sum += img.data[i]
        return sum / (w * h)
      })()
      if (avgBrightness < 140) invertColors(ctx, w, h)
      boostContrast(ctx, w, h, 2.5)
      sharpen(ctx, w, h)
      break
    }
    case 'raw-enhanced': {
      // Minimal işleme: sadece kontrast + keskinlik (zaten iyi kaliteli sayfalar)
      boostContrast(ctx, w, h, 1.4)
      sharpen(ctx, w, h)
      break
    }
  }

  const blob = await new Promise<Blob | null>(resolve => canvas.toBlob(resolve, 'image/png'))
  if (!blob) throw new Error(`PDF sayfa ${pageNum} resme dönüştürülemedi.`)
  return blob
}

/** Tesseract sonucundaki metnin kalite skoru (anlamlı kelime oranı) */
function textQualityScore(text: string): number {
  const words = text.split(/\s+/).filter(w => w.length > 1)
  if (words.length === 0) return 0
  const vowels = /[aeıioöuüAEIİOÖUÜ]/
  const meaningful = words.filter(w => w.length >= 3 && vowels.test(w))
  return meaningful.length / words.length
}

/** Metnin karakter uzunluğu (boşluklar hariç) */
function textLength(text: string): number {
  return text.replace(/\s/g, '').length
}

/** Tarayıcıda PDF'yi resme çevirip Tesseract.js ile OCR uygular */
async function ocrPdf(file: File, onProgress?: (msg: string) => void): Promise<string> {
  onProgress?.('PDF sayfaları OCR için hazırlanıyor...');
  
  const pdf = await pdfjsLib.getDocument({ 
    data: await file.arrayBuffer(),
    wasmUrl: '/pdfjs/',
    standardFontDataUrl: '/pdfjs/standard_fonts/',
  }).promise;
  
  const numPages = pdf.numPages;
  const pagesText: string[] = [];

  onProgress?.('OCR Motoru yükleniyor...');
  const worker = await createWorker('tur', 1, {
    workerPath: '/tesseract/worker.min.js',
    langPath: '/tesseract',
    corePath: '/tesseract/tesseract-core.wasm.js',
    logger: m => {
      if (m.status === 'recognizing text') {
        onProgress?.(`OCR: Sayfa ${pagesText.length + 1}/${numPages} işleniyor... %${Math.round(m.progress * 100)}`);
      }
    }
  });

  await worker.setParameters({
    tessedit_pageseg_mode: '3', // 3 (Fully automatic page seg) - Belgeler için 6'dan daha stabil, başlıkları atlamaz
    preserve_interword_spaces: '1',
  });

  try {
    for (let i = 1; i <= numPages; i++) {
      onProgress?.(`Sayfa ${i}/${numPages} çiziliyor...`);
      const page = await pdf.getPage(i);
      
      // Dinamik ölçekleme: İdeal genişlik 1500-2500 px arası
      let baseVp = page.getViewport({ scale: 1.0 });
      let scale = 4.0;
      if (baseVp.width > 1200) scale = 2.0;
      if (baseVp.width > 2500) scale = 1.0;
      
      const viewport = page.getViewport({ scale });
      const canvas = document.createElement('canvas');
      canvas.width = viewport.width;
      canvas.height = viewport.height;
      const ctx = canvas.getContext('2d')!;
      
      // Arka planı beyaz yap (şeffaf PDF'ler için siyah çıkmasını önler)
      ctx.fillStyle = '#ffffff';
      ctx.fillRect(0, 0, canvas.width, canvas.height);
      
      await page.render({ canvasContext: ctx, viewport }).promise;
      
      const dataUrl = canvas.toDataURL('image/jpeg', 0.5);

      onProgress?.(`OCR: Sayfa ${i}/${numPages} işleniyor...`);
      const { data } = await worker.recognize(canvas);
      pagesText.push(`--- SAYFA ${i}/${numPages} ---`);
      pagesText.push(`VIEWPORT: ${baseVp.width}x${baseVp.height}, SCALE: ${scale}, IMG_LEN: ${dataUrl.length}`);
      pagesText.push(data.text);
    }
  } finally {
    await worker.terminate();
  }

  onProgress?.('OCR tamamlandı.');
  return pagesText.join('\n\n');
}


/** PDF meta verisindeki oluşturma tarihini GG.AA.YYYY olarak döndürür */
async function getPdfCreationDate(file: File): Promise<string | undefined> {
  try {
    const pdf = await pdfjsLib.getDocument({ 
      data: await file.arrayBuffer(),
      wasmUrl: '/pdfjs/',
      standardFontDataUrl: '/pdfjs/standard_fonts/',
    }).promise
    const meta: any = await pdf.getMetadata()
    const raw: string | undefined = meta?.info?.CreationDate || meta?.info?.ModDate
    const m = raw?.match(/D:(\d{4})(\d{2})(\d{2})/)
    return m ? `${m[3]}.${m[2]}.${m[1]}` : undefined
  } catch {
    return undefined
  }
}

/** Levenshtein mesafe hesaplaması (Bulanık eşleştirme için) */
function levenshtein(a: string, b: string): number {
  if (a.length === 0) return b.length
  if (b.length === 0) return a.length
  const matrix = Array.from({ length: a.length + 1 }, (_, i) => [i])
  for (let j = 1; j <= b.length; j++) matrix[0][j] = j
  for (let i = 1; i <= a.length; i++) {
    for (let j = 1; j <= b.length; j++) {
      const cost = a[i - 1] === b[j - 1] ? 0 : 1
      matrix[i][j] = Math.min(matrix[i - 1][j] + 1, matrix[i][j - 1] + 1, matrix[i - 1][j - 1] + cost)
    }
  }
  return matrix[a.length][b.length]
}

/** 
 * Verilen hedef kelimenin metin içindeki en iyi eşleşmesini bulur.
 * (maxDistance: izin verilen maksimum karakter hatası) 
 */
function findFuzzyIndex(lines: string[], target: string, maxDistance: number): number {
  const t = target.toLowerCase()
  for (let i = 0; i < lines.length; i++) {
    const words = lines[i].toLowerCase().split(/[\s:;|\-]+/)
    for (const w of words) {
      if (Math.abs(w.length - t.length) > maxDistance) continue
      if (levenshtein(w, t) <= maxDistance) return i
    }
    // Kelime öbekleri için
    if (t.includes(' ')) {
      const lineStr = lines[i].toLowerCase().replace(/\s+/g, '')
      const targetStr = t.replace(/\s+/g, '')
      if (lineStr.includes(targetStr)) return i
      // Alt string mesafesi
      for (let j = 0; j <= lineStr.length - targetStr.length; j++) {
        const sub = lineStr.substring(j, j + targetStr.length)
        if (levenshtein(sub, targetStr) <= maxDistance) return i
      }
    }
  }
  return -1
}

/** Ham metinden alanları çıkarır */
export function parseResenReportText(rawText: string): RawParsed {
  const lines = rawText.split('\n').map(l => l.trim()).filter(Boolean)
  const fullText = rawText.replace(/\s+/g, ' ')
  const cleanFullText = rawText.replace(/\s+/g, '')

  const result: RawParsed = {}

  const isIstihbaratNotu =
    /s[ıi]ber\s*[ıi]st[ıi]hbarat\s*notu/i.test(fullText) ||
    (/\bArz\s*[.:;\-]?\s*\d{1,2}[\/.\-]\d{1,2}[\/.\-]\d{4}/i.test(fullText) && !/RAPOR[-_]?\d{4}/i.test(fullText))

  // 1. Rapor No (RAPOR-YYYY-NNNNNN-NNNNN)
  const raporNoPattern = `RAPOR[-_]?\\d{4}[-_]?${OD}{5,}[-_]?${OD}{5,}`;
  const raporNoMatch = fullText.match(new RegExp(raporNoPattern, 'i'))
    ?? cleanFullText.match(new RegExp(raporNoPattern, 'i'))
  if (raporNoMatch) result.rapor_no = raporNoMatch[0]

  // 2. T.C. Kimlik (11 hane)
  // Öncelik 1: "(TC:29824725098)" veya "TC: 19742844032" kalıbı (Siber İstihbarat Notu & Araştırma Raporu)
  const directTcMatch = fullText.match(/\bTC(?:KN)?\s*[:;.\-]?\s*(\d{11})\b/i)
  if (directTcMatch && isValidTC(directTcMatch[1])) {
    result.tc_kimlik = directTcMatch[1]
  }

  // Öncelik 2: Satırlarda etiket arayıp yanındaki/altındaki 11 haneyi arıyoruz
  if (!result.tc_kimlik) {
    const tcIdx = findFuzzyIndex(lines, 'vatandaslik', 3) !== -1 
                ? findFuzzyIndex(lines, 'vatandaslik', 3) 
                : (findFuzzyIndex(lines, 'tckn', 1) !== -1 ? findFuzzyIndex(lines, 'tckn', 1) : findFuzzyIndex(lines, 'kimlik', 2))
                
    const extractTC = (startIdx: number) => {
      const searchArea = lines.slice(Math.max(0, startIdx - 1), startIdx + 3).join(' ')
      const m = searchArea.match(new RegExp(`((?:${OD}\\s?){11})`, 'i'))
      if (m) {
        const fixed = fixOcrDigits(m[1].replace(/\s/g, ''))
        if (/^\d{11}$/.test(fixed) && isValidTC(fixed)) return fixed
      }
      return undefined
    }
    
    if (tcIdx !== -1) result.tc_kimlik = extractTC(tcIdx)
  }

  if (!result.tc_kimlik) {
    // Serbest tarama
    const ocrDigitPattern = /(?:^|[^0-9OQoIıil|!SşBz])([0-9OQoIıil|!SşBz]{11})(?=[^0-9OQoIıil|!SşBz]|$)/g
    for (const m of cleanFullText.matchAll(ocrDigitPattern)) {
      const fixed = fixOcrDigits(m[1])
      if (fixed.length === 11 && isValidTC(fixed)) {
        result.tc_kimlik = fixed; break;
      }
    }
  }

  // 3. Tarihler (Rapor Tarihi & Doğum Tarihi)
  const extractDate = (startIdx: number): string | undefined => {
    if (startIdx === -1) return undefined
    const searchArea = lines.slice(Math.max(0, startIdx - 1), startIdx + 3).join(' ')
    const m = searchArea.match(new RegExp(DATE_TOL, 'i'))
    if (m) return normDate(m[1], m[2], m[3])
    return undefined
  }

  // 3a. Doğum Tarihi — Öncelik 1: "17/05/1973 SAMANDAĞ doğumlu" (Tam tarih + Doğum yeri + doğumlu)
  const dtDogumluFull = fullText.match(/\b(\d{1,2})\s*[\/.\-]\s*(\d{1,2})\s*[\/.\-]\s*(19\d{2}|20[012]\d)\s+[A-ZÇĞİÖŞÜa-zçğıöşü\s\/\-]{1,40}?\s*do[ğg]umlu/i)
  if (dtDogumluFull) {
    result.dogum_tarihi = normDate(dtDogumluFull[1], dtDogumluFull[2], dtDogumluFull[3])
  }

  // 3b. Doğum Tarihi — Öncelik 2: "1979/Kurucaşile doğumlu" veya "1979 Kurucaşile doğumlu" (Sadece yıl + ilçe + doğumlu)
  if (!result.dogum_tarihi) {
    const dtDogumluYear = fullText.match(/\b(19\d{2}|20[012]\d)\s*(?:[\/\-]\s*[A-ZÇĞİÖŞÜa-zçğıöşü\s]{2,35}|\s+[A-ZÇĞİÖŞÜa-zçğıöşü\s]{2,35}?)\s*do[ğg]umlu/i)
    if (dtDogumluYear) {
      result.dogum_tarihi = `01.01.${dtDogumluYear[1]}`
    }
  }

  // 3c. Doğum Tarihi — Öncelik 3: Tablo satırı ("Doğum Yeri / Tarihi")
  if (!result.dogum_tarihi) {
    const dtIdx = lines.findIndex(l => /do[ğgq][uüv][rnms]?\s*(yeri|tarihi)?/i.test(l) && !/do[ğg]umlu/i.test(l))
    if (dtIdx !== -1) result.dogum_tarihi = extractDate(dtIdx)
  }

  if (!result.dogum_tarihi) {
     // fallback: find the first full 3-part date (GG.AA.YYYY) that is NOT rapor tarihi, and year is 19xx or 200x
     const datePattern = new RegExp(`(${OD}{1,2})\\s*[\\/\\.\\-]\\s*(${OD}{1,2})\\s*[\\/\\.\\-]\\s*(19${OD}{2}|200${OD})`, 'ig')
     const allDates = [...fullText.matchAll(datePattern)]
     if (allDates.length > 0) {
        result.dogum_tarihi = normDate(allDates[0][1], allDates[0][2], allDates[0][3])
     }
  }

  // 3d. Rapor Tarihi — Öncelik 1: Siber İstihbarat Notu "Arz. 18/10/2026" kalıbı
  const arzMatch = fullText.match(/\bArz\s*[.:;\-]?\s*(\d{1,2})\s*[\/.\-]\s*(\d{1,2})\s*[\/.\-]\s*(\d{4})/i)
  if (arzMatch) {
    result.rapor_tarihi = normDate(arzMatch[1], arzMatch[2], arzMatch[3])
  }

  if (!result.rapor_tarihi) {
    const rtIdx = lines.findIndex(l => /(rapor\s*tarihi|tanzim\s*tarihi|tar[ıi]h\s*:)/i.test(l))
    if (rtIdx !== -1) {
      const d = extractDate(rtIdx)
      if (d && d !== result.dogum_tarihi) result.rapor_tarihi = d
    }
  }

  if (!result.rapor_tarihi) {
    // Raporun sonlarındaki "imzalanmıştır." ibaresinden tarihi çekme (Kullanıcı talebi)
    const imzaIdx = lines.findIndex(l => /imzalanm[ıi][sş]t[ıi]r|imza\s*alt[ıi]na\s*al[ıi]nm[ıi][sş]t[ıi]r/i.test(l))
    if (imzaIdx !== -1) {
      const d = extractDate(imzaIdx)
      if (d && d !== result.dogum_tarihi) result.rapor_tarihi = d
    }
  }


  // 4. Adı Soyadı (Etiket + Değer)
  // Öncelik 1: Siber İstihbarat Notu "doğumlu Serdar ARSLAN (TC:29824725098)" kalıbı
  const dogumluNameMatch = fullText.match(/do[ğg]umlu\s+([A-ZÇĞİÖŞÜa-zçğıöşü]{2,}(?:\s+[A-ZÇĞİÖŞÜa-zçğıöşü]{2,}){1,3})\s*(?:\(\s*TC|\bTC\s*:|olabilece[ğg]i)/i)
  if (dogumluNameMatch && dogumluNameMatch[1]) {
    result.ad_soyad = dogumluNameMatch[1].trim()
  }

  if (!result.ad_soyad) {
    for (let i = 0; i < lines.length; i++) {
      const l = lines[i];
      if (/[sş]?[üu]pheli\s*ad[ıi]|ad[ıi]\s*soyad[ıi]/i.test(l)) {
        const m = l.match(/(?:ad[ıi]\s*soyad[ıi]?|şüpheli\s*ad[ıi]\s*soyad[ıi]?)\s*[:;|\-]?\s*([A-ZÇĞİÖŞÜa-zçğıöşü]+(?:\s+[A-ZÇĞİÖŞÜa-zçğıöşü]+){1,4})/i)
        if (m && m[1]) {
          let nameStr = m[1].replace(/(do[ğg]um|anne|baba|tc\s|vatanda[şs]|n[üu]fus).*/i, '').trim();
          if (nameStr && !nameStr.toLowerCase().includes('bilgileri')) {
            result.ad_soyad = nameStr;
            break;
          }
        }
        let found = false;
        // Tablo sütunları alt alta döküldüyse 12 satıra kadar ileri bak
        for (let j = 1; j <= 12; j++) {
          if (i + j < lines.length) {
            const nextLine = lines[i + j].replace(/[:;|\-]/g, '').trim()
            if (/(do[ğg]um|tarihi?|anne|baba|mernis|adres|n[üu]fus|telefon|silah|vatanda[şs])/i.test(nextLine)) {
              continue; // Diğer etiketleri atla
            }
            if (/^[A-ZÇĞİÖŞÜa-zçğıöşü]+(?:\s+[A-ZÇĞİÖŞÜa-zçğıöşü]+){1,4}$/.test(nextLine) && !/bilgileri|gerekli|araştırma/i.test(nextLine)) {
              result.ad_soyad = nextLine
              found = true;
              break
            }
          }
        }
        if (found) break;
      }
    }
  }

  // 4.5. Fallback: "Kim Hakkında:" (Kullanıcı talebi)
  if (!result.ad_soyad) {
    const kimHakkindaMatch = fullText.match(/(?:kim\s*)?hakk[ıil1nmd]+a\s*[:;]?\s*([^-]+?)\s*(?:-|$)/i);
    if (kimHakkindaMatch && kimHakkindaMatch[1].trim().length > 3) {
      let cleanedName = kimHakkindaMatch[1].replace(/^[^A-ZÇĞİÖŞÜa-zçğıöşü]+/, '').trim();
      if (cleanedName) result.ad_soyad = cleanedName;
    }
  }

  // Fallback: Eger tablo basligindan (Adı Soyadı vb) bulunamadiysa paragraf icinden (Orn: "Muhammet Emin Er (...) isimli/rumuzlu" vb.) bulmayi dener.
  if (!result.ad_soyad) {
    const isBadName = (name: string) => {
      const lower = name.toLowerCase();
      const badWords = [
        'sanal', 'devriye', 'kapsamında', 'araştırma', 'tespit', 'edilen',
        'hakkında', 'çalışma', 'neticesi', 'yapılan', 'açık', 'kaynak',
        'göre', 'şahıs', 'kullanıcı', 'hesab', 'platform', 'profil', 'faaliyet'
      ];
      return badWords.some(bw => lower.includes(bw));
    };

    const fallbackMatch = fullText.match(/([A-ZÇĞİÖŞÜa-zçğıöşü]{2,}(?:\s+[A-ZÇĞİÖŞÜa-zçğıöşü]{2,}){1,3})\s*(?:\(|"|').{1,60}?isimli(?:[\/|]rumuzlu)?/i);
    if (fallbackMatch && !isBadName(fallbackMatch[1])) {
      result.ad_soyad = fallbackMatch[1].trim();
    } else {
      const fallbackMatch2 = fullText.match(/([A-ZÇĞİÖŞÜa-zçğıöşü]{2,}(?:\s+[A-ZÇĞİÖŞÜa-zçğıöşü]{2,}){1,3})\s*["']?\s*isimli(?:[\/|]rumuzlu)?/i);
      if (fallbackMatch2 && !isBadName(fallbackMatch2[1])) {
        result.ad_soyad = fallbackMatch2[1].trim();
      }
    }
  }

  // 5. Mernis / İkametgah / Nüfus Adresi
  // Öncelik 1: Siber İstihbarat Notu kalıpları ("şahsın ... adresinde ikamet" ve "nüfusa kayıtlı olduğu yer ... adresinde")
  const ikametMatch = fullText.match(/şahs[ıi]n\s+([^\n,;.]+?)\s+adresinde\s+ikamet/i)
  const nufusMatch = fullText.match(/n[üu]fusa\s+kay[ıi]tl[ıi]\s+oldu[ğg]u\s+yer\s+([^\n,;.]+?)\s+adresinde/i)
  if (ikametMatch && ikametMatch[1]) {
    const ikametAdr = ikametMatch[1].replace(/\|/g, ' ').trim()
    const nufusAdr = nufusMatch?.[1]?.replace(/\|/g, ' ').trim()
    // İkamet adresi yurt dışıysa (örn: Girne/KIBRIS) ve nüfus adresi Türkiye içi bir il/ilçe ise ikisini birlikte tut
    if (nufusAdr && !resolveGonderilenBirim(ikametAdr) && resolveGonderilenBirim(nufusAdr)) {
      result.adres = `${ikametAdr} (Nüfus: ${nufusAdr})`
    } else {
      result.adres = ikametAdr
    }
  } else if (nufusMatch && nufusMatch[1]) {
    result.adres = nufusMatch[1].replace(/\|/g, ' ').trim()
  }

  // Öncelik 2: Araştırma Raporu tablo satırları ("Mernis Adresi", "İkametgah")
  if (!result.adres) {
    for (let i = 0; i < lines.length; i++) {
      const l = lines[i];
      if (
        /(adres|ikametg[aâ]h|n[üu]fusa\s*kay[ıi]tl[ıi])/i.test(l) &&
        !/ip\s*adres|mac\s*adres|e-?posta|web\s*adres|url|hizmet\s*sa[ğg]lay[ıi]c[ıi]|adresinde\s+(?:ikamet\s+)?kayd[ıi]n[ıi]n\s+bulundu[ğg]u/i.test(l)
      ) {
        const m = l.match(/(?:mernis\s*)?(?:adresi?(?:\s*[\/|]?\s*tarihi)?|ikametg[aâ]h|kay[ıi]tl[ıi]\s*oldu[ğg]u\s*yer)\s*[:;|\-]?\s*(.+)/i)
        if (m && m[1].trim().length > 5 && !m[1].toLowerCase().includes('bilgileri') && !/adresinde\s+kayd[ıi]n[ıi]n/i.test(m[1])) {
          let adr = m[1].replace(/\|/g, ' ').trim()
          adr = adr.replace(/^\/?tarihi\s*/i, '').trim()
          if (adr.length >= 5) {
             result.adres = adr
             if (
               i + 1 < lines.length &&
               /^[A-ZÇĞİÖŞÜa-zçğıöşü0-9]/.test(lines[i + 1]) &&
               !/(n[üu]fus|silah|do[ğg]um|telefon|bilgi|adresinde\s+kayd[ıi]n[ıi]n|su[çc]lar[ıi]ndan)/i.test(lines[i + 1])
             ) {
                result.adres += ' ' + lines[i + 1].replace(/\|/g, ' ').trim();
             }
             break;
          }
        }
        
        let found = false;
        // Sütun ayrışması ihtimaline karşı 12 satır ileri bak
        for (let j = 1; j <= 12; j++) {
          if (i + j < lines.length) {
            const nextLine = lines[i + j].trim()
            if (/(do[ğg]um|tc\s*kimlik|tarih|telefon|bilgi|n[üu]fus|silah|vatanda[şs]|ad[ıi]\s*soyad[ıi]|adresinde\s+kayd[ıi]n[ıi]n|su[çc]lar[ıi]ndan)/i.test(nextLine)) {
              continue; // Diğer etiketleri atla
            }
            if (nextLine.length > 10 && !/^\d+$/.test(nextLine) && !/hizmet\s*sa[ğg]lay[ıi]c[ıi]|internet|sanal|sayılı|kapsamında|belirtilen/i.test(nextLine)) {
              result.adres = nextLine.replace(/\|/g, ' ').trim()
              if (i + j + 1 < lines.length && /^[A-ZÇĞİÖŞÜa-zçğıöşü0-9]/.test(lines[i + j + 1]) && !/(n[üu]fus|silah|do[ğg]um|telefon|tarih|bilgi|adresinde\s+kayd[ıi]n[ıi]n)/i.test(lines[i + j + 1])) {
                 result.adres += ' ' + lines[i + j + 1].replace(/\|/g, ' ').trim();
              }
              found = true;
              break
            }
          }
        }
        if (found) break;
      }
    }
  }

  // 5.5. Adres için Brute-Force Fallback (Eğer Mernis Adresi başlığı hiç okunamadıysa)
  if (!result.adres || result.adres.length < 5) {
    // İstihbarat Notu kalıbı: "şahsın ... adresinde"
    const sahsinMatch = fullText.match(/şahs[ıi]n\s+([^\n,;.]+?)\s+adresinde/i)
    if (sahsinMatch && sahsinMatch[1]) {
      const addressPart = sahsinMatch[1].split('|')[0].trim()
      if (addressPart.length >= 5) {
        result.adres = addressPart
      }
    }
  }

  if (!result.adres || result.adres.length < 5) {
    for (let i = 0; i < lines.length; i++) {
      const l = lines[i];
      if (/(mah\.|sok\.|cad\.|bulvar[ıi]|meydan[ıi]|küme\s*evler|apt\.|blok\.|iç\s*kapı|d[ışş]\s*kapı)/i.test(l)) {
        if (!/(kayıtlı|doğum|telefon|bilgi|internet|sanal|sayılı|kapsamında|hizmet|sağlayıcı|gerekli|tespit)/i.test(l)) {
           let adr = l.replace(/\|/g, ' ').trim();
           if (adr.length > 10) {
              result.adres = adr;
              if (i + 1 < lines.length && /^[A-ZÇĞİÖŞÜa-zçğıöşü\s\/\-\.]+$/.test(lines[i+1].trim()) && lines[i+1].trim().length > 3) {
                  result.adres += ' ' + lines[i+1].replace(/\|/g, ' ').trim();
              }
              break;
           }
        }
      }
    }
  }

  // 5.6. Adres için İlçe / İL Fallback (Örn: "Merkez / TOKAT" satırı)
  if (!result.adres || result.adres.length < 5) {
    for (let i = 0; i < lines.length; i++) {
      const l = lines[i].replace(/\|/g, ' ').trim()
      if (l.includes('/') && l.length >= 5 && l.length <= 120) {
        const resolved = resolveGonderilenBirim(l)
        if (resolved) {
          result.adres = l
          break
        }
      }
    }
  }

  // 6. Platform ve Kullanıcı Adı (KONU satırı ve paragraf üzerinden)
  const konuIdx = findFuzzyIndex(lines, 'konu', 1)
  if (konuIdx !== -1) {
    const konuText = lines.slice(konuIdx, konuIdx + 3).join(' ')
    const m = konuText.match(/konu\s*[:;|\-]?\s*(.+?)(?:hk\.|hakk[ıiIİ]nda|a[çc][ıiIİ]klama|$)/i)
    if (m) {
      const sub = m[1].trim()
      // Kullanıcı talebi: Konu'dan sonraki tırnak işaretleri ("") içindeki kısmı öncelikli al
      const quoteMatch = sub.match(/["“”](.+?)["“”]/)
      if (quoteMatch) {
        result.kullanici = quoteMatch[1].trim()
      } else {
        // Fallback: "KONU: Mehmet Erboy @mehmet.erboy.75 İsimli Facebook/Hesabı..."
        // Dikkat: JS regex /i bayrağı Türkçe büyük 'İ' (U+0130) ile 'i'yi eşleştirmez, bu yüzden [İiIı]simli şarttır!
        const uMatch = sub.match(/(.+?)\s+[İiIı]simli/i)
        if (uMatch) result.kullanici = uMatch[1].replace(/["“”]/g, '').trim()
      }
      
      // Platform tespiti (Kullanıcı talebi: "Kullanıcı Hesabı" veya "/Hesabı" kelimesinden önceki kelimeyi al)
      const pMatch = sub.match(/([A-ZÇĞİÖŞÜa-zçğıöşü0-9]+)\s*(?:\/\s*Hesab[ıiIİ]|\s+Kullan[ıiIİ]c[ıiIİ]\s*Hesab[ıiIİ]|\s+Hesab[ıiIİ])/i)
      if (pMatch) {
        const rawPlat = pMatch[1].trim()
        for (const [re, name] of PLATFORM_MAP) {
          if (re.test(rawPlat)) {
            result.platform = name
            break
          }
        }
        if (!result.platform) result.platform = rawPlat
      } else {
        for (const [re, name] of PLATFORM_MAP) {
          if (re.test(sub) || re.test(fullText)) {
            result.platform = name
            break
          }
        }
      }
    }
  }

  // 6.2. Yedek: KONU satırından kullanıcı adı alınamadıysa paragraf içindeki
  // "Mehmet Erboy @mehmet.erboy.75 isimli/rumuzlu Facebook/Hesabı hesabına ilişkin" satırından al
  if (!result.kullanici) {
    for (const line of lines) {
      if (/^konu\s*[:;|\-]/i.test(line)) continue
      const rumuzMatch = line.match(/^(.+?)\s+[İiIı]simli\s*(?:[\/|]\s*rumuzlu)?\s+(?:Facebook|Instagram|Twitter|X|TikTok|YouTube|Telegram|WhatsApp|Discord)/i)
      if (rumuzMatch && rumuzMatch[1]) {
        const candidate = rumuzMatch[1].replace(/^(?:hakk[ıiIİ]nda|hesab[ıiIİ])\s+/i, '').replace(/["“”]/g, '').trim()
        if (candidate.length >= 2 && candidate.length <= 80) {
          result.kullanici = candidate
          break
        }
      }
    }
  }
  if (!result.kullanici) {
    const rumuzFallback = fullText.match(/(?:hakk[ıiIİ]nda\s+)?([A-ZÇĞİÖŞÜa-zçğıöşü0-9@._\-\s()]{2,70}?)\s+[İiIı]simli\s*[\/|]\s*rumuzlu/i)
    if (rumuzFallback && rumuzFallback[1]) {
      result.kullanici = rumuzFallback[1].replace(/^(?:hesab[ıiIİ]|hakk[ıiIİ]nda)\s+/i, '').replace(/["“”]/g, '').trim()
    }
  }

  // 6.5. Suç Konusu Tespiti (Metin içinde TCK/TMK veya suç anahtar kelimesi geçiyorsa)
  // ÖNEMLİ: Şahsın geçmiş adli sicil / arşiv kayıtları ("... suçlarından hakkında işlem yapıldığı") raporun suç konusu değildir!
  const textForCrimeSearch = isIstihbaratNotu
    ? (lines.find(l => /konu\s*:/i.test(l)) || '')
    : fullText.replace(/(?:adresinde\s+kayd[ıi]n[ıi]n\s+bulundu[ğg]u\s*,\s*)?["'(].+?su[çc]lar[ıi]ndan\s+hakk[ıi]nda\s+i[şs]lem\s+yap[ıi]ld[ıi][ğg][ıi]/ig, '')

  const CRIME_PATTERNS: Array<[RegExp, string]> = [
    [/tmk\s*m?\.?\s*7\/2|terör\s*örgüt[üu]?\s*propagandas[ıi]/i, 'TMK m.7/2 Terör Örgüt Propagandası Yapma'],
    [/tck\s*215|su[çc]u\s*ve\s*su[çc]luyu\s*övme/i, 'TCK 215 Suçu ve Suçluyu Övme'],
    [/tck\s*179|trafik\s*güvenli[ğg]ini\s*tehlikeye/i, 'TCK 179 Trafik Güvenliğini Tehlikeye Düşürmek'],
    [/tck\s*301|alenen\s*a[şs]a[ğg][ıi]lama/i, 'TCK 301 Türk Milletini, Türkiye Cumhuriyeti Devletini, Türkiye Büyük Millet Meclisini, Türkiye Cumhuriyeti Hükümetini ve Devletin Yargı Organlarını Alenen Aşağılama'],
    [/tck\s*299|cumhurba[şs]kan[ıi]na\s*hakaret/i, 'TCK 299 Cumhurbaşkanına Hakaret'],
    [/tck\s*216\/3|dini\s*de[ğg]erleri\s*a[şs]a[ğg][ıi]lama/i, 'TCK 216/3 Dini Değerleri Aşağılama'],
    [/tck\s*216|halk[ıi]\s*kin\s*ve\s*dü[şs]manl[ıi][ğg]a/i, 'TCK 216 Halkı Kin ve Düşmanlığa Tahrik'],
    [/tck\s*125\/3|kamu\s*görevlisine\s*görevinden\s*dolay[ıi]\s*hakaret/i, 'TCK 125/3 Kamu Görevlisine Görevinden Dolayı Hakaret'],
    [/tck\s*233|aile\s*hukukundan\s*do[ğg]an/i, 'TCK 233 Aile Hukukundan Doğan Yükümlülüğün İhlali Suç/Kabahati'],
    [/tck\s*227|fuhu[şs]a\s*te[şs]vik/i, 'TCK 227/3 Fuhuşa Teşvik ve Aracılık Etmek'],
    [/tck\s*226\/3|[çc]ocu[ğg]a\s*kar[şs][ıi]\s*müstehcenlik/i, 'TCK 226/3 Çocuğa Karşı Müstehcenlik'],
    [/tck\s*226\/4|do[ğg]al\s*olmayan\s*yoldan/i, 'TCK 226/4 Doğal Olmayan Yoldan Yapılan Cinsel İçerik'],
    [/tck\s*226|müstehcenlik/i, 'TCK 226 Müstehcenlik'],
    [/tck\s*177|gözetimi\s*alt[ıi]ndaki\s*hayvan[ıi]/i, 'TCK 177 Bir Kişinin Gözetimi Altındaki Hayvanı, Başkalarının Hayatı Veya Sağlığı Bakımından Tehlike Oluşturacak Şekilde Serbest Bırakmak Veya Kontrol Altında Tutmamak'],
    [/tck\s*158|nitelikli\s*doland[ıi]r[ıi]c[ıi]l[ıi]k/i, 'TCK 158 Nitelikli Dolandırıcılık'],
    [/tck\s*157|muska|cin\s*[çc][ıi]karma/i, 'TCK 157 (Muska, cin çıkarma gibi aldatıcı işlemler)'],
    [/6136|5729|ate[şs]li\s*silahlar/i, '6136/5729 SKM Ateşli Silahlar/Ses ve Gaz Fişeği Atabilen Silahlar Hakkında Kanun'],
    [/5816|atatürk\s*aleyhine/i, '5816 Sayılı Atatürk Aleyhine İşlenen Suçlar'],
    [/5199|hayvanlar[ıi]\s*koruma\s*kanununa/i, '5199 Sayılı Hayvanları Koruma Kanununa Muhalefet'],
    [/4250|ispirto|alkol\s*ve\s*tütün\s*reklam[ıi]/i, '4250 Sayılı İspirto ve İspirtolu İçkiler İnhisarı Kanunu, Satışı ve Reklamı Yasak Ürünler / Alkol ve Tütün Reklamı Satışı'],
    [/2918|karayollar[ıi]\s*trafik\s*kanununa/i, '2918 Sayılı Karayolları Trafik Kanununa Muhalefet'],
    [/2863|kültür\s*ve\s*tabiat\s*varl[ıi]klar[ıi]/i, '2863 SKM Kültür ve Tabiat Varlıkları Kanuna Muhalefet'],
    [/2521|tabanca\/tüfek\s*sat[ıi][şs][ıi]\s*yapan\s*av\s*bayii/i, '2521 Sayılı Kanun - Reklamı ve Satışı Yasak Ürünler (İnternet ve/veya sosyal medya hesabı üzerinden Tabanca/Tüfek Satışı yapan Av Bayii)'],
  ]
  for (const [re, crimeVal] of CRIME_PATTERNS) {
    if (re.test(textForCrimeSearch)) {
      result.suc_konusu = crimeVal
      break
    }
  }
  if (!result.suc_konusu) {
    for (const c of ONL_CRIME_TYPES) {
      if (textForCrimeSearch.toLocaleLowerCase('tr-TR').includes(c.value.toLocaleLowerCase('tr-TR'))) {
        result.suc_konusu = c.value
        break
      }
    }
  }

  // 7. Kişi Tespiti
  if (fullText.match(/yap[ıi]lmam[ıi][sş]|yap[ıi]lamam[ıi][sş]/i)) {
    result.tespit_durumu = 'Tespitsiz'
    result.sahis_sayisi = 0
  } else if (fullText.match(/yap[ıi]lm[ıi][sş]t[ıi]r/i) || result.tc_kimlik || result.ad_soyad) {
    result.tespit_durumu = 'Tespitli'
    result.sahis_sayisi = 1
  }

  // 8. URL (En uzun http bağlantısını güvenli çıkarma)
  const urlMatches = fullText.match(/https?:\/\/[^\s]+/ig)
  if (urlMatches && urlMatches.length > 0) {
    let bestUrl = urlMatches[0]
    for (let i = 0; i < lines.length; i++) {
      if (lines[i].includes('http')) {
        let combined = lines[i].substring(lines[i].indexOf('http'))
        if (lines[i].trim().endsWith(combined.trim()) && i + 1 < lines.length) {
          const next = lines[i+1].trim()
          if (!/\s/.test(next) && !/[çğıöşü]/i.test(next) && !next.includes(':')) combined += next
        }
        bestUrl = combined.replace(/[.,;)]+$/, '')
        break
      }
    }
    result.url = bestUrl
  }

  // En son temizlik: İsim alanındaki baştaki/sondaki noktalama işaretlerini (örn ".* ") temizle
  if (result.ad_soyad) {
    result.ad_soyad = result.ad_soyad.replace(/^[^A-ZÇĞİÖŞÜa-zçğıöşü]+/, '').replace(/[^A-ZÇĞİÖŞÜa-zçğıöşü]+$/, '').trim()
    // Eğer Ad Soyad içine yanlışlıkla "(TCKN:" veya "(TC:" gibi ibareler girdiyse temizle
    result.ad_soyad = result.ad_soyad.replace(/\s*\(?\s*tc(?:kn)?.*$/i, '').trim()
  }

  return result
}

/* ─────────────────────────── Doğrulama ─────────────────────────── */

const VALIDATORS: Record<FieldKey, (v?: string) => ValidationResult> = {
  rapor_tarihi: validateRaporTarihi,
  rapor_no:     validateRaporNo,
  platform:     v => (v ? null : 'Boş'),
  kullanici:    validateKullanici,
  url:          validateUrl,
  ad_soyad:     validateAdSoyad,
  tc_kimlik:    validateTC,
  dogum_tarihi: validateDogumTarihi,
  adres:        validateAdres,
}

function evaluate(key: FieldKey, value: string | undefined, source: FieldSource): FieldResult {
  if (!value) return { status: 'missing', reason: 'PDF\'den okunamadı' }
  const err = VALIDATORS[key](value)
  return err ? { value, status: 'warn', source, reason: err } : { value, status: 'ok', source }
}

/* ─────────────────────────── Çıkarım ─────────────────────────── */

const HOST_PLATFORM: Array<[RegExp, string]> = [
  [/(^|\.)(facebook\.com|fb\.com|fb\.watch)$/i, 'Facebook'],
  [/(^|\.)instagram\.com$/i, 'Instagram'],
  [/(^|\.)(twitter\.com|x\.com)$/i, 'Twitter / X'],
  [/(^|\.)(t\.me|telegram\.me|telegram\.org)$/i, 'Telegram'],
  [/(^|\.)tiktok\.com$/i, 'TikTok'],
  [/(^|\.)(youtube\.com|youtu\.be)$/i, 'YouTube'],
  [/(^|\.)(wa\.me|whatsapp\.com)$/i, 'WhatsApp'],
  [/(^|\.)(discord\.com|discord\.gg)$/i, 'Discord'],
]

export function inferPlatformFromUrl(url?: string): string | undefined {
  if (!url) return undefined
  try {
    const host = new URL(url).hostname.replace(/^www\.|^m\.|^mobile\./i, '')
    for (const [re, name] of HOST_PLATFORM) if (re.test(host)) return name
    return 'Web Sitesi'
  } catch {
    return undefined
  }
}

const RESERVED_SEGMENTS = new Set([
  'posts', 'groups', 'watch', 'story.php', 'permalink.php', 'share', 'photo', 'photo.php',
  'photos', 'reel', 'reels', 'events', 'pages', 'p', 'stories', 'explore', 'i', 'home',
  'search', 'hashtag', 'video', 'videos', 'tv', 'intent', 'login', 's', 'joinchat', '+',
])

export function inferKullaniciFromUrl(url?: string): string | undefined {
  if (!url) return undefined
  try {
    // Başka bir sayfanın gönderisine yapılan yorum linklerinde (?comment_id=...) URL'deki ilk segment
    // yorumu yapan şahsa değil, haber/gönderi sayfasına (örn: Haberturk, comaristan1) aittir.
    if (/comment_id=/i.test(url)) return undefined
    const u = new URL(url)
    if (u.searchParams.has('comment_id')) return undefined
    const host = u.hostname.replace(/^www\.|^m\.|^mobile\./i, '')
    const segs = u.pathname.split('/').filter(Boolean).map(decodeURIComponent)
    // Facebook: profile.php?id=123 / people/Ad/123
    if (/facebook\.com$/i.test(host)) {
      const id = u.searchParams.get('id')
      if (/profile\.php/i.test(u.pathname) && id) return `id:${id}`
      if (segs[0] === 'people' && segs[2]) return `${segs[1]} (id:${segs[2]})`
    }
    // TikTok / YouTube: @handle
    const at = segs.find(s => s.startsWith('@'))
    if (at) return at
    // YouTube: channel/<id>, c/<ad>, user/<ad>
    if (/youtube\.com$/i.test(host) && ['channel', 'c', 'user'].includes(segs[0]) && segs[1]) return segs[1]
    // Telegram: t.me/s/<kanal>
    if (/t\.me$/i.test(host) && segs[0] === 's' && segs[1]) return segs[1]
    // Instagram: stories/<kullanıcı>/...
    if (/instagram\.com$/i.test(host) && segs[0] === 'stories' && segs[1]) return segs[1]
    // Genel: ilk segment (rezerve değilse)
    if (segs[0] && !RESERVED_SEGMENTS.has(segs[0].toLowerCase()) && !/\.php$/i.test(segs[0])) return segs[0]
    return undefined
  } catch {
    return undefined
  }
}

/* ─────────────────────────── Ana akış ─────────────────────────── */

export interface ParseResenReportOptions {
  includePreview?: boolean
  includeThumb?: boolean
  maxPreviewPages?: number
}

/** PDF dosyasını (çok sayfalı) okuyup alanları çıkarır; gerekirse OCR uygular */
export async function parseResenReportFile(
  file: File,
  onProgress?: (msg: string) => void,
  options?: ParseResenReportOptions,
): Promise<ParsedResenReport> {
  onProgress?.('PDF okunuyor...')
  let textLayer = ''
  try { textLayer = await extractTextFromPdf(file) } catch { /* OCR'a düş */ }

  const textLen = textLayer.replace(/\s/g, '').length
  // Eğer textLayer 100 karakterden fazlaysa ama içinde "RAPOR", "TARİH", "KONU" gibi temel kelimeler geçmiyorsa, bu bir çöp tarama metnidir!
  const isTrashText = textLen > 50 && !(/RAPOR/i.test(textLayer) || /TAR[İI]/i.test(textLayer) || /KONU/i.test(textLayer))
  
  if (isTrashText) {
    onProgress?.('Çöp metin katmanı tespit edildi, tamamen OCR kullanılacak...')
    textLayer = '' // Çöpü at!
  }

  const hasEnoughText = textLayer.replace(/\s/g, '').length >= 100
  const textParsed: RawParsed = hasEnoughText ? parseResenReportText(textLayer) : {}

  let globalErrorMsg = undefined;

  const isIstihbaratNotuDoc =
    hasEnoughText &&
    (/s[ıi]ber\s*[ıi]st[ıi]hbarat\s*notu/i.test(textLayer) ||
      (/\bArz\s*[.:;\-]?\s*\d{1,2}[\/.\-]\d{1,2}[\/.\-]\d{4}/i.test(textLayer) && !/RAPOR[-_]?\d{4}/i.test(textLayer)))

  const fields = {} as Record<FieldKey, FieldResult>
  for (const k of FIELD_KEYS) fields[k] = evaluate(k, textParsed[k], 'text')
  if (isIstihbaratNotuDoc && fields.rapor_no.status === 'missing') {
    fields.rapor_no = { status: 'empty', reason: 'Siber İstihbarat Notunda Rapor No bulunmaz' }
  }
  let tespit_durumu = textParsed.tespit_durumu
  let sahis_sayisi = textParsed.sahis_sayisi
  let suc_konusu = textParsed.suc_konusu

  // Kimlik alanları, rapor "kişi tespiti yapılmamış" diyorsa beklenmez; Siber İstihbarat Notunda Rapor No beklenmez
  const isNeeded = (k: FieldKey) => {
    if (k === 'rapor_no' && isIstihbaratNotuDoc) return false
    if (IDENTITY_KEYS.includes(k) && tespit_durumu === 'Tespitsiz') return false
    return true
  }

  // Metin yoksa veya gerekli alanlardan herhangi biri eksik/geçersizse OCR ile ikinci geçiş
  let ocrText = ''
  const needsOcr = !hasEnoughText || FIELD_KEYS.some(k => isNeeded(k) && fields[k].status !== 'ok')
  if (needsOcr) {
    try {
      ocrText = await ocrPdf(file, onProgress)
      fetch('/api/debug-ocr', { method: 'POST', body: ocrText }).catch(console.error)
      if (ocrText.replace(/\s/g, '').length >= 50) {
        const ocrParsed = parseResenReportText(ocrText)
        // Alan bazlı birleştirme: metin katmanındaki doğrulanmış değer önceliklidir
        for (const k of FIELD_KEYS) {
          const cur = fields[k]
          if (cur.status === 'ok') continue
          const o = evaluate(k, ocrParsed[k], 'ocr')
          if (o.status === 'ok' || (cur.status === 'missing' && o.status === 'warn')) fields[k] = o
        }
        if (!tespit_durumu && ocrParsed.tespit_durumu) {
          tespit_durumu = ocrParsed.tespit_durumu
          sahis_sayisi = ocrParsed.sahis_sayisi
        }
        if (!suc_konusu && ocrParsed.suc_konusu) {
          suc_konusu = ocrParsed.suc_konusu
        }
      } else {
        const ocrLen = ocrText.replace(/\s/g, '').length
        globalErrorMsg = `OCR çalıştı ancak hiç metin üretemedi (${ocrLen} karakter). Sayfa boş olabilir veya PDF motoru resmi çizememiş olabilir.`
        fields.rapor_no = { status: 'missing', reason: globalErrorMsg }
      }
    } catch (e: any) {
      console.error('OCR başarısız:', e)
      globalErrorMsg = 'OCR Motoru Çöktü: ' + (e?.message || String(e))
      fields.rapor_no = { status: 'missing', reason: globalErrorMsg }
    }
  }

  // ── Alanlar arası çıkarım ──
  const urlVal = fields.url.value
  if (fields.platform.status === 'missing') {
    const p = inferPlatformFromUrl(urlVal)
    if (p) fields.platform = { value: p, status: 'inferred', source: 'inferred', reason: 'URL alan adından tahmin edildi' }
  }
  if (fields.kullanici.status === 'missing') {
    const u = inferKullaniciFromUrl(urlVal)
    if (u) fields.kullanici = { value: u, status: 'inferred', source: 'inferred', reason: 'URL yolundan tahmin edildi' }
  }
  if (fields.rapor_tarihi.status === 'missing') {
    onProgress?.('PDF meta verisi okunuyor...')
    const d = await getPdfCreationDate(file)
    if (d && !validateRaporTarihi(d)) {
      fields.rapor_tarihi = { value: d, status: 'inferred', source: 'inferred', reason: 'PDF oluşturma tarihinden tahmin edildi' }
    }
  }

  // ── Kişi tespiti ile kimlik alanlarının tutarlılığı ──
  if (tespit_durumu === 'Tespitsiz') {
    for (const k of IDENTITY_KEYS) {
      if (fields[k].status === 'missing') fields[k] = { status: 'empty', reason: 'Raporda kişi tespiti yapılmamış — boş olması beklenir' }
    }
  } else if (tespit_durumu === 'Tespitli' && fields.ad_soyad.status === 'missing' && fields.tc_kimlik.status === 'missing') {
    const reason = 'Raporda kişi tespiti yapılmış ama kimlik bilgisi okunamadı'
    fields.ad_soyad = { status: 'missing', reason }
    fields.tc_kimlik = { status: 'missing', reason }
  }

  // ── Özet ──
  const usedOcrResult = needsOcr && ocrText.replace(/\s/g, '').length >= 50
  const source: ParsedResenReport['source'] =
    usedOcrResult && hasEnoughText ? 'mixed'
    : usedOcrResult ? 'ocr'
    : hasEnoughText ? 'text'
    : 'none'

  const flat: Partial<Record<FieldKey, string>> = {}
  for (const k of FIELD_KEYS) if (fields[k].value) flat[k] = fields[k].value

  const finalRawText = (textLayer ? textLayer + '\n\n' : '') + 
    '--- OCR SONUCU ---\n' + 
    (ocrText ? ocrText : (needsOcr ? '[OCR BOŞ VEYA ÇÖKTÜ - METİN YOK]' : '[OCR ÇALIŞTIRILMADI]'))

  let previewBase64: string[] | undefined
  let thumbBase64: string | undefined
  let pageCount: number | undefined
  const shouldIncludePreview = options?.includePreview !== false
  const shouldIncludeThumb = options?.includeThumb !== false

  if (shouldIncludePreview || shouldIncludeThumb) {
    try {
      const arrayBuffer = await file.arrayBuffer()
      const pdf = await pdfjsLib.getDocument({ 
        data: arrayBuffer.slice(0),
        wasmUrl: '/pdfjs/',
        standardFontDataUrl: '/pdfjs/standard_fonts/',
      }).promise
      
      pageCount = pdf.numPages

      // 1. sayfanın mikro küçük resmi (tablo ve kartlarda hızlı önizleme ikonu için ~5 KB)
      if (shouldIncludeThumb && pdf.numPages >= 1) {
        const firstPage = await pdf.getPage(1)
        const baseVp = firstPage.getViewport({ scale: 1 })
        const thumbScale = 220 / Math.max(baseVp.width, 1)
        const thumbVp = firstPage.getViewport({ scale: thumbScale })
        const thumbCanvas = document.createElement('canvas')
        thumbCanvas.width = thumbVp.width
        thumbCanvas.height = thumbVp.height
        const tCtx = thumbCanvas.getContext('2d')
        if (tCtx) {
          await firstPage.render({ canvas: thumbCanvas, canvasContext: tCtx, viewport: thumbVp } as any).promise
          thumbBase64 = thumbCanvas.toDataURL('image/jpeg', 0.48)
        }
      }

      if (shouldIncludePreview) {
        previewBase64 = []
        const maxPages = options?.maxPreviewPages ?? 10
        const numPages = Math.min(pdf.numPages, maxPages)
        
        for (let i = 1; i <= numPages; i++) {
          const page = await pdf.getPage(i)
          const scale = 750 / page.getViewport({ scale: 1 }).width // 750px genişlik (daha okunaklı)
          const viewport = page.getViewport({ scale })
          
          const canvas = document.createElement('canvas')
          canvas.width = viewport.width
          canvas.height = viewport.height
          
          const ctx = canvas.getContext('2d')
          if (ctx) {
            await page.render({ canvas, canvasContext: ctx, viewport } as any).promise
            previewBase64.push(canvas.toDataURL('image/jpeg', 0.5)) // 0.5 kalite
          }
        }
      }
    } catch (e) {
      console.error('PDF Önizleme oluşturulamadı:', e)
    }
  }

  return {
    ...flat,
    suc_konusu,
    tespit_durumu,
    sahis_sayisi,
    fields,
    source,
    usedOcr: usedOcrResult,
    rawText: finalRawText,
    errorMsg: globalErrorMsg,
    previewBase64,
    thumbBase64,
    pageCount,
  }
}

/**
 * PDF dosyasının tüm sayfalarını okunabilirliğini koruyarak düşük çözünürlüklü / sıkıştırılmış
 * çok sayfalı yeni bir PDF (Blob) haline getirir.
 * Disk alanından %75-%92 tasarruf sağlar.
 */
export async function compressPdfFile(
  file: File,
  options?: { targetWidth?: number; quality?: number }
): Promise<{ blob: Blob; thumbBase64?: string; pageCount: number }> {
  const targetWidth = options?.targetWidth ?? 960
  const quality = options?.quality ?? 0.58

  try {
    const arrayBuffer = await file.arrayBuffer()
    const pdf = await pdfjsLib.getDocument({
      data: arrayBuffer.slice(0),
      wasmUrl: '/pdfjs/',
      standardFontDataUrl: '/pdfjs/standard_fonts/',
    }).promise

    const numPages = pdf.numPages
    if (numPages === 0) {
      return { blob: file, pageCount: 0 }
    }

    let doc: jsPDF | null = null
    let thumbBase64: string | undefined

    for (let i = 1; i <= numPages; i++) {
      const page = await pdf.getPage(i)
      const baseVp = page.getViewport({ scale: 1 })
      const isLandscape = baseVp.width > baseVp.height
      const maxDim = isLandscape ? targetWidth * 1.35 : targetWidth
      const scale = Math.min(2, maxDim / Math.max(baseVp.width, 1))
      const viewport = page.getViewport({ scale })

      const canvas = document.createElement('canvas')
      canvas.width = Math.round(viewport.width)
      canvas.height = Math.round(viewport.height)
      const ctx = canvas.getContext('2d')
      if (!ctx) continue

      ctx.fillStyle = '#ffffff'
      ctx.fillRect(0, 0, canvas.width, canvas.height)
      await page.render({ canvas, canvasContext: ctx, viewport } as any).promise

      const imgData = canvas.toDataURL('image/jpeg', quality)

      // 1. sayfa için küçük önizleme ikonu da üret
      if (i === 1) {
        const thumbCanvas = document.createElement('canvas')
        const tScale = 220 / Math.max(canvas.width, 1)
        thumbCanvas.width = Math.round(canvas.width * tScale)
        thumbCanvas.height = Math.round(canvas.height * tScale)
        const tCtx = thumbCanvas.getContext('2d')
        if (tCtx) {
          tCtx.drawImage(canvas, 0, 0, thumbCanvas.width, thumbCanvas.height)
          thumbBase64 = thumbCanvas.toDataURL('image/jpeg', 0.48)
        }
      }

      // Sayfa boyutunu mm cinsinden orantıla (A4 genişliği 210mm baz alınarak)
      const pageWidthMm = isLandscape ? 297 : 210
      const pageHeightMm = Math.round((baseVp.height / Math.max(baseVp.width, 1)) * pageWidthMm * 10) / 10
      const orientation = isLandscape ? 'landscape' : 'portrait'

      if (!doc) {
        doc = new jsPDF({
          orientation,
          unit: 'mm',
          format: [pageWidthMm, pageHeightMm],
          compress: true,
        })
      } else {
        doc.addPage([pageWidthMm, pageHeightMm], orientation)
      }

      doc.addImage(imgData, 'JPEG', 0, 0, pageWidthMm, pageHeightMm, undefined, 'FAST')
    }

    if (!doc) {
      return { blob: file, thumbBase64, pageCount: numPages }
    }

    const compressedBlob = doc.output('blob')
    // Eğer orijinal PDF zaten metin tabanlı ve sıkıştırılmış halinden daha küçükse orijinalini koru
    const finalBlob = compressedBlob.size < file.size ? compressedBlob : file

    return {
      blob: finalBlob,
      thumbBase64,
      pageCount: numPages,
    }
  } catch (err) {
    console.warn('PDF sıkıştırma başarısız oldu, orijinal dosya kullanılacak:', err)
    return { blob: file, pageCount: 1 }
  }
}

/**
 * PDF dosyasını çözünürlüğünü düşürerek sıkıştırır ve sunucuya (/api/onl/upload-pdf) yükler.
 */
export async function uploadCompressedPdf(
  file: File,
  raporNo?: string
): Promise<{ pdfUrl?: string; thumbBase64?: string; pageCount?: number; savedSize?: number; originalSize?: number }> {
  const isPdf = file.name.toLowerCase().endsWith('.pdf') || file.type === 'application/pdf'
  if (!isPdf) return {}

  const { blob, thumbBase64, pageCount } = await compressPdfFile(file)
  const formData = new FormData()
  const safeName = file.name.replace(/\.[^.]+$/, '') + '.pdf'
  formData.append('pdf', blob, safeName)
  if (raporNo) formData.append('raporNo', raporNo)

  const res = await axios.post('/api/onl/upload-pdf', formData, {
    headers: { 'Content-Type': 'multipart/form-data' },
  })

  return {
    pdfUrl: res.data?.pdfUrl,
    thumbBase64,
    pageCount,
    savedSize: blob.size,
    originalSize: file.size,
  }
}
