/**
 * OCR Parser — Adli Evrak Metin Ayrıştırıcı (v2 — Gelişmiş Algoritma)
 *
 * Sorunlar ve çözümleri:
 *  - OCR çıktısında Türkçe karakterler bozulabiliyor (ş→s, ı→i/1, İ→I, ğ→g, ş→5 vb.)
 *  - Savcılık tespiti T.C. satırına bağlıydı → şimdi "CUMHURIYET"+"BASSAVCI" kalıbına bakıyor
 *  - Soruşturma No: hem "Sayı" hem "Soruşturma No" hem de bozuk OCR varyasyonlarını yakalıyor
 *  - Genel yaklaşım: önce normalize et, sonra eşleştir; çıktıyı orijinal metinden al
 */

import { ONL_JUDICIAL_UNITS, ONL_REQUESTING_UNITS } from '../../constants'

export interface ParsedEvrakData {
  ebysNo: string | null
  belgeTarihi: string | null
  savcilik: string | null
  sorusturmaNo: string | null
  sevkTarihi: string | null
  rawText: string
}

/**
 * OCR metnini aramaya uygun ASCII formata normalize eder.
 * Türkçe karakterler ve OCR hataları ASCII karşılıklarına çevrilir.
 * SADECE eşleştirme için kullanılır, çıktı için değil.
 */
function normalizeOCR(text: string): string {
  return text
    .replace(/\u0307/g, '') // birleşik nokta (i̇) temizliği
    .replace(/İ/g, 'I').replace(/ı/g, 'i')
    .replace(/ğ|Ğ/g, 'g')
    .replace(/ü|Ü/g, 'u')
    .replace(/ş|Ş/g, 's')
    .replace(/ö|Ö/g, 'o')
    .replace(/ç|Ç/g, 'c')
    .replace(/â|Â/g, 'a')
    // Sık OCR hataları (NOT: 0→O dönüşümü SADECE kelime bağlamında; tarih ve numaraları bozmamak için DİKKATLİ)
    .replace(/\|/g, 'I')   // | → I
    // NOT: 0→O dönüşümünü KALDIRIYORUZ çünkü EBYS ve tarihlerdeki rakamları bozuyor
    .toLowerCase()
}

/**
 * Ana ayrıştırıcı — tüm alanları çıkarır
 */
export function parseAdliEvrak(text: string): ParsedEvrakData {
  const result: ParsedEvrakData = {
    ebysNo: null,
    belgeTarihi: null,
    savcilik: null,
    sorusturmaNo: null,
    sevkTarihi: null,
    rawText: text,
  }

  // ── 1. EBYS Numarası ─────────────────────────────────────────────
  // Örnek: EBYS-2026.09.28-08.17.12.657-86 veya EBYS-2026.09.29-17.14.31.350-50
  // Kusursuz EBYS formatı (4 basamak). (2).(2) - (2).(2).(2) . (3) - (2)
  // OCR Halüsinasyonlarına karşı çok esnek (0->O, 1->l, 2->Z, 5->S, 8->B vb.)
  const D = '[\\dOoIlZzSsB]'; 
  const ebysPattern = new RegExp(`EBYS[\\s\\-]*(${D}{4})[.\\s\\-](${D}{2})[.\\s\\-](${D}{2})[.\\s\\-](${D}{2})[.\\s\\-](${D}{2})[.\\s\\-](${D}{2})[.\\s\\-](${D}{3})[.\\s\\-](${D}{2})`, 'i');

  const ebysMatch = text.match(ebysPattern);
  if (ebysMatch) {
    const clean = (s: string) => s
      .replace(/[Oo]/g, '0')
      .replace(/[Il]/g, '1')
      .replace(/[Zz]/g, '2')
      .replace(/[Ss]/g, '5')
      .replace(/[B]/g, '8');

    // 2026.09.28-08.17.12.657-86 şeklinde formata sokuyoruz (Baştaki EBYS- kelimesini kaldırıyoruz)
    result.ebysNo = `${clean(ebysMatch[1])}.${clean(ebysMatch[2])}.${clean(ebysMatch[3])}-${clean(ebysMatch[4])}.${clean(ebysMatch[5])}.${clean(ebysMatch[6])}.${clean(ebysMatch[7])}-${clean(ebysMatch[8])}`;
  } else {
    // Normal regex olarak hala şansımızı deneyelim (eğer farklı bir format veya uzunluktaysa)
    const ebysLooseMatch = text.match(/EBYS[ \t\-\.]*([\d]{4}[.\- \t][\d]{2}[.\- \t][\d]{2}[.\- \t][\d]{2}[.\- \t][\d]{2}[.\- \t][\w.\- \t]{5,25})/i);
    if (ebysLooseMatch && ebysLooseMatch[1]) {
      let matched = ebysLooseMatch[1]
        .replace(/^[\-\.\s]+/, '')
        .replace(/\s+/g, '.')
        .replace(/[COcoD]/g, '0')
        .replace(/[Ssq]/g, '5')
        .replace(/[Iil]/g, '1')
        .replace(/[B]/g, '8');
      
      result.ebysNo = matched;
    }
  }

  // ── 2. Belge Tarihi ───────────────────────────────────────────────
  // Örnek: "Belge Tarihi: 25.09.2026" veya "Belge Tarihi: 25/09/2026" veya "Belge Tarihi 29 09 2026"
  // OCR'da "Tarih" → "Tarjh", "Tarihi" → "Tarih1" olabilir; "Belge" -> "8elge".
  // Tarihi kelimesi ile tarih arasındaki işaretler bozuk olabilir veya hiç olmayabilir: [^\d]{0,8}
  const belgeTarihiPatterns = [
    /[Bb8]el[gq]e\s*[Tt]ar[iıİ1l]?[h]?[iıİ1l]?\s*[^\d]{0,8}\s*(\d{1,2}[./\-\s]+\d{1,2}[./\-\s]+\d{4})/i
  ]
  for (const bp of belgeTarihiPatterns) {
    const belgeTarihiMatch = text.match(bp)
    if (belgeTarihiMatch) {
      // Aradaki her türlü boşluk, çizgi, taksim işaretini noktaya çevir
      result.belgeTarihi = belgeTarihiMatch[1].replace(/[.\-\/\s]+/g, '.')
      break
    }
  }

  // ── 3. Soruşturma Numarası ────────────────────────────────────────
  // Çıkarılabilecek formatlar:
  //   "Sayı      : 2026/8805 Soruşturma"
  //   "Sayı: 2026/1344 CBS Soruşturma Dosyası"
  //   "Soruşturma No: 2026/2241"
  //   "Sorusturma No : 2026/2241"  ← OCR bozukluğu
  //   "Soru5turma No: 2026/2241"   ← OCR bozukluğu (ş→5)
  result.sorusturmaNo = extractSorusturmaNo(text)

  // ── 4. Savcılık Bilgisi ───────────────────────────────────────────
  // T.C. + ilçe/il + CUMHURİYET BAŞSAVCILIĞI kalıbını ara
  result.savcilik = extractSavcilikRobust(text)

  // ── 5. Savcılık Sevk Tarihi ───────────────────────────────────────
  // Sayı satırının yakınında veya belgede sağ üstteki tarih
  result.sevkTarihi = extractSevkTarihi(text, result.belgeTarihi)

  return result
}

// ─────────────────────────────────────────────────────────────────────────────
// Soruşturma No Çıkarıcı
// ─────────────────────────────────────────────────────────────────────────────

function extractSorusturmaNo(text: string): string | null {
  // Denenecek patternler, öncelik sırasıyla
  // \d{4}\/\d+ → 2026/8805 | \d+\/\d{4} → 8805/2026 (ters format)
  const NUMBER_PAT = '(\\d{4}\\/\\d+|\\d+\\/\\d{4})'

  const patterns = [
    // "Soruşturma No:" veya bozuk varyasyonları — geniş karakter sınıfları
    new RegExp(`[Ss][Oo][Rr][Uu][^\\n]{0,10}[Nn][Oo][^\\n]{0,5}:?\\s*${NUMBER_PAT}`),
    // "Sayı :" — ı yerine i, 1, I, l gelebilir
    new RegExp(`[Ss][Aa][Yy][Iiıİl1]\\s*:?\\s*${NUMBER_PAT}`),
    // Fallback: Metin içinde herhangi bir "2026/NNNN" veya "NNNN/2026" kalıbı
    // (belge numarası olmayacak kadar büyük numaralar)
    /(\d{4}\/\d{3,6})/,
  ]

  for (const pat of patterns) {
    const m = text.match(pat)
    if (m) {
      // Son grubu al (parantezli yakalama)
      const captured = m[m.length - 1]
      if (captured && /\d{4}\/\d+/.test(captured)) {
        return captured
      }
    }
  }

  return null
}

// ─────────────────────────────────────────────────────────────────────────────
// Savcılık Çıkarıcı — Dayanıklı Algoritma
// ─────────────────────────────────────────────────────────────────────────────

function extractSavcilikRobust(text: string): string | null {
  const lines = text.split(/\n/).map(l => l.trim()).filter(l => l.length > 0)
  const normLines = lines.map(l => normalizeOCR(l))

  // "cumhuriyet" VE ("bassavci" veya "bassavciligi") içeren satırı bul
  let cbaIndex = -1
  for (let i = 0; i < normLines.length; i++) {
    const nl = normLines[i]
    if (
      (nl.includes('cumhuriyet') || nl.includes('cumuriyet') || nl.includes('cumhur')) &&
      (nl.includes('bassavci') || nl.includes('savci') || nl.includes('savcilik'))
    ) {
      cbaIndex = i
      break
    }
  }

  if (cbaIndex === -1) {
    // İkinci şans: sadece "bassavciligi" veya "bassavcılığı" içeren satır
    for (let i = 0; i < normLines.length; i++) {
      if (normLines[i].includes('bassavci') || normLines[i].includes('savcilik')) {
        cbaIndex = i
        break
      }
    }
  }

  if (cbaIndex === -1) return null

  // Bu satırın öncesinde il/ilçe adını bul
  // T.C. satırından sonra, CUMHURİYET satırından önce kısa bir satır olmalı
  let ilce = ''
  const lookBack = Math.max(0, cbaIndex - 5)

  for (let i = lookBack; i < cbaIndex; i++) {
    const line = lines[i]
    const normLine = normLines[i]

    // T.C. satırını atla
    if (/^[Tt]\s*[.,]?\s*[Cc]\s*[.,]?\s*$/.test(line)) continue
    // Çok uzun satırları atla (başlık değil gövde metni olabilir)
    if (line.length > 35) continue
    // Sayısal satırları atla
    if (/^\d+$/.test(line)) continue
    // Büro/birim gibi kelimeler içeren satırları atla
    if (
      normLine.includes('muracaat') || normLine.includes('hazirlik') ||
      normLine.includes('burosu') || normLine.includes('mudurlu')
    ) continue
    // Muhtemelen şehir/ilçe adı: büyük harf, kısa, kelime
    if (line.length >= 2 && line.length <= 30 && /^[A-ZÇĞİÖŞÜa-zçğışöüı\s.\-]+$/.test(line)) {
      ilce = line.replace(/[.\-]/g, '').trim()
    }
  }

  if (ilce) {
    // İlçeyi normalize et (baş harfleri büyük yap)
    const normalized = toTitleCase(ilce)
    return matchSavcilik(normalized + ' Cumhuriyet Başsavcılığı')
  }

  return null
}

function toTitleCase(str: string): string {
  return str
    .replace(/İ/g, 'i').replace(/I/g, 'ı')
    .toLocaleLowerCase('tr-TR')
    .replace(/(?:^|\s)\S/g, (a) => a.toLocaleUpperCase('tr-TR'))
}

// ─────────────────────────────────────────────────────────────────────────────
// Sevk Tarihi Çıkarıcı
// ─────────────────────────────────────────────────────────────────────────────

function extractSevkTarihi(text: string, belgeTarihi: string | null): string | null {
  // Hem noktalı hem eğik çizgili hem de boşluklu tarihleri yakala
  const DATE_PAT = /(\d{1,2}[./\-\s]+\d{1,2}[./\-\s]+\d{4})/g
  const allDates = [...text.matchAll(DATE_PAT)].map(m => m[1].replace(/[.\-\/\s]+/g, '.'))

  if (allDates.length === 0) return null

  const normBelge = belgeTarihi?.replace(/[\-\/]/g, '.') || ''

  // Sayı / Soruşturma satırıyla aynı satırda veya hemen sonrasında tarih ara
  const lines = text.split(/\n/)
  const sayiIdx = lines.findIndex(l =>
    /[Ss][Aa][Yy][Iiıİİl1]/.test(l) ||
    /[Ss]oru[ssŞ5][t1]urma/.test(l)
  )

  if (sayiIdx >= 0) {
    const contextText = lines.slice(sayiIdx, sayiIdx + 3).join('\n')
    const dateInContext = [...contextText.matchAll(DATE_PAT)].map(m => m[1].replace(/[\-\/]/g, '.'))
    if (dateInContext.length > 0) {
      const different = dateInContext.find(d => d !== normBelge)
      if (different) return different
      return dateInContext[0]
    }
  }

  // Fallback: belge tarihinden farklı ilk tarih
  for (const d of allDates) {
    if (d !== normBelge) return d
  }

  return allDates[allDates.length - 1] || null
}

// ─────────────────────────────────────────────────────────────────────────────
// Savcılık Fuzzy Matching
// ─────────────────────────────────────────────────────────────────────────────

export function matchSavcilik(ocrSavcilik: string): string | null {
  if (!ocrSavcilik) return null

  const normalized = normForMatch(ocrSavcilik)

  let bestMatch: string | null = null
  let bestScore = 0

  for (const unit of ONL_JUDICIAL_UNITS) {
    const unitNorm = normForMatch(unit)
    const score = jaccard(normalized, unitNorm)

    if (score > bestScore) {
      bestScore = score
      bestMatch = unit
    }
  }

  return bestScore > 0.4 ? bestMatch : ocrSavcilik
}

function normForMatch(text: string): string {
  return text
    .replace(/İ/g, 'i').replace(/I/g, 'i')
    .toLocaleLowerCase('tr-TR')
    .replace(/ı/g, 'i')
    .replace(/ğ/g, 'g')
    .replace(/ü/g, 'u')
    .replace(/ş/g, 's')
    .replace(/ö/g, 'o')
    .replace(/ç/g, 'c')
    .replace(/â/g, 'a')
    .replace(/\s+/g, ' ')
    .trim()
}

function jaccard(a: string, b: string): number {
  const setA = new Set(a.split(/\s+/))
  const setB = new Set(b.split(/\s+/))
  let inter = 0
  for (const t of setA) { if (setB.has(t)) inter++ }
  const union = setA.size + setB.size - inter
  return union === 0 ? 0 : inter / union
}

// ═════════════════════════════════════════════════════════════════════════════
// GELEN DİĞER BİRİM EVRAKI AYRIŞTIRICI
// ═════════════════════════════════════════════════════════════════════════════
//
// Örnek belge:
//            T.C.
//     NİKSAR KAYMAKAMLIĞI
//    İlçe Emniyet Müdürlüğü
//   Sayı : E-89281836-91244-2026100109375426341            01.10.2026
//   Konu : 2024/2554 CBS
//
// Alan eşlemesi (ParsedEvrakData alanları yeniden kullanılır):
//   ebysNo       → "E-89281836-91244-" sonrasındaki numara
//   sevkTarihi   → Sayı satırındaki en sağdaki tarih (Evrak Tarihi)
//   sorusturmaNo → "Konu:" sonrasındaki metin (Evrak No)
//   savcilik     → T.C. altındaki ilçeye göre İlçe Emniyet birimi (Talep Eden Birim)
//   belgeTarihi  → kullanılmaz (null)

const ILCE_KEYS: { key: string; ilce: string }[] = [
  { key: 'niksar', ilce: 'Niksar' },
  { key: 'turhal', ilce: 'Turhal' },
  { key: 'erbaa', ilce: 'Erbaa' },
  { key: 'zile', ilce: 'Zile' },
  { key: 'almus', ilce: 'Almus' },
  { key: 'pazar', ilce: 'Pazar' },
  { key: 'basciftlik', ilce: 'Başçiftlik' },
  { key: 'yesilyurt', ilce: 'Yeşilyurt' },
  { key: 'sulusaray', ilce: 'Sulusaray' },
  { key: 'artova', ilce: 'Artova' },
  { key: 'resadiye', ilce: 'Reşadiye' },
]

const DIGER_DATE_PAT = /(\d{1,2})\s*[./\-]\s*(\d{1,2})\s*[./\-]\s*(\d{4})/g

function formatDate(m: RegExpMatchArray): string {
  return `${m[1].padStart(2, '0')}.${m[2].padStart(2, '0')}.${m[3]}`
}

export function parseDigerBirimEvrak(text: string): ParsedEvrakData {
  const result: ParsedEvrakData = {
    ebysNo: null,
    belgeTarihi: null,
    savcilik: null,
    sorusturmaNo: null,
    sevkTarihi: null,
    rawText: text,
  }

  const lines = text.split(/\n/).map(l => l.trim()).filter(l => l.length > 0)
  const normLines = lines.map(l => normalizeOCR(l))

  // ── 1. Sayı satırı + EBYS No ─────────────────────────────────────
  // "E-89281836 -91244-2026100109375426341" → "2026100109375426341"
  const D = '[\\dOoIlSsB]'
  const ebysRe = new RegExp(`E\\s*[-–—]\\s*${D}{5,10}\\s*[-–—]\\s*${D}{3,6}\\s*[-–—]\\s*(${D}{8,25})`)
  const cleanDigits = (s: string) => s
    .replace(/[Oo]/g, '0').replace(/[Il]/g, '1').replace(/[Ss]/g, '5').replace(/B/g, '8')

  let sayiIdx = -1
  for (let i = 0; i < lines.length; i++) {
    const m = lines[i].match(ebysRe)
    if (m) {
      result.ebysNo = cleanDigits(m[1])
      sayiIdx = i
      break
    }
  }
  if (sayiIdx === -1) {
    sayiIdx = normLines.findIndex(l => /^sa[yv][i1l]?\s*[:;.]?/.test(l))
  }
  // Fallback EBYS: Sayı satırındaki en uzun rakam dizisi (12+ hane)
  if (!result.ebysNo && sayiIdx >= 0) {
    const longNums = lines[sayiIdx].match(/\d{12,25}/g)
    if (longNums && longNums.length) result.ebysNo = longNums[longNums.length - 1]
  }

  // ── 2. Tarih: Sayı satırındaki en sağdaki tarih ───────────────────
  if (sayiIdx >= 0) {
    // EBYS numarasını tarihe benzetmemek için önce E-... kısmını çıkar
    const lineNoEbys = lines[sayiIdx].replace(ebysRe, ' ')
    const dates = [...lineNoEbys.matchAll(DIGER_DATE_PAT)]
    if (dates.length) result.sevkTarihi = formatDate(dates[dates.length - 1])
  }
  if (!result.sevkTarihi) {
    // Fallback: Konu satırından önceki bölgedeki son tarih
    const konuIdxTmp = normLines.findIndex(l => /^k[o0a]nu\b/.test(l))
    const limit = konuIdxTmp >= 0 ? konuIdxTmp + 1 : Math.min(lines.length, 8)
    for (let i = limit - 1; i >= 0; i--) {
      const dates = [...lines[i].replace(ebysRe, ' ').matchAll(DIGER_DATE_PAT)]
      if (dates.length) { result.sevkTarihi = formatDate(dates[dates.length - 1]); break }
    }
  }
  if (!result.sevkTarihi) {
    // Fallback 2: OCR sağdaki tarihi ayrı satıra koymuş olabilir veya evrakın ilk kısımlarında farklı bir satırda olabilir.
    for (let i = 0; i < Math.min(lines.length, 15); i++) {
      const dates = [...lines[i].replace(ebysRe, ' ').matchAll(DIGER_DATE_PAT)]
      if (dates.length) {
        result.sevkTarihi = formatDate(dates[dates.length - 1])
        break
      }
    }
  }

  // ── 3. Evrak No: "Konu :" sonrası ──────────────────────────────────
  for (let i = 0; i < lines.length; i++) {
    const line = lines[i]
    const m = line.match(/^\s*K[o0aO]nu\s*[:;.,]?\s*(.*)$/i)
    if (m) {
      let val = m[1].replace(/^[:;.,\s]+/, '').replace(/\s+/g, ' ').trim()
      
      // Konu birden fazla satıra yayılmış olabilir
      for (let j = i + 1; j < Math.min(lines.length, i + 4); j++) {
        const nextLine = lines[j].trim()
        if (!nextLine) break // Boş satıra gelindiyse konu bitmiştir
        // Başka bir bölüme geçildiyse (İlgi, T.C., vs) veya başlık gibi büyük harfleyse çık
        if (/^(İlgi|Sayı|T\.C\.|Evrak|Tarih)\b/i.test(nextLine)) break
        if (/^[A-Z0-9ŞÇÖĞÜİ\s]+$/.test(nextLine) && nextLine.length > 15) break // Örn: SİBER SUÇLARLA MÜCADELE
        
        val += (val ? ' ' : '') + nextLine
      }
      
      val = val.trim()
      if (val) {
        result.sorusturmaNo = val
        break
      }
    }
  }

  // ── 4. Talep Eden Birim: T.C. altındaki ilçe ─────────────────────
  // Sadece başlık bölgesine bakılır (gövdede "Niksar Cumhuriyet..." geçebilir)
  const tcIdx = lines.findIndex(l => /^[Tt]\s*[.,]?\s*[Cc]\s*[.,]?$/.test(l))
  const headerStart = tcIdx >= 0 ? tcIdx + 1 : 0
  let headerEnd = sayiIdx > headerStart ? sayiIdx : Math.min(lines.length, headerStart + 4)
  if (headerEnd - headerStart > 6) headerEnd = headerStart + 6

  const findIlce = (from: number, to: number): string | null => {
    for (let i = from; i < to; i++) {
      const nl = normLines[i]
      for (const { key, ilce } of ILCE_KEYS) {
        if (new RegExp(`(^|[^a-z])${key}([^a-z]|$)`).test(nl)) return ilce
      }
    }
    return null
  }

  let ilce = findIlce(headerStart, headerEnd)
  if (!ilce && tcIdx === -1) ilce = findIlce(0, Math.min(lines.length, 5))

  if (ilce) {
    const ilceName: string = ilce
    const unit = ONL_REQUESTING_UNITS.find(u => u.startsWith(ilceName + ' '))
    result.savcilik = unit || `${ilceName} İlçe Emniyet Müdürlüğü`
  } else {
    // ── İl merkezi (TOKAT VALİLİĞİ İl Emniyet Müdürlüğü) evrakı ──
    // Birim, imza bloğundaki unvan satırından alınır:
    //     Yunus Emre EKİNCİ
    //     Güvenlik Şube Müdür V.   ← buradan "Güvenlik Şube Müdürlüğü"
    //     Komiser
    result.savcilik = findBirimFromSignature(lines, normLines)
  }

  return result
}

/** Karşılaştırma için: normalize + noktalama → boşluk */
function normUnit(s: string): string {
  return normalizeOCR(s).replace(/[^a-z0-9]+/g, ' ').replace(/\s+/g, ' ').trim()
}

/** Birim adından unvan ekini at: "Güvenlik Şube Müdürlüğü" → "guvenlik" */
const UNIT_SUFFIX_RE = /\s+(sube mudurlugu|buro amirligi|polis merkezi amirligi|ilce emniyet mudurlugu|ilce emniyet amirligi)$/

function findBirimFromSignature(lines: string[], normLines: string[]): string | null {
  // İl merkezindeki birimler (ilçe birimleri hariç), anahtar = ek atılmış ad
  const candidates = ONL_REQUESTING_UNITS
    .filter(u => !/İlçe Emniyet/.test(u))
    .map(u => ({ unit: u as string, key: normUnit(u).replace(UNIT_SUFFIX_RE, '') }))
    .filter(c => c.key.length > 0)

  // Özel eşleşmeler için kısaltmalar
  const ALIASES: Array<{ alias: string; unit: string }> = [
    { alias: 'medya halk', unit: 'Medya - Halkla İlişkiler Ve Protokol Şube Müdürlüğü' },
    { alias: 'gop', unit: 'Gazi Osman Paşa Polis Merkezi Amirliği' },
    { alias: 'gazi osman pasa', unit: 'Gazi Osman Paşa Polis Merkezi Amirliği' },
  ]

  // Sondan başa: imza bloğu belgenin sonundadır. Kısa ve unvan içeren satırlar aranır.
  const start = Math.max(0, lines.length - 15)
  for (let i = lines.length - 1; i >= start; i--) {
    if (lines[i].length > 60) continue
    const nl = normUnit(normLines[i])
    
    // Alias kontrolü önce (kısaltmalar veya özel durumlar için)
    for (const a of ALIASES) {
      if (nl.includes(a.alias)) return a.unit
    }

    if (!/(mudur|amir)/.test(nl)) continue
    if (nl.includes('siber')) continue // muhatap satırı (SİBER SUÇLARLA MÜCADELE ŞUBE MÜDÜRLÜĞÜNE)

    // En uzun eşleşen anahtar kazanır (örn. "ozel guvenlik" > "guvenlik")
    let best: { unit: string; key: string } | null = null
    for (const c of candidates) {
      if (new RegExp(`(^| )${c.key}( |$)`).test(nl) && (!best || c.key.length > best.key.length)) {
        best = c
      }
    }
    if (best) return best.unit
  }
  return null
}
