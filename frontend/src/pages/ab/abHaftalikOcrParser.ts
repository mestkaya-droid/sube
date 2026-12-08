/**
 * abHaftalikOcrParser.ts
 *
 * Adli Bilişim Büro Amirliği — Haftalık İstatistik Excel Tablosu
 * Izgara Tabanlı Hücre OCR Okuyucu ve Ayrıştırıcı
 *
 * Desteklenen tablo düzeni:
 *   Satır 0 (Opsiyonel): "05.11.2026 - 12.11.2026 Tarihleri Arası Biten -Gelen Materyal Sayıları"
 *   Satır 1 (Opsiyonel): [Etiket] | Şahıs | Cep telefonu | Sim Kart | H. Kartı | Tablet | PC ve HDD | Flash Disk | Hafıza Kartı | Fotoğraf Makinası, Mp3 Çalar, ... | Toplam
 *   Satır 2: Yeni Gelen  | 8 | 13 | 13 | 4 |   | 6 | 1 |   | 1 | 38
 *   Satır 3: Biten       | 14 | 15 | 17 |   | 1 | 5 | 1 |   |   | 39
 */

import Tesseract from 'tesseract.js'
import { ABHaftalikHareket, calcHareketBitenMateryal, calcHareketYeniMateryal } from './abTypesAndHelpers'

export interface ABHaftalikOcrRowValues {
  sahis: number
  cep_telefonu: number
  sim_kart: number
  mobil_hafiza: number
  tablet: number
  pc_hdd: number
  flash_disk: number
  veri_hafiza: number
  diger_veri: number
}

export interface ABHaftalikOcrResult {
  baslangic_tarihi: string | null
  bitis_tarihi: string | null
  yeni: ABHaftalikOcrRowValues
  biten: ABHaftalikOcrRowValues
  yeniToplamOkunan: number | null
  bitenToplamOkunan: number | null
  yeniToplamHesaplanan: number
  bitenToplamHesaplanan: number
  yeniDogrulandi: boolean | null
  bitenDogrulandi: boolean | null
  mode: 'grid' | 'fallback'
  rawText: string
}

export function createEmptyOcrRow(): ABHaftalikOcrRowValues {
  return {
    sahis: 0,
    cep_telefonu: 0,
    sim_kart: 0,
    mobil_hafiza: 0,
    tablet: 0,
    pc_hdd: 0,
    flash_disk: 0,
    veri_hafiza: 0,
    diger_veri: 0,
  }
}

export function calcOcrRowMateryalToplam(r: ABHaftalikOcrRowValues): number {
  return (
    (Number(r.cep_telefonu) || 0) +
    (Number(r.sim_kart) || 0) +
    (Number(r.mobil_hafiza) || 0) +
    (Number(r.tablet) || 0) +
    (Number(r.pc_hdd) || 0) +
    (Number(r.flash_disk) || 0) +
    (Number(r.veri_hafiza) || 0) +
    (Number(r.diger_veri) || 0)
  )
}

export function ocrResultToHareket(res: ABHaftalikOcrResult): ABHaftalikHareket {
  return {
    yeni_sahis: Number(res.yeni.sahis) || 0,
    biten_sahis: Number(res.biten.sahis) || 0,
    yeni_cep_telefonu: Number(res.yeni.cep_telefonu) || 0,
    biten_cep_telefonu: Number(res.biten.cep_telefonu) || 0,
    yeni_sim_kart: Number(res.yeni.sim_kart) || 0,
    biten_sim_kart: Number(res.biten.sim_kart) || 0,
    yeni_mobil_hafiza: Number(res.yeni.mobil_hafiza) || 0,
    biten_mobil_hafiza: Number(res.biten.mobil_hafiza) || 0,
    yeni_tablet: Number(res.yeni.tablet) || 0,
    biten_tablet: Number(res.biten.tablet) || 0,
    yeni_pc_hdd: Number(res.yeni.pc_hdd) || 0,
    biten_pc_hdd: Number(res.biten.pc_hdd) || 0,
    yeni_flash_disk: Number(res.yeni.flash_disk) || 0,
    biten_flash_disk: Number(res.biten.flash_disk) || 0,
    yeni_veri_hafiza: Number(res.yeni.veri_hafiza) || 0,
    biten_veri_hafiza: Number(res.biten.veri_hafiza) || 0,
    yeni_diger_veri: Number(res.yeni.diger_veri) || 0,
    biten_diger_veri: Number(res.biten.diger_veri) || 0,
  }
}

/* ═══════════════════════════════════════════════════════════
   GÖRÜNTÜ YÜKLEME & IZGARA TESPİTİ (CANVAS PİKSEL ANALİZİ)
═══════════════════════════════════════════════════════════ */

function loadImage(src: string): Promise<HTMLImageElement> {
  return new Promise((resolve, reject) => {
    const img = new Image()
    img.onload = () => resolve(img)
    img.onerror = reject
    img.src = src
  })
}

/** Ardışık çizgi indekslerini tek çizgi merkezine birleştirir */
function clusterIndices(indices: number[], maxGap = 3): number[] {
  if (!indices.length) return []
  const clusters: number[][] = [[indices[0]]]
  for (let i = 1; i < indices.length; i++) {
    const last = clusters[clusters.length - 1]
    if (indices[i] - last[last.length - 1] <= maxGap) {
      last.push(indices[i])
    } else {
      clusters.push([indices[i]])
    }
  }
  return clusters.map((c) => Math.round((c[0] + c[c.length - 1]) / 2))
}

interface DetectedGrid {
  hLines: number[]
  vLines: number[]
  tableLeft: number
  tableRight: number
  tableTop: number
  tableBottom: number
}

/**
 * Siyah tablo kenarlıklarını yatay ve dikey piksel projeksiyonuyla tespit eder.
 * Başlık satırı birleşik hücre olduğu için dikey çizgileri 2. yatay çizgiden itibaren arar.
 */
function detectTableGrid(canvas: HTMLCanvasElement): DetectedGrid | null {
  const ctx = canvas.getContext('2d')!
  const w = canvas.width
  const h = canvas.height
  const imgData = ctx.getImageData(0, 0, w, h).data

  const isDark = (x: number, y: number): boolean => {
    const idx = (y * w + x) * 4
    const lum = 0.299 * imgData[idx] + 0.587 * imgData[idx + 1] + 0.114 * imgData[idx + 2]
    return lum < 125
  }

  // 1. Yatay çizgileri bul (görüntü genişliğinin >= %45'i siyah olan satırlar)
  const hCounts = new Int32Array(h)
  for (let y = 0; y < h; y++) {
    let cnt = 0
    for (let x = 0; x < w; x++) {
      if (isDark(x, y)) cnt++
    }
    hCounts[y] = cnt
  }

  let maxHCount = 0
  for (let y = 0; y < h; y++) {
    if (hCounts[y] > maxHCount) maxHCount = hCounts[y]
  }
  if (maxHCount < w * 0.4) return null

  const hThreshold = Math.max(w * 0.4, maxHCount * 0.82)
  const rawHLines: number[] = []
  for (let y = 0; y < h; y++) {
    if (hCounts[y] >= hThreshold) rawHLines.push(y)
  }
  const hLines = clusterIndices(rawHLines, 4)
  if (hLines.length < 3) return null

  const tableTop = hLines[0]
  const tableBottom = hLines[hLines.length - 1]

  // Tablo sol-sağ sınırını yatay çizgiler üzerinden belirle
  let tableLeft = w
  let tableRight = 0
  for (const hy of hLines) {
    for (let x = 0; x < w; x++) {
      if (isDark(x, hy)) {
        if (x < tableLeft) tableLeft = x
        if (x > tableRight) tableRight = x
      }
    }
  }
  if (tableRight - tableLeft < w * 0.4) return null

  // 2. Dikey çizgileri bul:
  // 4 satırlı tabloda (hLines.length >= 5) ilk satır birleşik başlık olduğu için
  // dikey çizgiler hLines[1]..tableBottom arasında kesintisiz uzanır.
  const vScanTop = hLines.length >= 5 ? hLines[1] : tableTop
  const vScanBottom = tableBottom
  const vSpan = vScanBottom - vScanTop + 1
  if (vSpan < 16) return null

  const vCounts = new Int32Array(w)
  for (let x = Math.max(0, tableLeft - 2); x <= Math.min(w - 1, tableRight + 2); x++) {
    let cnt = 0
    for (let y = vScanTop; y <= vScanBottom; y++) {
      if (isDark(x, y)) cnt++
    }
    vCounts[x] = cnt
  }

  const vThreshold = vSpan * 0.65
  const rawVLines: number[] = []
  for (let x = Math.max(0, tableLeft - 2); x <= Math.min(w - 1, tableRight + 2); x++) {
    if (vCounts[x] >= vThreshold) rawVLines.push(x)
  }
  const vLines = clusterIndices(rawVLines, 4)

  // En az 10 sütun (11 dikey çizgi: Etiket + 9 veri sütunu; 11 sütun = 12 dikey çizgi: + Toplam)
  if (vLines.length < 11) return null

  return { hLines, vLines, tableLeft, tableRight, tableTop, tableBottom }
}

/**
 * Tek bir hücreyi kenar çizgilerinden arındırır, boş olup olmadığını kontrol eder
 * ve doluysa Tesseract için 4x büyütülmüş + beyaz çerçeveli DataURL üretir.
 */
function prepareCellForOcr(
  srcCanvas: HTMLCanvasElement,
  x1: number,
  y1: number,
  x2: number,
  y2: number,
  options?: { isHeader?: boolean; isLabel?: boolean }
): { isEmpty: boolean; dataUrl: string } {
  const cellW = x2 - x1
  const cellH = y2 - y1
  if (cellW < 6 || cellH < 6) return { isEmpty: true, dataUrl: '' }

  // Siyah kenar çizgilerini tamamen dışarıda bırakmak için içe gir
  const insetX = Math.min(Math.max(3, Math.floor(cellW * 0.04)), Math.floor(cellW * 0.18))
  const insetY = Math.min(Math.max(3, Math.floor(cellH * 0.12)), Math.floor(cellH * 0.22))

  const sx = x1 + insetX
  const sy = y1 + insetY
  const sw = Math.max(2, cellW - insetX * 2)
  const sh = Math.max(2, cellH - insetY * 2)

  // Ham hücre piksellerini incele (boş hücre kontrolü)
  const rawCanvas = document.createElement('canvas')
  rawCanvas.width = sw
  rawCanvas.height = sh
  const rawCtx = rawCanvas.getContext('2d')!
  rawCtx.drawImage(srcCanvas, sx, sy, sw, sh, 0, 0, sw, sh)

  const id = rawCtx.getImageData(0, 0, sw, sh)
  const d = id.data
  let darkCount = 0
  for (let i = 0; i < d.length; i += 4) {
    const lum = 0.299 * d[i] + 0.587 * d[i + 1] + 0.114 * d[i + 2]
    if (lum < 165) darkCount++
  }

  // Boş hücrelerde hiç mürekkep pikseli olmaz (<= 3 piksel gürültü elenir)
  if (darkCount <= 3) {
    return { isEmpty: true, dataUrl: '' }
  }

  // Büyütme faktörü (metin/rakam yüksekliğini ~70-90px bandına getir)
  const targetHeight = options?.isHeader ? 72 : 84
  const scale = Math.min(5, Math.max(3, Math.ceil(targetHeight / Math.max(12, sh))))
  const pad = options?.isLabel || options?.isHeader ? 18 : 26

  const out = document.createElement('canvas')
  out.width = sw * scale + pad * 2
  out.height = sh * scale + pad * 2
  const outCtx = out.getContext('2d')!
  outCtx.fillStyle = '#ffffff'
  outCtx.fillRect(0, 0, out.width, out.height)
  outCtx.imageSmoothingEnabled = true
  outCtx.imageSmoothingQuality = 'high'
  outCtx.drawImage(rawCanvas, 0, 0, sw, sh, pad, pad, sw * scale, sh * scale)

  // Yumuşak kontrast artırımı (arka planı saf beyaz, yazıyı koyu siyah yap)
  const outId = outCtx.getImageData(0, 0, out.width, out.height)
  const od = outId.data
  for (let i = 0; i < od.length; i += 4) {
    let lum = 0.299 * od[i] + 0.587 * od[i + 1] + 0.114 * od[i + 2]
    if (lum > 205) {
      lum = 255
    } else {
      lum = Math.max(0, Math.round((lum - 45) * 1.35))
    }
    od[i] = od[i + 1] = od[i + 2] = lum
  }
  outCtx.putImageData(outId, 0, 0)

  return { isEmpty: false, dataUrl: out.toDataURL('image/png') }
}

/* ═══════════════════════════════════════════════════════════
   TARİH VE SAYI AYRIŞTIRMA YARDIMCILARI
═══════════════════════════════════════════════════════════ */

function extractDateRangeFromText(text: string): {
  baslangic: string | null
  bitis: string | null
} {
  // OCR'ın tarih içindeki yaygın karakter karışıklıklarını düzelt
  const cleaned = text
    .replace(/[Oo]/g, '0')
    .replace(/[Il|]/g, '1')
    .replace(/[,]/g, '.')

  const matches = cleaned.match(/\b(\d{1,2})[./-](\d{1,2})[./-](\d{4})\b/g)
  if (!matches || matches.length === 0) {
    return { baslangic: null, bitis: null }
  }

  const normalizeDate = (raw: string): string | null => {
    const m = raw.match(/^(\d{1,2})[./-](\d{1,2})[./-](\d{4})$/)
    if (!m) return null
    const dd = Number(m[1])
    const mm = Number(m[2])
    const yyyy = Number(m[3])
    if (dd < 1 || dd > 31 || mm < 1 || mm > 12 || yyyy < 2010 || yyyy > 2050) return null
    return `${String(dd).padStart(2, '0')}.${String(mm).padStart(2, '0')}.${yyyy}`
  }

  const validDates = matches.map(normalizeDate).filter((d): d is string => Boolean(d))
  if (validDates.length >= 2) {
    return { baslangic: validDates[0], bitis: validDates[1] }
  }
  if (validDates.length === 1) {
    return { baslangic: null, bitis: validDates[0] }
  }
  return { baslangic: null, bitis: null }
}

function parseCellInt(text: string): number {
  const digits = String(text || '').replace(/[^\d]/g, '')
  if (!digits) return 0
  const n = parseInt(digits, 10)
  return Number.isFinite(n) ? n : 0
}

function detectRowKind(labelText: string): 'yeni' | 'biten' | 'unknown' {
  const norm = String(labelText || '')
    .toLocaleLowerCase('tr-TR')
    .replace(/[^a-zçğıöşü]/g, '')
  if (norm.includes('yeni') || norm.includes('gelen')) return 'yeni'
  if (norm.includes('biten') || norm.includes('bit')) return 'biten'
  return 'unknown'
}

const DATA_FIELD_KEYS: (keyof ABHaftalikOcrRowValues)[] = [
  'sahis',
  'cep_telefonu',
  'sim_kart',
  'mobil_hafiza',
  'tablet',
  'pc_hdd',
  'flash_disk',
  'veri_hafiza',
  'diger_veri',
]

/* ═══════════════════════════════════════════════════════════
   ANA OCR MOTORU (IZGARA + YEDEK METİN MODU)
═══════════════════════════════════════════════════════════ */

export async function runAbHaftalikOcr(
  imageDataUrl: string,
  onProgress?: (percent: number, msg: string) => void
): Promise<ABHaftalikOcrResult> {
  const report = (p: number, m: string) => {
    if (onProgress) onProgress(p, m)
  }

  report(5, 'Görüntü yükleniyor...')
  const img = await loadImage(imageDataUrl)

  const srcCanvas = document.createElement('canvas')
  srcCanvas.width = img.naturalWidth
  srcCanvas.height = img.naturalHeight
  const srcCtx = srcCanvas.getContext('2d')!
  srcCtx.drawImage(img, 0, 0)

  report(12, 'Tablo ızgarası analiz ediliyor...')
  const grid = detectTableGrid(srcCanvas)

  report(18, 'Offline OCR motoru hazırlanıyor...')
  const worker = await Tesseract.createWorker('tur', 1, {
    workerPath: '/tesseract/worker.min.js',
    corePath: '/tesseract/tesseract-core.wasm.js',
    langPath: '/tesseract',
  })

  try {
    // ── MOD 1: IZGARA TABANLI HÜCRE OKUMA (YÜKSEK DOĞRULUK) ──
    if (grid) {
      const { hLines, vLines, tableLeft, tableRight } = grid
      const rowCount = hLines.length - 1
      const colCount = vLines.length - 1

      // Satır indekslerini belirle:
      // 4 satır: 0=Başlık(Tarih), 1=Sütun Adları, 2=Veri1, 3=Veri2
      // 3 satır: 0=Sütun Adları, 1=Veri1, 2=Veri2
      // 2 satır: 0=Veri1, 1=Veri2
      const hasTitleRow = rowCount >= 4
      const dataRow1Idx = rowCount - 2
      const dataRow2Idx = rowCount - 1
      const hasTotalCol = colCount >= 11

      const rawLogs: string[] = [
        `[IZGARA TESPİT EDİLDİ] ${rowCount} satır × ${colCount} sütun`,
      ]

      // 1. Başlık satırından tarih aralığını oku
      let baslangic_tarihi: string | null = null
      let bitis_tarihi: string | null = null
      if (hasTitleRow) {
        report(24, 'Tarih aralığı başlığı okunuyor...')
        const titleCell = prepareCellForOcr(
          srcCanvas,
          tableLeft,
          hLines[0],
          tableRight,
          hLines[1],
          { isHeader: true }
        )
        if (!titleCell.isEmpty) {
          await worker.setParameters({
            tessedit_pageseg_mode: '7' as any,
            tessedit_char_whitelist: '',
          })
          const { data } = await worker.recognize(titleCell.dataUrl)
          const titleTxt = data.text.trim()
          rawLogs.push(`Başlık: ${titleTxt}`)
          const dates = extractDateRangeFromText(titleTxt)
          baslangic_tarihi = dates.baslangic
          bitis_tarihi = dates.bitis
        }
      }

      // 2. Veri satırlarının etiketlerini oku (Yeni Gelen / Biten)
      report(32, 'Satır başlıkları (Yeni Gelen / Biten) tespit ediliyor...')
      await worker.setParameters({
        tessedit_pageseg_mode: '7' as any,
        tessedit_char_whitelist: '',
      })

      const readLabel = async (rIdx: number): Promise<string> => {
        const cell = prepareCellForOcr(
          srcCanvas,
          vLines[0],
          hLines[rIdx],
          vLines[1],
          hLines[rIdx + 1],
          { isLabel: true }
        )
        if (cell.isEmpty) return ''
        const { data } = await worker.recognize(cell.dataUrl)
        return data.text.trim()
      }

      const label1 = await readLabel(dataRow1Idx)
      const label2 = await readLabel(dataRow2Idx)
      rawLogs.push(`Satır 1 Etiket: "${label1}" | Satır 2 Etiket: "${label2}"`)

      const rawKind1 = detectRowKind(label1)
      const rawKind2 = detectRowKind(label2)
      let kind1: 'yeni' | 'biten' = 'yeni'
      let kind2: 'yeni' | 'biten' = 'biten'
      if (rawKind1 === 'biten' || rawKind2 === 'yeni') {
        if (rawKind1 !== rawKind2) {
          kind1 = 'biten'
          kind2 = 'yeni'
        }
      }

      // 3. Veri hücrelerini sadece rakam filtresiyle tek tek oku
      const yeni = createEmptyOcrRow()
      const biten = createEmptyOcrRow()
      let yeniToplamOkunan: number | null = null
      let bitenToplamOkunan: number | null = null

      const maxColToRead = Math.min(colCount - 1, hasTotalCol ? 10 : 9)
      const totalCells = 2 * maxColToRead
      let doneCells = 0

      await worker.setParameters({
        tessedit_pageseg_mode: '7' as any,
        tessedit_char_whitelist: '0123456789',
      })

      const readNumericCell = async (rIdx: number, cIdx: number): Promise<number> => {
        const cell = prepareCellForOcr(
          srcCanvas,
          vLines[cIdx],
          hLines[rIdx],
          vLines[cIdx + 1],
          hLines[rIdx + 1]
        )
        if (cell.isEmpty) return 0

        await worker.setParameters({
          tessedit_pageseg_mode: '7' as any,
          tessedit_char_whitelist: '0123456789',
        })
        let res = await worker.recognize(cell.dataUrl)
        let val = parseCellInt(res.data.text)

        // Tek basamaklı rakamlar (1, 4, 6, 8 vb.) PSM 7'de boş dönerse PSM 10 (tek karakter) dene
        if (val === 0 && !res.data.text.trim().includes('0')) {
          await worker.setParameters({
            tessedit_pageseg_mode: '10' as any,
            tessedit_char_whitelist: '0123456789',
          })
          res = await worker.recognize(cell.dataUrl)
          val = parseCellInt(res.data.text)
        }
        return val
      }

      const rowSpecs: Array<{ rIdx: number; target: ABHaftalikOcrRowValues; kind: 'yeni' | 'biten' }> = [
        { rIdx: dataRow1Idx, target: kind1 === 'yeni' ? yeni : biten, kind: kind1 },
        { rIdx: dataRow2Idx, target: kind2 === 'yeni' ? yeni : biten, kind: kind2 },
      ]

      for (const spec of rowSpecs) {
        const rowLogNums: string[] = []
        for (let c = 1; c <= maxColToRead; c++) {
          const val = await readNumericCell(spec.rIdx, c)
          doneCells++
          const pct = Math.round(38 + (doneCells / totalCells) * 58)
          report(
            pct,
            `${spec.kind === 'yeni' ? 'Yeni Gelen' : 'Biten'} hücreleri okunuyor (${doneCells}/${totalCells})...`
          )

          if (c <= 9) {
            const key = DATA_FIELD_KEYS[c - 1]
            spec.target[key] = val
            rowLogNums.push(`${key}=${val}`)
          } else if (c === 10) {
            if (spec.kind === 'yeni') yeniToplamOkunan = val
            else bitenToplamOkunan = val
            rowLogNums.push(`TOPLAM=${val}`)
          }
        }
        rawLogs.push(`${spec.kind === 'yeni' ? 'Yeni Gelen' : 'Biten'}: ${rowLogNums.join(', ')}`)
      }

      const yeniToplamHesaplanan = calcOcrRowMateryalToplam(yeni)
      const bitenToplamHesaplanan = calcOcrRowMateryalToplam(biten)

      report(100, 'Tablo taraması tamamlandı!')
      return {
        baslangic_tarihi,
        bitis_tarihi,
        yeni,
        biten,
        yeniToplamOkunan,
        bitenToplamOkunan,
        yeniToplamHesaplanan,
        bitenToplamHesaplanan,
        yeniDogrulandi:
          yeniToplamOkunan !== null ? yeniToplamHesaplanan === yeniToplamOkunan : null,
        bitenDogrulandi:
          bitenToplamOkunan !== null ? bitenToplamHesaplanan === bitenToplamOkunan : null,
        mode: 'grid',
        rawText: rawLogs.join('\n'),
      }
    }

    // ── MOD 2: YEDEK METİN MODU (IZGARA ÇİZGİSİ TESPİT EDİLEMEZSE) ──
    report(35, 'Izgara bulunamadı, genel satır OCR modu çalışıyor...')
    const scale = 2.5
    const up = document.createElement('canvas')
    up.width = Math.round(srcCanvas.width * scale)
    up.height = Math.round(srcCanvas.height * scale)
    const upCtx = up.getContext('2d')!
    upCtx.fillStyle = '#ffffff'
    upCtx.fillRect(0, 0, up.width, up.height)
    upCtx.imageSmoothingEnabled = true
    upCtx.imageSmoothingQuality = 'high'
    upCtx.drawImage(srcCanvas, 0, 0, up.width, up.height)

    await worker.setParameters({
      tessedit_pageseg_mode: '6' as any,
      tessedit_char_whitelist: '',
    })
    const { data } = await worker.recognize(up.toDataURL('image/png'))
    const fullText = data.text || ''
    const dates = extractDateRangeFromText(fullText)

    const yeni = createEmptyOcrRow()
    const biten = createEmptyOcrRow()
    let yeniToplamOkunan: number | null = null
    let bitenToplamOkunan: number | null = null

    const lines = fullText
      .split(/\r?\n/)
      .map((l) => l.trim())
      .filter(Boolean)

    const fillFromLine = (line: string, target: ABHaftalikOcrRowValues): number | null => {
      const nums = (line.match(/\d+/g) || []).map((n) => parseInt(n, 10))
      if (nums.length === 0) return null
      // İlk sayı Şahıs, son sayı 10 adet varsa Toplam
      const hasTot = nums.length >= 10
      const dataNums = hasTot ? nums.slice(0, 9) : nums
      dataNums.forEach((v, idx) => {
        if (idx < DATA_FIELD_KEYS.length) {
          target[DATA_FIELD_KEYS[idx]] = v
        }
      })
      return hasTot ? nums[nums.length - 1] : null
    }

    for (const line of lines) {
      const low = line.toLocaleLowerCase('tr-TR')
      if (low.includes('yeni') && low.includes('gelen')) {
        yeniToplamOkunan = fillFromLine(line, yeni)
      } else if (/^biten\b/.test(low) || (low.includes('biten') && !low.includes('tarih'))) {
        bitenToplamOkunan = fillFromLine(line, biten)
      }
    }

    const yeniToplamHesaplanan = calcOcrRowMateryalToplam(yeni)
    const bitenToplamHesaplanan = calcOcrRowMateryalToplam(biten)

    report(100, 'Tarama tamamlandı!')
    return {
      baslangic_tarihi: dates.baslangic,
      bitis_tarihi: dates.bitis,
      yeni,
      biten,
      yeniToplamOkunan,
      bitenToplamOkunan,
      yeniToplamHesaplanan,
      bitenToplamHesaplanan,
      yeniDogrulandi:
        yeniToplamOkunan !== null ? yeniToplamHesaplanan === yeniToplamOkunan : null,
      bitenDogrulandi:
        bitenToplamOkunan !== null ? bitenToplamHesaplanan === bitenToplamOkunan : null,
      mode: 'fallback',
      rawText: `[YEDEK METİN MODU]\n${fullText}`,
    }
  } finally {
    await worker.terminate()
  }
}

export function recalcOcrResultTotals(res: ABHaftalikOcrResult): ABHaftalikOcrResult {
  const h = ocrResultToHareket(res)
  const yeniToplamHesaplanan = calcHareketYeniMateryal(h)
  const bitenToplamHesaplanan = calcHareketBitenMateryal(h)
  return {
    ...res,
    yeniToplamHesaplanan,
    bitenToplamHesaplanan,
    yeniDogrulandi:
      res.yeniToplamOkunan !== null ? yeniToplamHesaplanan === res.yeniToplamOkunan : null,
    bitenDogrulandi:
      res.bitenToplamOkunan !== null ? bitenToplamHesaplanan === res.bitenToplamOkunan : null,
  }
}
