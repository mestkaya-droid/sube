/**
 * Adli İstatistik (Tokat Adli İstatistik Web Ekranı) Görsel Kutu Algılama & OCR Motoru
 *
 * Üst tablo (Haftalık Girilen Adres / Personel / 15 Temmuz Sonrası Bekleyen) hariç tutularak:
 *   Satır 1 (10 kutu): Hard Disk + GB, Cep Tel/Tablet + GB, Hafıza Kartı + GB, Sim Kart + GB, Fotoğraf Mak. + GB
 *   Satır 2 (12 kutu): Kamera + GB, CD/DVD + GB, Flash Bellek + GB, Kart Kopyalama (ATM) + GB, Laptop + GB, DİĞER + GB
 *   Satır 3  (4 kutu): İmajı Alınıp Henüz İncelenmesi Yapılmamış -> Mobil + GB, HDD ve Diğer + GB
 *   Satır 4  (2 kutu): Haftalık Yeni Gelen Materyal Sayısı -> ADET, BOYUT - GB
 * alanlarını otomatik algılar ve yerel Tesseract.js ile okur.
 */

import Tesseract from 'tesseract.js'

export interface ABOcrRawCell {
  key: string
  label: string
  group: 'incelenen' | 'imaj' | 'yeni_gelen'
  rowIndex: number
  colIndex: number
  isGb: boolean
  value: number | null
  rawText: string
  box: { x1: number; y1: number; x2: number; y2: number }
}

export interface ParsedABStatOCR {
  cells: ABOcrRawCell[]
  // Form & Boyut eşleştirmeleri
  biten_pc_hdd: number
  biten_cep_telefonu: number
  biten_mobil_hafiza: number
  biten_sim_kart: number
  biten_flash_disk: number
  detay_fotograf: number
  detay_cd_dvd: number
  detay_dvr: number
  detay_mp3_diger: number
  imaji_alinan: number
  yeni_gelen_kontrol_adet: number
  // Boyut (GB) alanları
  gb_hard_disk: number
  gb_cep_telefonu_tablet_pc: number
  gb_hafiza_karti: number
  gb_sim_kart: number
  gb_fotograf_makinasi: number
  gb_kamera: number
  gb_cd_dvd: number
  gb_flash_bellek: number
  gb_kart_kopyalama_aparati: number
  gb_laptop: number
  gb_diger: number
  imaj_mobil_adet: number
  imaj_mobil_gb: number
  imaj_hdd_diger_adet: number
  imaj_hdd_diger_gb: number
  yeni_gelen_gb: number
  // İstatistik & Debug
  detectedRowCount: number
  readSuccessCount: number
  totalExpectedCount: number
  skippedUpperTable: boolean
  annotatedPreviewUrl: string
  rawDebugText: string
}

interface CellSpec {
  key: string
  label: string
  group: 'incelenen' | 'imaj' | 'yeni_gelen'
  isGb: boolean
}

const ROW_SPECS: CellSpec[][] = [
  // Satır 1 — 10 kutu
  [
    { key: 'r1_hard_disk', label: 'Hard Disk (Adet)', group: 'incelenen', isGb: false },
    { key: 'r1_hard_disk_gb', label: 'Hard Disk (GB)', group: 'incelenen', isGb: true },
    { key: 'r1_cep_tel', label: 'Cep Tel / Tablet PC (Adet)', group: 'incelenen', isGb: false },
    { key: 'r1_cep_tel_gb', label: 'Cep Tel / Tablet PC (GB)', group: 'incelenen', isGb: true },
    { key: 'r1_hafiza', label: 'Hafıza Kartı (Adet)', group: 'incelenen', isGb: false },
    { key: 'r1_hafiza_gb', label: 'Hafıza Kartı (GB)', group: 'incelenen', isGb: true },
    { key: 'r1_sim', label: 'Sim Kart (Adet)', group: 'incelenen', isGb: false },
    { key: 'r1_sim_gb', label: 'Sim Kart (GB)', group: 'incelenen', isGb: true },
    { key: 'r1_foto', label: 'Fotoğraf Makinası (Adet)', group: 'incelenen', isGb: false },
    { key: 'r1_foto_gb', label: 'Fotoğraf Makinası (GB)', group: 'incelenen', isGb: true },
  ],
  // Satır 2 — 12 kutu
  [
    { key: 'r2_kamera', label: 'Kamera (Adet)', group: 'incelenen', isGb: false },
    { key: 'r2_kamera_gb', label: 'Kamera (GB)', group: 'incelenen', isGb: true },
    { key: 'r2_cddvd', label: 'CD/DVD (Adet)', group: 'incelenen', isGb: false },
    { key: 'r2_cddvd_gb', label: 'CD/DVD (GB)', group: 'incelenen', isGb: true },
    { key: 'r2_flash', label: 'Flash Bellek (Adet)', group: 'incelenen', isGb: false },
    { key: 'r2_flash_gb', label: 'Flash Bellek (GB)', group: 'incelenen', isGb: true },
    { key: 'r2_kart_kopya', label: 'Kart Kopyalama ATM (Adet)', group: 'incelenen', isGb: false },
    { key: 'r2_kart_kopya_gb', label: 'Kart Kopyalama ATM (GB)', group: 'incelenen', isGb: true },
    { key: 'r2_laptop', label: 'Laptop (Adet)', group: 'incelenen', isGb: false },
    { key: 'r2_laptop_gb', label: 'Laptop (GB)', group: 'incelenen', isGb: true },
    { key: 'r2_diger', label: 'DİĞER (Adet)', group: 'incelenen', isGb: false },
    { key: 'r2_diger_gb', label: 'DİĞER (GB)', group: 'incelenen', isGb: true },
  ],
  // Satır 3 — 4 kutu (İmajı Alınıp Henüz İncelenmesi Yapılmamış)
  [
    { key: 'r3_imaj_mobil', label: 'İmajı Alınan Mobil (Adet)', group: 'imaj', isGb: false },
    { key: 'r3_imaj_mobil_gb', label: 'İmajı Alınan Mobil (GB)', group: 'imaj', isGb: true },
    { key: 'r3_imaj_hdd', label: 'İmajı Alınan HDD ve Diğer (Adet)', group: 'imaj', isGb: false },
    { key: 'r3_imaj_hdd_gb', label: 'İmajı Alınan HDD ve Diğer (GB)', group: 'imaj', isGb: true },
  ],
  // Satır 4 — 2 kutu (Haftalık Yeni Gelen)
  [
    { key: 'r4_yeni_adet', label: 'Haftalık Yeni Gelen (ADET)', group: 'yeni_gelen', isGb: false },
    { key: 'r4_yeni_gb', label: 'Haftalık Yeni Gelen (GB)', group: 'yeni_gelen', isGb: true },
  ],
]

function loadImage(src: string): Promise<HTMLImageElement> {
  return new Promise((res, rej) => {
    const img = new Image()
    img.onload = () => res(img)
    img.onerror = rej
    img.src = src
  })
}

export function parseNumericText(raw: string, allowDecimal: boolean): number | null {
  const s = raw.replace(/[^\d.,]/g, '').trim()
  if (!s || !/\d/.test(s)) return null

  if (!allowDecimal) {
    // Tam sayı: sadece tüm rakamları birleştir (ör. 1.250 -> 1250)
    const digits = s.replace(/[.,]/g, '')
    const n = parseInt(digits, 10)
    return Number.isFinite(n) ? n : null
  }

  // GB (ondalıklı olabilir): "1.250,5" veya "128.5" veya "0"
  let normalized = s
  if (normalized.includes(',') && normalized.includes('.')) {
    normalized = normalized.replace(/\./g, '').replace(',', '.')
  } else if (normalized.includes(',')) {
    normalized = normalized.replace(',', '.')
  } else if ((normalized.match(/\./g) || []).length > 1) {
    const parts = normalized.split('.')
    const last = parts.pop()
    normalized = parts.join('') + '.' + last
  }
  const n = parseFloat(normalized)
  return Number.isFinite(n) ? Math.round(n * 100) / 100 : null
}

/** Görüntüdeki yatay mavi şeritleri (B) ve beyaz veri satırlarını (W) algılar */
function detectHorizontalBands(d: Uint8ClampedArray, w: number, h: number) {
  const stepX = w > 1200 ? 3 : 2
  const bands: { y: number; t: 'B' | 'W' | 'G' }[] = []

  for (let y = 0; y < h; y++) {
    let blue = 0
    let white = 0
    let samp = 0
    for (let x = 0; x < w; x += stepX) {
      const i = (y * w + x) * 4
      const r = d[i]
      const g = d[i + 1]
      const b = d[i + 2]
      samp++
      if (b > r + 18 && b > 125 && r < 135) blue++
      else if (r > 232 && g > 232 && b > 232) white++
    }
    const bf = blue / samp
    const wf = white / samp
    if (bf > 0.38) bands.push({ y, t: 'B' })
    else if (wf > 0.38) bands.push({ y, t: 'W' })
    else bands.push({ y, t: 'G' })
  }

  const segs: { t: 'B' | 'W' | 'G'; y1: number; y2: number }[] = []
  let cur: { t: 'B' | 'W' | 'G'; y1: number; y2: number } | null = null
  for (const b of bands) {
    if (!cur || cur.t !== b.t) {
      if (cur) segs.push(cur)
      cur = { t: b.t, y1: b.y, y2: b.y }
    } else {
      cur.y2 = b.y
    }
  }
  if (cur) segs.push(cur)

  // Gürültü olan 1-3px'lik şeritleri ele, hemen ardından aynı tipteki yakın şeritleri birleştir
  return segs.filter((s) => s.y2 - s.y1 >= Math.max(4, Math.round(h * 0.008)))
}

/** Belirli bir beyaz veri satırı (y1..y2) içindeki beyaz input kutularının X sınırlarını çıkarır */
function detectInputBoxesInRow(
  d: Uint8ClampedArray,
  w: number,
  y1: number,
  y2: number,
  expectedCount: number
): { x1: number; x2: number }[] {
  const bh = y2 - y1
  const padY = Math.max(2, Math.round(bh * 0.16))
  const midY1 = y1 + padY
  const midY2 = Math.max(midY1 + 1, y2 - padY)

  const colIsBox: boolean[] = new Array(w).fill(false)
  for (let x = 0; x < w; x++) {
    let boxPx = 0
    let tot = 0
    for (let y = midY1; y <= midY2; y++) {
      const i = (y * w + x) * 4
      const r = d[i]
      const g = d[i + 1]
      const b = d[i + 2]
      tot++
      const lum = 0.299 * r + 0.587 * g + 0.114 * b
      const isBlueTint = b - r > 5 && r < 245
      if (!isBlueTint && (lum >= 240 || lum < 170)) {
        boxPx++
      }
    }
    colIsBox[x] = boxPx / tot > 0.52
  }

  const rawBoxes: [number, number][] = []
  let inB = false
  let sx = 0
  for (let x = 0; x < w; x++) {
    if (colIsBox[x] && !inB) {
      inB = true
      sx = x
    } else if (!colIsBox[x] && inB) {
      inB = false
      rawBoxes.push([sx, x - 1])
    }
  }
  if (inB) rawBoxes.push([sx, w - 1])

  // Kutu içi karakter kesintilerinden doğan çok küçük boşlukları birleştir
  const maxMergeGap = Math.max(4, Math.round(w * 0.005))
  const merged: [number, number][] = []
  for (const b of rawBoxes) {
    if (merged.length && b[0] - merged[merged.length - 1][1] <= maxMergeGap) {
      merged[merged.length - 1][1] = b[1]
    } else {
      merged.push([...b])
    }
  }

  const minBoxWidth = Math.max(22, Math.round(w * 0.032))
  const filtered = merged
    .filter((b) => b[1] - b[0] >= minBoxWidth)
    .map(([x1, x2]) => ({ x1, x2 }))

  if (filtered.length === expectedCount) {
    return filtered
  }

  // Fallback: Bulunan tablo sol/sağ dış sınırını alıp beklenen sütun sayısına orantılı böl
  const tableLeft = filtered.length > 0 ? filtered[0].x1 : Math.round(w * 0.015)
  const tableRight = filtered.length > 0 ? filtered[filtered.length - 1].x2 : Math.round(w * 0.985)
  const span = Math.max(100, tableRight - tableLeft)
  const cellW = span / expectedCount
  const gap = Math.round(w * 0.008)
  return Array.from({ length: expectedCount }, (_, idx) => ({
    x1: Math.round(tableLeft + idx * cellW + (idx === 0 ? 0 : gap * 0.4)),
    x2: Math.round(tableLeft + (idx + 1) * cellW - (idx === expectedCount - 1 ? 0 : gap * 0.4)),
  }))
}

/** Bir kutu içindeki rakam/sayı mürekkebini sıkı kırpıp büyütülmüş OCR kanvası üretir */
function renderZoomedBoxCanvas(
  srcCanvas: HTMLCanvasElement,
  d: Uint8ClampedArray,
  w: number,
  box: { x1: number; y1: number; x2: number; y2: number },
  darkThreshold: number,
  binThreshold: number
): string | null {
  const bhRow = box.y2 - box.y1
  const iy1 = box.y1 + Math.max(2, Math.round(bhRow * 0.14))
  const iy2 = box.y2 - Math.max(2, Math.round(bhRow * 0.14))

  const hasInkX: { x: number; dark: boolean }[] = []
  for (let x = box.x1 + 1; x < box.x2 - 1; x++) {
    let dark = false
    for (let y = iy1; y <= iy2; y++) {
      const i = (y * w + x) * 4
      const lum = 0.299 * d[i] + 0.587 * d[i + 1] + 0.114 * d[i + 2]
      if (lum < darkThreshold) {
        dark = true
        break
      }
    }
    hasInkX.push({ x, dark })
  }

  const first = hasInkX.findIndex((p) => p.dark)
  if (first < 0) return null

  let end = first
  let gap = 0
  const maxCharGap = Math.max(10, Math.round((box.y2 - box.y1) * 0.7))
  for (let k = first; k < hasInkX.length; k++) {
    if (hasInkX[k].dark) {
      end = k
      gap = 0
    } else {
      gap++
      if (gap > maxCharGap) break
    }
  }

  const minX = Math.max(box.x1 + 1, hasInkX[first].x - 3)
  const maxX = Math.min(box.x2 - 1, hasInkX[end].x + 3)

  let minY = iy2
  let maxY = iy1
  for (let y = iy1; y <= iy2; y++) {
    for (let x = minX; x <= maxX; x++) {
      const i = (y * w + x) * 4
      const lum = 0.299 * d[i] + 0.587 * d[i + 1] + 0.114 * d[i + 2]
      if (lum < darkThreshold) {
        if (y < minY) minY = y
        if (y > maxY) maxY = y
      }
    }
  }

  minY = Math.max(box.y1 + 1, minY - 3)
  maxY = Math.min(box.y2 - 1, maxY + 3)

  const bw = Math.max(4, maxX - minX + 1)
  const bh = Math.max(5, maxY - minY + 1)
  const scale = Math.max(3, Math.min(7, Math.round(64 / bh)))
  const pad = 28

  const out = document.createElement('canvas')
  out.width = bw * scale + pad * 2
  out.height = bh * scale + pad * 2
  const octx = out.getContext('2d')!
  octx.fillStyle = '#ffffff'
  octx.fillRect(0, 0, out.width, out.height)
  octx.imageSmoothingEnabled = true
  octx.imageSmoothingQuality = 'high'
  octx.drawImage(srcCanvas, minX, minY, bw, bh, pad, pad, bw * scale, bh * scale)

  const imgData = octx.getImageData(0, 0, out.width, out.height)
  const pd = imgData.data
  for (let i = 0; i < pd.length; i += 4) {
    const lum = 0.299 * pd[i] + 0.587 * pd[i + 1] + 0.114 * pd[i + 2]
    const v = lum > 215 ? 255 : lum < binThreshold ? 0 : Math.round((lum - binThreshold) * 5.5)
    const clamped = Math.min(255, Math.max(0, v))
    pd[i] = pd[i + 1] = pd[i + 2] = clamped
  }
  octx.putImageData(imgData, 0, 0)
  return out.toDataURL('image/png')
}

export async function scanAdliIstatistikImage(
  rawDataUrl: string,
  onProgress?: (percent: number, message: string) => void
): Promise<ParsedABStatOCR> {
  onProgress?.(5, 'Görüntü yükleniyor ve mavi tablo şeritleri analiz ediliyor...')
  const img = await loadImage(rawDataUrl)
  const w = img.naturalWidth || img.width
  const h = img.naturalHeight || img.height

  const srcCanvas = document.createElement('canvas')
  srcCanvas.width = w
  srcCanvas.height = h
  const ctx = srcCanvas.getContext('2d')!
  ctx.drawImage(img, 0, 0)
  const d = ctx.getImageData(0, 0, w, h).data

  const segs = detectHorizontalBands(d, w, h)

  // İçerisinde mavi başlık bandı bulunan veri satırlarını seç:
  // Adli İstatistik sayfasında beyaz veri satırlarının üstünde daima mavi başlık bandı bulunur.
  // Üst tablodan sonraki hedef bloklar "Haftalık İncelenen Materyal Sayısı" ile başlar ve alt alta 4 veri satırıdır.
  const whiteRows = segs.filter((s) => s.t === 'W')
  const dataRowCandidates: { y1: number; y2: number }[] = []
  for (let i = 0; i < segs.length; i++) {
    const s = segs[i]
    if (s.t !== 'W') continue
    const prev = i > 0 ? segs[i - 1] : null
    // Önünde mavi başlık şeridi olan beyaz satır (veya önceki satır ince gri/boşluk olup ondan önceki mavi olan)
    const prev2 = i > 1 ? segs[i - 2] : null
    const hasBlueAbove = prev?.t === 'B' || (prev?.t === 'G' && prev2?.t === 'B')
    // Üst başlıktaki "Tokat Adli İstatistik" logosunun beyaz arka planını (y < %8 ve kutu değil) ele
    if (hasBlueAbove) {
      dataRowCandidates.push({ y1: s.y1, y2: s.y2 })
    }
  }

  let targetRows: { y1: number; y2: number }[] = []
  let skippedUpperTable = false

  if (dataRowCandidates.length >= 5) {
    // 5+ satır varsa en üstteki "Haftalık Girilen Adres / 15 Temmuz Bekleyen" satır(lar)ını atla, son 4 satırı al
    targetRows = dataRowCandidates.slice(-4)
    skippedUpperTable = true
  } else if (dataRowCandidates.length === 4) {
    targetRows = dataRowCandidates
  } else if (whiteRows.length >= 4) {
    targetRows = whiteRows.slice(-4).map((s) => ({ y1: s.y1, y2: s.y2 }))
    skippedUpperTable = whiteRows.length >= 5
  } else {
    targetRows = dataRowCandidates
  }

  onProgress?.(20, 'Kutular konumlandırılıyor, yerel OCR motoru hazırlanıyor...')

  const worker = await Tesseract.createWorker('tur', 1, {
    workerPath: '/tesseract/worker.min.js',
    corePath: '/tesseract/tesseract-core.wasm.js',
    langPath: '/tesseract',
  })

  const cells: ABOcrRawCell[] = []
  const debugLines: string[] = []
  const totalExpected = 28
  let processed = 0

  try {
    await worker.setParameters({
      tessedit_pageseg_mode: '7',
      tessedit_ocr_engine_mode: '1',
      tessedit_char_whitelist: '0123456789.,',
    } as any)

    for (let ri = 0; ri < Math.min(4, targetRows.length); ri++) {
      const rowBand = targetRows[ri]
      const specs = ROW_SPECS[ri]
      const boxes = detectInputBoxesInRow(d, w, rowBand.y1, rowBand.y2, specs.length)
      const rowDebug: string[] = []

      for (let ci = 0; ci < specs.length; ci++) {
        const spec = specs[ci]
        const box = boxes[ci] || boxes[boxes.length - 1]
        const fullBox = { x1: box.x1, y1: rowBand.y1, x2: box.x2, y2: rowBand.y2 }

        let parsedVal: number | null = null
        let rawTxt = ''

        for (const [th, bin, psm] of [
          [175, 175, '7'],
          [168, 185, '7'],
          [190, 185, '8'],
          [165, 195, '8'],
        ] as [number, number, string][]) {
          const dataUrl = renderZoomedBoxCanvas(srcCanvas, d, w, fullBox, th, bin)
          if (!dataUrl) continue
          await worker.setParameters({ tessedit_pageseg_mode: psm } as any)
          const { data } = await worker.recognize(dataUrl)
          const clean = (data.text || '').replace(/[^\d.,]/g, '').replace(/^[.,]+|[.,]+$/g, '').trim()
          if (clean && /\d/.test(clean)) {
            const num = parseNumericText(clean, spec.isGb)
            if (num !== null) {
              parsedVal = num
              rawTxt = clean
              break
            }
          }
        }

        cells.push({
          key: spec.key,
          label: spec.label,
          group: spec.group,
          rowIndex: ri,
          colIndex: ci,
          isGb: spec.isGb,
          value: parsedVal,
          rawText: rawTxt,
          box: fullBox,
        })

        rowDebug.push(`${spec.label}: ${parsedVal !== null ? parsedVal : '?'}`)
        processed++
        onProgress?.(
          Math.min(96, Math.round(20 + (processed / totalExpected) * 76)),
          `Okunuyor: ${spec.label} (${processed}/${totalExpected})...`
        )
      }

      debugLines.push(`Satır ${ri + 1}: ${rowDebug.join(' | ')}`)
    }
  } finally {
    await worker.terminate()
  }

  // Algılanan kutuları işaretleyen önizleme görseli üret (kullanıcının neyin tarandığını görmesi için)
  const prevCanvas = document.createElement('canvas')
  prevCanvas.width = w
  prevCanvas.height = h
  const pctx = prevCanvas.getContext('2d')!
  pctx.drawImage(srcCanvas, 0, 0)
  if (skippedUpperTable && targetRows.length > 0) {
    // Üst tablonun atlandığını göstermek için yarı saydam maske
    pctx.fillStyle = 'rgba(15, 23, 42, 0.55)'
    pctx.fillRect(0, 0, w, Math.max(0, targetRows[0].y1 - 48))
  }
  for (const c of cells) {
    pctx.strokeStyle = c.value !== null ? '#52c41a' : '#faad14'
    pctx.lineWidth = 2
    pctx.strokeRect(c.box.x1, c.box.y1, c.box.x2 - c.box.x1, c.box.y2 - c.box.y1)
  }
  const annotatedPreviewUrl = prevCanvas.toDataURL('image/png')

  const getVal = (key: string): number => {
    const found = cells.find((c) => c.key === key)
    return found?.value ?? 0
  }

  const hardDisk = getVal('r1_hard_disk')
  const laptop = getVal('r2_laptop')
  const foto = getVal('r1_foto')
  const kamera = getVal('r2_kamera')
  const cdDvd = getVal('r2_cddvd')
  const kartKopya = getVal('r2_kart_kopya')
  const diger = getVal('r2_diger')
  const imajMobil = getVal('r3_imaj_mobil')
  const imajHdd = getVal('r3_imaj_hdd')

  onProgress?.(100, 'Tarama tamamlandı!')

  return {
    cells,
    biten_pc_hdd: hardDisk + laptop,
    biten_cep_telefonu: getVal('r1_cep_tel'),
    biten_mobil_hafiza: getVal('r1_hafiza'),
    biten_sim_kart: getVal('r1_sim'),
    biten_flash_disk: getVal('r2_flash'),
    detay_fotograf: foto + kamera,
    detay_cd_dvd: cdDvd,
    detay_dvr: 0,
    detay_mp3_diger: kartKopya + diger,
    imaji_alinan: imajMobil + imajHdd,
    yeni_gelen_kontrol_adet: getVal('r4_yeni_adet'),
    gb_hard_disk: getVal('r1_hard_disk_gb'),
    gb_cep_telefonu_tablet_pc: getVal('r1_cep_tel_gb'),
    gb_hafiza_karti: getVal('r1_hafiza_gb'),
    gb_sim_kart: getVal('r1_sim_gb'),
    gb_fotograf_makinasi: getVal('r1_foto_gb'),
    gb_kamera: getVal('r2_kamera_gb'),
    gb_cd_dvd: getVal('r2_cddvd_gb'),
    gb_flash_bellek: getVal('r2_flash_gb'),
    gb_kart_kopyalama_aparati: getVal('r2_kart_kopya_gb'),
    gb_laptop: getVal('r2_laptop_gb'),
    gb_diger: getVal('r2_diger_gb'),
    imaj_mobil_adet: imajMobil,
    imaj_mobil_gb: getVal('r3_imaj_mobil_gb'),
    imaj_hdd_diger_adet: imajHdd,
    imaj_hdd_diger_gb: getVal('r3_imaj_hdd_gb'),
    yeni_gelen_gb: getVal('r4_yeni_gb'),
    detectedRowCount: targetRows.length,
    readSuccessCount: cells.filter((c) => c.value !== null).length,
    totalExpectedCount: totalExpected,
    skippedUpperTable,
    annotatedPreviewUrl,
    rawDebugText: debugLines.join('\n'),
  }
}
