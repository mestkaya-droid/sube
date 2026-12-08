import * as XLSX from 'xlsx'
import dayjs from 'dayjs'
import { resolveGonderilenBirim } from './birimResolver'

export interface ParsedResenRow {
  id: number | string
  rapor_tarihi: string
  rapor_no: string
  platform: string
  kullanici: string
  url: string
  supheli: string
  tc_kimlik: string
  adres: string
  suc_konusu: string
  tespit_durumu: 'Tespitli' | 'Tespitsiz'
  sahis_sayisi: number
  gonderilen_birim: string
  ebys_no?: string
  adli_akibet: string
  personel: string
  _kaynak: string
  _sheet?: string
  _satir: number
}

export interface ParseExcelResult {
  fileName: string
  filePath?: string
  sheetName?: string
  totalRowsFound: number
  rows: ParsedResenRow[]
  warning?: string
  error?: string
}

function normalizeHeader(str: any): string {
  return String(str || '')
    .toLocaleLowerCase('tr-TR')
    .replace(/[^a-z0-9çğıöşü]/gi, ' ')
    .trim()
    .replace(/\s+/g, ' ')
}

function matchHeaderField(norm: string): keyof ParsedResenRow | 's_no' | null {
  if (!norm) return null
  if (/^(s\s*no|sıra\s*no|sno)$/.test(norm)) return 's_no'
  if (/^(tarih|rapor\s*tarih|düzenleme\s*tarih|evrak\s*tarih)$/.test(norm) || (norm.includes('tarih') && !norm.includes('gönderilme') && !norm.includes('yukleme'))) {
    return 'rapor_tarihi'
  }
  if (/rapor\s*no|rapor\s*numara|rapor\s*sayı/.test(norm)) return 'rapor_no'
  if (/platform|sosyal\s*medya/.test(norm)) return 'platform'
  if (/kullanıcı\s*adı|kullanici\s*adi|kullanıcı|hesap|profil/.test(norm)) return 'kullanici'
  if (/url|web\s*adres|link/.test(norm)) return 'url'
  if (/adı\s*soyad|adi\s*soyad|şüpheli|supheli|şahıs/.test(norm)) return 'supheli'
  if (/tc\s*kimlik|t\s*\.?\s*c\s*\.?\s*kimlik|^tc$|^t\.c\.$/.test(norm)) return 'tc_kimlik'
  if (/adres|ikamet|il\s*\/\s*ilçe/.test(norm)) return 'adres'
  if (/suç\s*konu|suc\s*konu|tck\s*madde/.test(norm)) return 'suc_konusu'
  if (/birim\s*\/\s*şube|birim|gönderilen\s*birim|talep\s*eden/.test(norm)) return 'gonderilen_birim'
  if (/ebys|giden\s*evrak/.test(norm)) return 'ebys_no'
  if (/akıbet|akibet|netice|adli\s*tedbir/.test(norm)) return 'adli_akibet'
  if (/personel|rapor\s*düzenleyen|düzenleyen/.test(norm)) return 'personel'
  return null
}

export function parseExcelDate(val: any): string {
  if (val === undefined || val === null || val === '') {
    return dayjs().format('DD.MM.YYYY')
  }

  // Sayısal Excel Serial Date (örn: 45292 veya 46023)
  if (typeof val === 'number') {
    if (val > 20000 && val < 60000) {
      const utc_days = Math.floor(val - 25569)
      const date_info = new Date(utc_days * 86400 * 1000)
      const d = String(date_info.getUTCDate()).padStart(2, '0')
      const m = String(date_info.getUTCMonth() + 1).padStart(2, '0')
      const y = date_info.getUTCFullYear()
      return `${d}.${m}.${y}`
    }
  }

  const str = String(val).trim()

  // 1.01.2026 veya 01.01.2026 formatı
  const dotParts = str.split('.')
  if (dotParts.length === 3) {
    const d = dotParts[0].padStart(2, '0')
    const m = dotParts[1].padStart(2, '0')
    let y = dotParts[2]
    if (y.length === 2) y = '20' + y
    if (d.length === 2 && m.length === 2 && y.length === 4) {
      return `${d}.${m}.${y}`
    }
  }

  // 01/01/2026 veya 2026-01-01 formatı
  const slashParts = str.split('/')
  if (slashParts.length === 3) {
    const d = slashParts[0].padStart(2, '0')
    const m = slashParts[1].padStart(2, '0')
    let y = slashParts[2]
    if (y.length === 2) y = '20' + y
    if (d.length === 2 && m.length === 2 && y.length === 4) {
      return `${d}.${m}.${y}`
    }
  }

  const parsed = dayjs(str)
  if (parsed.isValid() && parsed.year() > 1990 && parsed.year() < 2100) {
    return parsed.format('DD.MM.YYYY')
  }

  return str || dayjs().format('DD.MM.YYYY')
}

/**
 * Gönderilen birimlerin başındaki rakam ve ayraçları temizler (Örn: "20 Denizli SSM" -> "Denizli SSM", "00 İl Güvenlik..." -> "İl Güvenlik...")
 */
export function cleanGonderilenBirim(raw: any): string {
  if (raw === undefined || raw === null) return '—'
  let s = String(raw).trim()
  if (!s || s === '—') return '—'

  // Baştaki rakamları ve sonrasındaki boşluk / ayraçları atla
  s = s.replace(/^\s*(\d+[\s\.\-_/:]*)+/, '').trim()
  return s || '—'
}

/**
 * Tek bir Excel ArrayBuffer/Uint8Array verisini çözümler.
 */
export function parseExcelWorkbookData(
  buffer: ArrayBuffer | Uint8Array,
  fileName: string,
  defaultPersonel = '—'
): ParseExcelResult {
  try {
    const workbook = XLSX.read(buffer, { type: 'array' })
    if (!workbook.SheetNames || workbook.SheetNames.length === 0) {
      return { fileName, totalRowsFound: 0, rows: [], warning: 'Çalışma sayfası bulunamadı.' }
    }

    // Öncelikli sayfa bulma: "RESEN" veya "SİBER DEVRİYE" içeren
    let selectedSheetName = workbook.SheetNames.find(s => 
      /resen|siber\s*devriye/i.test(s)
    )

    // Eğer öncelikli sayfa yoksa ya da uymuyorsa, sayfaları sırayla dene
    let targetSheet: XLSX.WorkSheet | null = null
    let headerRowIndex = -1
    let colMap: Record<number, keyof ParsedResenRow | 's_no'> = {}

    const candidateSheets = selectedSheetName 
      ? [selectedSheetName, ...workbook.SheetNames.filter(s => s !== selectedSheetName)]
      : workbook.SheetNames

    for (const name of candidateSheets) {
      const sheet = workbook.Sheets[name]
      if (!sheet) continue
      const matrix = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' }) as any[][]
      if (matrix.length < 2) continue

      // İlk 20 satırda başlık imzası ara
      for (let r = 0; r < Math.min(matrix.length, 20); r++) {
        const row = matrix[r]
        if (!Array.isArray(row)) continue
        let matches = 0
        const tempMap: Record<number, keyof ParsedResenRow | 's_no'> = {}

        for (let c = 0; c < row.length; c++) {
          const norm = normalizeHeader(row[c])
          const field = matchHeaderField(norm)
          if (field) {
            matches++
            tempMap[c] = field
          }
        }

        // Başlık satırı kriteri: En az 3 eşleşme veya (s_no + tarih veya rapor_no)
        const hasCritical = tempMap && Object.values(tempMap).some(f => f === 'rapor_no' || f === 'kullanici' || f === 'url' || f === 'supheli')
        if (matches >= 3 && hasCritical) {
          headerRowIndex = r
          colMap = tempMap
          selectedSheetName = name
          targetSheet = sheet
          break
        }
      }

      if (headerRowIndex !== -1 && targetSheet) {
        break
      }
    }

    if (headerRowIndex === -1 || !targetSheet || !selectedSheetName) {
      return {
        fileName,
        totalRowsFound: 0,
        rows: [],
        warning: 'Uygun başlık satırı (S.NO, TARİH, Rapor No, Kullanıcı Adı vb.) bulunamadı.'
      }
    }

    const matrix = XLSX.utils.sheet_to_json(targetSheet, { header: 1, defval: '' }) as any[][]
    const parsedRows: ParsedResenRow[] = []

    for (let r = headerRowIndex + 1; r < matrix.length; r++) {
      const row = matrix[r]
      if (!Array.isArray(row) || row.length === 0) continue

      // Tüm hücreler boş mu?
      const isAllEmpty = row.every(c => c === undefined || c === null || String(c).trim() === '')
      if (isAllEmpty) continue

      // Alt özet veya dipnot satırlarını kontrol et
      const firstFewCells = row.slice(0, 4).map(c => normalizeHeader(c)).join(' ')
      if (
        firstFewCells.includes('toplam') ||
        firstFewCells.includes('ele gecirilen') ||
        firstFewCells.includes('birimlere duzenlenen') ||
        firstFewCells.includes('suclara gore') ||
        firstFewCells.includes('istatistik')
      ) {
        continue
      }

      // Satırdaki alanları eşleştir
      const rawData: Partial<Record<keyof ParsedResenRow | 's_no', any>> = {}
      for (const [colIndexStr, fieldKey] of Object.entries(colMap)) {
        const c = Number(colIndexStr)
        if (row[c] !== undefined && row[c] !== null) {
          rawData[fieldKey] = row[c]
        }
      }

      const kullanici = String(rawData.kullanici || '').trim()
      const url = String(rawData.url || '').trim()
      const supheli = String(rawData.supheli || '').trim()
      const tcRaw = String(rawData.tc_kimlik || '').trim().replace(/\D/g, '')
      const tc_kimlik = tcRaw.length === 11 ? tcRaw : ''
      const suc_konusu = String(rawData.suc_konusu || '').trim()
      const platform = String(rawData.platform || '').trim()
      const adres = String(rawData.adres || '').trim()
      let rapor_no = String(rawData.rapor_no || '').trim()
      const rapor_tarihi = parseExcelDate(rawData.rapor_tarihi)

      // Satırda hiçbir anlamlı veri yoksa atla
      if (!kullanici && !url && !supheli && !tc_kimlik && !suc_konusu && !rapor_no) {
        continue
      }

      if (!rapor_no || rapor_no === '—') {
        rapor_no = 'RPR-' + new Date().getFullYear() + '-' + Math.floor(Math.random() * 90000 + 10000)
      }

      // Tespit durumu: TC Kimlik veya Şüpheli adı varsa Tespitli
      const hasIdentity = (tc_kimlik && tc_kimlik.length === 11) || (supheli && supheli !== '—' && supheli.length > 2)
      const tespit_durumu: 'Tespitli' | 'Tespitsiz' = hasIdentity ? 'Tespitli' : 'Tespitsiz'
      const sahis_sayisi = hasIdentity ? 1 : 0

      // Gönderilen birim: başındaki rakamları atla, boşsa adresten çöz
      let gonderilen_birim = cleanGonderilenBirim(rawData.gonderilen_birim)
      if (!gonderilen_birim || gonderilen_birim === '—') {
        if (adres) {
          gonderilen_birim = cleanGonderilenBirim(resolveGonderilenBirim(adres)) || '—'
        } else {
          gonderilen_birim = '—'
        }
      }

      // Personel
      let personel = String(rawData.personel || '').trim()
      if (!personel || personel === '—') {
        personel = defaultPersonel || '—'
      }

      // Adli Akıbet
      let adli_akibet = String(rawData.adli_akibet || '').trim()
      if (!adli_akibet || adli_akibet === '—') {
        adli_akibet = 'Devam Ediyor'
      }

      parsedRows.push({
        id: Math.random(),
        rapor_tarihi,
        rapor_no,
        platform: platform || '—',
        kullanici: kullanici || (url ? url : '—'),
        url: url || '—',
        supheli: supheli || '—',
        tc_kimlik,
        adres: adres || '—',
        suc_konusu: suc_konusu || '—',
        tespit_durumu,
        sahis_sayisi,
        gonderilen_birim,
        ebys_no: String(rawData.ebys_no || '').trim() || '—',
        adli_akibet,
        personel,
        _kaynak: fileName,
        _sheet: selectedSheetName,
        _satir: r + 1,
      })
    }

    return {
      fileName,
      sheetName: selectedSheetName,
      totalRowsFound: parsedRows.length,
      rows: parsedRows,
    }
  } catch (err: any) {
    return {
      fileName,
      totalRowsFound: 0,
      rows: [],
      error: 'Excel okuma hatası: ' + (err?.message || String(err)),
    }
  }
}

/**
 * File nesnesini ArrayBuffer olarak okuyup parseExcelWorkbookData'ya iletir.
 */
export async function parseExcelFileObject(
  file: File,
  defaultPersonel = '—'
): Promise<ParseExcelResult> {
  return new Promise((resolve) => {
    const reader = new FileReader()
    reader.onload = (e) => {
      try {
        const buffer = e.target?.result as ArrayBuffer
        const res = parseExcelWorkbookData(buffer, file.name, defaultPersonel)
        resolve(res)
      } catch (err: any) {
        resolve({
          fileName: file.name,
          totalRowsFound: 0,
          rows: [],
          error: err?.message || 'Dosya okunamadı',
        })
      }
    }
    reader.onerror = () => {
      resolve({
        fileName: file.name,
        totalRowsFound: 0,
        rows: [],
        error: 'Dosya okunurken hata oluştu',
      })
    }
    reader.readAsArrayBuffer(file)
  })
}
