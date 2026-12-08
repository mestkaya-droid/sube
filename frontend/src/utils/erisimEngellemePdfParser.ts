import ExcelJS from 'exceljs'
import * as XLSX from 'xlsx'
import * as pdfjsLib from 'pdfjs-dist'
import Tesseract from 'tesseract.js'
import { extractTextFromPdf } from './pdfParser'

pdfjsLib.GlobalWorkerOptions.workerSrc = '/pdfjs/pdf.worker.min.mjs'

/**
 * Örnek Excel şablonundaki (I3:I14) standart Konu Başlıkları referans listesi
 */
export const ERISIM_ENGELI_KONU_BASLIKLARI: string[] = [
  'Sayın Cumhurbaşkanımıza Hakaret',
  "Atatürk'e Hakaret",
  'Sayın İçişleri Bakanımıza Hakaret',
  'PKK/KCK',
  'FETÖ',
  'Provokatif',
  'SOL TERÖR',
  'Dini Değerlere Hakaret',
  'Yasadışı Bahis',
  'Müstehcenlik',
  'Organize Suç Örgütleri',
  'Diğer',
]

export const DEFAULT_IL_ADI = 'TOKAT'

export type EngellemeKararDurumu = 'onaylanan' | 'ret'
export type ScanFilterMode = 'smart' | 'prefix' | 'all'

export interface ErisimEngeliScanCriteria {
  excludeContentPhrases: string[]
  excludeExactFileNames: string[]
  excludeFileNameTokens: string[]
  requireCourtMarkers: boolean
  deduplicateSameFolderDecisions: boolean
  defaultIlAdi: string
}

export const DEFAULT_SCAN_CRITERIA: ErisimEngeliScanCriteria = {
  excludeContentPhrases: [
    'BİLGİ TEKNOLOJİLERİ ve İLETİŞİM KURUMU BAŞKANLIĞINA',
    'ERİŞİM SAĞLAYICILARI BİRLİĞİNE',
    'SULH CEZA HÂKİMLİĞİNE',
  ],
  excludeExactFileNames: [],
  excludeFileNameTokens: [
    'arastirma_rapor',
    'arastirma_tutanag',
    'sanal_devriye',
    'acik_kaynak',
    'ekran_goruntu',
    'ekran_alinti',
    'ust_yazi',
    'muzekkere',
    'talep_yazisi',
    'fezleke',
    'nufus_kayit',
    'adli_sicil',
    'btk_cevap',
    'kimlik_tespit',
  ],
  requireCourtMarkers: true,
  deduplicateSameFolderDecisions: true,
  defaultIlAdi: DEFAULT_IL_ADI,
}

export interface ErisimEngeliUrlItem {
  siraNo: number
  url: string
  durum: EngellemeKararDurumu
  konusu?: string
}

export interface ParsedEngellemeDecisionPdf {
  fileName: string
  relativePath?: string
  disNo: string
  kararTarihi: string // GG.AA.YYYY
  ilAdi: string
  konusu: string
  urls: ErisimEngeliUrlItem[]
  expectedUrlCount: number | null
  isScannedOcr: boolean
  isDecisionPdf: boolean
  skipReason?: string
  rawText: string
  warnings: string[]
}

export interface ErisimEngeliTakibiRecord {
  id?: string
  il_adi: string
  konusu: string
  talep_edilen: string
  onaylanan: string // 'X' | ''
  ret_olan: string // 'X' | ''
  durum: EngellemeKararDurumu
  tarih: string // GG.AA.YYYY
  dis_no: string // örn: 2026/745
  sira_no?: number
  kaynak_pdf?: string
  ekleyen?: string
  kayit_zamani?: string
}

/**
 * Türkçe karakterleri ve birleşik Unicode işaretlerini (NFC/NFD) ASCII'ye indirger.
 */
export function normalizeTrAscii(input: string): string {
  return String(input || '')
    .normalize('NFC')
    .toLocaleLowerCase('tr-TR')
    .replace(/ı/g, 'i')
    .replace(/i̇/g, 'i')
    .replace(/ğ/g, 'g')
    .replace(/ü/g, 'u')
    .replace(/ş/g, 's')
    .replace(/ö/g, 'o')
    .replace(/ç/g, 'c')
    .replace(/â/g, 'a')
    .replace(/î/g, 'i')
    .replace(/û/g, 'u')
}

/**
 * Dosya adının içinde "Internet_Iceriginin_Engellenmesi" ibaresinin geçip geçmediğini kontrol eder.
 * Türkçe karakter / NFD-NFC / büyük-küçük harf / boşluk-tire-altçizgi farklarını tamamen tolere eder.
 * Hem .pdf hem de UYAP .udf karar dosyalarını destekler.
 */
export function isEngellemeKararPdfFileName(fileName: string): boolean {
  const cleanName = String(fileName || '').trim()
  if (!cleanName || cleanName.startsWith('~$')) {
    return false
  }
  const base = cleanName.replace(/^.*[\\/]/, '')
  if (!/\.(pdf|udf)$/i.test(base)) {
    return false
  }
  const norm = base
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
    .replace(/[^a-z0-9]+/g, '_')
    .replace(/^_+|_+$/g, '')

  return (
    norm.includes('internet_iceriginin_engellenmesi') ||
    norm.includes('iceriginin_engellenmesi') ||
    (norm.includes('internet') && norm.includes('engellenmesi'))
  )
}

/**
 * Dosya adına bakarak kesinlikle Sulh Ceza Hâkimliği karar PDF'i OLMAYAN yan evrakları eler (0 ms).
 * (Örn: EBYS resmi üst yazı E-13281368-..., araştırma tutanağı, sanal devriye raporu, nüfus vb.)
 */
export function isDefinitelyNonDecisionPdfName(
  fileName: string,
  criteria?: Partial<ErisimEngeliScanCriteria>
): boolean {
  const cleanName = String(fileName || '').trim()
  if (!cleanName || cleanName.startsWith('~$')) return true
  const base = cleanName.replace(/^.*[\\/]/, '')
  if (!/\.(pdf|udf)$/i.test(base)) return true

  const normWithExt = normalizeTrAscii(base).replace(/\s+/g, ' ').trim()
  const normBaseNoExt = normWithExt.replace(/\.(pdf|udf)$/i, '').trim()

  // 1. Öncelik: Kullanıcının açıkça belirttiği atlanacak tam dosya isimleri (adında "karar" geçse bile atlanır)
  if (criteria?.excludeExactFileNames && criteria.excludeExactFileNames.length > 0) {
    for (const exactName of criteria.excludeExactFileNames) {
      const targetNorm = normalizeTrAscii(exactName).replace(/\s+/g, ' ').trim()
      if (!targetNorm) continue
      const targetNoExt = targetNorm.replace(/\.(pdf|udf)$/i, '').trim()
      if (
        normWithExt === targetNorm ||
        normBaseNoExt === targetNoExt
      ) {
        return true
      }
    }
  }

  // Eğer adında karar/mahkeme/sulh/engelleme geçiyorsa genel kelime elemesinden koru
  const norm = base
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
    .replace(/[^a-z0-9]+/g, '_')
    .replace(/^_+|_+$/g, '')

  if (
    norm.includes('karar') ||
    norm.includes('sulh_ceza') ||
    norm.includes('engellenme') ||
    norm.includes('degisik_is') ||
    norm.includes('mahkeme')
  ) {
    return false
  }

  // EBYS üst yazı numaraları: E-13281368-..., E.2026...
  if (/^e[-_.]\d{4,}/i.test(base)) return true

  // Bilinen ve kullanıcı tanımlı yan evrak / ek isimleri
  const rawTokens =
    criteria?.excludeFileNameTokens && criteria.excludeFileNameTokens.length > 0
      ? criteria.excludeFileNameTokens
      : DEFAULT_SCAN_CRITERIA.excludeFileNameTokens
  const normalizedTokens = rawTokens
    .map((t) => normalizeTrAscii(t).replace(/[^a-z0-9]+/g, '_').replace(/^_+|_+$/g, ''))
    .filter(Boolean)

  return normalizedTokens.some((tok) => norm.includes(tok))
}

/**
 * Metnin Emniyet / İdari Makam üst yazısı veya BTK müzekkeresi olup olmadığını kontrol eder.
 * Örn:
 * 1) "T.C. TOKAT VALİLİĞİ İl Emniyet Müdürlüğü ... TOKAT 1. SULH CEZA HÂKİMLİĞİNE ... Arz ederim."
 * 2) "T.C. TOKAT 2. SULH CEZA HÂKİMLİĞİ 2026/745 D.İş Konu: İnternet Erişimi Engelleme BİLGİ TEKNOLOJİLERİ ve İLETİŞİM KURUMU BAŞKANLIĞINA"
 */
export function isCoverLetterOrRequest(
  text: string,
  criteria?: Partial<ErisimEngeliScanCriteria>
): boolean {
  const norm = normalizeTrAscii(text)
  if (!norm) return false

  // Gerçek karar gövdesi belirteçleri (BTK müzekkeresinde "DEĞİŞİK İŞ KARAR", "GEREĞİ DÜŞÜNÜLDÜ", "TÜRK MİLLETİ ADINA" bulunmaz)
  const hasFullDecisionBody =
    /degisik\s*is\s*karar/.test(norm) ||
    /de\s+k\s+karar/.test(norm) ||
    /turk\s*m[i\s]*llet[i\s]*adina/.test(norm) ||
    /geregi\s*dusunuldu/.test(norm) ||
    /de[g\s]*elendirme\s*:/.test(norm)

  // 1. Kesin BTK / ESB Müzekkeresi kontrolü ("... BAŞKANLIĞINA" / "... BİRLİĞİNE" muhatap başlığı)
  if (
    !hasFullDecisionBody &&
    (/bilgi\s*teknolojileri\s*ve\s*iletisim\s*kurumu\s*baskanligina/.test(norm) ||
      /btk\s*baskanligina/.test(norm) ||
      /erisim\s*saglayicilari\s*birligine/.test(norm))
  ) {
    return true
  }

  // 2. Kullanıcının belirlediği dışlanacak içerik ifadeleri (gerçek karar gövdesi yoksa dışla)
  const customPhrases =
    criteria?.excludeContentPhrases && criteria.excludeContentPhrases.length > 0
      ? criteria.excludeContentPhrases
      : DEFAULT_SCAN_CRITERIA.excludeContentPhrases

  if (!hasFullDecisionBody) {
    for (const phrase of customPhrases) {
      const pNorm = normalizeTrAscii(phrase).replace(/\s+/g, ' ').trim()
      if (pNorm.length >= 4 && norm.replace(/\s+/g, ' ').includes(pNorm)) {
        return true
      }
    }
  }

  // Eğer belgede UYAP altbilgisi veya "DEĞİŞİK İŞ NO" varsa ve yukarıdaki müzekkere/üst-yazı kurallarına takılmadıysa karar olabilir
  const hasRealCourtMarkers =
    hasFullDecisionBody ||
    /degisik\s*is\s*no/.test(norm) ||
    /de\s+k\s+no/.test(norm) ||
    norm.includes('vatandas.uyap.gov.tr')

  if (hasRealCourtMarkers) return false

  const hasAddressedToCourt = /sulh\s*ceza\s*h[a\s]*kimligine/.test(norm)
  const hasPoliceHeader =
    /il\s*emniyet\s*mudurlug/.test(norm) ||
    /\bvaliligi\b/.test(norm) ||
    /siber\s*suclarla\s*mucadele/.test(norm)
  const hasEbysNumber = /sayi\s*:\s*e-\d{4,}/.test(norm)
  const hasArzEderim = /\barz\s*ederim\b/.test(norm)

  return (
    (hasAddressedToCourt && (hasPoliceHeader || hasEbysNumber || hasArzEderim)) ||
    (hasPoliceHeader && hasEbysNumber && hasArzEderim)
  )
}

/**
 * 1. sayfa metninde Sulh Ceza Hâkimliği Değişik İş Karar imzası olup olmadığını kontrol eder.
 * Dosya adı farklı olan PDF'lerin karar olup olmadığını anlamak için kullanılır.
 */
export function hasDecisionSignature(
  page1Text: string,
  criteria?: Partial<ErisimEngeliScanCriteria>
): boolean {
  const norm = normalizeTrAscii(page1Text)
  if (!norm || norm.replace(/\s+/g, '').length < 25) return false

  // Emniyet üst yazısı veya BTK müzekkeresi ise kesinlikle karar değildir
  if (isCoverLetterOrRequest(page1Text, criteria)) return false

  if (criteria?.requireCourtMarkers === false) {
    return /https?:\/\//i.test(page1Text) || /sulh\s*ceza/.test(norm) || /karar/.test(norm)
  }

  const hasDegisikIs =
    /degisik\s*is/.test(norm) ||
    /de\s+k\s+no/.test(norm) ||
    /de\s+k\s+karar/.test(norm) ||
    /d\s*\.\s*is\s*\.?\s*no/.test(norm) ||
    /turk\s*m[i\s]*llet[i\s]*adina/.test(norm)
  const hasUyap = norm.includes('vatandas.uyap.gov.tr')
  const hasCourtBody =
    /geregi\s*dusunuldu/.test(norm) ||
    /de[g\s]*elendirme\s*:/.test(norm) ||
    (/\bhakim\b/.test(norm) && /\bkatip\b/.test(norm)) ||
    /karar\s+verildi\b/.test(norm)

  return hasDegisikIs || hasUyap || (hasCourtBody && /sulh\s*ceza/.test(norm))
}

/**
 * D.İş numarasını karşılaştırma/eşleştirme için normalize eder (örn: "2026/745 D.İş" -> "2026/745")
 */
export function normalizeDisNoKey(raw: string | undefined | null): string {
  if (!raw) return ''
  let s = String(raw).trim()
  if (!s || s === '—' || s === '-') return ''
  // "2026/745 D.İş", "2026 / 745 Karar No" vb. son ekleri temizle
  const m = s.match(/(\d{4})\s*\/\s*(\d+)/)
  if (m) return `${m[1]}/${m[2]}`
  s = normalizeTrAscii(s)
    .replace(/\bd\.?\s*is\.?\b/g, '')
    .replace(/\bkarar\s*no\b/g, '')
    .replace(/\s+/g, '')
  return s
}

/**
 * Herhangi bir tarih dizgesini ("12/03/2026", "2026-03-12", "12.3.2026") -> "GG.AA.YYYY" yapar.
 */
export function formatTarihGGAAYYYY(raw: string | undefined | null): string {
  if (!raw) return ''
  const s = String(raw).trim()
  if (!s || s === '—' || s === '-') return ''

  let m = s.match(/^(\d{1,2})\s*[./-]\s*(\d{1,2})\s*[./-]\s*(\d{4})/)
  if (m) {
    return `${m[1].padStart(2, '0')}.${m[2].padStart(2, '0')}.${m[3]}`
  }
  m = s.match(/^(\d{4})\s*[./-]\s*(\d{1,2})\s*[./-]\s*(\d{1,2})/)
  if (m) {
    return `${m[3].padStart(2, '0')}.${m[2].padStart(2, '0')}.${m[1]}`
  }
  return s
}

/**
 * "GG.AA.YYYY" tarihini milisaniyeye çevirir (sıralama ve dönem aralığı için)
 */
export function parseTarihMs(tarih: string | undefined | null): number {
  const formatted = formatTarihGGAAYYYY(tarih)
  const m = formatted.match(/^(\d{2})\.(\d{2})\.(\d{4})$/)
  if (!m) return 0
  return new Date(Number(m[3]), Number(m[2]) - 1, Number(m[1])).getTime()
}

/**
 * Belge metninden "DEĞİŞİK İŞ NO : .... D.İş" arasındaki numarayı çıkarır.
 * Örn: "DEĞİŞİK İŞ NO : 2026/745 D.İş" -> "2026/745"
 */
export function extractDegisikIsNo(rawText: string): string {
  const text = String(rawText || '')

  // 1. Öncelik: "DEĞİŞİK İŞ NO : 2026/745 D.İş" (bozuk PDF fontlarında "DE   K   NO : 2026/745 D." veya OCR sapmaları dahil)
  const patterns: RegExp[] = [
    /DE[ĞGİIıiŞS\s]{1,14}K\s+[İIıiŞSşs\s]{0,8}NO\s*[:;.]\s*([^\n\r:]+?)\s*D\s*\.\s*(?:[İIıi]\s*[ŞSşs]?|\b)/i,
    /D\s*\.\s*[İIıiŞSşs\s]{0,6}\.?\s*No\s*[:;.]\s*([^\n\r:]+?)\s*D\s*\.\s*(?:[İIıi]\s*[ŞSşs]?|\b)/i,
    /DE[ĞGİIıiŞS\s]{1,14}K\s+[İIıiŞSşs\s]{0,8}NO\s*[:;.]\s*(\d{4}\s*\/\s*\d+)/i,
    /D\s*\.\s*[İIıiŞSşs\s]{0,6}\.?\s*No\s*[:;.]\s*(\d{4}\s*\/\s*\d+)/i,
    /\b(20\d{2}\s*\/\s*\d{1,6})\s*D\s*\.\s*[İIıi]\s*[ŞSşs]?/i,
  ]

  for (const re of patterns) {
    const m = text.match(re)
    if (m?.[1]) {
      const cleaned = m[1]
        .replace(/\s*\/\s*/g, '/')
        .replace(/\s+/g, ' ')
        .trim()
      if (cleaned) return cleaned
    }
  }

  return ''
}

/**
 * Belge sonundaki "karar verildi." ibaresinde noktadan sonra gelen tarihi okur -> "GG.AA.YYYY"
 * Örn: "... itiraz yolu açık olmak üzere karar verildi. 12/03/2026" veya "karar verildi.17.02.2026" -> "12.03.2026"
 */
export function extractKararTarihi(rawText: string): string {
  const text = String(rawText || '')

  // 1. Öncelik: "karar verildi." sonrasındaki tarih (boşluksuz bitişik ".17.02.2026" dahil)
  const kararVerildiMatches = [
    ...text.matchAll(
      /karar\s+veril(?:di|mi[şs]?tir)\s*[.:;\-]?\s*(\d{1,2}\s*[./-]\s*\d{1,2}\s*[./-]\s*\d{4})/gi
    ),
  ]
  if (kararVerildiMatches.length > 0) {
    const last = kararVerildiMatches[kararVerildiMatches.length - 1]
    return formatTarihGGAAYYYY(last[1])
  }

  // Satır sonuna bölünmüş "karar verildi.\n12/03/2026" veya OCR bozulması
  const multilineMatches = [
    ...text.matchAll(
      /karar\s+veril(?:di|mi[şs]?tir)[\s.:;\-]{0,20}(\d{1,2}\s*[./-]\s*\d{1,2}\s*[./-]\s*\d{4})/gi
    ),
  ]
  if (multilineMatches.length > 0) {
    const last = multilineMatches[multilineMatches.length - 1]
    return formatTarihGGAAYYYY(last[1])
  }

  // Yedek: Açık "KARAR TARİHİ : GG/AA/YYYY" etiketi
  const kararTarihiLabel = text.match(
    /KARAR\s*TAR[İIıi\s]*H[İIıi]?\s*:\s*(\d{1,2}\s*[./-]\s*\d{1,2}\s*[./-]\s*\d{4})/i
  )
  if (kararTarihiLabel?.[1]) {
    return formatTarihGGAAYYYY(kararTarihiLabel[1])
  }

  return ''
}

/**
 * Verilen metin parçasından eşleşen standart konu başlıklarını öncelik sırasına göre döndürür.
 */
function matchKonularInText(normText: string): string[] {
  const found: string[] = []
  const rules: Array<[RegExp, string]> = [
    [/cumhurbaskan[a-z\s]*hakaret|\b299\b/, 'Sayın Cumhurbaşkanımıza Hakaret'],
    [/ataturk|\b5816\b/, "Atatürk'e Hakaret"],
    [/icisleri\s*bakan/, 'Sayın İçişleri Bakanımıza Hakaret'],
    [/yasa\s*disi\s*bahis|yasadisi\s*bahis|bahis\s*ve\s*kumar|\b7258\b|jackpot|kumar\s*site/, 'Yasadışı Bahis'],
    [/mustehcen|\b226\b|pornograf/, 'Müstehcenlik'],
    [/\bpkk\b|\bkck\b|\bypg\b|\bpyd\b/, 'PKK/KCK'],
    [/\bfeto\b|\bpdy\b|fetullah/, 'FETÖ'],
    [/\bdhkp\b|\bmlkp\b|\btkp\/ml\b|sol\s*teror/, 'SOL TERÖR'],
    [/dini\s*deger/, 'Dini Değerlere Hakaret'],
    [/organize\s*suc|suc\s*orgut/, 'Organize Suç Örgütleri'],
    [/provokatif|yaniltici\s*bilgi|dezenformasyon|kin\s*ve\s*dusmanl|toplanma\s*ca[g\s]?r|eylem\s*ve\s*protesto|yayin\s*yasag/, 'Provokatif'],
  ]
  for (const [re, label] of rules) {
    if (re.test(normText)) found.push(label)
  }
  return found
}

/**
 * Karar metni içinde Emniyet talep bölümünü izole eder (şablon değerlendirme kalıntılarını önlemek için).
 */
function extractPoliceRequestSegment(rawText: string): string {
  const startMatch = rawText.match(/GERE[ĞG]İ\s*D[ÜU][ŞS][ÜU]N[ÜU]LD[ÜU]|Talepte\s+bulunan\b[^\n]{0,120}talebinde/i)
  const startIdx = startMatch?.index ?? 0
  const afterStart = rawText.slice(startIdx)
  const endMatch = afterStart.match(/T[üu]m\s+dosya\s+kapsam[ıi]|DE[ĞG]E[RL]*END[İI]RME\s*:|\bK\s*A\s*R\s*A\s*R\s*:/i)
  if (endMatch?.index && endMatch.index > 50) {
    return afterStart.slice(0, endMatch.index)
  }
  return afterStart.slice(0, 2600)
}

/**
 * Karar metni ve dosya yolundan standart 12 Konu Başlığından birini tahmin eder.
 * Emniyet talep paragrafına 1. önceliği verir (alt şablonlarda kalan sehven kalıntıları eler).
 */
export function detectKonusuFromDecision(rawText: string, fileOrFolderHint = ''): string {
  const requestSegment = extractPoliceRequestSegment(rawText)
  const normReq = normalizeTrAscii(requestSegment)
  const reqMatches = matchKonularInText(normReq)

  // Talep bölümünde net bir konu tespit edildiyse onu önceliklendir
  if (reqMatches.length > 0) {
    // Eğer "Provokatif" + "PKK" birlikte değil de yalnızca talep bölümünde Provokatif varsa onu al
    return reqMatches[0]
  }

  const combined = normalizeTrAscii(`${fileOrFolderHint} ${rawText}`)
  const allMatches = matchKonularInText(combined)
  if (allMatches.length > 0) {
    return allMatches[0]
  }

  return 'Diğer'
}

/**
 * Kararın karma (torba) karar olup olmadığını kontrol eder ve URL içeriğinden satır bazlı konu çıkarır.
 */
function detectUrlItemKonusu(
  url: string,
  explicitRowText: string | undefined,
  decisionKonusu: string,
  isMixedDecision: boolean
): string {
  // 1. Öncelik: 2026/458 gibi satırda açıkça yazan suç konusu ("1 Müstehcenlik X (Twitter) https://...")
  if (explicitRowText && explicitRowText.trim().length > 2) {
    const rowMatches = matchKonularInText(normalizeTrAscii(explicitRowText))
    if (rowMatches.length > 0) return rowMatches[0]
  }

  // 2. Öncelik: Torba kararlarda URL domain/path üzerinden bariz suç türünü tanı
  if (isMixedDecision) {
    const u = normalizeTrAscii(url)
    if (/(?:bahis|bet\d*|casino|grandpasha|1-king|jackpot|kumar|poker|slot|venombet|dedebet|palazzo|leon\d|betlesene|yohohobet)/.test(u)) {
      return 'Yasadışı Bahis'
    }
    if (/(?:fethullah|gulen|hizmetten|feto|kirik-testi|mefkure)/.test(u)) {
      return 'FETÖ'
    }
    if (/(?:porn|sex|milf|adult|nuds|xxx|cuckold|gavat|sikici|libido|mustehcen|azgin|orgasm)/.test(u)) {
      return 'Müstehcenlik'
    }
    if (/(?:\bpkk\b|rojava|kurd|amed|gerilla|ypg)/.test(u)) {
      return 'PKK/KCK'
    }
  }

  return decisionKonusu
}

/**
 * Sistemin Suç Konuları (ONL Erişim Engelleme) ile Excel Konu Başlıkları arasında akıllı eşleştirme yapar.
 */
export function mapTakipKonuToSystemCrimeType(konusu: string, availableCrimeTypes: string[]): string {
  const normTarget = normalizeTrAscii(konusu).replace(/\s+/g, ' ').trim()
  if (!normTarget) return availableCrimeTypes[0] || 'Diğer'

  // 1. Birebir (normalize) eşleşme varsa onu döndür
  for (const ct of availableCrimeTypes) {
    const normCt = normalizeTrAscii(ct).replace(/\s+/g, ' ').trim()
    if (normCt === normTarget) return ct
  }

  // 2. Bilinen kurumsal karşılıklar
  const keywordPairs: Array<[RegExp, RegExp]> = [
    [/bahis/, /bahis|kumar/],
    [/pkk|kck/, /pkk|kck/],
    [/feto/, /feto/],
    [/mustehcen/, /mustehcen/],
    [/cumhurbaskan|ataturk|icisleri|hakaret/, /hakaret/],
    [/sol\s*teror/, /sol|teror|dhkp/],
    [/dini\s*deger/, /dini|hakaret/],
    [/provokatif/, /provokatif|dezenformasyon|halki/],
    [/organize/, /organize|orgut/],
  ]

  for (const [srcRe, dstRe] of keywordPairs) {
    if (srcRe.test(normTarget)) {
      const found = availableCrimeTypes.find((c) => dstRe.test(normalizeTrAscii(c)))
      if (found) return found
    }
  }

  const diger = availableCrimeTypes.find((c) => normalizeTrAscii(c) === 'diger')
  return diger || konusu || 'Diğer'
}

/**
 * Metin içinde geçen "(41) adet sosyal medya hesap/paylaşımına ait ID/URL" gibi beklenen URL sayısını bulur.
 */
function extractExpectedUrlCount(rawText: string): number | null {
  const text = String(rawText || '')
  const patterns: RegExp[] = [
    /\(\s*(\d{1,5})\s*\)\s*adet\s+[^\n.]{0,90}?(?:ID\/URL|URL|adres|hesap|payla)/i,
    /ekte\s+belirtilen\s*\(?\s*(\d{1,5})\s*\)?\s*adet/i,
    /\b(\d{1,5})\s*adet\s+[^\n.]{0,60}?(?:ID\/URL|URL\s+adres)/i,
  ]
  for (const re of patterns) {
    const m = text.match(re)
    if (m?.[1]) {
      const n = Number(m[1])
      if (Number.isFinite(n) && n > 0) return n
    }
  }
  return null
}

/**
 * Alt hüküm cümlesinden ilgili URL bloğunun Onaylanan mı Ret mi olduğunu belirler.
 */
function detectVerdictFromTail(tailText: string, globalFallback: EngellemeKararDurumu): EngellemeKararDurumu {
  const norm = normalizeTrAscii(tailText)
  const hasReject = /\breddine\b|red\s*edilmesine|yer\s*olmadigina/.test(norm)
  const hasApprove =
    /engellenmes|engelenmes|cikarilmas|kabulune|erisimin\s*engel/.test(norm)

  if (hasReject && !hasApprove) return 'ret'
  if (hasApprove && !hasReject) return 'onaylanan'
  return globalFallback
}

/**
 * Bozuk protokol öneklerini ve OCR boşluklarını temizleyerek geçerli URL üretir.
 * Örn: "ttps://x.com/Yohohobet_tr" -> "https://x.com/Yohohobet_tr"
 */
function normalizeAndRepairUrl(raw: string): string {
  let u = String(raw || '').trim()
  if (!u) return ''
  // OCR veya PDF kırma kaynaklı boşlukları ve bozuk karakterleri temizle
  u = u
    .replace(/\uFFFD/g, '-')
    .replace(/[•·°‘’“”`]/g, '')
    .replace(/\s+/g, '')
    .replace(/^(?:h?[iı]?t{1,2}ps?|https?)[;:][\/\\]{1,2}/i, (m) =>
      /^http[^s]/i.test(m) ? 'http://' : 'https://'
    )
    .replace(/^ttps:\/\//i, 'https://')
    .replace(/^ttp:\/\//i, 'http://')
    .replace(/^https\/\//i, 'https://')
    .replace(/^http\/\//i, 'http://')
    .replace(/^(https?:\/\/)www(?!\.)([a-z0-9-]+\.)/i, '$1www.$2')

  if (/^www\./i.test(u)) {
    u = `https://${u}`
  }
  return u.replace(/[,;]+$/, '').trim()
}

/**
 * Karar metninden 1. https://... (veya tablo/numarasız) URL listesini çıkarır.
 * - Klasik numaralı ("1. https://...", "10.https://...")
 * - Tablo/sütunlu ("1 Müstehcenlik X (Twitter) https://...")
 * - Sıra numarasız düz liste ("https://...")
 * Sayfa geçişlerindeki UYAP üst/alt bilgilerini temizler, 2-3 satıra taşan URL'leri birleştirir,
 * çift listeleri (Talep + KARAR) tekilleştirir ve kısmen kabul / kısmen ret bloklarını sınıflandırır.
 */
export function extractDecisionUrls(
  rawText: string,
  options?: { decisionKonusu?: string; isMixedDecision?: boolean }
): ErisimEngeliUrlItem[] {
  const fullText = String(rawText || '')
  const normFull = normalizeTrAscii(fullText)

  // Genel karar eğilimi (varsayılan onaylanan; yalnızca ret hükmü varsa ret)
  const hasGlobalRejectOnly =
    /\btalebin(?:in)?\s+reddine\b/.test(normFull) &&
    !/engellenmes|cikarilmas|\bkabulune\b/.test(normFull)
  const globalDefault: EngellemeKararDurumu = hasGlobalRejectOnly ? 'ret' : 'onaylanan'

  // Varsa "K A R A R :" bölümünden sonrasını önceliklendir (2026/254 gibi hem talepte hem kararda URL olanlarda çift okumayı önler)
  const kararHeaderMatch = fullText.match(/\bK\s*A\s*R\s*A\s*R\s*:/i)
  const candidateSections =
    kararHeaderMatch && kararHeaderMatch.index !== undefined
      ? [fullText.slice(kararHeaderMatch.index), fullText]
      : [fullText]

  const decisionKonusu = options?.decisionKonusu || 'Diğer'
  const isMixedDecision = !!options?.isMixedDecision

  for (const sectionText of candidateSections) {
    const rawLines = sectionText.split(/\r?\n/)

    // Sayfa üst/alt bilgilerini temizle
    const cleanedLines: string[] = []
    for (const rawLine of rawLines) {
      const line = rawLine.trim()
      if (!line) continue
      const normLine = normalizeTrAscii(line)

      // UYAP doğrulama altbilgisi (http://vatandas.uyap.gov.tr ...)
      if (normLine.includes('vatandas.uyap.gov.tr') || normLine.includes('uyap bilisim sistemindeki')) {
        continue
      }
      // Sayfa numarası (1/3, 2/3, 3/3)
      if (/^\d{1,3}\s*\/\s*\d{1,3}$/.test(line)) {
        continue
      }
      // Sayfa başı tekrar eden mahkeme başlığı ("T.C. TOKAT 2. SULH CEZA ... D. İş. No : ...")
      if (/^t\.?\s*c\.?\b/.test(normLine) && /sulh\s*ceza/.test(normLine) && /\bno\s*:/.test(normLine)) {
        continue
      }

      cleanedLines.push(line)
    }

    interface UrlBlock {
      items: Array<{ siraNo: number; url: string; explicitRowText?: string }>
      tailLines: string[]
    }

    const blocks: UrlBlock[] = []
    let currentBlock: UrlBlock | null = null
    let activeItem: { siraNo: number; url: string; explicitRowText?: string } | null = null
    let inVerdictTail = false
    let autoSiraCounter = 1

    const urlTokenPattern = '(?:(?:h?[iı]?t{1,2}ps?|https?)[;:][\\/\\\\]{1,2}|h?ttps?\\/\\/|www\\.)[^\\n]+'
    // Format A: "1. https://...", "10.https://...", "1- https://...", "1) ttps://..."
    const numberedUrlRe = new RegExp(`^(\\d{1,5})\\s*[.)\\-:]?\\s*(${urlTokenPattern})`, 'i')
    // Format B (Tablo/Sütunlu): "1 Müstehcenlik X (Twitter) https://x.com/..."
    const tabularUrlRe = new RegExp(
      `^(\\d{1,5})\\s+([^\\n]{2,100}?)\\s+((?:(?:h?[iı]?t{1,2}ps?|https?)[;:][\\/\\\\]{1,2}|h?ttps?\\/\\/|www\\.)\\S+)$`,
      'i'
    )
    // Format C (Sıra numarasız düz URL satırı): "https://x.com/..." veya "ttps://x.com/..."
    const unnumberedUrlRe = new RegExp(`^(${urlTokenPattern})`, 'i')

    const bareNumberRe = /^(\d{1,5})\s*[.)\-:]?$/
    const stopContinuationRe =
      /^(?:url\s+adres|twitter\s+hesap|hesaplar[ıi]na|yukar[ıi]da\s+belirtilen|\d+\s*-\s*karar|karar[ıi]m[ıi]z[ıi]n|karar[ıi]n\s+gere|eri[şs]im(?:in)?\s+engellen|i[çc]eri[ğg]in\s+[çc][ıi]kar|bu\s+ba[ğg]lamda|t[üu]m\s+dosya|dair\s*[,;]|katip\b|hakim\b|e-imzal)/i

    const cleanUrlLinePrefix = (s: string) =>
      s
        .replace(/^['"“”‘’•·\-–—\s]+/, '')
        .replace(/\b(h?[iı]?t{1,2}ps?)\s*[;:]\s*[\/\\]\s*[\/\\]?\s*/gi, (_, proto) =>
          /^http[^s]/i.test(proto) ? 'http://' : 'https://'
        )
        .replace(/(https?:\/\/[^\s]+)\s+\/\s+/gi, '$1/')

    for (let i = 0; i < cleanedLines.length; i++) {
      // OCR veya PDF font kırılmalarında "https: // x.com / ..." gibi boşluklu URL'leri toparla
      const rawL = cleanedLines[i]
      const line = cleanUrlLinePrefix(rawL)

      let siraNo: number | null = null
      let rawUrl = ''
      let explicitRowText: string | undefined

      const mTab = line.match(tabularUrlRe)
      const mNumbered = !mTab ? line.match(numberedUrlRe) : null
      if (mTab) {
        siraNo = Number(mTab[1])
        explicitRowText = mTab[2].trim()
        rawUrl = mTab[3]
      } else if (mNumbered) {
        siraNo = Number(mNumbered[1])
        rawUrl = mNumbered[2]
      } else if (bareNumberRe.test(line) && i + 1 < cleanedLines.length) {
        const nextL = cleanUrlLinePrefix(cleanedLines[i + 1])
        if (unnumberedUrlRe.test(nextL)) {
          siraNo = Number(line.match(bareNumberRe)![1])
          rawUrl = nextL
          i++
        }
      } else {
        const mUnnum = line.match(unnumberedUrlRe)
        if (mUnnum) {
          siraNo = autoSiraCounter++
          rawUrl = mUnnum[1]
        }
      }

      if (siraNo !== null && rawUrl) {
        // Satırın devamında boşlukla ayrılmış URL parçaları varsa (örn: "https://www .facebook.com/...") birleştir;
        // yalnızca açıkça hüküm cümlesi ("URL adreslerine...") başladığında dur.
        const tokens = rawUrl.trim().split(/\s+/)
        let joinedUrl = tokens[0] || ''
        let trailingOnSameLine = ''
        for (let tIdx = 1; tIdx < tokens.length; tIdx++) {
          const restFromHere = tokens.slice(tIdx).join(' ')
          if (stopContinuationRe.test(restFromHere)) {
            trailingOnSameLine = restFromHere
            break
          }
          const tokClean = tokens[tIdx].replace(/[•·°‘’“”`\\|]/g, '')
          if (tokClean) {
            joinedUrl += tokClean
          }
        }
        rawUrl = joinedUrl

        // Eğer bir önceki blok hüküm cümlesini aldıysa ve sıra no tekrar 1'den başladıysa yeni blok aç
        if (!currentBlock || (inVerdictTail && (siraNo === 1 || currentBlock.tailLines.length > 0))) {
          currentBlock = { items: [], tailLines: [] }
          blocks.push(currentBlock)
          inVerdictTail = false
        }

        activeItem = { siraNo, url: rawUrl, explicitRowText }
        currentBlock.items.push(activeItem)

        if (trailingOnSameLine && stopContinuationRe.test(trailingOnSameLine)) {
          activeItem = null
          inVerdictTail = true
          currentBlock.tailLines.push(trailingOnSameLine)
        }
        continue
      }

      if (!currentBlock) continue

      // Aktif URL satır sonundan alt satıra taşmış mı? (Örn: Facebook/YouTube/PDF ve OCR boşluklu/Türkçe query satırları)
      if (activeItem && !inVerdictTail) {
        const cleanCont = line.replace(/[•·°‘’“”`\\|]/g, '').trim()
        const hasSpaces = /\s/.test(cleanCont)
        const isStopLine = stopContinuationRe.test(cleanCont)
        const hasUrlChars = /[\/=?&_%]/.test(cleanCont) || /\.com\b|\.net\b|\.org\b|\.club\b|\.pdf\b/i.test(cleanCont)
        const looksLikeShortTail = cleanCont.length > 0 && cleanCont.length <= 12 && !/[.,;!?]\s/.test(cleanCont)
        const looksLikeUrlPart =
          cleanCont.length > 0 &&
          !isStopLine &&
          (!hasSpaces || hasUrlChars || looksLikeShortTail)

        if (looksLikeUrlPart) {
          activeItem.url += cleanCont.replace(/\s+/g, '')
          continue
        } else {
          activeItem = null
          inVerdictTail = true
        }
      }

      if (inVerdictTail && currentBlock.tailLines.length < 6) {
        currentBlock.tailLines.push(line)
      }
    }

    const extracted: ErisimEngeliUrlItem[] = []
    for (const block of blocks) {
      const blockDurum = detectVerdictFromTail(block.tailLines.join(' '), globalDefault)
      for (let idx = 0; idx < block.items.length; idx++) {
        const it = block.items[idx]
        const cleanUrl = normalizeAndRepairUrl(it.url)
        if (!cleanUrl || cleanUrl.toLowerCase().includes('vatandas.uyap.gov.tr')) continue
        const itemKonu = detectUrlItemKonusu(
          cleanUrl,
          it.explicitRowText,
          decisionKonusu,
          isMixedDecision
        )
        extracted.push({
          siraNo: it.siraNo || idx + 1,
          url: cleanUrl,
          durum: blockDurum,
          konusu: itemKonu,
        })
      }
    }

    if (extracted.length > 0) {
      return extracted
    }
  }

  return []
}

/**
 * PDF'in yalnızca 1. sayfasının metin katmanını hızlıca okur (karar imzası kontrolü için).
 */
async function extractFirstPageTextOnly(file: File): Promise<string> {
  const arrayBuffer = await file.arrayBuffer()
  const pdf = await pdfjsLib.getDocument({
    data: arrayBuffer.slice(0),
    wasmUrl: '/pdfjs/',
    standardFontDataUrl: '/pdfjs/standard_fonts/',
  }).promise
  if (pdf.numPages < 1) return ''
  const page = await pdf.getPage(1)
  const content = await page.getTextContent()
  const items = content.items.filter((item: any) => 'str' in item && item.str.trim().length > 0)
  return items.map((i: any) => i.str.trim()).join(' ')
}

/**
 * Taranmış PDF'in yalnızca 1. sayfa üst %38 başlık alanına hızlı OCR uygular (karar olup olmadığını anlamak için).
 */
async function extractFirstPageHeaderViaOcr(file: File): Promise<string> {
  const arrayBuffer = await file.arrayBuffer()
  const pdf = await pdfjsLib.getDocument({
    data: arrayBuffer.slice(0),
    wasmUrl: '/pdfjs/',
    standardFontDataUrl: '/pdfjs/standard_fonts/',
  }).promise
  if (pdf.numPages < 1) return ''
  const page = await pdf.getPage(1)
  const viewport = page.getViewport({ scale: 1.8 })
  const fullCanvas = document.createElement('canvas')
  fullCanvas.width = viewport.width
  fullCanvas.height = viewport.height
  const fullCtx = fullCanvas.getContext('2d')
  if (!fullCtx) return ''
  await page.render({ canvasContext: fullCtx, viewport }).promise

  const cropHeight = Math.max(120, Math.floor(viewport.height * 0.4))
  const cropCanvas = document.createElement('canvas')
  cropCanvas.width = viewport.width
  cropCanvas.height = cropHeight
  const cropCtx = cropCanvas.getContext('2d')
  if (!cropCtx) return ''
  cropCtx.drawImage(fullCanvas, 0, 0, viewport.width, cropHeight, 0, 0, viewport.width, cropHeight)

  const worker = await Tesseract.createWorker('tur', 1, {
    workerPath: '/tesseract/worker.min.js',
    corePath: '/tesseract/tesseract-core.wasm.js',
    langPath: '/tesseract',
  })
  try {
    const { data } = await worker.recognize(cropCanvas.toDataURL('image/png'))
    return data.text || ''
  } finally {
    await worker.terminate()
  }
}

/**
 * Metin katmanı boş/taranmış PDF'ler için yerel Tesseract OCR yedek okuyucusu (yüksek çözünürlüklü)
 */
async function extractTextViaOfflineOcr(
  file: File,
  onProgress?: (msg: string) => void
): Promise<string> {
  const arrayBuffer = await file.arrayBuffer()
  const pdf = await pdfjsLib.getDocument({
    data: arrayBuffer.slice(0),
    wasmUrl: '/pdfjs/',
    standardFontDataUrl: '/pdfjs/standard_fonts/',
  }).promise

  const worker = await Tesseract.createWorker('tur', 1, {
    workerPath: '/tesseract/worker.min.js',
    corePath: '/tesseract/tesseract-core.wasm.js',
    langPath: '/tesseract',
  })

  const pageTexts: string[] = []
  try {
    for (let p = 1; p <= pdf.numPages; p++) {
      onProgress?.(`${file.name} — Sayfa ${p}/${pdf.numPages} OCR ile okunuyor...`)
      const page = await pdf.getPage(p)
      const viewport = page.getViewport({ scale: 2.5 })
      const canvas = document.createElement('canvas')
      canvas.width = viewport.width
      canvas.height = viewport.height
      const ctx = canvas.getContext('2d')
      if (!ctx) continue
      await page.render({ canvasContext: ctx, viewport }).promise
      const dataUrl = canvas.toDataURL('image/png')
      const { data } = await worker.recognize(dataUrl)
      pageTexts.push(data.text || '')
    }
  } finally {
    await worker.terminate()
  }

  return pageTexts.join('\n\n')
}

/**
 * Tek bir Erişim Engelleme Karar PDF (veya UYAP .udf) dosyasını okur ve tüm alanları ayrıştırır.
 * requireDecisionSignature=true iken dosya adı farklı olan PDF'lerin 1. sayfasını kontrol edip
 * Sulh Ceza kararı değilse kalan sayfaları/OCR'ı çalıştırmadan hızlıca eler.
 */
export async function parseEngellemeDecisionPdfFile(
  file: File,
  options?: {
    defaultIlAdi?: string
    onProgress?: (msg: string) => void
    requireDecisionSignature?: boolean
    criteria?: Partial<ErisimEngeliScanCriteria>
  }
): Promise<ParsedEngellemeDecisionPdf> {
  const defaultIl = options?.defaultIlAdi?.trim() || options?.criteria?.defaultIlAdi?.trim() || DEFAULT_IL_ADI
  const relativePath = (file as any).relativePath || (file as any).webkitRelativePath || file.name
  const criteria = options?.criteria

  let rawText = ''
  let isScannedOcr = false

  if (file.name.toLowerCase().endsWith('.udf')) {
    const JSZip = (await import('jszip')).default
    const ab = await file.arrayBuffer()
    const zip = await JSZip.loadAsync(ab)
    const contentXml = zip.file('content.xml')
    if (contentXml) {
      const xmlStr = await contentXml.async('string')
      rawText = xmlStr
        .replace(/<!\[CDATA\[([\s\S]*?)\]\]>/g, '$1')
        .replace(/<[^>]+>/g, '\n')
        .replace(/[ \t]+/g, ' ')
        .trim()
    }
    if (options?.requireDecisionSignature && !hasDecisionSignature(rawText, criteria)) {
      return {
        fileName: file.name,
        relativePath,
        disNo: '',
        kararTarihi: '',
        ilAdi: defaultIl,
        konusu: 'Diğer',
        urls: [],
        expectedUrlCount: null,
        isScannedOcr: false,
        isDecisionPdf: false,
        skipReason: 'UDF dosyasında Sulh Ceza karar imzası bulunamadı veya üst yazı olarak dışlandı.',
        rawText,
        warnings: [],
      }
    }
  } else {
    if (options?.requireDecisionSignature) {
      const page1QuickText = await extractFirstPageTextOnly(file)
      if (page1QuickText.replace(/\s+/g, '').length >= 60) {
        if (!hasDecisionSignature(page1QuickText, criteria)) {
          return {
            fileName: file.name,
            relativePath,
            disNo: '',
            kararTarihi: '',
            ilAdi: defaultIl,
            konusu: 'Diğer',
            urls: [],
            expectedUrlCount: null,
            isScannedOcr: false,
            isDecisionPdf: false,
            skipReason: isCoverLetterOrRequest(page1QuickText, criteria)
              ? 'Üst yazı / Kurum müzekkeresi olarak dışlandı.'
              : '1. sayfada Sulh Ceza karar imzası bulunamadı.',
            rawText: page1QuickText,
            warnings: [],
          }
        }
      } else {
        options?.onProgress?.(`${file.name} — 1. sayfa başlığı kontrol ediliyor...`)
        const headerOcr = await extractFirstPageHeaderViaOcr(file)
        if (!hasDecisionSignature(headerOcr, criteria)) {
          return {
            fileName: file.name,
            relativePath,
            disNo: '',
            kararTarihi: '',
            ilAdi: defaultIl,
            konusu: 'Diğer',
            urls: [],
            expectedUrlCount: null,
            isScannedOcr: true,
            isDecisionPdf: false,
            skipReason: isCoverLetterOrRequest(headerOcr, criteria)
              ? 'Taranmış üst yazı / Kurum müzekkeresi olarak dışlandı.'
              : 'Taranmış PDF 1. sayfasında Sulh Ceza karar başlığı bulunamadı.',
            rawText: headerOcr,
            warnings: [],
          }
        }
      }
    }

    rawText = await extractTextFromPdf(file)
    if (rawText.replace(/\s+/g, '').length < 80) {
      rawText = await extractTextViaOfflineOcr(file, options?.onProgress)
      isScannedOcr = true
    }
  }

  return parseEngellemeDecisionText(rawText, {
    fileName: file.name,
    relativePath,
    defaultIlAdi: defaultIl,
    isScannedOcr,
    criteria,
  })
}

/**
 * Ham karar metnini ayrıştırarak yapılandırılmış karar nesnesi döndürür.
 */
export function parseEngellemeDecisionText(
  rawText: string,
  meta: {
    fileName: string
    relativePath?: string
    defaultIlAdi?: string
    isScannedOcr?: boolean
    criteria?: Partial<ErisimEngeliScanCriteria>
  }
): ParsedEngellemeDecisionPdf {
  const warnings: string[] = []
  const disNo = extractDegisikIsNo(rawText)
  const kararTarihi = extractKararTarihi(rawText)
  const konusu = detectKonusuFromDecision(rawText, meta.relativePath || meta.fileName)
  const reqMatches = matchKonularInText(normalizeTrAscii(extractPoliceRequestSegment(rawText)))
  const isMixedDecision = reqMatches.length > 1
  const urls = extractDecisionUrls(rawText, {
    decisionKonusu: konusu,
    isMixedDecision,
  })
  const expectedUrlCount = extractExpectedUrlCount(rawText)
  const ilAdi = meta.defaultIlAdi?.trim() || DEFAULT_IL_ADI

  if (!disNo) {
    warnings.push('D.İş Numarası metinde tespit edilemedi.')
  }
  if (!kararTarihi) {
    warnings.push('"karar verildi." sonrasında tarih tespit edilemedi.')
  }
  if (urls.length === 0) {
    warnings.push('Belgede sıralı veya düz URL listesi bulunamadı.')
  } else if (expectedUrlCount !== null && expectedUrlCount !== urls.length) {
    warnings.push(`Metinde (${expectedUrlCount}) adet belirtilmiş, ${urls.length} adet URL okundu.`)
  }

  const isCover = isCoverLetterOrRequest(rawText, meta.criteria)
  const isDecisionPdf = !isCover && (urls.length > 0 || hasDecisionSignature(rawText, meta.criteria))

  return {
    fileName: meta.fileName,
    relativePath: meta.relativePath,
    disNo,
    kararTarihi,
    ilAdi,
    konusu,
    urls,
    expectedUrlCount,
    isScannedOcr: !!meta.isScannedOcr,
    isDecisionPdf,
    skipReason: isCover ? 'Emniyet üst yazısı / Kurum müzekkeresi (karar değil).' : undefined,
    rawText,
    warnings,
  }
}

/**
 * Base64 dizgesini tarayıcı File nesnesine dönüştürür (ağ/sunucu klasör taraması için).
 */
export function base64ToPdfFile(base64: string, fileName: string, fullPath?: string): File {
  const binary = atob(base64)
  const len = binary.length
  const bytes = new Uint8Array(len)
  for (let i = 0; i < len; i++) {
    bytes[i] = binary.charCodeAt(i)
  }
  const file = new File([bytes], fileName, { type: 'application/pdf' })
  if (fullPath) {
    ;(file as any).relativePath = fullPath
  }
  return file
}

/**
 * Örnek Excel şablonuna birebir uygun (.xlsx) dosya üretir ve tarayıcıdan indirir.
 *
 * Satır 1 (A1): Dönem tarih aralığı (GG.AA.YYYY-GG.AA.YYYY)
 * Satır 2: İl Adı | Konusu | Talep Edilen | Onaylanan | Ret Olan | Tarih | D.İş Numarası | [Boş] | Konu Başlıkları
 * Satır 3+: Her URL için 1 satır, Tarih = GG.AA.YYYY, I3:I14 = Konu Başlıkları referans listesi
 */
export async function exportErisimEngeliExcel(
  records: ErisimEngeliTakibiRecord[],
  options?: {
    customPeriodLabel?: string
    fileName?: string
  }
): Promise<void> {
  const wb = new ExcelJS.Workbook()
  wb.creator = 'Şube Yönetim Sistemi — Önleme Büro'
  wb.created = new Date()

  const ws = wb.addWorksheet('Erişim Engeli Takibi')

  // Dönem aralığını hesapla (en küçük tarih - en büyük tarih, GG.AA.YYYY-GG.AA.YYYY)
  let periodLabel = options?.customPeriodLabel?.trim() || ''
  if (!periodLabel) {
    const validDates = records
      .map((r) => ({ str: formatTarihGGAAYYYY(r.tarih), ms: parseTarihMs(r.tarih) }))
      .filter((d) => d.ms > 0)
      .sort((a, b) => a.ms - b.ms)

    if (validDates.length > 0) {
      periodLabel = `${validDates[0].str}-${validDates[validDates.length - 1].str}`
    } else {
      const today = formatTarihGGAAYYYY(new Date().toISOString().slice(0, 10))
      periodLabel = `01.01.${new Date().getFullYear()}-${today}`
    }
  }

  // 1. Satır: Dönem Başlığı (A1)
  const row1 = ws.getRow(1)
  row1.getCell(1).value = periodLabel
  row1.getCell(1).font = { name: 'Calibri', size: 11, bold: true }
  row1.height = 20

  // 2. Satır: Sütun Başlıkları (A2:G2 + H2 boş + I2 Konu Başlıkları)
  const headers = [
    'İl Adı',
    'Konusu',
    'Talep Edilen',
    'Onaylanan',
    'Ret Olan',
    'Tarih',
    'D.İş Numarası',
    '',
    'Konu Başlıkları',
  ]
  const row2 = ws.getRow(2)
  headers.forEach((h, idx) => {
    const cell = row2.getCell(idx + 1)
    cell.value = h
    if (h) {
      cell.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FFFFFFFF' } }
      cell.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: idx === 8 ? 'FF4B5563' : 'FF1F4E78' },
      }
      cell.alignment = { vertical: 'middle', horizontal: idx === 2 ? 'left' : 'center' }
      cell.border = {
        top: { style: 'thin', color: { argb: 'FFCBD5E1' } },
        left: { style: 'thin', color: { argb: 'FFCBD5E1' } },
        bottom: { style: 'thin', color: { argb: 'FFCBD5E1' } },
        right: { style: 'thin', color: { argb: 'FFCBD5E1' } },
      }
    }
  })
  row2.height = 24

  const totalRows = Math.max(records.length, ERISIM_ENGELI_KONU_BASLIKLARI.length)
  const thinBorder: Partial<ExcelJS.Borders> = {
    top: { style: 'thin', color: { argb: 'FFD9E0E9' } },
    left: { style: 'thin', color: { argb: 'FFD9E0E9' } },
    bottom: { style: 'thin', color: { argb: 'FFD9E0E9' } },
    right: { style: 'thin', color: { argb: 'FFD9E0E9' } },
  }

  for (let i = 0; i < totalRows; i++) {
    const excelRowIdx = i + 3
    const row = ws.getRow(excelRowIdx)
    const rec = records[i]
    const refKonu = ERISIM_ENGELI_KONU_BASLIKLARI[i]

    if (rec) {
      const isRet =
        rec.durum === 'ret' ||
        (String(rec.ret_olan || '').toUpperCase() === 'X' && String(rec.onaylanan || '').toUpperCase() !== 'X')

      row.getCell(1).value = rec.il_adi || DEFAULT_IL_ADI
      row.getCell(2).value = rec.konusu || 'Diğer'
      row.getCell(3).value = rec.talep_edilen || ''
      row.getCell(4).value = isRet ? '' : 'X'
      row.getCell(5).value = isRet ? 'X' : ''
      row.getCell(6).value = formatTarihGGAAYYYY(rec.tarih)
      row.getCell(7).value = rec.dis_no || ''

      for (let c = 1; c <= 7; c++) {
        const cell = row.getCell(c)
        cell.font = {
          name: 'Calibri',
          size: 10.5,
          bold: c === 4 || c === 5,
        }
        cell.border = thinBorder
        cell.alignment = {
          vertical: 'middle',
          horizontal: c === 3 ? 'left' : c === 2 ? 'left' : 'center',
        }
      }

      // Konusu hücresine I3:I14 referans listesinden açılır menü doğrulaması ekle
      row.getCell(2).dataValidation = {
        type: 'list',
        allowBlank: true,
        formulae: ['$I$3:$I$14'],
      }
    }

    if (refKonu) {
      const refCell = row.getCell(9)
      refCell.value = refKonu
      refCell.font = { name: 'Calibri', size: 10.5 }
      refCell.border = thinBorder
      refCell.alignment = { vertical: 'middle', horizontal: 'left' }
    }

    row.height = 19
  }

  // Sütun genişlikleri
  ws.columns = [
    { width: 13 }, // A: İl Adı
    { width: 28 }, // B: Konusu
    { width: 54 }, // C: Talep Edilen
    { width: 13 }, // D: Onaylanan
    { width: 12 }, // E: Ret Olan
    { width: 15 }, // F: Tarih (GG.AA.YYYY)
    { width: 17 }, // G: D.İş Numarası
    { width: 4 },  // H: Boş ayırıcı sütun
    { width: 34 }, // I: Konu Başlıkları
  ]

  const buffer = await wb.xlsx.writeBuffer()
  const blob = new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  })
  const url = URL.createObjectURL(blob)
  const a = document.createElement('a')
  a.href = url
  const safePeriod = periodLabel.replace(/[^\d.\-_]/g, '_')
  a.download = options?.fileName || `Erisim_Engeli_Takibi_${safePeriod}.xlsx`
  document.body.appendChild(a)
  a.click()
  document.body.removeChild(a)
  URL.revokeObjectURL(url)
}

/**
 * Mevcut örnek Excel (.xlsx / .xls / .csv) dosyasından Erişim Engeli Takibi satırlarını okur.
 */
export async function parseErisimEngeliExcelFile(file: File): Promise<ErisimEngeliTakibiRecord[]> {
  const ab = await file.arrayBuffer()
  const wb = XLSX.read(ab, { type: 'array', cellDates: true })
  const out: ErisimEngeliTakibiRecord[] = []

  for (const sheetName of wb.SheetNames) {
    const ws = wb.Sheets[sheetName]
    if (!ws) continue
    const rows: any[][] = XLSX.utils.sheet_to_json(ws, { header: 1, raw: false, defval: '' })
    if (!rows.length) continue

    let headerRowIdx = -1
    let colMap = {
      ilAdi: 0,
      konusu: 1,
      talepEdilen: 2,
      onaylanan: 3,
      retOlan: 4,
      tarih: 5,
      disNo: 6,
    }

    for (let r = 0; r < Math.min(rows.length, 10); r++) {
      const cells = rows[r].map((c) => normalizeTrAscii(String(c || '')).trim())
      const talepIdx = cells.findIndex((c) => c.includes('talep edilen') || c === 'url')
      const disIdx = cells.findIndex((c) => c.includes('d.is') || c.includes('karar'))
      if (talepIdx !== -1 || disIdx !== -1) {
        headerRowIdx = r
        const ilIdx = cells.findIndex((c) => c.includes('il adi') || c === 'il')
        const konuIdx = cells.findIndex((c) => c === 'konusu' || c === 'suc konusu')
        const onayIdx = cells.findIndex((c) => c.includes('onaylanan') || c === 'kabul')
        const retIdx = cells.findIndex((c) => c.includes('ret olan') || c === 'ret' || c === 'red')
        const tarihIdx = cells.findIndex((c) => c.includes('tarih'))

        if (ilIdx !== -1) colMap.ilAdi = ilIdx
        if (konuIdx !== -1) colMap.konusu = konuIdx
        if (talepIdx !== -1) colMap.talepEdilen = talepIdx
        if (onayIdx !== -1) colMap.onaylanan = onayIdx
        if (retIdx !== -1) colMap.retOlan = retIdx
        if (tarihIdx !== -1) colMap.tarih = tarihIdx
        if (disIdx !== -1) colMap.disNo = disIdx
        break
      }
    }

    const startRow = headerRowIdx !== -1 ? headerRowIdx + 1 : 0
    for (let r = startRow; r < rows.length; r++) {
      const row = rows[r]
      if (!row || !row.length) continue
      const urlVal = String(row[colMap.talepEdilen] ?? '').trim()
      if (!urlVal || (!/^https?:\/\//i.test(urlVal) && !/^www\./i.test(urlVal))) continue

      const ilVal = String(row[colMap.ilAdi] ?? '').trim() || DEFAULT_IL_ADI
      const konuVal = String(row[colMap.konusu] ?? '').trim() || 'Diğer'
      const onayVal = String(row[colMap.onaylanan] ?? '').trim().toUpperCase()
      const retVal = String(row[colMap.retOlan] ?? '').trim().toUpperCase()
      const rawTarih = row[colMap.tarih]

      let tarihFormatted = ''
      if (rawTarih instanceof Date && !isNaN(rawTarih.getTime())) {
        const d = String(rawTarih.getDate()).padStart(2, '0')
        const m = String(rawTarih.getMonth() + 1).padStart(2, '0')
        const y = rawTarih.getFullYear()
        tarihFormatted = `${d}.${m}.${y}`
      } else {
        tarihFormatted = formatTarihGGAAYYYY(String(rawTarih ?? ''))
      }

      const disVal = normalizeDisNoKey(String(row[colMap.disNo] ?? '')) || String(row[colMap.disNo] ?? '').trim()
      const durum: EngellemeKararDurumu = retVal === 'X' && onayVal !== 'X' ? 'ret' : 'onaylanan'

      out.push({
        il_adi: ilVal,
        konusu: konuVal,
        talep_edilen: urlVal,
        onaylanan: durum === 'onaylanan' ? 'X' : '',
        ret_olan: durum === 'ret' ? 'X' : '',
        durum,
        tarih: tarihFormatted,
        dis_no: disVal,
        kaynak_pdf: file.name,
      })
    }
  }

  return out
}
