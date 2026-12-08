import axios from 'axios'
import * as XLSX from 'xlsx'
import ExcelJS from 'exceljs'
import dayjs from 'dayjs'
import isoWeek from 'dayjs/plugin/isoWeek'
import { fetchCollectionData, setCachedData } from '../../utils/dataCache'
import { SIBERAY_INITIAL_ETKINLIKLER, SIBERAY_INITIAL_OKULLAR } from './siberayInitialSeed'

dayjs.extend(isoWeek)

export const AI_COLL_SIBERAY_ETKINLIK = 'ai_siberay_etkinlikler'
export const AI_COLL_SIBERAY_OKUL = 'ai_siberay_okullar'

export type SiberayOkulTuru = 'İlkokul' | 'Ortaokul' | 'Lise' | 'Üniversite' | 'Diğer'

export interface SiberayOkul {
  id: string
  sira_no: number
  turu: SiberayOkulTuru
  okul_adi: string
  adres: string
  telefon: string
}

export interface SiberayEtkinlik {
  id: string
  sira_no: number
  tarih: string // YYYY-MM-DD
  bitis_tarihi: string // YYYY-MM-DD
  okul_adi: string
  etkinlik_yeri?: string
  kisi_sayisi: number
  brosur: number
  afis: number
  etkinlik_turu: string
  koordinator: string
  egitim_konusu?: string
  birimler: string
  yil: number
  ekleyen?: string
  kayit_zamani?: string
}

export const SIBERAY_AY_ISIMLERI = [
  'Ocak',
  'Şubat',
  'Mart',
  'Nisan',
  'Mayıs',
  'Haziran',
  'Temmuz',
  'Ağustos',
  'Eylül',
  'Ekim',
  'Kasım',
  'Aralık',
]

export const SIBERAY_VARSAYILAN_TURLER = [
  'Konferans',
  'Broşür - Stand Çalışması',
  'Eğitim Faaliyeti',
  'Esnaf Ziyareti',
  'Bilgilendirme SMS',
  'Seminer',
  'Veli Toplantısı',
]

export const SIBERAY_VARSAYILAN_KONULAR = [
  'Güvenli İnternet Kullanımı',
  'Siber Zorbalık ve Siber Güvenlik',
  'Teknoloji Bağımlılığı',
  'Sosyal Medya Güvenliği',
  'Nitelikli Dolandırıcılık ve Oltalama',
  'Yasa Dışı Bahis ve Dijital Farkındalık',
]

export const SIBERAY_TOKAT_ILCELERI = [
  'Merkez',
  'Almus',
  'Artova',
  'Başçiftlik',
  'Erbaa',
  'Niksar',
  'Pazar',
  'Reşadiye',
  'Sulusaray',
  'Turhal',
  'Yeşilyurt',
  'Zile',
]

export function inferSiberayIlce(okulAdi: string, birimler?: string): string {
  const hay = `${okulAdi || ''} ${birimler || ''}`.toLocaleLowerCase('tr-TR')
  if (!hay.trim()) return 'Merkez'
  // İlçe adlarını uzun/özel olandan başlayarak ara ("Pazar" kelimesi diğer kelimelerle karışmasın diye kelime sınırı kontrolü)
  const ilceler = SIBERAY_TOKAT_ILCELERI.filter((x) => x !== 'Merkez')
  for (const ilce of ilceler) {
    const low = ilce.toLocaleLowerCase('tr-TR')
    if (new RegExp(`(^|[^a-zçğıöşü])${low}([^a-zçğıöşü]|$)`, 'i').test(hay)) {
      return ilce
    }
  }
  return 'Merkez'
}

// ─── Türkçe Yazım Kurallarına Göre Metin Düzenleyici ─────────────────────────
const UPPER_ACRONYMS = new Set([
  'TOGÜ',
  'TOKİ',
  'TOBB',
  'GOP',
  'MTAL',
  'ÇPL',
  'BİLSEM',
  'TDP',
  'TEM',
  'SMS',
  'KYK',
  'SİBERAY',
  'PK',
  'A/B',
  'A',
  'B',
])

const LOWER_WORDS = new Set(['ve', 'ile', 'veya', 'için', 'de', 'da'])

function capTrWord(w: string, isFirst: boolean): string {
  if (!w) return w
  if (/^[IVX]+\.?$/.test(w.toUpperCase())) return w.toUpperCase()
  const upper = w.toLocaleUpperCase('tr-TR')
  if (UPPER_ACRONYMS.has(upper)) return upper
  if (/^PK:\d+$/i.test(w)) return 'PK: ' + w.slice(3)
  if (/^NO:\d+/i.test(w)) return 'No: ' + w.slice(3)

  const lower = w.toLocaleLowerCase('tr-TR')
  if (!isFirst && LOWER_WORDS.has(lower)) return lower
  if (lower === 'ibn-i') return 'İbn-i'
  if (lower === 'behzat-ı') return 'Behzat-ı'
  if (lower === "kur'an") return "Kur'an"

  if (w.includes('-') && !lower.startsWith('ibn-') && !lower.startsWith('behzat-')) {
    return w
      .split('-')
      .map((p, idx) => capTrWord(p, idx === 0 ? isFirst : true))
      .join('-')
  }
  if (w.includes('/') && !/^\d/.test(w)) {
    return w
      .split('/')
      .map((p) => capTrWord(p, true))
      .join('/')
  }
  const firstChar = lower[0].toLocaleUpperCase('tr-TR')
  return firstChar + lower.slice(1)
}

export function cleanSiberayTurkishText(
  raw: any,
  opts: { isCoordinator?: boolean; isHyphenSeparated?: boolean } = {}
): string {
  let s = String(raw ?? '').trim()
  if (!s || s === '-') return ''

  s = s.replace(/\)\s*Erbaa/gi, '(Erbaa')
  s = s.replace(/([^\s(])\(/g, '$1 (')
  s = s.replace(/\)([^\s),.;:])/g, ') $1')
  s = s.replace(/\s*,\s*/g, ', ')
  s = s.replace(/100\.YIL/gi, '100. Yıl')
  s = s.replace(/M\.EMİN/gi, 'M. Emin')
  s = s.replace(/H\.ONUR/gi, 'H. Onur')
  s = s.replace(/NO\s*:\s*/gi, 'No: ')
  s = s.replace(/\bNO\s+(\d+)/gi, 'No: $1')
  s = s.replace(/İLK\.OKULU/gi, 'İlkokulu')

  // Yaygın Türkçe yazım yanlışlarını düzelt
  s = s.replace(/\bCOK\b/gi, 'Çok')
  s = s.replace(/PROĞRAMLI/gi, 'Programlı')
  s = s.replace(/PROĞRAMI/gi, 'Programı')
  s = s.replace(/\bCPL\b/gi, 'ÇPL')
  s = s.replace(/ORTAOKULI\b/gi, 'Ortaokulu')
  s = s.replace(/BİRLİĞİİ/gi, 'Birliği')
  s = s.replace(/İnavosyon/gi, 'İnovasyon')
  s = s.replace(/\(2 Oturum Halide\)/gi, '(2 Oturum Halinde)')
  s = s.replace(/Politkalar/gi, 'Politikalar')
  s = s.replace(/FALİYETİ/gi, 'Faaliyeti')
  s = s.replace(/FALİYET/gi, 'Faaliyet')
  s = s.replace(/KORDİNESİNDE/gi, 'Koordinesinde')
  s = s.replace(/KORDİNATÖR/gi, 'Koordinatör')
  s = s.replace(/KADINA ŞİD\./gi, 'Kadına Şiddet')
  s = s.replace(/KURAN KURSU/gi, "Kur'an Kursu")
  s = s.replace(/ÇAYOCAĞI/gi, 'Çay Ocağı')
  s = s.replace(/OYNANILAN/gi, 'Oynanan')
  s = s.replace(/MESLEK YÜKSEK OKULU/gi, 'Meslek Yüksekokulu')
  s = s.replace(/AHMETAZİZ/gi, 'Ahmet Aziz')
  s = s.replace(/AHMETZ AZİZ/gi, 'Ahmet Aziz')
  s = s.replace(/MESUT KAYA DUYGU SENA DEMİRCAN/gi, 'Mesut Kaya - Duygu Sena Demircan')

  if (opts.isCoordinator || opts.isHyphenSeparated) {
    s = s.replace(/\s*-\s*/g, ' - ')
  }

  s = s.replace(/\s+/g, ' ').trim().replace(/\.$/, '')

  const tokens = s.split(' ')
  const formatted = tokens.map((tok, idx) => {
    let prefix = ''
    let suffix = ''
    let core = tok
    while (core.startsWith('(')) {
      prefix += '('
      core = core.slice(1)
    }
    while (core.endsWith(')') || core.endsWith(',') || core.endsWith('.')) {
      const lowerCore = core.toLocaleLowerCase('tr-TR')
      if (
        core.endsWith('.') &&
        /^(şb|müd|cad|sk|mah|bul|üni|emn|no|h|m|\d+|[ivx]+)\.$/.test(lowerCore)
      ) {
        break
      }
      suffix = core.slice(-1) + suffix
      core = core.slice(0, -1)
    }
    if (!core) return tok
    const isFirst = idx === 0 || prefix.includes('(') || tokens[idx - 1] === '-'
    return prefix + capTrWord(core, isFirst) + suffix
  })

  let out = formatted.join(' ')
  out = out.replace(/(^|\s)Şb\.?(?=\s|$)/g, '$1Şb.')
  out = out.replace(/\bMüd\b\./g, 'Müd.')
  out = out.replace(/\bEmn\b\./g, 'Emn.')
  out = out.replace(/\bÜni\b\./g, 'Üni.')
  out = out.replace(/\bMah\b\./g, 'Mah.')
  out = out.replace(/\bSk\b\./g, 'Sk.')
  out = out.replace(/\bBul\b\./g, 'Bul.')
  return out
}

export function cleanSiberayEtkinlikTuru(raw: any): string {
  const s = String(raw ?? '').trim()
  if (!s) return ''
  const u = s.toLocaleUpperCase('tr-TR')
  if (u === 'KONFERANS') return 'Konferans'
  if (u.includes('BROŞÜR') && u.includes('STAND')) return 'Broşür - Stand Çalışması'
  if (u.includes('ESNAF')) return 'Esnaf Ziyareti'
  if (u.includes('EĞİTİM')) return 'Eğitim Faaliyeti'
  if (u.includes('SMS')) return 'Bilgilendirme SMS'
  return cleanSiberayTurkishText(s)
}

export function formatSiberayDateDisplay(tarih: string, bitisTarihi?: string): string {
  const fmt = (iso: string) => {
    if (!iso) return ''
    const m = iso.match(/^(\d{4})-(\d{2})-(\d{2})$/)
    if (m) return `${m[3]}.${m[2]}.${m[1]}`
    return iso
  }
  const d1 = fmt(tarih)
  const d2 = bitisTarihi ? fmt(bitisTarihi) : d1
  return d2 && d2 !== d1 ? `${d1} - ${d2}` : d1
}

export function formatNumberTr(n: number | undefined | null): string {
  return Number(n || 0).toLocaleString('tr-TR')
}

export function parseSiberayDateCell(raw: any): { tarih: string; bitis_tarihi: string } | null {
  if (raw === null || raw === undefined || raw === '') return null
  if (typeof raw === 'number' && raw > 30000 && raw < 70000) {
    const d = XLSX.SSF.parse_date_code(raw)
    if (d) {
      const iso = `${d.y}-${String(d.m).padStart(2, '0')}-${String(d.d).padStart(2, '0')}`
      return { tarih: iso, bitis_tarihi: iso }
    }
  }
  if (raw instanceof Date && !isNaN(raw.getTime())) {
    const iso = dayjs(raw).format('YYYY-MM-DD')
    return { tarih: iso, bitis_tarihi: iso }
  }
  let s = String(raw).trim()
  if (!s) return null
  s = s.replace('15.09.2029', '15.09.2026')

  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) {
    return { tarih: s, bitis_tarihi: s }
  }
  const mRangeTr = s.match(/(\d{1,2})[./](\d{1,2})[./](\d{4})\s*-\s*(\d{1,2})[./](\d{1,2})[./](\d{4})/)
  if (mRangeTr) {
    let y1 = Number(mRangeTr[3])
    const y2 = Number(mRangeTr[6])
    if (y1 > y2 + 1) y1 = y2
    const d1 = `${y1}-${String(mRangeTr[2]).padStart(2, '0')}-${String(mRangeTr[1]).padStart(2, '0')}`
    const d2 = `${y2}-${String(mRangeTr[5]).padStart(2, '0')}-${String(mRangeTr[4]).padStart(2, '0')}`
    return { tarih: d1, bitis_tarihi: d2 }
  }
  const mTr = s.match(/^(\d{1,2})[./](\d{1,2})[./](\d{4})/)
  if (mTr) {
    const iso = `${mTr[3]}-${String(mTr[2]).padStart(2, '0')}-${String(mTr[1]).padStart(2, '0')}`
    return { tarih: iso, bitis_tarihi: iso }
  }
  const mIso = s.match(/^(\d{4})-(\d{2})-(\d{2})/)
  if (mIso) {
    const iso = `${mIso[1]}-${mIso[2]}-${mIso[3]}`
    return { tarih: iso, bitis_tarihi: iso }
  }
  return null
}

// ─── Veri Yükleme & Kaydetme (SQLite API) ────────────────────────────────────
export function sortSiberayEtkinlikler(list: SiberayEtkinlik[]): SiberayEtkinlik[] {
  const sorted = [...list].sort((a, b) => {
    const cmp = String(b.tarih || '').localeCompare(String(a.tarih || ''))
    if (cmp !== 0) return cmp
    return (b.sira_no || 0) - (a.sira_no || 0)
  })
  return sorted.map((item, idx) => ({
    ...item,
    etkinlik_yeri: item.etkinlik_yeri || inferSiberayIlce(item.okul_adi, item.birimler),
    sira_no: sorted.length - idx,
    yil: Number(String(item.tarih || '').slice(0, 4)) || item.yil || new Date().getFullYear(),
  }))
}

export async function loadSiberayData(force = false): Promise<{
  etkinlikler: SiberayEtkinlik[]
  okullar: SiberayOkul[]
}> {
  const [etkRes, okulRes] = await Promise.all([
    fetchCollectionData<SiberayEtkinlik[]>(AI_COLL_SIBERAY_ETKINLIK, force),
    fetchCollectionData<SiberayOkul[]>(AI_COLL_SIBERAY_OKUL, force),
  ])

  let etkinlikler = Array.isArray(etkRes.data) ? etkRes.data : []
  let okullar = Array.isArray(okulRes.data) ? okulRes.data : []

  if (etkinlikler.length === 0) {
    etkinlikler = sortSiberayEtkinlikler(SIBERAY_INITIAL_ETKINLIKLER)
    try {
      await axios.post(`/api/data/${AI_COLL_SIBERAY_ETKINLIK}`, etkinlikler)
      setCachedData(AI_COLL_SIBERAY_ETKINLIK, etkinlikler)
    } catch {
      // Çevrimdışıysa yerel seed ile devam et
    }
  } else {
    etkinlikler = sortSiberayEtkinlikler(etkinlikler)
  }

  if (okullar.length === 0) {
    okullar = [...SIBERAY_INITIAL_OKULLAR]
    try {
      await axios.post(`/api/data/${AI_COLL_SIBERAY_OKUL}`, okullar)
      setCachedData(AI_COLL_SIBERAY_OKUL, okullar)
    } catch {
      // Çevrimdışıysa yerel seed ile devam et
    }
  }

  return { etkinlikler, okullar }
}

export async function saveSiberayEtkinlikler(list: SiberayEtkinlik[]): Promise<SiberayEtkinlik[]> {
  const normalized = sortSiberayEtkinlikler(list)
  await axios.post(`/api/data/${AI_COLL_SIBERAY_ETKINLIK}`, normalized)
  setCachedData(AI_COLL_SIBERAY_ETKINLIK, normalized)
  return normalized
}

export async function saveSiberayOkullar(list: SiberayOkul[]): Promise<SiberayOkul[]> {
  const normalized = list.map((o, idx) => ({ ...o, sira_no: idx + 1 }))
  await axios.post(`/api/data/${AI_COLL_SIBERAY_OKUL}`, normalized)
  setCachedData(AI_COLL_SIBERAY_OKUL, normalized)
  return normalized
}

// ─── Günlük / Haftalık / Aylık İstatistik Gruplayıcılar ──────────────────────
export interface SiberayPeriyotIstatistik {
  key: string
  etiket: string
  alt_etiket?: string
  etkinlik_sayisi: number
  kisi_sayisi: number
  brosur: number
  afis: number
  turler: Record<string, number>
  kayitlar: SiberayEtkinlik[]
}

export function buildGunlukIstatistik(list: SiberayEtkinlik[]): SiberayPeriyotIstatistik[] {
  const map = new Map<string, SiberayPeriyotIstatistik>()
  for (const e of list) {
    const key = e.tarih
    if (!key) continue
    let grp = map.get(key)
    if (!grp) {
      const d = dayjs(key)
      const gunAdi = ['Pazar', 'Pazartesi', 'Salı', 'Çarşamba', 'Perşembe', 'Cuma', 'Cumartesi'][d.day()] || ''
      grp = {
        key,
        etiket: formatSiberayDateDisplay(key),
        alt_etiket: gunAdi,
        etkinlik_sayisi: 0,
        kisi_sayisi: 0,
        brosur: 0,
        afis: 0,
        turler: {},
        kayitlar: [],
      }
      map.set(key, grp)
    }
    grp.etkinlik_sayisi += 1
    grp.kisi_sayisi += Number(e.kisi_sayisi || 0)
    grp.brosur += Number(e.brosur || 0)
    grp.afis += Number(e.afis || 0)
    const tur = e.etkinlik_turu || 'Belirtilmedi'
    grp.turler[tur] = (grp.turler[tur] || 0) + 1
    grp.kayitlar.push(e)
  }
  return Array.from(map.values()).sort((a, b) => b.key.localeCompare(a.key))
}

export function buildHaftalikIstatistik(list: SiberayEtkinlik[]): SiberayPeriyotIstatistik[] {
  const map = new Map<string, SiberayPeriyotIstatistik>()
  for (const e of list) {
    if (!e.tarih) continue
    const d = dayjs(e.tarih)
    if (!d.isValid()) continue
    const wStart = d.startOf('isoWeek')
    const wEnd = d.endOf('isoWeek')
    const key = wStart.format('YYYY-MM-DD')
    let grp = map.get(key)
    if (!grp) {
      grp = {
        key,
        etiket: `${wStart.format('DD.MM.YYYY')} - ${wEnd.format('DD.MM.YYYY')}`,
        alt_etiket: `${wStart.isoWeekYear()} / ${d.isoWeek()}. Hafta`,
        etkinlik_sayisi: 0,
        kisi_sayisi: 0,
        brosur: 0,
        afis: 0,
        turler: {},
        kayitlar: [],
      }
      map.set(key, grp)
    }
    grp.etkinlik_sayisi += 1
    grp.kisi_sayisi += Number(e.kisi_sayisi || 0)
    grp.brosur += Number(e.brosur || 0)
    grp.afis += Number(e.afis || 0)
    const tur = e.etkinlik_turu || 'Belirtilmedi'
    grp.turler[tur] = (grp.turler[tur] || 0) + 1
    grp.kayitlar.push(e)
  }
  return Array.from(map.values()).sort((a, b) => b.key.localeCompare(a.key))
}

export function buildAylikIstatistik(list: SiberayEtkinlik[]): SiberayPeriyotIstatistik[] {
  const map = new Map<string, SiberayPeriyotIstatistik>()
  for (const e of list) {
    if (!e.tarih) continue
    const yil = Number(e.tarih.slice(0, 4))
    const ay = Number(e.tarih.slice(5, 7))
    if (!yil || !ay) continue
    const key = `${yil}-${String(ay).padStart(2, '0')}`
    let grp = map.get(key)
    if (!grp) {
      const ayAdi = SIBERAY_AY_ISIMLERI[ay - 1] || `${ay}. Ay`
      grp = {
        key,
        etiket: `${ayAdi} ${yil}`,
        alt_etiket: `${yil} / ${ay}. Ay`,
        etkinlik_sayisi: 0,
        kisi_sayisi: 0,
        brosur: 0,
        afis: 0,
        turler: {},
        kayitlar: [],
      }
      map.set(key, grp)
    }
    grp.etkinlik_sayisi += 1
    grp.kisi_sayisi += Number(e.kisi_sayisi || 0)
    grp.brosur += Number(e.brosur || 0)
    grp.afis += Number(e.afis || 0)
    const tur = e.etkinlik_turu || 'Belirtilmedi'
    grp.turler[tur] = (grp.turler[tur] || 0) + 1
    grp.kayitlar.push(e)
  }
  return Array.from(map.values()).sort((a, b) => b.key.localeCompare(a.key))
}

// ─── Excel İçe Aktarım (Türkçe Kurallarına Göre Otomatik Düzenlemeli) ────────
export function parseSiberayExcelFile(buffer: ArrayBuffer): {
  etkinlikler: SiberayEtkinlik[]
  okullar: SiberayOkul[]
} {
  const wb = XLSX.read(buffer, { type: 'array', cellDates: false })
  const importedEvents: SiberayEtkinlik[] = []
  const importedSchools: SiberayOkul[] = []

  const cleanPhone = (raw: any): string => {
    const s = String(raw ?? '').trim()
    if (!s || s === '-') return ''
    const digits = s.replace(/\D/g, '')
    if (digits.length === 7) return `0356 ${digits.slice(0, 3)} ${digits.slice(3, 5)} ${digits.slice(5)}`
    if (digits.length === 10 && digits.startsWith('5')) {
      return `0${digits.slice(0, 3)} ${digits.slice(3, 6)} ${digits.slice(6, 8)} ${digits.slice(8)}`
    }
    return s
  }

  for (const sheetName of wb.SheetNames) {
    const ws = wb.Sheets[sheetName]
    const rows: any[][] = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' })
    let mode: 'auto' | 'okul' | 'etkinlik' = 'auto'
    let colMap = { tarih: 1, okul: 2, yer: -1, kisi: 3, brosur: 4, afis: 5, tur: 6, koor: 8, konu: -1, birim: 9 }

    for (const r of rows) {
      if (!Array.isArray(r)) continue
      const joined = r.map((c) => String(c ?? '').trim()).join(' ').toLocaleUpperCase('tr-TR')
      if (!joined.trim()) continue

      if (joined.includes('OKUL ADRES') || (joined.includes('TÜRÜ') && joined.includes('TELEFON'))) {
        mode = 'okul'
        continue
      }
      if (joined.includes('ULAŞILAN') || joined.includes('BROŞÜR') || joined.includes('KORDİNATÖR') || joined.includes('KOORDİNATÖR')) {
        mode = 'etkinlik'
        r.forEach((cell, idx) => {
          const cu = String(cell ?? '').trim().toLocaleUpperCase('tr-TR')
          if (cu === 'TARİH') colMap.tarih = idx
          else if (cu.includes('OKUL ADI') || cu.includes('KURUM')) colMap.okul = idx
          else if (cu.includes('ETKİNLİK YERİ') || cu === 'İLÇE' || cu === 'YER') colMap.yer = idx
          else if (cu.includes('ULAŞILAN') || cu.includes('KİŞİ SAYISI')) colMap.kisi = idx
          else if (cu.includes('BROŞÜR')) colMap.brosur = idx
          else if (cu.includes('AFİŞ')) colMap.afis = idx
          else if (cu.includes('ETKİNLİK TÜR')) colMap.tur = idx
          else if (cu.includes('KORDİNATÖR') || cu.includes('KOORDİNATÖR')) colMap.koor = idx
          else if (cu.includes('EĞİTİM KONU') || cu === 'KONU' || cu === 'KONUSU') colMap.konu = idx
          else if (cu.includes('BİRİM')) colMap.birim = idx
        })
        continue
      }
      if (joined.includes('YAPILAN ETKİNLİKLER') || joined.includes('EĞİTİM ÖĞRETİM DÖNEMİ')) {
        if (!joined.includes('OKUL TABLOSU')) mode = 'etkinlik'
        continue
      }

      if (mode === 'okul') {
        const sno = Number(r[0])
        const turRaw = String(r[1] ?? '').trim().toLocaleUpperCase('tr-TR')
        const adRaw = String(r[2] ?? '').trim()
        if (!sno || !adRaw || !['İLKOKUL', 'ORTAOKUL', 'LİSE', 'ÜNİVERSİTE'].some((t) => turRaw.includes(t))) continue
        const turu: SiberayOkulTuru = turRaw.includes('İLKOKUL')
          ? 'İlkokul'
          : turRaw.includes('ORTAOKUL')
            ? 'Ortaokul'
            : turRaw.includes('LİSE')
              ? 'Lise'
              : turRaw.includes('ÜNİVERSİTE')
                ? 'Üniversite'
                : 'Diğer'
        importedSchools.push({
          id: `siberay_okul_imp_${Date.now()}_${importedSchools.length}`,
          sira_no: importedSchools.length + 1,
          turu,
          okul_adi: cleanSiberayTurkishText(adRaw),
          adres: cleanSiberayTurkishText(r[3]),
          telefon: cleanPhone(r[4]),
        })
      } else {
        const parsedDate = parseSiberayDateCell(r[colMap.tarih])
        const okulAdi = cleanSiberayTurkishText(r[colMap.okul])
        if (!parsedDate || !okulAdi || okulAdi.toLocaleUpperCase('tr-TR') === 'TOPLAM') continue
        const koordinatorRaw = r[colMap.koor] || r[colMap.koor - 1] || ''
        const birimVal = cleanSiberayTurkishText(r[colMap.birim], { isHyphenSeparated: true })
        const yerVal =
          colMap.yer >= 0 && r[colMap.yer]
            ? cleanSiberayTurkishText(r[colMap.yer])
            : inferSiberayIlce(okulAdi, birimVal)
        importedEvents.push({
          id: `siberay_etk_imp_${Date.now()}_${importedEvents.length}`,
          sira_no: importedEvents.length + 1,
          tarih: parsedDate.tarih,
          bitis_tarihi: parsedDate.bitis_tarihi,
          okul_adi: okulAdi,
          etkinlik_yeri: yerVal,
          kisi_sayisi: Number(r[colMap.kisi] || 0) || 0,
          brosur: Number(r[colMap.brosur] || 0) || 0,
          afis: Number(r[colMap.afis] || 0) || 0,
          etkinlik_turu: cleanSiberayEtkinlikTuru(r[colMap.tur]),
          koordinator: cleanSiberayTurkishText(koordinatorRaw, { isCoordinator: true }),
          egitim_konusu: colMap.konu >= 0 ? cleanSiberayTurkishText(r[colMap.konu]) : '',
          birimler: birimVal,
          yil: Number(parsedDate.tarih.slice(0, 4)) || new Date().getFullYear(),
        })
      }
    }
  }

  return { etkinlikler: importedEvents, okullar: importedSchools }
}

// ─── Kurumsal Excel Dışa Aktarım (Etkinlikler + İstatistik + Okul Tablosu) ───
export async function exportSiberayKurumsalExcel(opts: {
  etkinlikler: SiberayEtkinlik[]
  okullar: SiberayOkul[]
  filtreAciklama?: string
}): Promise<void> {
  const wb = new ExcelJS.Workbook()
  wb.creator = 'Şube Yönetim Sistemi — SİBERAY'
  wb.created = new Date()

  const HEADER_FILL: ExcelJS.Fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1F4E78' } }
  const SUB_FILL: ExcelJS.Fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFD9E1F2' } }
  const TOTAL_FILL: ExcelJS.Fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE2EFDA' } }
  const BORDER: Partial<ExcelJS.Borders> = {
    top: { style: 'thin', color: { argb: 'FFBFBFBF' } },
    left: { style: 'thin', color: { argb: 'FFBFBFBF' } },
    bottom: { style: 'thin', color: { argb: 'FFBFBFBF' } },
    right: { style: 'thin', color: { argb: 'FFBFBFBF' } },
  }

  // 1. Sayfa: Yapılan Etkinlikler
  const wsEtk = wb.addWorksheet('Yapılan Etkinlikler')
  wsEtk.columns = [
    { width: 8 },
    { width: 20 },
    { width: 46 },
    { width: 16 },
    { width: 18 },
    { width: 12 },
    { width: 10 },
    { width: 24 },
    { width: 28 },
    { width: 30 },
    { width: 28 },
  ]
  const t1 = wsEtk.addRow([
    `ADLİ İŞLEMLER BÜRO AMİRLİĞİ — SİBERAY YAPILAN ETKİNLİKLER${opts.filtreAciklama ? ` (${opts.filtreAciklama})` : ''}`,
  ])
  wsEtk.mergeCells(t1.number, 1, t1.number, 11)
  t1.height = 26
  t1.getCell(1).font = { bold: true, size: 12, color: { argb: 'FFFFFFFF' } }
  t1.getCell(1).fill = HEADER_FILL
  t1.getCell(1).alignment = { horizontal: 'center', vertical: 'middle' }

  const h1 = wsEtk.addRow([
    'SIRA',
    'TARİH',
    'OKUL ADI',
    'ETKİNLİK YERİ',
    'ULAŞILAN KİŞİ SAYISI',
    'BROŞÜR',
    'AFİŞ',
    'ETKİNLİK TÜRÜ',
    'KOORDİNATÖR',
    'EĞİTİM KONUSU',
    'BİRİMLER',
  ])
  h1.height = 22
  h1.eachCell((c) => {
    c.font = { bold: true, size: 10 }
    c.fill = SUB_FILL
    c.border = BORDER
    c.alignment = { horizontal: 'center', vertical: 'middle' }
  })

  const chrono = [...opts.etkinlikler].sort((a, b) => a.tarih.localeCompare(b.tarih))
  let topKisi = 0
  let topBrosur = 0
  let topAfis = 0
  chrono.forEach((e, idx) => {
    topKisi += Number(e.kisi_sayisi || 0)
    topBrosur += Number(e.brosur || 0)
    topAfis += Number(e.afis || 0)
    const r = wsEtk.addRow([
      idx + 1,
      formatSiberayDateDisplay(e.tarih, e.bitis_tarihi),
      e.okul_adi,
      e.etkinlik_yeri || inferSiberayIlce(e.okul_adi, e.birimler),
      e.kisi_sayisi || 0,
      e.brosur || 0,
      e.afis || 0,
      e.etkinlik_turu || '',
      e.koordinator || '',
      e.egitim_konusu || '',
      e.birimler || '',
    ])
    r.eachCell((c, cIdx) => {
      c.border = BORDER
      c.font = { size: 10 }
      c.alignment = {
        horizontal: cIdx === 3 || cIdx === 9 || cIdx === 10 || cIdx === 11 ? 'left' : 'center',
        vertical: 'middle',
        wrapText: true,
      }
    })
  })

  const totRow = wsEtk.addRow(['', '', 'TOPLAM', '', topKisi, topBrosur, topAfis, `${chrono.length} Etkinlik`, '', '', ''])
  totRow.height = 22
  totRow.eachCell((c) => {
    c.font = { bold: true, size: 10 }
    c.fill = TOTAL_FILL
    c.border = BORDER
    c.alignment = { horizontal: 'center', vertical: 'middle' }
  })

  // 2. Sayfa: Aylık ve Haftalık İstatistik Özeti
  const wsIst = wb.addWorksheet('Aylık-Haftalık İstatistik')
  wsIst.columns = [
    { width: 26 },
    { width: 18 },
    { width: 18 },
    { width: 20 },
    { width: 16 },
    { width: 14 },
  ]
  const addStatSection = (baslik: string, rows: SiberayPeriyotIstatistik[]) => {
    const tr = wsIst.addRow([baslik])
    wsIst.mergeCells(tr.number, 1, tr.number, 6)
    tr.height = 24
    tr.getCell(1).font = { bold: true, size: 11, color: { argb: 'FFFFFFFF' } }
    tr.getCell(1).fill = HEADER_FILL
    tr.getCell(1).alignment = { horizontal: 'center', vertical: 'middle' }

    const hr = wsIst.addRow(['DÖNEM', 'DETAY', 'ETKİNLİK SAYISI', 'ULAŞILAN KİŞİ', 'BROŞÜR', 'AFİŞ'])
    hr.height = 20
    hr.eachCell((c) => {
      c.font = { bold: true, size: 10 }
      c.fill = SUB_FILL
      c.border = BORDER
      c.alignment = { horizontal: 'center', vertical: 'middle' }
    })

    for (const s of rows) {
      const r = wsIst.addRow([s.etiket, s.alt_etiket || '', s.etkinlik_sayisi, s.kisi_sayisi, s.brosur, s.afis])
      r.eachCell((c, idx) => {
        c.border = BORDER
        c.font = { size: 10 }
        c.alignment = { horizontal: idx <= 2 ? 'left' : 'center', vertical: 'middle' }
      })
    }
    wsIst.addRow([])
  }

  addStatSection('AYLIK SİBERAY İSTATİSTİK TABLOSU', buildAylikIstatistik(opts.etkinlikler))
  addStatSection('HAFTALIK SİBERAY İSTATİSTİK TABLOSU', buildHaftalikIstatistik(opts.etkinlikler))
  addStatSection('GÜNLÜK SİBERAY İSTATİSTİK TABLOSU', buildGunlukIstatistik(opts.etkinlikler))

  // 3. Sayfa: Genel Okul Tablosu
  const wsOkul = wb.addWorksheet('Genel Okul Tablosu')
  wsOkul.columns = [{ width: 8 }, { width: 14 }, { width: 46 }, { width: 52 }, { width: 18 }]
  const tOkul = wsOkul.addRow(['GENEL OKUL REHBERİ TABLOSU'])
  wsOkul.mergeCells(tOkul.number, 1, tOkul.number, 5)
  tOkul.height = 24
  tOkul.getCell(1).font = { bold: true, size: 11, color: { argb: 'FFFFFFFF' } }
  tOkul.getCell(1).fill = HEADER_FILL
  tOkul.getCell(1).alignment = { horizontal: 'center', vertical: 'middle' }

  const hOkul = wsOkul.addRow(['S.NO', 'TÜRÜ', 'OKUL ADI', 'OKUL ADRESİ', 'TELEFON NO'])
  hOkul.height = 20
  hOkul.eachCell((c) => {
    c.font = { bold: true, size: 10 }
    c.fill = SUB_FILL
    c.border = BORDER
    c.alignment = { horizontal: 'center', vertical: 'middle' }
  })
  opts.okullar.forEach((o, idx) => {
    const r = wsOkul.addRow([idx + 1, o.turu, o.okul_adi, o.adres, o.telefon || '-'])
    r.eachCell((c, cIdx) => {
      c.border = BORDER
      c.font = { size: 10 }
      c.alignment = { horizontal: cIdx === 3 || cIdx === 4 ? 'left' : 'center', vertical: 'middle' }
    })
  })

  const buf = await wb.xlsx.writeBuffer()
  const blob = new Blob([buf], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  })
  const url = URL.createObjectURL(blob)
  const a = document.createElement('a')
  const damga = new Date().toLocaleDateString('tr-TR').replace(/\./g, '_')
  a.href = url
  a.download = `SIBERAY_Faaliyet_ve_Istatistik_${damga}.xlsx`
  document.body.appendChild(a)
  a.click()
  document.body.removeChild(a)
  URL.revokeObjectURL(url)
}
