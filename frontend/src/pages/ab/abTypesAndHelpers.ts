import axios from 'axios'
import * as XLSX from 'xlsx'
import ExcelJS from 'exceljs'
import { fetchCollectionData, setCachedData } from '../../utils/dataCache'
import {
  AB_INITIAL_AYLIK,
  AB_INITIAL_DOSYA,
  AB_INITIAL_HAFTALIK_RECENT,
  AB_INITIAL_YILLIK,
} from './abInitialSeed'

// ─── Koleksiyon Anahtarları (backend/sube.sqlite) ─────────────────────────
export const AB_COLL_DOSYA = 'ab_dosya_kayitlari'
export const AB_COLL_SAHIS = 'ab_sahis_raporlari'
export const AB_COLL_HAFTALIK = 'ab_haftalik_donemler'
export const AB_COLL_AYLIK = 'ab_aylik_tablolar'
export const AB_COLL_YILLIK = 'ab_yillik_tablo'

// ─── Veri Modelleri ───────────────────────────────────────────────────────
export type ABListeTuru = 'delil' | 'biten'
export type ABDosyaDurumu = 'beklemede' | 'inceleniyor' | 'bitti' | 'iade'
export type ABImajDurumu = 'belirtilmedi' | 'alindi' | 'alinmadi'

export interface ABDosyaKaydi {
  id: string
  sira_no: number
  liste_turu: ABListeTuru
  gelis_tarihi: string
  bitis_tarihi: string
  tarih?: string
  rapor_tarihi?: string
  birim: string
  evrak_rafi: string
  sorusturma_no: string
  aciklama: string
  tc_kimlik: string
  supheli: string
  personel?: string
  durum: ABDosyaDurumu
  imaj_durumu: ABImajDurumu
  baskanliga_gonderildi: boolean
  // MOBİL (4 Sütun)
  cep_telefonu: number
  sim_kart: number
  mobil_hafiza_karti: number
  tablet: number
  // VERİ (8 Alt Alan — hem Dosya Defteri hem Haftalık/Aylık tabloyla %100 uyumlu)
  pc: number
  hdd: number
  flash_disk: number
  veri_hafiza_karti: number
  fotograf_makinesi: number
  cd_dvd_disket: number
  dvr: number
  mp3_navigasyon_diger: number
  kayit_zamani?: string
  ekleyen?: string
}

export interface ABSahisRaporu {
  id: string
  sira_no: number
  ad_soyad: string
  tc_kimlik: string
  sorusturma_no?: string
  birim?: string
  rapor_tarihi?: string
  aciklama?: string
  kayit_zamani?: string
  ekleyen?: string
}

export interface ABHaftalikHareket {
  biten_sahis: number
  yeni_sahis: number
  biten_cep_telefonu: number
  yeni_cep_telefonu: number
  biten_sim_kart: number
  yeni_sim_kart: number
  biten_mobil_hafiza: number
  yeni_mobil_hafiza: number
  biten_tablet: number
  yeni_tablet: number
  biten_pc_hdd: number
  yeni_pc_hdd: number
  biten_flash_disk: number
  yeni_flash_disk: number
  biten_veri_hafiza: number
  yeni_veri_hafiza: number
  biten_diger_veri: number
  yeni_diger_veri: number
}

export interface ABDetayVeriKirilimi {
  biten_cd_dvd_disket: number
  biten_fotograf_kamera: number
  biten_dvr: number
  biten_mp3_navi_diger: number
}

export interface ABHaftalikBoyutGb {
  hard_disk: number
  cep_telefonu_tablet_pc: number
  hafiza_karti: number
  sim_kart: number
  fotograf_makinasi: number
  kamera: number
  cd_dvd: number
  flash_bellek: number
  kart_kopyalama_aparati: number
  laptop: number
  diger: number
  toplam_incelenen_gb: number
  imaj_mobil_adet: number
  imaj_mobil_gb: number
  imaj_hdd_diger_adet: number
  imaj_hdd_diger_gb: number
  yeni_gelen_kontrol_adet: number | null
  yeni_gelen_gb: number
}

export function createEmptyBoyutGb(): ABHaftalikBoyutGb {
  return {
    hard_disk: 0,
    cep_telefonu_tablet_pc: 0,
    hafiza_karti: 0,
    sim_kart: 0,
    fotograf_makinasi: 0,
    kamera: 0,
    cd_dvd: 0,
    flash_bellek: 0,
    kart_kopyalama_aparati: 0,
    laptop: 0,
    diger: 0,
    toplam_incelenen_gb: 0,
    imaj_mobil_adet: 0,
    imaj_mobil_gb: 0,
    imaj_hdd_diger_adet: 0,
    imaj_hdd_diger_gb: 0,
    yeni_gelen_kontrol_adet: null,
    yeni_gelen_gb: 0,
  }
}

export function calcIncelenenToplamGb(b?: Partial<ABHaftalikBoyutGb> | null): number {
  if (!b) return 0
  const sum =
    toNum(b.hard_disk) +
    toNum(b.cep_telefonu_tablet_pc) +
    toNum(b.hafiza_karti) +
    toNum(b.sim_kart) +
    toNum(b.fotograf_makinasi) +
    toNum(b.kamera) +
    toNum(b.cd_dvd) +
    toNum(b.flash_bellek) +
    toNum(b.kart_kopyalama_aparati) +
    toNum(b.laptop) +
    toNum(b.diger)
  return Math.round((sum || toNum(b.toplam_incelenen_gb)) * 100) / 100
}

export interface ABHaftalikDonem {
  id: string
  sira_no: number
  yil: number
  ay: number
  baslangic_tarihi: string
  bitis_tarihi: string
  tarih?: string
  rapor_tarihi?: string
  donem_etiketi: string
  not: string
  hareket: ABHaftalikHareket
  detay_veri_kirilimi?: ABDetayVeriKirilimi
  boyut_gb?: ABHaftalikBoyutGb | null
  acilis_bakiyesi?: Pick<ABHaftalikDonem, 'mobil' | 'veri' | 'genel_toplam'> | null
  mobil: {
    biten: {
      cep_telefonu: number
      sim_kart: number
      mobil_hafiza_karti: number
      tablet: number
      toplam: number
    }
    bekleyen: {
      cep_telefonu: number
      sim_kart: number
      mobil_hafiza_karti: number
      tablet: number
      toplam: number
    }
    toplam: number
  }
  veri: {
    biten: {
      pc_hdd: number
      flash_disk: number
      veri_hafiza_karti: number
      diger_veri: number
      toplam: number
    }
    bekleyen: {
      pc_hdd: number
      flash_disk: number
      veri_hafiza_karti: number
      diger_veri: number
      toplam: number
    }
    toplam: number
  }
  genel_toplam: {
    biten_sahis: number
    biten_materyal: number
    bekleyen_sahis: number
    bekleyen_materyal: number
    toplam_sahis: number
    toplam_materyal: number
  }
  alt_ozet: {
    islemi_tamamlanan: number
    imaji_alinan: number | null
    imaji_alinmayan: number | null
  }
  kayit_zamani?: string
  ekleyen?: string
}

export type ABSucUnsuruKey =
  | 'bilgisayar_hdd'
  | 'cd_dvd_disket'
  | 'fotograf_kamera'
  | 'hafiza_flash'
  | 'dvr'
  | 'tablet'
  | 'sim_kart'
  | 'cep_telefonu'

export interface ABAylikAyVerisi {
  girildi: boolean
  bilgisayar_hdd: number
  cd_dvd_disket: number
  fotograf_kamera: number
  hafiza_flash: number
  dvr: number
  tablet: number
  sim_kart: number
  cep_telefonu: number
  gelen_evrak: number
  giden_evrak: number
}

export type ABAylikYilVerisi = Record<string, ABAylikAyVerisi>
export type ABAylikTablolar = Record<string, ABAylikYilVerisi>

export interface ABYillikKayit {
  bilgisayar_hdd: number
  cd_dvd_disket: number
  fotograf_kamera: number
  hafiza_flash: number
  dvr: number
  tablet: number
  sim_kart: number
  cep_telefonu: number
  toplam: number
  baskanliga_gonderilen: number | null
}

export type ABYillikTablo = Record<string, ABYillikKayit>

// ─── Kurumsal Sabitler ────────────────────────────────────────────────────
export const AB_SUC_UNSURU_SATIRLARI: { key: ABSucUnsuruKey; label: string; shortLabel: string; group: 'MOBİL' | 'VERİ' }[] = [
  { key: 'bilgisayar_hdd', label: 'BİLGİSAYAR, LAPTOP, HARDDİSK', shortLabel: 'Bilgisayar / HDD', group: 'VERİ' },
  { key: 'hafiza_flash', label: 'HAFIZA KARTI, FLASH DİSK', shortLabel: 'Hafıza Kartı / Flash', group: 'VERİ' },
  { key: 'dvr', label: 'DVD, CD, Kamera, Ses Kayıt Cihazı, DVR vb.', shortLabel: 'DVD, CD, Kamera, Ses Kayıt, DVR vb.', group: 'VERİ' },
  { key: 'tablet', label: 'TABLET', shortLabel: 'Tablet', group: 'MOBİL' },
  { key: 'sim_kart', label: 'SİM KART', shortLabel: 'SİM Kart', group: 'MOBİL' },
  { key: 'cep_telefonu', label: 'CEP TELEFONU/PDA', shortLabel: 'Cep Telefonu / PDA', group: 'MOBİL' },
]

export const AB_AY_ISIMLERI = [
  'Ocak', 'Şubat', 'Mart', 'Nisan', 'Mayıs', 'Haziran',
  'Temmuz', 'Ağustos', 'Eylül', 'Ekim', 'Kasım', 'Aralık',
]

export const AB_VARSAYILAN_BIRIMLER = [
  'Tokat CBS',
  'Turhal CBS',
  'Erbaa CBS',
  'Niksar CBS',
  'Zile CBS',
  'Reşadiye CBS',
  'Almus CBS',
  'Pazar CBS',
  'Artova CBS',
  'Yeşilyurt CBS',
  'Sulusaray CBS',
  'Başçiftlik CBS',
  'GOP Polis Merkezi',
  'Karşıyaka PMA',
  'KOM Şb. Md.',
  'TEM Şb. Md.',
  'Narkotik Suçlarla Müc. Şb. Md.',
  'Asayiş Şb. Md.',
  'Çocuk Şb. Md.',
  'Siber Suçlarla Müc. Şb. Md.',
  'İl Jandarma K.lığı',
  'Tokat Ağır Ceza Mah.',
  'Tokat Asliye Ceza Mah.',
]

export const AB_DURUM_META: Record<ABDosyaDurumu, { label: string; color: string }> = {
  beklemede: { label: 'Beklemede', color: 'orange' },
  inceleniyor: { label: 'İnceleniyor', color: 'processing' },
  bitti: { label: 'Tamamlandı (Bitti)', color: 'success' },
  iade: { label: 'İade / İmaj Alınmadı', color: 'default' },
}

export const AB_IMAJ_META: Record<ABImajDurumu, { label: string; color: string }> = {
  belirtilmedi: { label: 'Belirtilmedi', color: 'default' },
  alindi: { label: 'İmajı Alındı', color: 'cyan' },
  alinmadi: { label: 'İmajı Alınmadı', color: 'volcano' },
}

// ─── Yardımcı Sayı / Tarih Fonksiyonları ──────────────────────────────────
export function toNum(v: any): number {
  if (v === null || v === undefined || v === '') return 0
  const n = Number(v)
  return Number.isFinite(n) ? n : 0
}

export function formatNumberTr(v: number | null | undefined): string {
  if (v === null || v === undefined || Number.isNaN(Number(v))) return '0'
  return Number(v).toLocaleString('tr-TR')
}

/** 'GG.AA.YYYY' veya 'YYYY-AA-GG' -> zaman damgası (gece yarısı ms); geçersizse 0 */
export function parseTrDateMs(raw?: string | null): number {
  if (!raw) return 0
  const s = String(raw).trim().split(' ')[0]
  if (!s || s === '-' || s === '—') return 0
  let m = s.match(/^(\d{1,2})[./-](\d{1,2})[./-](\d{4})$/)
  if (m) return new Date(Number(m[3]), Number(m[2]) - 1, Number(m[1])).getTime()
  m = s.match(/^(\d{4})[./-](\d{1,2})[./-](\d{1,2})$/)
  if (m) return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3])).getTime()
  return 0
}

export function normalizeTrDateStr(raw?: string | null): string {
  const ms = parseTrDateMs(raw)
  if (!ms) return String(raw || '').trim()
  const d = new Date(ms)
  const dd = String(d.getDate()).padStart(2, '0')
  const mm = String(d.getMonth() + 1).padStart(2, '0')
  return `${dd}.${mm}.${d.getFullYear()}`
}

export function trDateToIso(raw?: string | null): string {
  const ms = parseTrDateMs(raw)
  if (!ms) return ''
  const d = new Date(ms)
  const dd = String(d.getDate()).padStart(2, '0')
  const mm = String(d.getMonth() + 1).padStart(2, '0')
  return `${d.getFullYear()}-${mm}-${dd}`
}

export function calcDosyaMobilToplam(r: Partial<ABDosyaKaydi>): number {
  return (
    toNum(r.cep_telefonu) +
    toNum(r.sim_kart) +
    toNum(r.mobil_hafiza_karti) +
    toNum(r.tablet)
  )
}

export function calcDosyaVeriToplam(r: Partial<ABDosyaKaydi>): number {
  return (
    toNum(r.pc) +
    toNum(r.hdd) +
    toNum(r.flash_disk) +
    toNum(r.veri_hafiza_karti) +
    toNum(r.fotograf_makinesi) +
    toNum(r.cd_dvd_disket) +
    toNum(r.dvr) +
    toNum(r.mp3_navigasyon_diger)
  )
}

export function calcDosyaGenelToplam(r: Partial<ABDosyaKaydi>): number {
  return calcDosyaMobilToplam(r) + calcDosyaVeriToplam(r)
}

export function createEmptyAyVerisi(girildi = false): ABAylikAyVerisi {
  return {
    girildi,
    bilgisayar_hdd: 0,
    cd_dvd_disket: 0,
    fotograf_kamera: 0,
    hafiza_flash: 0,
    dvr: 0,
    tablet: 0,
    sim_kart: 0,
    cep_telefonu: 0,
    gelen_evrak: 0,
    giden_evrak: 0,
  }
}

export function createEmptyYilAylikTablo(): ABAylikYilVerisi {
  const out: ABAylikYilVerisi = {}
  for (let m = 1; m <= 12; m++) {
    out[String(m)] = createEmptyAyVerisi(false)
  }
  return out
}

export function calcAyToplamMateryal(ay?: Partial<ABAylikAyVerisi> | null): number {
  if (!ay) return 0
  return AB_SUC_UNSURU_SATIRLARI.reduce((sum, row) => sum + toNum((ay as any)[row.key]), 0)
}

export function createEmptyHareket(): ABHaftalikHareket {
  return {
    biten_sahis: 0,
    yeni_sahis: 0,
    biten_cep_telefonu: 0,
    yeni_cep_telefonu: 0,
    biten_sim_kart: 0,
    yeni_sim_kart: 0,
    biten_mobil_hafiza: 0,
    yeni_mobil_hafiza: 0,
    biten_tablet: 0,
    yeni_tablet: 0,
    biten_pc_hdd: 0,
    yeni_pc_hdd: 0,
    biten_flash_disk: 0,
    yeni_flash_disk: 0,
    biten_veri_hafiza: 0,
    yeni_veri_hafiza: 0,
    biten_diger_veri: 0,
    yeni_diger_veri: 0,
  }
}

export function calcHareketBitenMateryal(h?: Partial<ABHaftalikHareket> | null): number {
  if (!h) return 0
  return (
    toNum(h.biten_cep_telefonu) +
    toNum(h.biten_sim_kart) +
    toNum(h.biten_mobil_hafiza) +
    toNum(h.biten_tablet) +
    toNum(h.biten_pc_hdd) +
    toNum(h.biten_flash_disk) +
    toNum(h.biten_veri_hafiza) +
    toNum(h.biten_diger_veri)
  )
}

export function calcHareketYeniMateryal(h?: Partial<ABHaftalikHareket> | null): number {
  if (!h) return 0
  return (
    toNum(h.yeni_cep_telefonu) +
    toNum(h.yeni_sim_kart) +
    toNum(h.yeni_mobil_hafiza) +
    toNum(h.yeni_tablet) +
    toNum(h.yeni_pc_hdd) +
    toNum(h.yeni_flash_disk) +
    toNum(h.yeni_veri_hafiza) +
    toNum(h.yeni_diger_veri)
  )
}

export function calcHareketMobilMateryal(h?: Partial<ABHaftalikHareket> | null): { yeni: number; biten: number } {
  if (!h) return { yeni: 0, biten: 0 }
  return {
    yeni:
      toNum(h.yeni_cep_telefonu) +
      toNum(h.yeni_sim_kart) +
      toNum(h.yeni_mobil_hafiza) +
      toNum(h.yeni_tablet),
    biten:
      toNum(h.biten_cep_telefonu) +
      toNum(h.biten_sim_kart) +
      toNum(h.biten_mobil_hafiza) +
      toNum(h.biten_tablet),
  }
}

export function calcHareketVeriMateryal(h?: Partial<ABHaftalikHareket> | null): { yeni: number; biten: number } {
  if (!h) return { yeni: 0, biten: 0 }
  return {
    yeni:
      toNum(h.yeni_pc_hdd) +
      toNum(h.yeni_flash_disk) +
      toNum(h.yeni_veri_hafiza) +
      toNum(h.yeni_diger_veri),
    biten:
      toNum(h.biten_pc_hdd) +
      toNum(h.biten_flash_disk) +
      toNum(h.biten_veri_hafiza) +
      toNum(h.biten_diger_veri),
  }
}

/**
 * Bir önceki haftanın kümülatif Biten/Bekleyen bakiyesinin üzerine haftalık
 * Biten ve Yeni Gelen sayılarını ekleyerek yeni haftanın tüm tablolarını hesaplar.
 */
export function computeHaftalikBalances(
  prev: ABHaftalikDonem | null | undefined,
  hareket: ABHaftalikHareket,
  altOzetOverrides?: { imaji_alinan?: number | null; imaji_alinmayan?: number | null }
): Pick<ABHaftalikDonem, 'mobil' | 'veri' | 'genel_toplam' | 'alt_ozet'> {
  const pmBiten = prev?.mobil?.biten || { cep_telefonu: 0, sim_kart: 0, mobil_hafiza_karti: 0, tablet: 0, toplam: 0 }
  const pmBek = prev?.mobil?.bekleyen || { cep_telefonu: 0, sim_kart: 0, mobil_hafiza_karti: 0, tablet: 0, toplam: 0 }
  const pvBiten = prev?.veri?.biten || { pc_hdd: 0, flash_disk: 0, veri_hafiza_karti: 0, diger_veri: 0, toplam: 0 }
  const pvBek = prev?.veri?.bekleyen || { pc_hdd: 0, flash_disk: 0, veri_hafiza_karti: 0, diger_veri: 0, toplam: 0 }
  const pg = prev?.genel_toplam || {
    biten_sahis: 0,
    biten_materyal: 0,
    bekleyen_sahis: 0,
    bekleyen_materyal: 0,
    toplam_sahis: 0,
    toplam_materyal: 0,
  }

  // MOBİL Biten & Bekleyen
  const mBiten = {
    cep_telefonu: toNum(pmBiten.cep_telefonu) + toNum(hareket.biten_cep_telefonu),
    sim_kart: toNum(pmBiten.sim_kart) + toNum(hareket.biten_sim_kart),
    mobil_hafiza_karti: toNum(pmBiten.mobil_hafiza_karti) + toNum(hareket.biten_mobil_hafiza),
    tablet: toNum(pmBiten.tablet) + toNum(hareket.biten_tablet),
    toplam: 0,
  }
  mBiten.toplam = mBiten.cep_telefonu + mBiten.sim_kart + mBiten.mobil_hafiza_karti + mBiten.tablet

  const mBek = {
    cep_telefonu: toNum(pmBek.cep_telefonu) + toNum(hareket.yeni_cep_telefonu) - toNum(hareket.biten_cep_telefonu),
    sim_kart: toNum(pmBek.sim_kart) + toNum(hareket.yeni_sim_kart) - toNum(hareket.biten_sim_kart),
    mobil_hafiza_karti: toNum(pmBek.mobil_hafiza_karti) + toNum(hareket.yeni_mobil_hafiza) - toNum(hareket.biten_mobil_hafiza),
    tablet: toNum(pmBek.tablet) + toNum(hareket.yeni_tablet) - toNum(hareket.biten_tablet),
    toplam: 0,
  }
  mBek.toplam = mBek.cep_telefonu + mBek.sim_kart + mBek.mobil_hafiza_karti + mBek.tablet

  // VERİ Biten & Bekleyen
  const vBiten = {
    pc_hdd: toNum(pvBiten.pc_hdd) + toNum(hareket.biten_pc_hdd),
    flash_disk: toNum(pvBiten.flash_disk) + toNum(hareket.biten_flash_disk),
    veri_hafiza_karti: toNum(pvBiten.veri_hafiza_karti) + toNum(hareket.biten_veri_hafiza),
    diger_veri: toNum(pvBiten.diger_veri) + toNum(hareket.biten_diger_veri),
    toplam: 0,
  }
  vBiten.toplam = vBiten.pc_hdd + vBiten.flash_disk + vBiten.veri_hafiza_karti + vBiten.diger_veri

  const vBek = {
    pc_hdd: toNum(pvBek.pc_hdd) + toNum(hareket.yeni_pc_hdd) - toNum(hareket.biten_pc_hdd),
    flash_disk: toNum(pvBek.flash_disk) + toNum(hareket.yeni_flash_disk) - toNum(hareket.biten_flash_disk),
    veri_hafiza_karti: toNum(pvBek.veri_hafiza_karti) + toNum(hareket.yeni_veri_hafiza) - toNum(hareket.biten_veri_hafiza),
    diger_veri: toNum(pvBek.diger_veri) + toNum(hareket.yeni_diger_veri) - toNum(hareket.biten_diger_veri),
    toplam: 0,
  }
  vBek.toplam = vBek.pc_hdd + vBek.flash_disk + vBek.veri_hafiza_karti + vBek.diger_veri

  const bitenSahis = toNum(pg.biten_sahis) + toNum(hareket.biten_sahis)
  const bekleyenSahis = toNum(pg.bekleyen_sahis) + toNum(hareket.yeni_sahis) - toNum(hareket.biten_sahis)
  const bitenMateryal = mBiten.toplam + vBiten.toplam
  const bekleyenMateryal = mBek.toplam + vBek.toplam

  const islemiTamamlanan = calcHareketBitenMateryal(hareket)

  return {
    mobil: {
      biten: mBiten,
      bekleyen: mBek,
      toplam: mBiten.toplam + mBek.toplam,
    },
    veri: {
      biten: vBiten,
      bekleyen: vBek,
      toplam: vBiten.toplam + vBek.toplam,
    },
    genel_toplam: {
      biten_sahis: bitenSahis,
      biten_materyal: bitenMateryal,
      bekleyen_sahis: bekleyenSahis,
      bekleyen_materyal: bekleyenMateryal,
      toplam_sahis: bitenSahis + bekleyenSahis,
      toplam_materyal: bitenMateryal + bekleyenMateryal,
    },
    alt_ozet: {
      islemi_tamamlanan: islemiTamamlanan,
      imaji_alinan: altOzetOverrides?.imaji_alinan ?? null,
      imaji_alinmayan: altOzetOverrides?.imaji_alinmayan ?? null,
    },
  }
}

/**
 * Haftalık dönemleri kronolojik sıralar ve verilen başlangıç indeksinden (veya değişen dönemden)
 * itibaren sonraki tüm dönemlerin kümülatif bakiyelerini zincirleme günceller.
 * Geçmiş 2018-2026 dönemlerinin orijinal Excel bakiyelerini korumak için yalnızca
 * değişen dönem ve sonrasındaki dönemleri yeniden hesaplar; en yeni dönem en üstte döner.
 */
export function sortAndCascadeHaftalik(
  weeks: ABHaftalikDonem[],
  recalcFromId?: string
): ABHaftalikDonem[] {
  const chrono = [...weeks].sort((a, b) => {
    const da = parseTrDateMs(a.bitis_tarihi) || parseTrDateMs(a.baslangic_tarihi) || a.sira_no
    const db = parseTrDateMs(b.bitis_tarihi) || parseTrDateMs(b.baslangic_tarihi) || b.sira_no
    if (da !== db) return da - db
    return toNum(a.sira_no) - toNum(b.sira_no)
  })

  chrono.forEach((w, idx) => {
    w.sira_no = idx + 1
  })

  if (recalcFromId) {
    const startIdx = chrono.findIndex((w) => w.id === recalcFromId)
    if (startIdx >= 0) {
      for (let i = startIdx; i < chrono.length; i++) {
        const cur = chrono[i]
        const prev = i > 0 ? chrono[i - 1] : ((cur.acilis_bakiyesi as any) || null)
        const calc = computeHaftalikBalances(prev, cur.hareket, {
          imaji_alinan: cur.alt_ozet?.imaji_alinan ?? null,
          imaji_alinmayan: cur.alt_ozet?.imaji_alinmayan ?? null,
        })
        chrono[i] = {
          ...cur,
          ...calc,
        }
      }
    }
  }

  return chrono.reverse()
}

/**
 * Belirli bir yılın Aylık Kümülatif Tablosundaki en son girilmiş ayı alarak
 * Yıllar Arası Genel Tablodaki ilgili yıl sütununu senkronize eder.
 */
export function syncYillikFromAylikYear(
  aylikTablolar: ABAylikTablolar,
  yillikTablo: ABYillikTablo,
  yil: string
): ABYillikTablo {
  const yilData = aylikTablolar[yil]
  if (!yilData) return yillikTablo

  let latestMonth: ABAylikAyVerisi | null = null
  for (let m = 12; m >= 1; m--) {
    const rec = yilData[String(m)]
    if (rec && (rec.girildi || calcAyToplamMateryal(rec) > 0)) {
      latestMonth = rec
      break
    }
  }

  const prevYillik = yillikTablo[yil] || {
    bilgisayar_hdd: 0,
    cd_dvd_disket: 0,
    fotograf_kamera: 0,
    hafiza_flash: 0,
    dvr: 0,
    tablet: 0,
    sim_kart: 0,
    cep_telefonu: 0,
    toplam: 0,
    baskanliga_gonderilen: null,
  }

  if (!latestMonth) return yillikTablo

  const mergedDvr =
    toNum(latestMonth.dvr) + toNum(latestMonth.cd_dvd_disket) + toNum(latestMonth.fotograf_kamera)
  const toplam =
    toNum(latestMonth.bilgisayar_hdd) +
    toNum(latestMonth.hafiza_flash) +
    mergedDvr +
    toNum(latestMonth.tablet) +
    toNum(latestMonth.sim_kart) +
    toNum(latestMonth.cep_telefonu)
  return {
    ...yillikTablo,
    [yil]: {
      bilgisayar_hdd: toNum(latestMonth.bilgisayar_hdd),
      cd_dvd_disket: 0,
      fotograf_kamera: 0,
      hafiza_flash: toNum(latestMonth.hafiza_flash),
      dvr: mergedDvr,
      tablet: toNum(latestMonth.tablet),
      sim_kart: toNum(latestMonth.sim_kart),
      cep_telefonu: toNum(latestMonth.cep_telefonu),
      toplam,
      baskanliga_gonderilen: prevYillik.baskanliga_gonderilen ?? null,
    },
  }
}

/**
 * Bir haftalık dönemin hangi yıl ve ayda hesaplanacağını her zaman dönem BİTİŞ tarihine göre belirler.
 * Örn: 24.09.2026 - 01.10.2026 -> { yil: 2026, ay: 10 } (10. Ay / Ekim 2026)
 */
export function resolveHaftalikYilAy(
  w: Partial<Pick<ABHaftalikDonem, 'bitis_tarihi' | 'baslangic_tarihi' | 'yil' | 'ay'>>
): { yil: number; ay: number } {
  const endMs = parseTrDateMs(w?.bitis_tarihi)
  if (endMs) {
    const d = new Date(endMs)
    return { yil: d.getFullYear(), ay: d.getMonth() + 1 }
  }
  const basMs = parseTrDateMs(w?.baslangic_tarihi)
  const fallbackYil = toNum(w?.yil) || (basMs ? new Date(basMs).getFullYear() : new Date().getFullYear())
  const fallbackAy = toNum(w?.ay) || (basMs ? new Date(basMs).getMonth() + 1 : 1)
  return { yil: fallbackYil, ay: fallbackAy }
}

/**
 * Bir yıl içerisindeki Haftalık İstatistik kayıtlarından kümülatif Gelen Fiziki Evrak (Yeni Şahıs)
 * ve Giden Fiziki Evrak (Biten Şahıs) sayılarını ay bazında hesaplar.
 */
export function computeYearlyEvrakFromHaftalik(
  haftaliklar: ABHaftalikDonem[],
  yil: number
): Record<string, { kumulatifGelen: number; kumulatifGiden: number; aylikGelen: number; aylikGiden: number }> {
  const yearWeeks = haftaliklar
    .filter((w) => resolveHaftalikYilAy(w).yil === Number(yil))
    .sort((a, b) => (parseTrDateMs(a.bitis_tarihi) || 0) - (parseTrDateMs(b.bitis_tarihi) || 0))

  const result: Record<string, { kumulatifGelen: number; kumulatifGiden: number; aylikGelen: number; aylikGiden: number }> = {}
  let runningGelen = 0
  let runningGiden = 0

  for (let m = 1; m <= 12; m++) {
    const mWeeks = yearWeeks.filter((w) => resolveHaftalikYilAy(w).ay === m)
    const aylikGelen = mWeeks.reduce((s, w) => s + toNum(w.hareket?.yeni_sahis), 0)
    const aylikGiden = mWeeks.reduce((s, w) => s + toNum(w.hareket?.biten_sahis), 0)
    runningGelen += aylikGelen
    runningGiden += aylikGiden
    result[String(m)] = {
      kumulatifGelen: runningGelen,
      kumulatifGiden: runningGiden,
      aylikGelen,
      aylikGiden,
    }
  }
  return result
}

/**
 * Haftalık İstatistik dönemlerinden belirtilen yıl(lar) için Aylık Kümülatif
 * Suç Unsuru Tablosunu ve Yıllar Arası Genel Tabloyu sıfırdan, çift sayım olmadan
 * kümülatif olarak hesaplar ve senkronize eder.
 */
export function syncAylikAndYillikFromHaftalik(
  haftaliklar: ABHaftalikDonem[],
  aylikTablolar: ABAylikTablolar,
  yillikTablo: ABYillikTablo,
  targetYears?: string[]
): { nextAylik: ABAylikTablolar; nextYillik: ABYillikTablo; syncedYears: string[] } {
  const yearSet = new Set<string>()
  if (targetYears && targetYears.length > 0) {
    targetYears.forEach((y) => {
      if (y) yearSet.add(String(y))
    })
  } else {
    haftaliklar.forEach((w) => {
      const { yil } = resolveHaftalikYilAy(w)
      if (yil) yearSet.add(String(yil))
    })
  }

  const nextAylik: ABAylikTablolar = { ...aylikTablolar }
  let nextYillik: ABYillikTablo = { ...yillikTablo }
  const syncedYears = Array.from(yearSet).sort((a, b) => Number(a) - Number(b))

  for (const yilStr of syncedYears) {
    const yearWeeks = haftaliklar.filter((w) => String(resolveHaftalikYilAy(w).yil) === yilStr)
    const curYearObj = createEmptyYilAylikTablo()

    if (yearWeeks.length === 0) {
      nextAylik[yilStr] = curYearObj
      if (nextYillik[yilStr]) {
        nextYillik = {
          ...nextYillik,
          [yilStr]: {
            bilgisayar_hdd: 0,
            cd_dvd_disket: 0,
            fotograf_kamera: 0,
            hafiza_flash: 0,
            dvr: 0,
            tablet: 0,
            sim_kart: 0,
            cep_telefonu: 0,
            toplam: 0,
            baskanliga_gonderilen: nextYillik[yilStr].baskanliga_gonderilen ?? null,
          },
        }
      }
      continue
    }

    const running: ABAylikAyVerisi = createEmptyAyVerisi(false)
    for (let m = 1; m <= 12; m++) {
      const mWeeks = yearWeeks.filter((w) => resolveHaftalikYilAy(w).ay === m)
      if (mWeeks.length === 0) {
        curYearObj[String(m)] = createEmptyAyVerisi(false)
        continue
      }

      for (const w of mWeeks) {
        const h = w.hareket || createEmptyHareket()
        const d = w.detay_veri_kirilimi
        const altCd = toNum(d?.biten_cd_dvd_disket)
        const altFoto = toNum(d?.biten_fotograf_kamera)
        const altDvr = toNum(d?.biten_dvr)
        const altMp3 = toNum(d?.biten_mp3_navi_diger)
        const altToplam = altCd + altFoto + altDvr + altMp3

        running.bilgisayar_hdd += toNum(h.biten_pc_hdd)
        running.cd_dvd_disket = 0
        running.fotograf_kamera = 0
        running.hafiza_flash +=
          toNum(h.biten_mobil_hafiza) + toNum(h.biten_veri_hafiza) + toNum(h.biten_flash_disk)
        running.dvr += altToplam > 0 ? altToplam : toNum(h.biten_diger_veri)
        running.tablet += toNum(h.biten_tablet)
        running.sim_kart += toNum(h.biten_sim_kart)
        running.cep_telefonu += toNum(h.biten_cep_telefonu)
        running.gelen_evrak += toNum(h.yeni_sahis)
        running.giden_evrak += toNum(h.biten_sahis)
      }

      curYearObj[String(m)] = {
        ...running,
        girildi: true,
      }
    }

    nextAylik[yilStr] = curYearObj
    nextYillik = syncYillikFromAylikYear(nextAylik, nextYillik, yilStr)
  }

  return { nextAylik, nextYillik, syncedYears }
}

// ─── Şema Normalizasyonu (Eski/Yeni Başlangıç Verisi Uyumluluğu) ───────────
export function normalizeHaftalikDonem(raw: any, fallbackSira = 1): ABHaftalikDonem {
  const bas = String(raw?.baslangic_tarihi || '').trim()
  const bit = String(raw?.bitis_tarihi || '').trim()
  const { yil, ay } = resolveHaftalikYilAy({
    bitis_tarihi: bit,
    baslangic_tarihi: bas,
    yil: raw?.yil,
    ay: raw?.ay,
  })

  const hSrc = raw?.hareket
  const yg = raw?.yeni_gelen || {}
  const bt = raw?.biten || {}

  const hareket: ABHaftalikHareket = hSrc
    ? {
        biten_sahis: toNum(hSrc.biten_sahis),
        yeni_sahis: toNum(hSrc.yeni_sahis),
        biten_cep_telefonu: toNum(hSrc.biten_cep_telefonu),
        yeni_cep_telefonu: toNum(hSrc.yeni_cep_telefonu),
        biten_sim_kart: toNum(hSrc.biten_sim_kart),
        yeni_sim_kart: toNum(hSrc.yeni_sim_kart),
        biten_mobil_hafiza: toNum(hSrc.biten_mobil_hafiza),
        yeni_mobil_hafiza: toNum(hSrc.yeni_mobil_hafiza),
        biten_tablet: toNum(hSrc.biten_tablet),
        yeni_tablet: toNum(hSrc.yeni_tablet),
        biten_pc_hdd: toNum(hSrc.biten_pc_hdd),
        yeni_pc_hdd: toNum(hSrc.yeni_pc_hdd),
        biten_flash_disk: toNum(hSrc.biten_flash_disk),
        yeni_flash_disk: toNum(hSrc.yeni_flash_disk),
        biten_veri_hafiza: toNum(hSrc.biten_veri_hafiza),
        yeni_veri_hafiza: toNum(hSrc.yeni_veri_hafiza),
        biten_diger_veri: toNum(hSrc.biten_diger_veri),
        yeni_diger_veri: toNum(hSrc.yeni_diger_veri),
      }
    : {
        biten_sahis: toNum(bt.sahis),
        yeni_sahis: toNum(yg.sahis),
        biten_cep_telefonu: toNum(bt.cep_telefonu),
        yeni_cep_telefonu: toNum(yg.cep_telefonu),
        biten_sim_kart: toNum(bt.sim_kart),
        yeni_sim_kart: toNum(yg.sim_kart),
        biten_mobil_hafiza: toNum(bt.mobil_hafiza_karti),
        yeni_mobil_hafiza: toNum(yg.mobil_hafiza_karti),
        biten_tablet: toNum(bt.tablet),
        yeni_tablet: toNum(yg.tablet),
        biten_pc_hdd: toNum(bt.pc_hdd),
        yeni_pc_hdd: toNum(yg.pc_hdd),
        biten_flash_disk: toNum(bt.flash_disk),
        yeni_flash_disk: toNum(yg.flash_disk),
        biten_veri_hafiza: toNum(bt.veri_hafiza_karti),
        yeni_veri_hafiza: toNum(yg.veri_hafiza_karti),
        biten_diger_veri: toNum(bt.diger_veri),
        yeni_diger_veri: toNum(yg.diger_veri),
      }

  const mSrc = raw?.mobil || raw?.kumulatif_mobil || {}
  const mBiten = {
    cep_telefonu: toNum(mSrc?.biten?.cep_telefonu),
    sim_kart: toNum(mSrc?.biten?.sim_kart),
    mobil_hafiza_karti: toNum(mSrc?.biten?.mobil_hafiza_karti),
    tablet: toNum(mSrc?.biten?.tablet),
    toplam: 0,
  }
  mBiten.toplam =
    toNum(mSrc?.biten?.toplam) ||
    mBiten.cep_telefonu + mBiten.sim_kart + mBiten.mobil_hafiza_karti + mBiten.tablet

  const mBek = {
    cep_telefonu: toNum(mSrc?.bekleyen?.cep_telefonu),
    sim_kart: toNum(mSrc?.bekleyen?.sim_kart),
    mobil_hafiza_karti: toNum(mSrc?.bekleyen?.mobil_hafiza_karti),
    tablet: toNum(mSrc?.bekleyen?.tablet),
    toplam: 0,
  }
  mBek.toplam =
    toNum(mSrc?.bekleyen?.toplam) ||
    mBek.cep_telefonu + mBek.sim_kart + mBek.mobil_hafiza_karti + mBek.tablet

  const vSrc = raw?.veri || raw?.kumulatif_veri || {}
  const vBiten = {
    pc_hdd: toNum(vSrc?.biten?.pc_hdd),
    flash_disk: toNum(vSrc?.biten?.flash_disk),
    veri_hafiza_karti: toNum(vSrc?.biten?.veri_hafiza_karti),
    diger_veri: toNum(vSrc?.biten?.diger_veri),
    toplam: 0,
  }
  vBiten.toplam =
    toNum(vSrc?.biten?.toplam) ||
    vBiten.pc_hdd + vBiten.flash_disk + vBiten.veri_hafiza_karti + vBiten.diger_veri

  const vBek = {
    pc_hdd: toNum(vSrc?.bekleyen?.pc_hdd),
    flash_disk: toNum(vSrc?.bekleyen?.flash_disk),
    veri_hafiza_karti: toNum(vSrc?.bekleyen?.veri_hafiza_karti),
    diger_veri: toNum(vSrc?.bekleyen?.diger_veri),
    toplam: 0,
  }
  vBek.toplam =
    toNum(vSrc?.bekleyen?.toplam) ||
    vBek.pc_hdd + vBek.flash_disk + vBek.veri_hafiza_karti + vBek.diger_veri

  const gt = raw?.genel_toplam || {}
  const bitenMat = toNum(gt.biten_materyal) || mBiten.toplam + vBiten.toplam
  const bekMat = toNum(gt.bekleyen_materyal) || mBek.toplam + vBek.toplam
  const bitenSahis = toNum(gt.biten_sahis)
  const bekSahis = toNum(gt.bekleyen_sahis)

  return {
    id: String(raw?.id || `ab_hafta_${fallbackSira}`),
    sira_no: toNum(raw?.sira_no || raw?.sira || fallbackSira),
    yil,
    ay,
    baslangic_tarihi: bas,
    bitis_tarihi: bit,
    tarih: bit || bas,
    rapor_tarihi: String(raw?.rapor_tarihi || bit || bas),
    donem_etiketi:
      String(raw?.donem_etiketi || '').trim() ||
      (bas && bit ? `${bas} - ${bit}` : String(raw?.baslik || '').replace(/\s*Tarihleri.*$/i, '').trim()),
    not: String(raw?.not || ''),
    hareket,
    acilis_bakiyesi: raw?.acilis_bakiyesi || null,
    boyut_gb: raw?.boyut_gb || null,
    detay_veri_kirilimi: raw?.detay_veri_kirilimi || {
      biten_cd_dvd_disket: toNum(bt.cd_dvd_disket),
      biten_fotograf_kamera: toNum(bt.fotograf_makinesi),
      biten_dvr: toNum(bt.dvr),
      biten_mp3_navi_diger: toNum(bt.mp3_navigasyon_diger),
    },
    mobil: {
      biten: mBiten,
      bekleyen: mBek,
      toplam: mBiten.toplam + mBek.toplam,
    },
    veri: {
      biten: vBiten,
      bekleyen: vBek,
      toplam: vBiten.toplam + vBek.toplam,
    },
    genel_toplam: {
      biten_sahis: bitenSahis,
      biten_materyal: bitenMat,
      bekleyen_sahis: bekSahis,
      bekleyen_materyal: bekMat,
      toplam_sahis: toNum(gt.toplam_sahis) || bitenSahis + bekSahis,
      toplam_materyal: toNum(gt.toplam_materyal) || bitenMat + bekMat,
    },
    alt_ozet: {
      islemi_tamamlanan:
        raw?.alt_ozet?.islemi_tamamlanan !== undefined
          ? toNum(raw.alt_ozet.islemi_tamamlanan)
          : calcHareketBitenMateryal(hareket),
      imaji_alinan: raw?.alt_ozet?.imaji_alinan ?? null,
      imaji_alinmayan: raw?.alt_ozet?.imaji_alinmayan ?? null,
    },
    kayit_zamani: raw?.kayit_zamani,
    ekleyen: raw?.ekleyen,
  }
}

export function normalizeAylikTablolar(raw: any): ABAylikTablolar {
  const out: ABAylikTablolar = {}
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) return out
  for (const [yKey, yVal] of Object.entries<any>(raw)) {
    if (!yVal || typeof yVal !== 'object') continue
    const yObj: ABAylikYilVerisi = createEmptyYilAylikTablo()
    for (let m = 1; m <= 12; m++) {
      const mStr = String(m)
      const rec = yVal[mStr]
      if (!rec || typeof rec !== 'object') continue
      const mergedDvr = toNum(rec.dvr) + toNum(rec.cd_dvd_disket) + toNum(rec.fotograf_kamera)
      yObj[mStr] = {
        girildi: Boolean(rec.girildi),
        bilgisayar_hdd: toNum(rec.bilgisayar_hdd),
        cd_dvd_disket: 0,
        fotograf_kamera: 0,
        hafiza_flash: toNum(rec.hafiza_flash),
        dvr: mergedDvr,
        tablet: toNum(rec.tablet),
        sim_kart: toNum(rec.sim_kart),
        cep_telefonu: toNum(rec.cep_telefonu),
        gelen_evrak: toNum(rec.gelen_evrak),
        giden_evrak: toNum(rec.giden_evrak),
      }
    }
    out[yKey] = yObj
  }
  return out
}

export function normalizeYillikTablo(raw: any): ABYillikTablo {
  const out: ABYillikTablo = {}
  if (!raw || typeof raw !== 'object') return out
  for (const [yKey, rec] of Object.entries<any>(raw)) {
    if (!rec || typeof rec !== 'object') continue
    const mergedDvr = toNum(rec.dvr) + toNum(rec.cd_dvd_disket) + toNum(rec.fotograf_kamera)
    const item: ABYillikKayit = {
      bilgisayar_hdd: toNum(rec.bilgisayar_hdd),
      cd_dvd_disket: 0,
      fotograf_kamera: 0,
      hafiza_flash: toNum(rec.hafiza_flash),
      dvr: mergedDvr,
      tablet: toNum(rec.tablet),
      sim_kart: toNum(rec.sim_kart),
      cep_telefonu: toNum(rec.cep_telefonu),
      toplam: 0,
      baskanliga_gonderilen:
        rec.baskanliga_gonderilen !== null && rec.baskanliga_gonderilen !== undefined && toNum(rec.baskanliga_gonderilen) > 0
          ? toNum(rec.baskanliga_gonderilen)
          : Number(yKey) >= 2021 && rec.baskanliga_gonderilen !== null && rec.baskanliga_gonderilen !== undefined
            ? toNum(rec.baskanliga_gonderilen)
            : null,
    }
    item.toplam =
      item.bilgisayar_hdd +
      item.hafiza_flash +
      item.dvr +
      item.tablet +
      item.sim_kart +
      item.cep_telefonu || toNum(rec.toplam)
    out[yKey] = item
  }
  return out
}

// ─── Sunucu Veri Okuma / Kaydetme Katmanı ──────────────────────────────────
export async function loadABAllData(force = false): Promise<{
  dosyalar: ABDosyaKaydi[]
  haftaliklar: ABHaftalikDonem[]
  aylikTablolar: ABAylikTablolar
  yillikTablo: ABYillikTablo
  sahisToplam: number
}> {
  const [dosyaRes, haftalikRes, aylikRes, yillikRes, sahisCountRes] = await Promise.all([
    fetchCollectionData<ABDosyaKaydi[]>(AB_COLL_DOSYA, { force }).catch(() => ({ data: AB_INITIAL_DOSYA as ABDosyaKaydi[], changed: false })),
    fetchCollectionData<any[]>(AB_COLL_HAFTALIK, { force }).catch(() => ({ data: AB_INITIAL_HAFTALIK_RECENT as any[], changed: false })),
    axios.get(`/api/data/${AB_COLL_AYLIK}`).catch(() => ({ data: AB_INITIAL_AYLIK })),
    axios.get(`/api/data/${AB_COLL_YILLIK}`).catch(() => ({ data: AB_INITIAL_YILLIK })),
    axios.get(`/api/query/${AB_COLL_SAHIS}`, { params: { page: 1, size: 1 } }).catch(() => ({ data: { total: 0 } })),
  ])

  const dosyalar = Array.isArray(dosyaRes.data) ? dosyaRes.data : []

  const rawHaftalikList = Array.isArray(haftalikRes.data) ? haftalikRes.data : []
  const haftaliklar = rawHaftalikList.map((w, idx) =>
    normalizeHaftalikDonem(w, rawHaftalikList.length - idx)
  )

  const rawAylik = aylikRes?.data
  const aylikTablolar = normalizeAylikTablolar(rawAylik)

  const rawYillik = yillikRes?.data
  const rawYillikObj =
    rawYillik && typeof rawYillik === 'object' && !Array.isArray(rawYillik)
      ? rawYillik
      : {}
  const yillikTablo = normalizeYillikTablo(rawYillikObj)

  const sahisToplam = toNum(sahisCountRes?.data?.total)

  return { dosyalar, haftaliklar, aylikTablolar, yillikTablo, sahisToplam }
}

export async function saveABAylikAndYillik(
  aylikTablolar: ABAylikTablolar,
  yillikTablo: ABYillikTablo
): Promise<void> {
  await Promise.all([
    axios.post(`/api/data/${AB_COLL_AYLIK}`, aylikTablolar),
    axios.post(`/api/data/${AB_COLL_YILLIK}`, yillikTablo),
  ])
  setCachedData(AB_COLL_AYLIK, aylikTablolar)
  setCachedData(AB_COLL_YILLIK, yillikTablo)
}

export async function appendABSystemLog(kullanici: string, islem: string, detay: string): Promise<void> {
  try {
    await axios.post('/api/logs/append', {
      kullanici: kullanici || 'Bilinmeyen',
      modul: 'Adli Bilişim Büro',
      islem,
      detay,
    })
  } catch {
    // sessiz geç
  }
}

// ─── Kurumsal Çok Sayfalı ExcelJS Dışa Aktarım (5 Sayfa) ──────────────────
const THIN_BORDER: Partial<ExcelJS.Borders> = {
  top: { style: 'thin', color: { argb: 'FF9CA3AF' } },
  left: { style: 'thin', color: { argb: 'FF9CA3AF' } },
  bottom: { style: 'thin', color: { argb: 'FF9CA3AF' } },
  right: { style: 'thin', color: { argb: 'FF9CA3AF' } },
}

const HEADER_FILL: ExcelJS.Fill = {
  type: 'pattern',
  pattern: 'solid',
  fgColor: { argb: 'FF0F4C5C' },
}

const SUBHEADER_FILL: ExcelJS.Fill = {
  type: 'pattern',
  pattern: 'solid',
  fgColor: { argb: 'FFE0F2FE' },
}

const TOTAL_FILL: ExcelJS.Fill = {
  type: 'pattern',
  pattern: 'solid',
  fgColor: { argb: 'FFFDE68A' },
}

export async function exportABKurumsalExcel(opts: {
  dosyalar: ABDosyaKaydi[]
  haftaliklar: ABHaftalikDonem[]
  aylikTablolar: ABAylikTablolar
  yillikTablo: ABYillikTablo
  seciliYil: string
  includeSahisler?: boolean
  haftalikLimit?: number
  sadeceYedekle?: boolean
}): Promise<void> {
  const {
    dosyalar,
    haftaliklar,
    aylikTablolar,
    yillikTablo,
    seciliYil,
    includeSahisler = true,
    haftalikLimit = 52,
    sadeceYedekle = false,
  } = opts

  let sahisler: ABSahisRaporu[] = []
  if (includeSahisler) {
    try {
      const res = await axios.get(`/api/data/${AB_COLL_SAHIS}`)
      if (Array.isArray(res.data)) sahisler = res.data
    } catch {
      sahisler = []
    }
  }

  const wb = new ExcelJS.Workbook()
  wb.creator = 'Şube Yönetim Sistemi — Adli Bilişim Büro Amirliği'
  wb.created = new Date()

  // ── 1. Sayfa: Delil Listesi (Bekleyen / İncelenen) ──
  const wsDelil = wb.addWorksheet('Delil Listesi')
  const delilRows = dosyalar.filter((d) => d.liste_turu === 'delil' || d.durum !== 'bitti')
  buildDosyaSheet(wsDelil, 'ADLİ BİLİŞİM BÜRO AMİRLİĞİ — DELİL LİSTESİ (AKTİF / BEKLEYEN)', delilRows, false)

  // ── 2. Sayfa: Bitenlerin Listesi (Evrak Raflı) ──
  const wsBiten = wb.addWorksheet('Bitenlerin Listesi')
  const bitenRows = dosyalar.filter((d) => d.liste_turu === 'biten' || d.durum === 'bitti')
  buildDosyaSheet(wsBiten, 'ADLİ BİLİŞİM BÜRO AMİRLİĞİ — BİTENLERİN LİSTESİ', bitenRows, true)

  // ── 3. Sayfa: Haftalık İstatistik ──
  const wsHafta = wb.addWorksheet('Haftalık İstatistik')
  const selectedWeeks = haftaliklar.slice(0, haftalikLimit)
  buildHaftalikSheet(wsHafta, selectedWeeks)

  // ── 4. Sayfa: TC (Rapor Tutulan Şahıslar) ──
  const wsTc = wb.addWorksheet('TC')
  wsTc.columns = [
    { width: 10 },
    { width: 34 },
    { width: 18 },
    { width: 22 },
    { width: 18 },
    { width: 16 },
  ]
  wsTc.mergeCells('A1:F1')
  const tcTitle = wsTc.getCell('A1')
  tcTitle.value = `ADLİ BİLİŞİM BÜRO AMİRLİĞİ — RAPOR TUTULAN ŞAHISLAR ARŞİVİ (${sahisler.length} KAYIT)`
  tcTitle.font = { bold: true, size: 12, color: { argb: 'FFFFFFFF' } }
  tcTitle.fill = HEADER_FILL
  tcTitle.alignment = { horizontal: 'center', vertical: 'middle' }
  wsTc.getRow(1).height = 26

  const tcHead = wsTc.addRow(['S.NO', 'AD SOYAD', 'T.C. KİMLİK NO', 'BİRİM', 'SORUŞTURMA NO', 'RAPOR TARİHİ'])
  tcHead.height = 22
  tcHead.eachCell((cell) => {
    cell.font = { bold: true, size: 10, color: { argb: 'FF0F172A' } }
    cell.fill = SUBHEADER_FILL
    cell.border = THIN_BORDER
    cell.alignment = { horizontal: 'center', vertical: 'middle' }
  })

  sahisler.forEach((s, idx) => {
    const row = wsTc.addRow([
      idx + 1,
      s.ad_soyad || '',
      s.tc_kimlik || '',
      s.birim || '',
      s.sorusturma_no || '',
      s.rapor_tarihi || '',
    ])
    row.eachCell((cell, colIdx) => {
      cell.border = THIN_BORDER
      cell.font = { size: 10 }
      cell.alignment = { horizontal: colIdx === 2 || colIdx === 4 ? 'left' : 'center', vertical: 'middle' }
    })
  })

  // ── 5. Sayfa: Genel İstatistik (Aylık Kümülatif + Yıllar Arası 2013-2026+) ──
  const wsGenel = wb.addWorksheet(`Genel İstatistik ${seciliYil}`)
  buildGenelIstatistikSheet(wsGenel, aylikTablolar, yillikTablo, seciliYil)

  // Aylık sunucu yedeğini data/bureaus/ab/adlibilisimydk klasörüne kaydet
  const buffer = await wb.xlsx.writeBuffer()
  const simdi = new Date()
  const aylikDosyaAdi = `Adli_Bilisim_Genel_Istatistik_${simdi.getFullYear()}_${String(simdi.getMonth() + 1).padStart(2, '0')}.xlsx`
  try {
    await axios.post(
      `/api/bureau-db/ab/klasor/adlibilisimydk/${aylikDosyaAdi}`,
      buffer,
      { headers: { 'Content-Type': 'application/octet-stream' } }
    )
  } catch {
    // Sunucu yedeği yazılamasa bile tarayıcı indirmesini engelleme
  }

  if (sadeceYedekle) return

  // İndir
  const blob = new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  })
  const url = URL.createObjectURL(blob)
  const a = document.createElement('a')
  const tarihDamga = simdi.toLocaleDateString('tr-TR').replace(/\./g, '_')
  a.href = url
  a.download = `Adli_Bilisim_Genel_Istatistik_${seciliYil}_${tarihDamga}.xlsx`
  document.body.appendChild(a)
  a.click()
  document.body.removeChild(a)
  URL.revokeObjectURL(url)
}

let checkedMonthlyBackupKey = ''

export async function ensureMonthlyABExcelBackup(opts: {
  dosyalar: ABDosyaKaydi[]
  haftaliklar: ABHaftalikDonem[]
  aylikTablolar: ABAylikTablolar
  yillikTablo: ABYillikTablo
}): Promise<void> {
  if (opts.haftaliklar.length === 0 && opts.dosyalar.length === 0) return
  const simdi = new Date()
  const yil = String(simdi.getFullYear())
  const ay = String(simdi.getMonth() + 1).padStart(2, '0')
  const key = `${yil}_${ay}`
  if (checkedMonthlyBackupKey === key) return
  checkedMonthlyBackupKey = key

  const aylikDosyaAdi = `Adli_Bilisim_Genel_Istatistik_${key}.xlsx`
  try {
    const check = await axios.get(`/api/bureau-db/ab/klasor/adlibilisimydk/${aylikDosyaAdi}/var-mi`)
    if (check.data?.exists) return
    await exportABKurumsalExcel({
      ...opts,
      seciliYil: yil,
      haftalikLimit: Math.min(opts.haftaliklar.length || 52, 104),
      sadeceYedekle: true,
    })
  } catch {
    // Sessiz yedekleme hatası UI'ı etkilemez
  }
}

function buildDosyaSheet(
  ws: ExcelJS.Worksheet,
  title: string,
  rows: ABDosyaKaydi[],
  showRaf: boolean
) {
  const headers = showRaf
    ? [
        'S.No', 'Geliş Tarihi', 'Bitiş Tarihi', 'Birim', 'Evrak Rafı', 'Sor.Sayısı', 'AÇIKLAMA', 'Şüpheli', 'T.C. Kimlik',
        'Telefon', 'Sim', 'H. Kartı (Mobil)', 'Tablet',
        'PC', 'HDD', 'Flash', 'H. Kartı (Veri)', 'Fot. Mak.', 'CD/DVD/Disket', 'DVR', 'Mp3/Navi/Diğer', 'TOPLAM',
      ]
    : [
        'S.No', 'Geliş Tarihi', 'Birim', 'Sor.Sayısı', 'AÇIKLAMA', 'Şüpheli', 'T.C. Kimlik',
        'Telefon', 'Sim', 'H. Kartı (Mobil)', 'Tablet',
        'PC', 'HDD', 'Flash', 'H. Kartı (Veri)', 'Fot. Mak.', 'CD/DVD/Disket', 'DVR', 'Mp3/Navi/Diğer', 'TOPLAM',
      ]

  ws.columns = headers.map((h) => ({
    width: h === 'AÇIKLAMA' || h === 'Şüpheli' || h === 'Birim' ? 24 : h.includes('Tarih') || h.includes('Sor.') || h.includes('T.C.') ? 15 : 11,
  }))

  ws.mergeCells(1, 1, 1, headers.length)
  const titleCell = ws.getCell(1, 1)
  titleCell.value = title
  titleCell.font = { bold: true, size: 12, color: { argb: 'FFFFFFFF' } }
  titleCell.fill = HEADER_FILL
  titleCell.alignment = { horizontal: 'center', vertical: 'middle' }
  ws.getRow(1).height = 26

  const hRow = ws.addRow(headers)
  hRow.height = 24
  hRow.eachCell((cell) => {
    cell.font = { bold: true, size: 9, color: { argb: 'FF0F172A' } }
    cell.fill = SUBHEADER_FILL
    cell.border = THIN_BORDER
    cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true }
  })

  const matStartCol = showRaf ? 10 : 8
  const colTotals = new Array(13).fill(0)

  rows.forEach((r, idx) => {
    const mats = [
      toNum(r.cep_telefonu),
      toNum(r.sim_kart),
      toNum(r.mobil_hafiza_karti),
      toNum(r.tablet),
      toNum(r.pc),
      toNum(r.hdd),
      toNum(r.flash_disk),
      toNum(r.veri_hafiza_karti),
      toNum(r.fotograf_makinesi),
      toNum(r.cd_dvd_disket),
      toNum(r.dvr),
      toNum(r.mp3_navigasyon_diger),
    ]
    const rowSum = mats.reduce((a, b) => a + b, 0)
    mats.forEach((v, i) => { colTotals[i] += v })
    colTotals[12] += rowSum

    const vals = showRaf
      ? [
          idx + 1, r.gelis_tarihi || '', r.bitis_tarihi || '', r.birim || '', r.evrak_rafi || '',
          r.sorusturma_no || '', r.aciklama || '', r.supheli || '', r.tc_kimlik || '',
          ...mats, rowSum,
        ]
      : [
          idx + 1, r.gelis_tarihi || '', r.birim || '', r.sorusturma_no || '',
          r.aciklama || '', r.supheli || '', r.tc_kimlik || '',
          ...mats, rowSum,
        ]

    const dataRow = ws.addRow(vals)
    dataRow.eachCell((cell, cIdx) => {
      cell.border = THIN_BORDER
      cell.font = { size: 9, bold: cIdx === headers.length }
      cell.alignment = {
        horizontal: cIdx >= matStartCol || cIdx === 1 ? 'center' : 'left',
        vertical: 'middle',
      }
    })
  })

  const totalPrefix = new Array(matStartCol - 1).fill('')
  totalPrefix[0] = 'GENEL TOPLAM'
  const tRow = ws.addRow([...totalPrefix, ...colTotals])
  tRow.height = 22
  ws.mergeCells(tRow.number, 1, tRow.number, matStartCol - 1)
  tRow.eachCell((cell) => {
    cell.font = { bold: true, size: 10 }
    cell.fill = TOTAL_FILL
    cell.border = THIN_BORDER
    cell.alignment = { horizontal: 'center', vertical: 'middle' }
  })
}

function buildHaftalikSheet(ws: ExcelJS.Worksheet, weeks: ABHaftalikDonem[]) {
  ws.columns = [
    { width: 28 }, { width: 12 }, { width: 12 }, { width: 12 },
    { width: 4 },
    { width: 28 }, { width: 12 }, { width: 14 },
  ]

  ws.mergeCells('A1:H1')
  const topTitle = ws.getCell('A1')
  topTitle.value = 'ADLİ BİLİŞİM BÜRO AMİRLİĞİ — HAFTALIK İSTATİSTİK DÖNEM TABLOLARI'
  topTitle.font = { bold: true, size: 12, color: { argb: 'FFFFFFFF' } }
  topTitle.fill = HEADER_FILL
  topTitle.alignment = { horizontal: 'center', vertical: 'middle' }
  ws.getRow(1).height = 26

  let curRow = 3
  for (const w of weeks) {
    // Dönem Başlık Satırı
    ws.mergeCells(curRow, 1, curRow, 4)
    const leftTitle = ws.getCell(curRow, 1)
    leftTitle.value = `${w.donem_etiketi} — KÜMÜLATİF BAKİYE TABLOSU`
    leftTitle.font = { bold: true, size: 10, color: { argb: 'FFFFFFFF' } }
    leftTitle.fill = HEADER_FILL
    leftTitle.alignment = { horizontal: 'center', vertical: 'middle' }

    ws.mergeCells(curRow, 6, curRow, 8)
    const rightTitle = ws.getCell(curRow, 6)
    rightTitle.value = `${w.donem_etiketi} ARASI BİTEN - GELEN`
    rightTitle.font = { bold: true, size: 10, color: { argb: 'FFFFFFFF' } }
    rightTitle.fill = HEADER_FILL
    rightTitle.alignment = { horizontal: 'center', vertical: 'middle' }
    ws.getRow(curRow).height = 22
    curRow++

    // Alt Başlık
    const subLeft = ['MOBİL / VERİ KATEGORİSİ', 'BİTEN', 'BEKLEYEN', 'TOPLAM']
    subLeft.forEach((txt, i) => {
      const c = ws.getCell(curRow, i + 1)
      c.value = txt
      c.font = { bold: true, size: 9 }
      c.fill = SUBHEADER_FILL
      c.border = THIN_BORDER
      c.alignment = { horizontal: 'center', vertical: 'middle' }
    })
    const subRight = ['MATERYAL / ŞAHIS', 'BİTEN', 'YENİ GELEN']
    subRight.forEach((txt, i) => {
      const c = ws.getCell(curRow, 6 + i)
      c.value = txt
      c.font = { bold: true, size: 9 }
      c.fill = SUBHEADER_FILL
      c.border = THIN_BORDER
      c.alignment = { horizontal: 'center', vertical: 'middle' }
    })
    curRow++

    const leftLines: [string, number, number, number, boolean][] = [
      ['Cep Telefonu', w.mobil.biten.cep_telefonu, w.mobil.bekleyen.cep_telefonu, w.mobil.biten.cep_telefonu + w.mobil.bekleyen.cep_telefonu, false],
      ['SİM Kart', w.mobil.biten.sim_kart, w.mobil.bekleyen.sim_kart, w.mobil.biten.sim_kart + w.mobil.bekleyen.sim_kart, false],
      ['Hafıza Kartı (Mobil)', w.mobil.biten.mobil_hafiza_karti, w.mobil.bekleyen.mobil_hafiza_karti, w.mobil.biten.mobil_hafiza_karti + w.mobil.bekleyen.mobil_hafiza_karti, false],
      ['Tablet', w.mobil.biten.tablet, w.mobil.bekleyen.tablet, w.mobil.biten.tablet + w.mobil.bekleyen.tablet, false],
      ['MOBİL TOPLAM', w.mobil.biten.toplam, w.mobil.bekleyen.toplam, w.mobil.toplam, true],
      ['Bilgisayar ve Harddisk', w.veri.biten.pc_hdd, w.veri.bekleyen.pc_hdd, w.veri.biten.pc_hdd + w.veri.bekleyen.pc_hdd, false],
      ['Flash Bellek', w.veri.biten.flash_disk, w.veri.bekleyen.flash_disk, w.veri.biten.flash_disk + w.veri.bekleyen.flash_disk, false],
      ['Hafıza Kartı (Veri)', w.veri.biten.veri_hafiza_karti, w.veri.bekleyen.veri_hafiza_karti, w.veri.biten.veri_hafiza_karti + w.veri.bekleyen.veri_hafiza_karti, false],
      ['DVD, CD, Kamera, DVR vb.', w.veri.biten.diger_veri, w.veri.bekleyen.diger_veri, w.veri.biten.diger_veri + w.veri.bekleyen.diger_veri, false],
      ['VERİ TOPLAM', w.veri.biten.toplam, w.veri.bekleyen.toplam, w.veri.toplam, true],
      ['GENEL ŞAHIS TOPLAMI', w.genel_toplam.biten_sahis, w.genel_toplam.bekleyen_sahis, w.genel_toplam.toplam_sahis, true],
      ['GENEL MATERYAL TOPLAMI', w.genel_toplam.biten_materyal, w.genel_toplam.bekleyen_materyal, w.genel_toplam.toplam_materyal, true],
    ]

    const rightLines: [string, number, number, boolean][] = [
      ['Şahıs Sayısı', w.hareket.biten_sahis, w.hareket.yeni_sahis, true],
      ['Cep Telefonu', w.hareket.biten_cep_telefonu, w.hareket.yeni_cep_telefonu, false],
      ['SİM Kart', w.hareket.biten_sim_kart, w.hareket.yeni_sim_kart, false],
      ['Hafıza Kartı (Mobil)', w.hareket.biten_mobil_hafiza, w.hareket.yeni_mobil_hafiza, false],
      ['Tablet', w.hareket.biten_tablet, w.hareket.yeni_tablet, false],
      ['Bilgisayar ve Harddisk', w.hareket.biten_pc_hdd, w.hareket.yeni_pc_hdd, false],
      ['Flash Bellek', w.hareket.biten_flash_disk, w.hareket.yeni_flash_disk, false],
      ['Hafıza Kartı (Veri)', w.hareket.biten_veri_hafiza, w.hareket.yeni_veri_hafiza, false],
      ['DVD, CD, Kamera, DVR vb.', w.hareket.biten_diger_veri, w.hareket.yeni_diger_veri, false],
      ['HAFTALIK MATERYAL TOPLAMI', calcHareketBitenMateryal(w.hareket), calcHareketYeniMateryal(w.hareket), true],
    ]

    const maxLines = Math.max(leftLines.length, rightLines.length)
    for (let i = 0; i < maxLines; i++) {
      const rIdx = curRow + i
      const l = leftLines[i]
      if (l) {
        const [lbl, b, bek, top, isBold] = l
        const vals = [lbl, b, bek, top]
        vals.forEach((v, ci) => {
          const cell = ws.getCell(rIdx, ci + 1)
          cell.value = v
          cell.font = { bold: isBold, size: 9 }
          if (isBold) cell.fill = TOTAL_FILL
          cell.border = THIN_BORDER
          cell.alignment = { horizontal: ci === 0 ? 'left' : 'center', vertical: 'middle' }
        })
      }
      const r = rightLines[i]
      if (r) {
        const [lbl, b, yeni, isBold] = r
        const vals = [lbl, b, yeni]
        vals.forEach((v, ci) => {
          const cell = ws.getCell(rIdx, 6 + ci)
          cell.value = v
          cell.font = { bold: isBold, size: 9 }
          if (isBold) cell.fill = TOTAL_FILL
          cell.border = THIN_BORDER
          cell.alignment = { horizontal: ci === 0 ? 'left' : 'center', vertical: 'middle' }
        })
      }
    }
    curRow += maxLines

    if (w.boyut_gb) {
      const incGb = calcIncelenenToplamGb(w.boyut_gb)
      const yeniGb = toNum(w.boyut_gb.yeni_gelen_gb)
      const imajGb = toNum(w.boyut_gb.imaj_mobil_gb) + toNum(w.boyut_gb.imaj_hdd_diger_gb)
      if (incGb > 0 || yeniGb > 0 || imajGb > 0 || w.alt_ozet?.imaji_alinan !== null) {
        ws.mergeCells(curRow, 1, curRow, 8)
        const gbCell = ws.getCell(curRow, 1)
        gbCell.value = `BOYUT / İMAJ ÖZETİ: İncelenen Toplam ${incGb} GB | İmajı Alınan ${w.alt_ozet?.imaji_alinan ?? 0} Adet (${imajGb} GB) | Yeni Gelen ${yeniGb} GB`
        gbCell.font = { bold: true, size: 9, color: { argb: 'FF0F4C5C' } }
        curRow++
      }
    }

    if (w.not) {
      ws.mergeCells(curRow, 1, curRow, 8)
      const noteCell = ws.getCell(curRow, 1)
      noteCell.value = `NOT: ${w.not}`
      noteCell.font = { bold: true, italic: true, size: 9, color: { argb: 'FFB91C1C' } }
      curRow++
    }
    curRow += 2
  }
}

function buildGenelIstatistikSheet(
  ws: ExcelJS.Worksheet,
  aylikTablolar: ABAylikTablolar,
  yillikTablo: ABYillikTablo,
  seciliYil: string
) {
  const years = Object.keys(yillikTablo).sort((a, b) => Number(a) - Number(b))
  const totalCols = Math.max(14, years.length + 2)
  ws.columns = Array.from({ length: totalCols }, (_, idx) => ({
    width: idx === 0 ? 38 : 12,
  }))

  // Bölüm 1: Seçili Yıl Aylık Kümülatif Tablo (1. Ay - 12. Ay)
  ws.mergeCells(1, 1, 1, 13)
  const t1 = ws.getCell(1, 1)
  t1.value = `${seciliYil} YILI SUÇ UNSURU AYLIK KÜMÜLATİF İSTATİSTİK TABLOSU (HER AY ÜSTÜNE EKLENEREK GİTMEKTEDİR)`
  t1.font = { bold: true, size: 11, color: { argb: 'FFFFFFFF' } }
  t1.fill = HEADER_FILL
  t1.alignment = { horizontal: 'center', vertical: 'middle' }
  ws.getRow(1).height = 26

  const monthHeader = ['SUÇ UNSURU', ...Array.from({ length: 12 }, (_, i) => `${i + 1}. AY`)]
  const mhRow = ws.addRow(monthHeader)
  mhRow.height = 22
  mhRow.eachCell((cell, colNumber) => {
    if (colNumber <= 13) {
      cell.font = { bold: true, size: 9 }
      cell.fill = SUBHEADER_FILL
      cell.border = THIN_BORDER
      cell.alignment = { horizontal: 'center', vertical: 'middle' }
    }
  })

  const yilAylik = aylikTablolar[seciliYil] || createEmptyYilAylikTablo()
  for (const rowDef of AB_SUC_UNSURU_SATIRLARI) {
    const vals: (string | number)[] = [rowDef.label]
    for (let m = 1; m <= 12; m++) {
      const mRec = yilAylik[String(m)]
      vals.push(mRec && mRec.girildi ? toNum(mRec[rowDef.key]) : 0)
    }
    const r = ws.addRow(vals)
    r.eachCell((cell, cIdx) => {
      if (cIdx <= 13) {
        cell.border = THIN_BORDER
        cell.font = { size: 9, bold: cIdx === 1 }
        cell.alignment = { horizontal: cIdx === 1 ? 'left' : 'center', vertical: 'middle' }
      }
    })
  }

  // TOPLAM Satırı
  const topVals: (string | number)[] = ['TOPLAM']
  for (let m = 1; m <= 12; m++) {
    const mRec = yilAylik[String(m)]
    topVals.push(mRec && mRec.girildi ? calcAyToplamMateryal(mRec) : 0)
  }
  const topRow = ws.addRow(topVals)
  topRow.height = 21
  topRow.eachCell((cell, cIdx) => {
    if (cIdx <= 13) {
      cell.font = { bold: true, size: 10 }
      cell.fill = TOTAL_FILL
      cell.border = THIN_BORDER
      cell.alignment = { horizontal: cIdx === 1 ? 'left' : 'center', vertical: 'middle' }
    }
  })

  // Gelen & Giden Fiziki Evrak
  const gelenVals: (string | number)[] = ['GELEN FİZİKİ EVRAK (KÜMÜLATİF)']
  const gidenVals: (string | number)[] = ['GİDEN FİZİKİ EVRAK (KÜMÜLATİF)']
  for (let m = 1; m <= 12; m++) {
    const mRec = yilAylik[String(m)]
    gelenVals.push(toNum(mRec?.gelen_evrak))
    gidenVals.push(toNum(mRec?.giden_evrak))
  }
  for (const evVals of [gelenVals, gidenVals]) {
    const er = ws.addRow(evVals)
    er.eachCell((cell, cIdx) => {
      if (cIdx <= 13) {
        cell.border = THIN_BORDER
        cell.font = { bold: true, size: 9 }
        cell.alignment = { horizontal: cIdx === 1 ? 'left' : 'center', vertical: 'middle' }
      }
    })
  }

  ws.addRow([])
  ws.addRow([])

  // Bölüm 2: Yıllar Arası Genel Tablo (2013 - 2026+)
  const yColCount = years.length + 2
  const sec2TitleRow = ws.addRow(['YILLAR ARASI GENEL SUÇ UNSURU İSTATİSTİK TABLOSU'])
  ws.mergeCells(sec2TitleRow.number, 1, sec2TitleRow.number, yColCount)
  const t2 = ws.getCell(sec2TitleRow.number, 1)
  t2.font = { bold: true, size: 11, color: { argb: 'FFFFFFFF' } }
  t2.fill = HEADER_FILL
  t2.alignment = { horizontal: 'center', vertical: 'middle' }
  sec2TitleRow.height = 26

  const yhRow = ws.addRow(['SUÇ UNSURU', ...years, 'GENEL TOPLAM'])
  yhRow.height = 22
  yhRow.eachCell((cell, cIdx) => {
    if (cIdx <= yColCount) {
      cell.font = { bold: true, size: 9 }
      cell.fill = SUBHEADER_FILL
      cell.border = THIN_BORDER
      cell.alignment = { horizontal: 'center', vertical: 'middle' }
    }
  })

  for (const rowDef of AB_SUC_UNSURU_SATIRLARI) {
    let rowTotal = 0
    const vals: (string | number)[] = [rowDef.label]
    for (const y of years) {
      const v = toNum((yillikTablo[y] as any)?.[rowDef.key])
      rowTotal += v
      vals.push(v)
    }
    vals.push(rowTotal)
    const r = ws.addRow(vals)
    r.eachCell((cell, cIdx) => {
      if (cIdx <= yColCount) {
        cell.border = THIN_BORDER
        cell.font = { size: 9, bold: cIdx === 1 || cIdx === yColCount }
        cell.alignment = { horizontal: cIdx === 1 ? 'left' : 'center', vertical: 'middle' }
      }
    })
  }

  // Yıllık TOPLAM satırı
  let grandTotal = 0
  const yTopVals: (string | number)[] = ['TOPLAM']
  for (const y of years) {
    const v = toNum(yillikTablo[y]?.toplam)
    grandTotal += v
    yTopVals.push(v)
  }
  yTopVals.push(grandTotal)
  const yTopRow = ws.addRow(yTopVals)
  yTopRow.height = 22
  yTopRow.eachCell((cell, cIdx) => {
    if (cIdx <= yColCount) {
      cell.font = { bold: true, size: 10 }
      cell.fill = TOTAL_FILL
      cell.border = THIN_BORDER
      cell.alignment = { horizontal: cIdx === 1 ? 'left' : 'center', vertical: 'middle' }
    }
  })

  // Başkanlığa / Bölgeye Gönderilen satırı
  let baskanlikToplam = 0
  const bVals: (string | number)[] = ['BAŞKANLIĞA / BÖLGEYE GÖNDERİLEN']
  for (const y of years) {
    const bv = yillikTablo[y]?.baskanliga_gonderilen
    if (bv !== null && bv !== undefined) {
      baskanlikToplam += toNum(bv)
      bVals.push(toNum(bv))
    } else {
      bVals.push('-')
    }
  }
  bVals.push(baskanlikToplam)
  const bRow = ws.addRow(bVals)
  bRow.eachCell((cell, cIdx) => {
    if (cIdx <= yColCount) {
      cell.border = THIN_BORDER
      cell.font = { bold: true, size: 9 }
      cell.alignment = { horizontal: cIdx === 1 ? 'left' : 'center', vertical: 'middle' }
    }
  })
}

// ─── Excel'den (.xlsx) 5 Sayfalı Eşleştirmeli İçe Aktarım Ayrıştırıcısı ────
export type ABExcelSheetRole = 'delil' | 'biten' | 'tc' | 'haftalik' | 'genel'

export interface ABExcelSheetMapping {
  delil: string | null
  biten: string | null
  tc: string | null
  haftalik: string | null
  genel: string | null
}

export interface ABExcelWorkbookInspection {
  workbook: XLSX.WorkBook
  fileName: string
  sheetNames: string[]
  sheetRowCounts: Record<string, number>
  autoMapping: ABExcelSheetMapping
  missingRoles: ABExcelSheetRole[]
}

export interface ABExcelImportResult {
  dosyaKayitlari: ABDosyaKaydi[]
  sahisRaporlari: ABSahisRaporu[]
  haftalikDonemler: ABHaftalikDonem[]
  aylikTablolar: ABAylikTablolar
  yillikTablo: ABYillikTablo
  summary: string[]
}

const normTr = (s: any) =>
  String(s ?? '')
    .toLocaleLowerCase('tr-TR')
    .replace(/ı/g, 'i')
    .replace(/ğ/g, 'g')
    .replace(/ü/g, 'u')
    .replace(/ş/g, 's')
    .replace(/ö/g, 'o')
    .replace(/ç/g, 'c')
    .replace(/\s+/g, ' ')
    .trim()

function matchSucUnsuruKey(rawLabel: any): ABSucUnsuruKey | null {
  const n = normTr(rawLabel)
  if (!n || n.includes('toplam') || n.includes('baskan') || n.includes('bolge') || n.includes('evrak')) return null
  if (n.includes('bilgisayar') || n.includes('laptop') || n.includes('harddisk') || n.includes('hdd') || n.includes('pc')) {
    return 'bilgisayar_hdd'
  }
  if (n.includes('hafiza') || n.includes('flash') || n.includes('usb')) return 'hafiza_flash'
  // CD-DVD-DİSKET ve FOTOĞRAF MAKİNASI/KAMERA satırları da "DVD, CD, Kamera, Ses Kayıt Cihazı, DVR vb." (dvr) altında toplanır
  if (
    n.includes('dvr') ||
    n.includes('guvenlik') ||
    n.includes('kayit cihazi') ||
    n.includes('ses kayit') ||
    n.includes('cd') ||
    n.includes('dvd') ||
    n.includes('disket') ||
    n.includes('fotograf') ||
    n.includes('kamera')
  ) {
    return 'dvr'
  }
  if (n.includes('tablet')) return 'tablet'
  if (n.includes('sim')) return 'sim_kart'
  if (n.includes('cep') || n.includes('telefon') || n.includes('pda')) return 'cep_telefonu'
  return null
}

function extractDatesFromCell(raw: any): string[] {
  // ".02.10.2018" gibi tarih başındaki hatalı nokta karakterlerini temizle
  const txt = String(raw ?? '').replace(/(^|[^\d])\.+(\d{1,2}[./-]\d{1,2}[./-]\d{4})/g, '$1$2')
  const out: string[] = []
  const matches = txt.match(/\b(\d{1,2})[./-](\d{1,2})[./-](\d{4})\b/g) || []
  for (const m of matches) {
    const norm = normalizeTrDateStr(m)
    if (norm && parseTrDateMs(norm) > 0) out.push(norm)
  }
  return out
}

/**
 * Geçmiş Excel kayıtlarındaki bitiş yılı/ayı yazım hatalarını düzeltir.
 * Örn: "01.01.2022 - 07.01.2021" -> "07.01.2022", "30.12.2022 - 06.01.2022" -> "06.01.2023",
 *      "30.04.2021 - 07.04.2021" -> "07.05.2021"
 */
function fixDatePairOrder(basStr: string, bitStr: string): [string, string] {
  const basMs = parseTrDateMs(basStr)
  const bitMs = parseTrDateMs(bitStr)
  if (!basMs || !bitMs || bitMs >= basMs) return [basStr, bitStr]

  const [bd, bm, by] = basStr.split('.').map(Number)
  let [ed, em, ey] = bitStr.split('.').map(Number)
  if (!bd || !bm || !by || !ed || !em || !ey) return [basStr, bitStr]

  if (ey < by) {
    ey = bm === 12 && em === 1 ? by + 1 : by
  } else if (ey === by && em < bm) {
    if (bm === 12 && em === 1) ey = by + 1
    else if (ed >= bd) em = bm
    else em = bm + 1
  } else if (ey === by && em === bm && ed < bd) {
    if (bm === 12) {
      em = 1
      ey = by + 1
    } else {
      em = bm + 1
    }
  }

  const fixedBit = `${String(ed).padStart(2, '0')}.${String(em).padStart(2, '0')}.${ey}`
  return parseTrDateMs(fixedBit) >= basMs ? [basStr, fixedBit] : [basStr, bitStr]
}

interface HaftalikColMap {
  sahis?: number
  // 📱 MOBİL MATERYAL (Cep telefonu, Sim Kart, Cep telefonundan sonra gelen H. Kartı, Tablet)
  cep?: number
  sim?: number
  mobil_hafiza?: number
  tablet?: number
  // 💻 VERİ MATERYAL (PC ve HDD + PC ve HDD'den sonra gelen Flash Disk, Hafıza Kartı, Fotoğraf/Mp3/DVR vb.)
  pc_hdd?: number
  pcCols: number[]
  flash?: number
  veri_hafiza?: number
  diger?: number
  digerCols: number[]
  gbCols: number[]
}

function isHafizaHeader(cn: string): boolean {
  return (
    cn.includes('hafiza') ||
    cn.includes('h. kart') ||
    cn.includes('h.kart') ||
    cn.includes('h kart') ||
    cn.includes('sd kart') ||
    /^h\.?\s*k\b/.test(cn)
  )
}

function isPcHddHeader(cn: string): boolean {
  return (
    cn.includes('pc') ||
    cn.includes('hdd') ||
    cn.includes('harddisk') ||
    cn.includes('hard disk') ||
    cn.includes('bilgisayar') ||
    cn.includes('laptop')
  )
}

function parseHaftalikHeaderRow(r: any[], startCol: number): HaftalikColMap | null {
  const map: HaftalikColMap = { pcCols: [], digerCols: [], gbCols: [] }
  let matchedCount = 0
  const scanFrom = Math.max(0, startCol)

  // Sınır tespiti: "PC ve HDD" sütunu MOBİL MATERYAL ile 💻 VERİ MATERYAL arasındaki kesin ayrımdır.
  // - Cep telefonundan sonra (PC ve HDD'den önce) gelen "H. Kartı" -> 📱 MOBİL MATERYAL (mobil_hafiza)
  // - "PC ve HDD" ve sonrasında ("Toplam" sütununa kadar) gelen tüm sütunlar -> 💻 VERİ MATERYAL
  let pcBoundaryCol = -1
  let toplamCol = r.length
  let seenDataHeader = false
  for (let c = scanFrom; c < r.length; c++) {
    const cn = normTr(r[c])
    if (!cn) continue
    if (cn === 'toplam') {
      // İlk satırlarda sol taraftaki açılış tablosunun "Toplam" sütununa denk gelinirse atla;
      // yalnızca sağdaki haftalık başlık sütunları başladıktan sonraki "Toplam" bitiş sınırıdır.
      if (seenDataHeader || pcBoundaryCol !== -1) {
        toplamCol = c
        break
      }
      continue
    }
    if (cn.includes('boyut') || cn.includes('(gb)') || cn === 'gb') continue
    if (
      cn.includes('sahis') ||
      cn.includes('cep') ||
      cn.includes('telefon') ||
      cn.includes('sim') ||
      cn.includes('tablet') ||
      cn.includes('flash') ||
      isHafizaHeader(cn)
    ) {
      seenDataHeader = true
    }
    if (pcBoundaryCol === -1 && isPcHddHeader(cn)) {
      pcBoundaryCol = c
      seenDataHeader = true
    }
  }

  for (let c = scanFrom; c < toplamCol; c++) {
    const cn = normTr(r[c])
    if (!cn || cn === 'toplam') continue
    if (cn.includes('boyut') || cn.includes('(gb)') || cn === 'gb') {
      map.gbCols.push(c)
      continue
    }

    const isVeriZone = pcBoundaryCol !== -1 ? c >= pcBoundaryCol : map.pc_hdd !== undefined || map.flash !== undefined

    if (!isVeriZone) {
      // ── ŞAHIS & 📱 MOBİL MATERYAL BÖLGESİ (PC ve HDD öncesi) ──
      if (cn.includes('sahis')) {
        map.sahis = c
        matchedCount++
      } else if (cn.includes('cep') || cn.includes('telefon')) {
        map.cep = c
        matchedCount++
      } else if (cn.includes('sim')) {
        map.sim = c
        matchedCount++
      } else if (isHafizaHeader(cn)) {
        map.mobil_hafiza = c
        matchedCount++
      } else if (cn.includes('tablet')) {
        map.tablet = c
        matchedCount++
      }
    } else {
      // ── 💻 VERİ MATERYAL BÖLGESİ (PC ve HDD ve sonrası) ──
      if (isPcHddHeader(cn)) {
        if (map.pc_hdd === undefined) map.pc_hdd = c
        map.pcCols.push(c)
        matchedCount++
      } else if (cn.includes('flash') || cn.includes('usb') || cn.includes('bellek')) {
        map.flash = c
        matchedCount++
      } else if (isHafizaHeader(cn)) {
        map.veri_hafiza = c
        matchedCount++
      } else {
        // PC ve HDD'den sonra gelen Fotoğraf Makinası, Mp3 Çalar, Navigasyon, CD/DVD/Disket, DVR, Diğer vb.
        if (map.diger === undefined) map.diger = c
        map.digerCols.push(c)
        matchedCount++
      }
    }
  }
  return matchedCount >= 3 ? map : null
}

/**
 * Haftalık İstatistik sayfasının sol üst köşesindeki başlangıç kümülatif
 * MOBİL / VERİ açılış bakiyesini (Biten Materyal & Bekleyen Materyal) ayrıştırır.
 */
function parseTopLeftOpeningBalance(
  rows: any[][],
  startRow = 0,
  endRow?: number
): Pick<ABHaftalikDonem, 'mobil' | 'veri' | 'genel_toplam'> | null {
  const mBiten = { cep_telefonu: 0, sim_kart: 0, mobil_hafiza_karti: 0, tablet: 0, toplam: 0 }
  const mBek = { cep_telefonu: 0, sim_kart: 0, mobil_hafiza_karti: 0, tablet: 0, toplam: 0 }
  const vBiten = { pc_hdd: 0, flash_disk: 0, veri_hafiza_karti: 0, diger_veri: 0, toplam: 0 }
  const vBek = { pc_hdd: 0, flash_disk: 0, veri_hafiza_karti: 0, diger_veri: 0, toplam: 0 }
  let gBitenSahis = 0
  let gBekSahis = 0
  let foundAny = false

  const scanStart = Math.max(0, startRow)
  const scanLimit = Math.min(rows.length, endRow ?? 25)
  for (let i = scanStart; i < scanLimit; i++) {
    const r = rows[i]
    if (!Array.isArray(r)) continue
    for (let c = 0; c <= Math.min(5, r.length - 1); c++) {
      const lbl = normTr(r[c])
      if (lbl === 'genel toplam') {
        let sahisCol = -1
        for (let k = c + 1; k < Math.min(r.length, c + 6); k++) {
          const h = normTr(r[k])
          if (h.includes('sahis')) {
            sahisCol = k
            break
          }
        }
        if (sahisCol !== -1) {
          for (let j = i + 1; j <= Math.min(rows.length - 1, i + 4); j++) {
            const dr = rows[j]
            if (!Array.isArray(dr)) continue
            const rl = normTr(dr[c])
            if (rl === 'biten' || rl.includes('biten')) {
              gBitenSahis = toNum(dr[sahisCol])
              foundAny = true
            } else if (rl === 'bekleyen' || rl.includes('bekleyen')) {
              gBekSahis = toNum(dr[sahisCol])
              foundAny = true
            }
          }
        }
      } else if (lbl === 'mobil' || lbl === 'veri') {
        const isMobil = lbl === 'mobil'
        const colIdx: Record<string, number> = {}
        for (let k = c + 1; k < Math.min(r.length, 13); k++) {
          const h = normTr(r[k])
          if (!h || h === 'toplam') continue
          if (isMobil) {
            if (h.includes('cep') || h.includes('telefon')) colIdx.cep = k
            else if (h.includes('sim')) colIdx.sim = k
            else if (h.includes('hafiza') || h.includes('h. kart') || h.includes('h.kart')) colIdx.hafiza = k
            else if (h.includes('tablet')) colIdx.tablet = k
          } else {
            if (h.includes('pc') || h.includes('hdd') || h.includes('bilgisayar')) colIdx.pc = k
            else if (h.includes('flash') || h.includes('usb')) colIdx.flash = k
            else if (h.includes('hafiza') || h.includes('h. kart') || h.includes('h.kart')) colIdx.hafiza = k
            else if (
              h.includes('fotograf') ||
              h.includes('mp3') ||
              h.includes('navigasyon') ||
              h.includes('disket') ||
              h.includes('dvr') ||
              h.includes('diger') ||
              h.includes('kamera')
            ) {
              colIdx.diger = k
            }
          }
        }

        for (let j = i + 1; j <= Math.min(rows.length - 1, i + 4); j++) {
          const dr = rows[j]
          if (!Array.isArray(dr)) continue
          const rl = normTr(dr[c])
          if (rl.includes('biten')) {
            foundAny = true
            if (isMobil) {
              if (colIdx.cep !== undefined) mBiten.cep_telefonu = toNum(dr[colIdx.cep])
              if (colIdx.sim !== undefined) mBiten.sim_kart = toNum(dr[colIdx.sim])
              if (colIdx.hafiza !== undefined) mBiten.mobil_hafiza_karti = toNum(dr[colIdx.hafiza])
              if (colIdx.tablet !== undefined) mBiten.tablet = toNum(dr[colIdx.tablet])
            } else {
              if (colIdx.pc !== undefined) vBiten.pc_hdd = toNum(dr[colIdx.pc])
              if (colIdx.flash !== undefined) vBiten.flash_disk = toNum(dr[colIdx.flash])
              if (colIdx.hafiza !== undefined) vBiten.veri_hafiza_karti = toNum(dr[colIdx.hafiza])
              if (colIdx.diger !== undefined) vBiten.diger_veri = toNum(dr[colIdx.diger])
            }
          } else if (rl.includes('bekleyen')) {
            foundAny = true
            if (isMobil) {
              if (colIdx.cep !== undefined) mBek.cep_telefonu = toNum(dr[colIdx.cep])
              if (colIdx.sim !== undefined) mBek.sim_kart = toNum(dr[colIdx.sim])
              if (colIdx.hafiza !== undefined) mBek.mobil_hafiza_karti = toNum(dr[colIdx.hafiza])
              if (colIdx.tablet !== undefined) mBek.tablet = toNum(dr[colIdx.tablet])
            } else {
              if (colIdx.pc !== undefined) vBek.pc_hdd = toNum(dr[colIdx.pc])
              if (colIdx.flash !== undefined) vBek.flash_disk = toNum(dr[colIdx.flash])
              if (colIdx.hafiza !== undefined) vBek.veri_hafiza_karti = toNum(dr[colIdx.hafiza])
              if (colIdx.diger !== undefined) vBek.diger_veri = toNum(dr[colIdx.diger])
            }
          }
        }
      }
    }
  }

  if (!foundAny) return null
  mBiten.toplam = mBiten.cep_telefonu + mBiten.sim_kart + mBiten.mobil_hafiza_karti + mBiten.tablet
  mBek.toplam = mBek.cep_telefonu + mBek.sim_kart + mBek.mobil_hafiza_karti + mBek.tablet
  vBiten.toplam = vBiten.pc_hdd + vBiten.flash_disk + vBiten.veri_hafiza_karti + vBiten.diger_veri
  vBek.toplam = vBek.pc_hdd + vBek.flash_disk + vBek.veri_hafiza_karti + vBek.diger_veri
  const bitenMat = mBiten.toplam + vBiten.toplam
  const bekMat = mBek.toplam + vBek.toplam
  if (bitenMat === 0 && bekMat === 0) return null

  return {
    mobil: { biten: mBiten, bekleyen: mBek, toplam: mBiten.toplam + mBek.toplam },
    veri: { biten: vBiten, bekleyen: vBek, toplam: vBiten.toplam + vBek.toplam },
    genel_toplam: {
      biten_sahis: gBitenSahis,
      bekleyen_sahis: gBekSahis,
      toplam_sahis: gBitenSahis + gBekSahis,
      biten_materyal: bitenMat,
      bekleyen_materyal: bekMat,
      toplam_materyal: bitenMat + bekMat,
    },
  }
}

function parseBottomBekleyen(rows: any[][], startRow: number): number | null {
  for (let i = Math.max(0, startRow); i < rows.length; i++) {
    const r = rows[i]
    if (!Array.isArray(r)) continue
    for (let c = 0; c < r.length - 1; c++) {
      if (normTr(r[c]) === 'bekleyen') {
        for (let k = c + 1; k < Math.min(r.length, c + 4); k++) {
          const raw = String(r[k] ?? '').trim()
          if (raw !== '' && /^\d+$/.test(raw)) {
            return toNum(raw)
          }
        }
      }
    }
  }
  return null
}

function autoCalibrateHaftalikOpening(
  results: ABHaftalikDonem[],
  oldest: ABHaftalikDonem,
  bottomBekleyen: number | null,
  lastBlockCum?: Pick<ABHaftalikDonem, 'mobil' | 'veri' | 'genel_toplam'> | null
): ABHaftalikDonem[] {
  let cascaded = sortAndCascadeHaftalik(results, oldest.id)
  if (cascaded.length === 0 || !oldest.acilis_bakiyesi) return cascaded

  const mKeys = ['cep_telefonu', 'sim_kart', 'mobil_hafiza_karti', 'tablet'] as const
  const vKeys = ['pc_hdd', 'flash_disk', 'veri_hafiza_karti', 'diger_veri'] as const

  const minM: Record<(typeof mKeys)[number], number> = {
    cep_telefonu: 0,
    sim_kart: 0,
    mobil_hafiza_karti: 0,
    tablet: 0,
  }
  const minV: Record<(typeof vKeys)[number], number> = {
    pc_hdd: 0,
    flash_disk: 0,
    veri_hafiza_karti: 0,
    diger_veri: 0,
  }
  let minSahis = 0

  for (const w of cascaded) {
    for (const k of mKeys) {
      const val = toNum(w.mobil?.bekleyen?.[k])
      if (val < minM[k]) minM[k] = val
    }
    for (const k of vKeys) {
      const val = toNum(w.veri?.bekleyen?.[k])
      if (val < minV[k]) minV[k] = val
    }
    const sVal = toNum(w.genel_toplam?.bekleyen_sahis)
    if (sVal < minSahis) minSahis = sVal
  }

  const anyNegative =
    minSahis < 0 || mKeys.some((k) => minM[k] < 0) || vKeys.some((k) => minV[k] < 0)
  const latestRaw = cascaded[0]
  const rawLatestMat = toNum(latestRaw?.genel_toplam?.bekleyen_materyal)
  const needsBottomMatch = bottomBekleyen !== null && rawLatestMat !== bottomBekleyen
  const needsLastCumMatch = Boolean(
    lastBlockCum &&
      (toNum(latestRaw?.mobil?.biten?.toplam) !== toNum(lastBlockCum.mobil?.biten?.toplam) ||
        toNum(latestRaw?.mobil?.bekleyen?.toplam) !== toNum(lastBlockCum.mobil?.bekleyen?.toplam) ||
        toNum(latestRaw?.veri?.biten?.toplam) !== toNum(lastBlockCum.veri?.biten?.toplam) ||
        toNum(latestRaw?.veri?.bekleyen?.toplam) !== toNum(lastBlockCum.veri?.bekleyen?.toplam) ||
        toNum(latestRaw?.genel_toplam?.biten_sahis) !== toNum(lastBlockCum.genel_toplam?.biten_sahis) ||
        toNum(latestRaw?.genel_toplam?.bekleyen_sahis) !== toNum(lastBlockCum.genel_toplam?.bekleyen_sahis))
  )

  if (!anyNegative && !needsBottomMatch && !needsLastCumMatch) return cascaded

  const op = JSON.parse(JSON.stringify(oldest.acilis_bakiyesi))
  for (const k of mKeys) {
    if (minM[k] < 0) op.mobil.bekleyen[k] = toNum(op.mobil.bekleyen[k]) + Math.abs(minM[k])
  }
  for (const k of vKeys) {
    if (minV[k] < 0) op.veri.bekleyen[k] = toNum(op.veri.bekleyen[k]) + Math.abs(minV[k])
  }
  if (minSahis < 0) {
    op.genel_toplam.bekleyen_sahis = toNum(op.genel_toplam.bekleyen_sahis) + Math.abs(minSahis)
  }

  const recalcTotals = () => {
    op.mobil.biten.toplam = mKeys.reduce((s, k) => s + toNum(op.mobil.biten[k]), 0)
    op.mobil.bekleyen.toplam = mKeys.reduce((s, k) => s + toNum(op.mobil.bekleyen[k]), 0)
    op.mobil.toplam = op.mobil.biten.toplam + op.mobil.bekleyen.toplam
    op.veri.biten.toplam = vKeys.reduce((s, k) => s + toNum(op.veri.biten[k]), 0)
    op.veri.bekleyen.toplam = vKeys.reduce((s, k) => s + toNum(op.veri.bekleyen[k]), 0)
    op.veri.toplam = op.veri.biten.toplam + op.veri.bekleyen.toplam
    op.genel_toplam.biten_materyal = op.mobil.biten.toplam + op.veri.biten.toplam
    op.genel_toplam.bekleyen_materyal = op.mobil.bekleyen.toplam + op.veri.bekleyen.toplam
    op.genel_toplam.toplam_materyal =
      op.genel_toplam.biten_materyal + op.genel_toplam.bekleyen_materyal
    op.genel_toplam.toplam_sahis =
      toNum(op.genel_toplam.biten_sahis) + toNum(op.genel_toplam.bekleyen_sahis)
  }

  recalcTotals()
  oldest.acilis_bakiyesi = op
  cascaded = sortAndCascadeHaftalik(results, oldest.id)

  // Son haftanın sol tarafındaki kümülatif tablo (2. resim) okunduysa, her bir Biten & Bekleyen kalemini birebir eşitle
  if (lastBlockCum) {
    const curLatest = cascaded[0]
    let changed = false

    for (const k of mKeys) {
      const gapBek = toNum(lastBlockCum.mobil?.bekleyen?.[k]) - toNum(curLatest?.mobil?.bekleyen?.[k])
      if (gapBek !== 0 && toNum(op.mobil.bekleyen[k]) + gapBek >= 0) {
        op.mobil.bekleyen[k] = toNum(op.mobil.bekleyen[k]) + gapBek
        changed = true
      }
      const gapBit = toNum(lastBlockCum.mobil?.biten?.[k]) - toNum(curLatest?.mobil?.biten?.[k])
      if (gapBit !== 0 && toNum(op.mobil.biten[k]) + gapBit >= 0) {
        op.mobil.biten[k] = toNum(op.mobil.biten[k]) + gapBit
        changed = true
      }
    }

    for (const k of vKeys) {
      const gapBek = toNum(lastBlockCum.veri?.bekleyen?.[k]) - toNum(curLatest?.veri?.bekleyen?.[k])
      if (gapBek !== 0 && toNum(op.veri.bekleyen[k]) + gapBek >= 0) {
        op.veri.bekleyen[k] = toNum(op.veri.bekleyen[k]) + gapBek
        changed = true
      }
      const gapBit = toNum(lastBlockCum.veri?.biten?.[k]) - toNum(curLatest?.veri?.biten?.[k])
      if (gapBit !== 0 && toNum(op.veri.biten[k]) + gapBit >= 0) {
        op.veri.biten[k] = toNum(op.veri.biten[k]) + gapBit
        changed = true
      }
    }

    const gapSahisBek =
      toNum(lastBlockCum.genel_toplam?.bekleyen_sahis) - toNum(curLatest?.genel_toplam?.bekleyen_sahis)
    if (gapSahisBek !== 0 && toNum(op.genel_toplam.bekleyen_sahis) + gapSahisBek >= 0) {
      op.genel_toplam.bekleyen_sahis = toNum(op.genel_toplam.bekleyen_sahis) + gapSahisBek
      changed = true
    }

    const gapSahisBit =
      toNum(lastBlockCum.genel_toplam?.biten_sahis) - toNum(curLatest?.genel_toplam?.biten_sahis)
    if (gapSahisBit !== 0 && toNum(op.genel_toplam.biten_sahis) + gapSahisBit >= 0) {
      op.genel_toplam.biten_sahis = toNum(op.genel_toplam.biten_sahis) + gapSahisBit
      changed = true
    }

    if (changed) {
      recalcTotals()
      oldest.acilis_bakiyesi = op
      cascaded = sortAndCascadeHaftalik(results, oldest.id)
    }
    return cascaded
  }

  // Excel'in en altındaki "Bekleyen" toplamı biliniyorsa ve eksilerin sıfırlanmasından sonra hâlâ fark varsa tamamla
  if (bottomBekleyen !== null) {
    const curLatest = cascaded[0]
    const curMat = toNum(curLatest?.genel_toplam?.bekleyen_materyal)
    const gap = bottomBekleyen - curMat
    if (gap > 0) {
      // Farkı, tarihsel olarak eksiye düşmüş ana kalemlere (veya aktif kalemlere) orantılı dağıt
      const weights = [
        ...mKeys.map((k) => ({ zone: 'mobil' as const, key: k, w: Math.max(0, -minM[k]) })),
        ...vKeys.map((k) => ({ zone: 'veri' as const, key: k, w: Math.max(0, -minV[k]) })),
      ]
      const totalW = weights.reduce((s, x) => s + x.w, 0)
      if (totalW > 0) {
        let distributed = 0
        for (let idx = 0; idx < weights.length; idx++) {
          const item = weights[idx]
          if (item.w <= 0) continue
          const add =
            idx === weights.length - 1
              ? gap - distributed
              : Math.floor((gap * item.w) / totalW)
          if (add > 0) {
            if (item.zone === 'mobil') op.mobil.bekleyen[item.key] += add
            else op.veri.bekleyen[item.key] += add
            distributed += add
          }
        }
        if (distributed < gap) {
          op.mobil.bekleyen.cep_telefonu += gap - distributed
        }
      } else {
        op.mobil.bekleyen.cep_telefonu += gap
      }
      recalcTotals()
      oldest.acilis_bakiyesi = op
      cascaded = sortAndCascadeHaftalik(results, oldest.id)
    }
  }

  return cascaded
}

function parseHaftalikSheet(ws: XLSX.WorkSheet): ABHaftalikDonem[] {
  const rows: any[][] = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' })
  const results: ABHaftalikDonem[] = []
  const nowStr = new Date().toLocaleString('tr-TR')
  const topLeftOpening = parseTopLeftOpeningBalance(rows)
  let anyHasLeftCum = false
  let lastBlockHeaderRow = 0
  let lastBlockEnd = 0

  for (let i = 0; i < rows.length; i++) {
    const row = rows[i]
    if (!Array.isArray(row) || row.every((c) => String(c ?? '').trim() === '')) continue

    // Dönem başlık satırını bul: içinde 2 adet GG.AA.YYYY tarihi olan satır
    let foundDates: string[] = []
    let dateCellCol = -1
    for (let c = 0; c < row.length; c++) {
      const ds = extractDatesFromCell(row[c])
      if (ds.length >= 2) {
        foundDates = ds.slice(0, 2)
        dateCellCol = c
        break
      }
    }
    if (foundDates.length < 2) continue

    const [basStr, bitStr] = fixDatePairOrder(foundDates[0], foundDates[1])
    const { yil, ay } = resolveHaftalikYilAy({ baslangic_tarihi: basStr, bitis_tarihi: bitStr })
    const donemEtiketi = `${basStr} - ${bitStr}`

    const hareket = createEmptyHareket()
    let notText = ''
    let hasLeftCum = false
    let activeColMap: HaftalikColMap | null = null
    let blockIncelenenGb = 0
    let blockYeniGelenGb = 0
    const cumMobilBiten = { cep_telefonu: 0, sim_kart: 0, mobil_hafiza_karti: 0, tablet: 0, toplam: 0 }
    const cumMobilBek = { cep_telefonu: 0, sim_kart: 0, mobil_hafiza_karti: 0, tablet: 0, toplam: 0 }
    const cumVeriBiten = { pc_hdd: 0, flash_disk: 0, veri_hafiza_karti: 0, diger_veri: 0, toplam: 0 }
    const cumVeriBek = { pc_hdd: 0, flash_disk: 0, veri_hafiza_karti: 0, diger_veri: 0, toplam: 0 }
    let cumBitenSahis = 0
    let cumBekSahis = 0

    // Bu başlık bloğunun altındaki satırları (bir sonraki tarih başlığına veya en fazla 24 satıra kadar) tara
    let blockEnd = i
    let hasFormatARows = false
    for (let j = i + 1; j < Math.min(rows.length, i + 24); j++) {
      const r = rows[j]
      if (!Array.isArray(r)) continue
      // Yeni bir dönem başlığına ulaşıldıysa dur
      const nextDates = r.some((cell) => extractDatesFromCell(cell).length >= 2)
      if (nextDates && j > i + 2) break
      blockEnd = j

      const rowJoined = r.map((c) => String(c ?? '').trim()).filter(Boolean).join(' ')
      if (!rowJoined) continue
      const rowNorm = normTr(rowJoined)

      if (rowNorm.startsWith('not:') || rowNorm.includes('genel istatistige girildi')) {
        notText = rowJoined.replace(/^NOT:\s*/i, '').trim()
        continue
      }

      // FORMAT A Alt Başlık Satırını dinamik haritala (boş sütunlu / Boyut GB sütunlu / 9 sütunlu tüm düzenler)
      if (!activeColMap) {
        const parsedMap = parseHaftalikHeaderRow(r, Math.max(0, dateCellCol))
        if (parsedMap) {
          activeColMap = parsedMap
          continue
        }
      }

      // FORMAT A (Yatay Tablo — Kullanıcının orijinal Excel'i: Yeni Gelen / Gelen / Biten satırları)
      const labelSearchLimit =
        activeColMap?.sahis !== undefined
          ? activeColMap.sahis
          : activeColMap?.cep !== undefined
            ? activeColMap.cep
            : r.length
      let rowLabelCol = -1
      let firstCellNorm = ''
      // Sol taraftaki kümülatif tablolardaki "Biten" (Genel Toplam) etiketini hareket satırı sanmamak için
      // etiket sütunu veri sütunlarının en solundan en fazla 2 sütun uzakta olmalıdır
      const dataCols = activeColMap
        ? [activeColMap.sahis, activeColMap.cep, activeColMap.sim, activeColMap.pc_hdd].filter(
            (v): v is number => typeof v === 'number'
          )
        : []
      const labelSearchMin = dataCols.length > 0 ? Math.max(0, Math.min(...dataCols) - 2) : 0
      const candidateCols = [dateCellCol, 0]
      for (const cc of candidateCols) {
        if (cc >= labelSearchMin && cc < labelSearchLimit) {
          const cn = normTr(r[cc])
          if (cn === 'yeni gelen' || cn === 'gelen' || cn === 'biten') {
            rowLabelCol = cc
            firstCellNorm = cn
            break
          }
        }
      }
      if (rowLabelCol === -1) {
        for (let cc = labelSearchMin; cc < labelSearchLimit; cc++) {
          const cn = normTr(r[cc])
          if (cn === 'yeni gelen' || cn === 'gelen' || cn === 'biten') {
            rowLabelCol = cc
            firstCellNorm = cn
            break
          }
        }
      }

      if (firstCellNorm === 'yeni gelen' || firstCellNorm === 'gelen' || firstCellNorm === 'biten') {
        hasFormatARows = true
        const isYeni = firstCellNorm === 'yeni gelen' || firstCellNorm === 'gelen'
        const baseCol = rowLabelCol >= 0 ? rowLabelCol : 0
        const setVal = (yeniKey: keyof ABHaftalikHareket, bitenKey: keyof ABHaftalikHareket, val: number) => {
          if (isYeni) hareket[yeniKey] = val
          else hareket[bitenKey] = val
        }
        if (activeColMap) {
          // Bazı Excel dosyalarında başlık satırındaki "Şahıs" sütunu ile veri satırındaki
          // "Yeni Gelen / Biten" etiketinin hemen sağındaki ilk sayı sütunu arasında 1 sütun kayma
          // olabiliyor (ör. başlık 14'te, etiket 12'de ve Şahıs değeri 13'te). Etiket sütununa göre hizala.
          const firstHeaderCol =
            activeColMap.sahis !== undefined
              ? activeColMap.sahis
              : dataCols.length > 0
                ? Math.min(...dataCols)
                : undefined
          const colOffset =
            rowLabelCol >= 0 && firstHeaderCol !== undefined
              ? rowLabelCol + 1 - firstHeaderCol
              : 0
          const readCol = (col: number | undefined) =>
            col !== undefined && col + colOffset >= 0 ? toNum(r[col + colOffset]) : 0

          // Şahıs & 📱 MOBİL MATERYAL (Cep telefonu, Sim Kart, Cep telefonundan sonra gelen H. Kartı, Tablet)
          if (activeColMap.sahis !== undefined) setVal('yeni_sahis', 'biten_sahis', readCol(activeColMap.sahis))
          if (activeColMap.cep !== undefined) setVal('yeni_cep_telefonu', 'biten_cep_telefonu', readCol(activeColMap.cep))
          if (activeColMap.sim !== undefined) setVal('yeni_sim_kart', 'biten_sim_kart', readCol(activeColMap.sim))
          if (activeColMap.mobil_hafiza !== undefined) setVal('yeni_mobil_hafiza', 'biten_mobil_hafiza', readCol(activeColMap.mobil_hafiza))
          if (activeColMap.tablet !== undefined) setVal('yeni_tablet', 'biten_tablet', readCol(activeColMap.tablet))

          // 💻 VERİ MATERYAL (PC ve HDD + sonrasında gelen Flash Disk, Hafıza Kartı, Fotoğraf/Mp3/DVR/Diğer)
          if (activeColMap.pcCols.length > 0) {
            const pcSum = activeColMap.pcCols.reduce((acc, col) => acc + readCol(col), 0)
            setVal('yeni_pc_hdd', 'biten_pc_hdd', pcSum)
          } else if (activeColMap.pc_hdd !== undefined) {
            setVal('yeni_pc_hdd', 'biten_pc_hdd', readCol(activeColMap.pc_hdd))
          }
          if (activeColMap.flash !== undefined) setVal('yeni_flash_disk', 'biten_flash_disk', readCol(activeColMap.flash))
          if (activeColMap.veri_hafiza !== undefined) setVal('yeni_veri_hafiza', 'biten_veri_hafiza', readCol(activeColMap.veri_hafiza))
          if (activeColMap.digerCols.length > 0) {
            const digerSum = activeColMap.digerCols.reduce((acc, col) => acc + readCol(col), 0)
            setVal('yeni_diger_veri', 'biten_diger_veri', digerSum)
          } else if (activeColMap.diger !== undefined) {
            setVal('yeni_diger_veri', 'biten_diger_veri', readCol(activeColMap.diger))
          }

          if (activeColMap.gbCols.length > 0) {
            const gbSum = activeColMap.gbCols.reduce((acc, col) => acc + readCol(col), 0)
            if (isYeni) blockYeniGelenGb += gbSum
            else blockIncelenenGb += gbSum
          }
        } else {
          setVal('yeni_sahis', 'biten_sahis', toNum(r[baseCol + 1]))
          setVal('yeni_cep_telefonu', 'biten_cep_telefonu', toNum(r[baseCol + 2]))
          setVal('yeni_sim_kart', 'biten_sim_kart', toNum(r[baseCol + 3]))
          setVal('yeni_mobil_hafiza', 'biten_mobil_hafiza', toNum(r[baseCol + 4]))
          setVal('yeni_tablet', 'biten_tablet', toNum(r[baseCol + 5]))
          setVal('yeni_pc_hdd', 'biten_pc_hdd', toNum(r[baseCol + 6]))
          setVal('yeni_flash_disk', 'biten_flash_disk', toNum(r[baseCol + 7]))
          setVal('yeni_veri_hafiza', 'biten_veri_hafiza', toNum(r[baseCol + 8]))
          setVal('yeni_diger_veri', 'biten_diger_veri', toNum(r[baseCol + 9]))
        }
        continue
      }

      // FORMAT B (Dikey Tablo — Sistemimizin exportABKurumsalExcel çıktısı: Sol A-D Kümülatif, Sağ F-H Biten/Yeni Gelen)
      // Format A (yatay tablo) satırları zaten okunduysa veya bir sonraki dönemin sol "MOBİL/VERİ" başlık satırındaysak Format B'yi çalıştırma.
      if (!hasFormatARows && !activeColMap) {
        const leftLbl = normTr(r[0])
        if (leftLbl) {
          const bVal = toNum(r[1])
          const bekVal = toNum(r[2])
          if (leftLbl.includes('cep telefonu')) { cumMobilBiten.cep_telefonu = bVal; cumMobilBek.cep_telefonu = bekVal; hasLeftCum = true }
          else if (leftLbl.includes('sim kart')) { cumMobilBiten.sim_kart = bVal; cumMobilBek.sim_kart = bekVal; hasLeftCum = true }
          else if (leftLbl.includes('hafiza') && leftLbl.includes('mobil')) { cumMobilBiten.mobil_hafiza_karti = bVal; cumMobilBek.mobil_hafiza_karti = bekVal; hasLeftCum = true }
          else if (leftLbl === 'tablet') { cumMobilBiten.tablet = bVal; cumMobilBek.tablet = bekVal; hasLeftCum = true }
          else if (leftLbl.includes('bilgisayar') || leftLbl.includes('harddisk')) { cumVeriBiten.pc_hdd = bVal; cumVeriBek.pc_hdd = bekVal; hasLeftCum = true }
          else if (leftLbl.includes('flash')) { cumVeriBiten.flash_disk = bVal; cumVeriBek.flash_disk = bekVal; hasLeftCum = true }
          else if (leftLbl.includes('hafiza') && leftLbl.includes('veri')) { cumVeriBiten.veri_hafiza_karti = bVal; cumVeriBek.veri_hafiza_karti = bekVal; hasLeftCum = true }
          else if (leftLbl.includes('dvd') || leftLbl.includes('dvr')) { cumVeriBiten.diger_veri = bVal; cumVeriBek.diger_veri = bekVal; hasLeftCum = true }
          else if (leftLbl.includes('genel sahis')) { cumBitenSahis = bVal; cumBekSahis = bekVal; hasLeftCum = true }
        }

        const rightLbl = normTr(r[5])
        const col1Norm = normTr(r[1])
        const col6Norm = normTr(r[6])
        if (rightLbl && col1Norm !== 'mobil' && col1Norm !== 'veri' && col6Norm !== 'toplam') {
          const rb = toNum(r[6])
          const ry = toNum(r[7])
          if (rightLbl.includes('sahis')) { hareket.biten_sahis = rb; hareket.yeni_sahis = ry }
          else if (rightLbl.includes('cep telefonu')) { hareket.biten_cep_telefonu = rb; hareket.yeni_cep_telefonu = ry }
          else if (rightLbl.includes('sim kart')) { hareket.biten_sim_kart = rb; hareket.yeni_sim_kart = ry }
          else if (rightLbl.includes('hafiza') && rightLbl.includes('mobil')) { hareket.biten_mobil_hafiza = rb; hareket.yeni_mobil_hafiza = ry }
          else if (rightLbl === 'tablet') { hareket.biten_tablet = rb; hareket.yeni_tablet = ry }
          else if (rightLbl.includes('bilgisayar') || rightLbl.includes('harddisk')) { hareket.biten_pc_hdd = rb; hareket.yeni_pc_hdd = ry }
          else if (rightLbl.includes('flash')) { hareket.biten_flash_disk = rb; hareket.yeni_flash_disk = ry }
          else if (rightLbl.includes('hafiza') && rightLbl.includes('veri')) { hareket.biten_veri_hafiza = rb; hareket.yeni_veri_hafiza = ry }
          else if (rightLbl.includes('dvd') || rightLbl.includes('dvr')) { hareket.biten_diger_veri = rb; hareket.yeni_diger_veri = ry }
        }
      }
    }

    const calc = computeHaftalikBalances(null, hareket)
    if (!hasLeftCum) {
      let blockMobilRow = -1
      const searchFloor = Math.max(lastBlockHeaderRow > 0 ? lastBlockHeaderRow + 1 : 0, i - 10)
      for (let k = i; k >= searchFloor; k--) {
        const kr = rows[k]
        if (!Array.isArray(kr)) continue
        for (let c = 0; c <= Math.min(5, kr.length - 1); c++) {
          if (normTr(kr[c]) === 'mobil') {
            blockMobilRow = k
            break
          }
        }
        if (blockMobilRow !== -1) break
      }
      if (blockMobilRow !== -1) {
        // Sol tablo bloğu: MOBİL satırından "Genel Toplam" tablosunun sonuna kadar (sonraki haftanın tablolarına taşma yok)
        let blockLeftEnd = Math.min(blockEnd + 1, blockMobilRow + 25)
        for (let k = blockMobilRow; k < Math.min(rows.length, blockMobilRow + 25); k++) {
          const kr = rows[k]
          if (Array.isArray(kr) && normTr(kr[1]) === 'genel toplam') {
            blockLeftEnd = k + 4
            break
          }
        }
        const blockLeftCum = parseTopLeftOpeningBalance(rows, blockMobilRow, blockLeftEnd)
        if (blockLeftCum && blockLeftCum.genel_toplam.biten_materyal > 0) {
          hasLeftCum = true
          calc.mobil = blockLeftCum.mobil
          calc.veri = blockLeftCum.veri
          calc.genel_toplam = blockLeftCum.genel_toplam
        }
      }
    }
    if (hasLeftCum && calc.genel_toplam.biten_materyal > 0) {
      anyHasLeftCum = true
    } else if (hasLeftCum) {
      anyHasLeftCum = true
      cumMobilBiten.toplam = cumMobilBiten.cep_telefonu + cumMobilBiten.sim_kart + cumMobilBiten.mobil_hafiza_karti + cumMobilBiten.tablet
      cumMobilBek.toplam = cumMobilBek.cep_telefonu + cumMobilBek.sim_kart + cumMobilBek.mobil_hafiza_karti + cumMobilBek.tablet
      cumVeriBiten.toplam = cumVeriBiten.pc_hdd + cumVeriBiten.flash_disk + cumVeriBiten.veri_hafiza_karti + cumVeriBiten.diger_veri
      cumVeriBek.toplam = cumVeriBek.pc_hdd + cumVeriBek.flash_disk + cumVeriBek.veri_hafiza_karti + cumVeriBek.diger_veri
      calc.mobil = { biten: cumMobilBiten, bekleyen: cumMobilBek, toplam: cumMobilBiten.toplam + cumMobilBek.toplam }
      calc.veri = { biten: cumVeriBiten, bekleyen: cumVeriBek, toplam: cumVeriBiten.toplam + cumVeriBek.toplam }
      calc.genel_toplam = {
        biten_sahis: cumBitenSahis,
        bekleyen_sahis: cumBekSahis,
        toplam_sahis: cumBitenSahis + cumBekSahis,
        biten_materyal: cumMobilBiten.toplam + cumVeriBiten.toplam,
        bekleyen_materyal: cumMobilBek.toplam + cumVeriBek.toplam,
        toplam_materyal: cumMobilBiten.toplam + cumVeriBiten.toplam + cumMobilBek.toplam + cumVeriBek.toplam,
      }
    }

    const boyutGb =
      blockIncelenenGb > 0 || blockYeniGelenGb > 0
        ? {
            ...createEmptyBoyutGb(),
            toplam_incelenen_gb: Math.round(blockIncelenenGb * 100) / 100,
            yeni_gelen_gb: Math.round(blockYeniGelenGb * 100) / 100,
          }
        : null

    // Excel'de alt alta birebir kopyalanmış mükerrer dönem bloklarını çift saymamak için atla
    const prevAdded = results[results.length - 1]
    if (
      prevAdded &&
      prevAdded.donem_etiketi === donemEtiketi &&
      JSON.stringify(prevAdded.hareket) === JSON.stringify(hareket)
    ) {
      i = Math.max(i, blockEnd)
      continue
    }

    results.push({
      id: `ab_imp_h_${Date.now()}_${results.length}_${yil}${String(ay).padStart(2, '0')}`,
      sira_no: results.length + 1,
      yil,
      ay,
      baslangic_tarihi: basStr,
      bitis_tarihi: bitStr,
      tarih: bitStr,
      rapor_tarihi: bitStr,
      donem_etiketi: donemEtiketi,
      not: notText,
      hareket,
      ...(boyutGb ? { boyut_gb: boyutGb } : {}),
      ...calc,
      kayit_zamani: nowStr,
    })

    lastBlockHeaderRow = i
    i = Math.max(i, blockEnd)
    lastBlockEnd = Math.max(lastBlockEnd, blockEnd)
  }

  if (results.length > 0) {
    // Kronolojik en eski dönemi bul; sol-üst açılış bakiyesi varsa ona bağla ve tüm dönemleri zincirleme hesapla
    const chronoSorted = [...results].sort((a, b) => {
      const da = parseTrDateMs(a.bitis_tarihi) || parseTrDateMs(a.baslangic_tarihi) || a.sira_no
      const db = parseTrDateMs(b.bitis_tarihi) || parseTrDateMs(b.baslangic_tarihi) || b.sira_no
      return da - db
    })
    const oldest = chronoSorted[0]
    if (topLeftOpening && oldest) {
      oldest.acilis_bakiyesi = topLeftOpening
    }
    const shouldCascade =
      Boolean(topLeftOpening) ||
      !anyHasLeftCum ||
      results.some((w) => w.genel_toplam.biten_materyal === 0 && calcHareketBitenMateryal(w.hareket) > 0)
    if (shouldCascade && !anyHasLeftCum && oldest?.acilis_bakiyesi) {
      const bottomBekleyen = parseBottomBekleyen(rows, lastBlockEnd + 1)
      const lastBlockCum =
        results.length > 1
          ? parseTopLeftOpeningBalance(rows, Math.max(0, lastBlockHeaderRow - 10), Math.min(rows.length, lastBlockHeaderRow + 14))
          : null
      return autoCalibrateHaftalikOpening(results, oldest, bottomBekleyen, lastBlockCum)
    }
    if (anyHasLeftCum) {
      // Sol kümülatif tablolar okunduysa onları koru; yalnızca sol tablosu boş kalmış ara haftaları bir önceki haftadan tamamla
      for (let idx = 0; idx < chronoSorted.length; idx++) {
        const cur = chronoSorted[idx]
        if (toNum(cur.genel_toplam?.biten_materyal) === 0) {
          const prev = idx > 0 ? chronoSorted[idx - 1] : ((cur.acilis_bakiyesi as any) || null)
          const filled = computeHaftalikBalances(prev, cur.hareket)
          cur.mobil = filled.mobil
          cur.veri = filled.veri
          cur.genel_toplam = filled.genel_toplam
        }
      }
      return sortAndCascadeHaftalik(chronoSorted)
    }
    return sortAndCascadeHaftalik(results, shouldCascade && oldest ? oldest.id : undefined)
  }
  return []
}

function parseGenelIstatistikSheet(ws: XLSX.WorkSheet): {
  aylikTablolar: ABAylikTablolar
  yillikTablo: ABYillikTablo
} {
  const rows: any[][] = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' })
  const aylikTablolar: ABAylikTablolar = {}
  const yillikTablo: ABYillikTablo = {}

  for (let i = 0; i < rows.length; i++) {
    const r = rows[i]
    if (!Array.isArray(r) || r.every((c) => String(c ?? '').trim() === '')) continue

    // 1) AYLIK TABLO BAŞLIĞI TESPİTİ:
    // "1. AY", "1 ay", "2026 1 ay", "2026 1. AY", "2026/1 ay", "OCAK", "2026 OCAK" vb.
    const monthColMap: Record<number, number> = {}
    let inlineYear = ''
    for (let c = 0; c < r.length; c++) {
      const cn = normTr(r[c])
      if (!cn) continue
      const ymMatch = cn.match(/^(?:(20[1-4]\d)\s*[-/. ]+\s*)?(\d{1,2})\s*\.?\s*ay$/)
      if (ymMatch) {
        if (ymMatch[1] && !inlineYear) inlineYear = ymMatch[1]
        const mn = Number(ymMatch[2])
        if (mn >= 1 && mn <= 12) monthColMap[mn] = c
        continue
      }
      const ayIdx = AB_AY_ISIMLERI.findIndex((ad) => {
        const adN = normTr(ad)
        return cn === adN || cn.endsWith(` ${adN}`) || cn.startsWith(`${adN} `)
      })
      if (ayIdx >= 0) {
        const yInCell = cn.match(/\b(20[1-4]\d)\b/)
        if (yInCell && !inlineYear) inlineYear = yInCell[1]
        monthColMap[ayIdx + 1] = c
      }
    }

    if (Object.keys(monthColMap).length >= 6) {
      // Yıl bilgisini önce başlık hücrelerinden (örn. "2026 1 ay"), yoksa üst 2 satırdan al
      let detectedYear = inlineYear
      if (!detectedYear) {
        for (let back = 0; back <= 2 && i - back >= 0; back++) {
          const joined = (rows[i - back] || []).map((c) => String(c ?? '')).join(' ')
          const ym = joined.match(/\b(20[1-4]\d)\b/)
          if (ym) {
            detectedYear = ym[1]
            break
          }
        }
      }
      const yilKey = detectedYear || String(new Date().getFullYear())
      const yearObj = createEmptyYilAylikTablo()

      for (let j = i + 1; j < Math.min(rows.length, i + 18); j++) {
        const dr = rows[j]
        if (!Array.isArray(dr)) continue
        const lbl = normTr(dr[0])
        if (!lbl) continue
        if (lbl.includes('yillar arasi') || lbl.includes('suc unsuru')) break

        const sucKey = matchSucUnsuruKey(dr[0])
        if (sucKey) {
          for (const [mStr, colIdx] of Object.entries(monthColMap)) {
            const val = toNum(dr[colIdx])
            yearObj[mStr][sucKey] = toNum(yearObj[mStr][sucKey]) + val
            if (val > 0) yearObj[mStr].girildi = true
          }
        } else if (lbl.includes('gelen') && lbl.includes('evrak')) {
          for (const [mStr, colIdx] of Object.entries(monthColMap)) {
            const val = toNum(dr[colIdx])
            yearObj[mStr].gelen_evrak = val
            if (val > 0) yearObj[mStr].girildi = true
          }
        } else if (lbl.includes('giden') && lbl.includes('evrak')) {
          for (const [mStr, colIdx] of Object.entries(monthColMap)) {
            const val = toNum(dr[colIdx])
            yearObj[mStr].giden_evrak = val
            if (val > 0) yearObj[mStr].girildi = true
          }
        }
      }
      aylikTablolar[yilKey] = yearObj
      continue
    }

    // 2) YILLAR ARASI GENEL TABLO BAŞLIĞI TESPİTİ: aynı satırda >= 2 adet 20XX yılı
    const yearColMap: Record<string, number> = {}
    for (let c = 0; c < r.length; c++) {
      const txt = String(r[c] ?? '').trim()
      const ym = txt.match(/^(20[1-4]\d)$/)
      if (ym) yearColMap[ym[1]] = c
    }

    if (Object.keys(yearColMap).length >= 2) {
      for (const yKey of Object.keys(yearColMap)) {
        const prevBask = yillikTablo[yKey]?.baskanliga_gonderilen ?? null
        yillikTablo[yKey] = {
          bilgisayar_hdd: 0,
          cd_dvd_disket: 0,
          fotograf_kamera: 0,
          hafiza_flash: 0,
          dvr: 0,
          tablet: 0,
          sim_kart: 0,
          cep_telefonu: 0,
          toplam: 0,
          baskanliga_gonderilen: prevBask,
        }
      }

      for (let j = i + 1; j < Math.min(rows.length, i + 16); j++) {
        const dr = rows[j]
        if (!Array.isArray(dr)) continue
        const lbl = normTr(dr[0])
        if (!lbl) continue

        const sucKey = matchSucUnsuruKey(dr[0])
        if (sucKey) {
          for (const [yKey, colIdx] of Object.entries(yearColMap)) {
            yillikTablo[yKey][sucKey] = toNum(yillikTablo[yKey][sucKey]) + toNum(dr[colIdx])
          }
        } else if (lbl.includes('baskan') || lbl.includes('bolge')) {
          for (const [yKey, colIdx] of Object.entries(yearColMap)) {
            const raw = String(dr[colIdx] ?? '').trim()
            if (raw && raw !== '-' && raw !== '—') {
              yillikTablo[yKey].baskanliga_gonderilen = toNum(raw)
            }
          }
        }
      }

      // Yıllık toplamları hesapla
      for (const yKey of Object.keys(yearColMap)) {
        const rec = yillikTablo[yKey]
        rec.toplam = AB_SUC_UNSURU_SATIRLARI.reduce((s, def) => s + toNum((rec as any)[def.key]), 0)
      }
    }
  }

  // Aylık tabloda verisi olup Yıllık tabloda boş (veya toplamı 0) kalan yılları (örn. 2026) otomatik doldur
  let finalYillik: ABYillikTablo = { ...yillikTablo }
  for (const yKey of Object.keys(aylikTablolar)) {
    if (!finalYillik[yKey] || toNum(finalYillik[yKey].toplam) === 0) {
      finalYillik = syncYillikFromAylikYear(aylikTablolar, finalYillik, yKey)
    }
  }

  return { aylikTablolar, yillikTablo: finalYillik }
}

/** Excel çalışma kitabını açar, sayfa listesini ve otomatik eşleştirmeyi döndürür */
export async function inspectABExcelWorkbook(file: File): Promise<ABExcelWorkbookInspection> {
  const buf = await file.arrayBuffer()
  const workbook = XLSX.read(buf, { type: 'array', cellDates: true })
  const sheetNames = workbook.SheetNames || []
  const sheetRowCounts: Record<string, number> = {}
  for (const name of sheetNames) {
    const rows: any[][] = XLSX.utils.sheet_to_json(workbook.Sheets[name], { header: 1, defval: '' })
    sheetRowCounts[name] = rows.filter((r) => Array.isArray(r) && r.some((c) => String(c ?? '').trim() !== '')).length
  }

  const findBy = (pred: (norm: string, raw: string) => boolean) =>
    sheetNames.find((n) => pred(normTr(n), n)) || null

  const delil = findBy((n) => n.includes('delil'))
  const biten = findBy((n) => n.includes('biten'))
  const tc = findBy((n, raw) => raw.trim().toUpperCase() === 'TC' || n.includes('sahis'))
  const haftalik = findBy((n) => n.includes('haftal') || n.includes('hafta'))
  const genel = findBy(
    (n) =>
      n.includes('genel') ||
      (n.includes('istatistik') && !n.includes('haftal')) ||
      n.includes('aylik') ||
      n.includes('yillik')
  )

  const autoMapping: ABExcelSheetMapping = { delil, biten, tc, haftalik, genel }
  const missingRoles = (['delil', 'biten', 'tc', 'haftalik', 'genel'] as ABExcelSheetRole[]).filter(
    (r) => !autoMapping[r]
  )

  return { workbook, fileName: file.name, sheetNames, sheetRowCounts, autoMapping, missingRoles }
}

/** Verilen sayfa eşleştirmesine göre tüm seçili Excel sayfalarını ayrıştırır */
export function parseABExcelWithMapping(
  wb: XLSX.WorkBook,
  mapping: ABExcelSheetMapping
): ABExcelImportResult {
  const dosyaKayitlari: ABDosyaKaydi[] = []
  const sahisRaporlari: ABSahisRaporu[] = []
  let haftalikDonemler: ABHaftalikDonem[] = []
  let aylikTablolar: ABAylikTablolar = {}
  let yillikTablo: ABYillikTablo = {}
  const summary: string[] = []
  const nowStr = new Date().toLocaleString('tr-TR')
  const todayStr = new Date().toLocaleDateString('tr-TR')

  // 1. Delil Listesi
  const delilSheetName = mapping.delil && wb.Sheets[mapping.delil] ? mapping.delil : null
  if (delilSheetName) {
    const rows: any[][] = XLSX.utils.sheet_to_json(wb.Sheets[delilSheetName], { header: 1, defval: '' })
    let count = 0
    const isExtended = rows.some((hr) => Array.isArray(hr) && hr.some((c) => String(c || '').includes('Geliş Tarihi')))
    for (let i = 1; i < rows.length; i++) {
      const r = rows[i]
      if (!r || !r.length) continue
      const first = String(r[0] || '').trim().toLocaleLowerCase('tr-TR')
      if (first.includes('s.no') || first.includes('toplam')) continue
      if (isExtended) {
        if (!r[2] && !r[3] && !r[5]) continue
        dosyaKayitlari.push({
          id: `ab_imp_d_${Date.now()}_${i}`,
          sira_no: toNum(r[0]) || i,
          liste_turu: 'delil',
          gelis_tarihi: normalizeTrDateStr(String(r[1] || todayStr)) || todayStr,
          bitis_tarihi: '',
          tarih: normalizeTrDateStr(String(r[1] || todayStr)) || todayStr,
          birim: String(r[2] || '').trim(),
          evrak_rafi: '',
          sorusturma_no: String(r[3] || '').trim(),
          aciklama: String(r[4] || '').trim(),
          supheli: String(r[5] || '').trim(),
          tc_kimlik: String(r[6] || '').replace(/\D/g, '').slice(0, 11),
          durum: 'inceleniyor',
          imaj_durumu: 'belirtilmedi',
          baskanliga_gonderildi: false,
          cep_telefonu: toNum(r[7]),
          sim_kart: toNum(r[8]),
          mobil_hafiza_karti: toNum(r[9]),
          tablet: toNum(r[10]),
          pc: toNum(r[11]),
          hdd: toNum(r[12]),
          flash_disk: toNum(r[13]),
          veri_hafiza_karti: toNum(r[14]),
          fotograf_makinesi: toNum(r[15]),
          cd_dvd_disket: toNum(r[16]),
          dvr: toNum(r[17]),
          mp3_navigasyon_diger: toNum(r[18]),
          kayit_zamani: nowStr,
        })
        count++
      } else {
        if (!r[1] && !r[2] && !r[4]) continue
        dosyaKayitlari.push({
          id: `ab_imp_d_${Date.now()}_${i}`,
          sira_no: toNum(r[0]) || i,
          liste_turu: 'delil',
          gelis_tarihi: todayStr,
          bitis_tarihi: '',
          tarih: todayStr,
          birim: String(r[1] || '').trim(),
          evrak_rafi: '',
          sorusturma_no: String(r[2] || '').trim(),
          aciklama: String(r[3] || '').trim(),
          supheli: String(r[4] || '').trim(),
          tc_kimlik: '',
          durum: 'inceleniyor',
          imaj_durumu: 'belirtilmedi',
          baskanliga_gonderildi: false,
          cep_telefonu: toNum(r[5]),
          sim_kart: toNum(r[6]),
          mobil_hafiza_karti: toNum(r[7]),
          tablet: toNum(r[8]),
          pc: toNum(r[9]),
          hdd: toNum(r[10]),
          flash_disk: toNum(r[11]),
          veri_hafiza_karti: toNum(r[12]),
          fotograf_makinesi: toNum(r[13]),
          cd_dvd_disket: 0,
          dvr: toNum(r[16]),
          mp3_navigasyon_diger: toNum(r[14]) + toNum(r[15]),
          kayit_zamani: nowStr,
        })
        count++
      }
    }
    if (count > 0) summary.push(`Delil Listesi ("${delilSheetName}"): ${count} kayıt`)
  }

  // 2. Bitenlerin Listesi
  const bitenSheetName = mapping.biten && wb.Sheets[mapping.biten] ? mapping.biten : null
  if (bitenSheetName) {
    const rows: any[][] = XLSX.utils.sheet_to_json(wb.Sheets[bitenSheetName], { header: 1, defval: '' })
    let count = 0
    const isExtended = rows.some((hr) => Array.isArray(hr) && hr.some((c) => String(c || '').includes('Bitiş Tarihi')))
    for (let i = 1; i < rows.length; i++) {
      const r = rows[i]
      if (!r || !r.length) continue
      const first = String(r[0] || '').trim().toLocaleLowerCase('tr-TR')
      if (first.includes('s.no') || first.includes('toplam')) continue
      if (isExtended) {
        if (!r[3] && !r[5] && !r[7]) continue
        dosyaKayitlari.push({
          id: `ab_imp_b_${Date.now()}_${i}`,
          sira_no: toNum(r[0]) || i,
          liste_turu: 'biten',
          gelis_tarihi: normalizeTrDateStr(String(r[1] || todayStr)) || todayStr,
          bitis_tarihi: normalizeTrDateStr(String(r[2] || todayStr)) || todayStr,
          tarih: normalizeTrDateStr(String(r[2] || r[1] || todayStr)) || todayStr,
          birim: String(r[3] || '').trim(),
          evrak_rafi: String(r[4] || '').trim(),
          sorusturma_no: String(r[5] || '').trim(),
          aciklama: String(r[6] || '').trim(),
          supheli: String(r[7] || '').trim(),
          tc_kimlik: String(r[8] || '').replace(/\D/g, '').slice(0, 11),
          durum: 'bitti',
          imaj_durumu: 'alindi',
          baskanliga_gonderildi: false,
          cep_telefonu: toNum(r[9]),
          sim_kart: toNum(r[10]),
          mobil_hafiza_karti: toNum(r[11]),
          tablet: toNum(r[12]),
          pc: toNum(r[13]),
          hdd: toNum(r[14]),
          flash_disk: toNum(r[15]),
          veri_hafiza_karti: toNum(r[16]),
          fotograf_makinesi: toNum(r[17]),
          cd_dvd_disket: toNum(r[18]),
          dvr: toNum(r[19]),
          mp3_navigasyon_diger: toNum(r[20]),
          kayit_zamani: nowStr,
        })
        count++
      } else {
        if (!r[1] && !r[3] && !r[5]) continue
        const rawSupheli = String(r[5] || '').trim()
        const tcMatch = rawSupheli.match(/^(\d{11})\s+(.+)$/)
        dosyaKayitlari.push({
          id: `ab_imp_b_${Date.now()}_${i}`,
          sira_no: toNum(r[0]) || i,
          liste_turu: 'biten',
          gelis_tarihi: todayStr,
          bitis_tarihi: todayStr,
          tarih: todayStr,
          birim: String(r[1] || '').trim(),
          evrak_rafi: String(r[2] || '').trim(),
          sorusturma_no: String(r[3] || '').trim(),
          aciklama: String(r[4] || '').trim(),
          tc_kimlik: tcMatch ? tcMatch[1] : '',
          supheli: tcMatch ? tcMatch[2].trim() : rawSupheli,
          durum: 'bitti',
          imaj_durumu: 'alindi',
          baskanliga_gonderildi: false,
          cep_telefonu: toNum(r[6]),
          sim_kart: toNum(r[7]),
          mobil_hafiza_karti: toNum(r[8]),
          tablet: toNum(r[9]),
          pc: toNum(r[10]),
          hdd: toNum(r[11]),
          flash_disk: toNum(r[12]),
          veri_hafiza_karti: toNum(r[13]),
          fotograf_makinesi: toNum(r[14]),
          cd_dvd_disket: 0,
          dvr: toNum(r[17]),
          mp3_navigasyon_diger: toNum(r[15]) + toNum(r[16]),
          kayit_zamani: nowStr,
        })
        count++
      }
    }
    if (count > 0) summary.push(`Bitenlerin Listesi ("${bitenSheetName}"): ${count} kayıt`)
  }

  // 3. TC Şahıs Arşivi
  const tcSheetName = mapping.tc && wb.Sheets[mapping.tc] ? mapping.tc : null
  if (tcSheetName) {
    const rows: any[][] = XLSX.utils.sheet_to_json(wb.Sheets[tcSheetName], { header: 1, defval: '' })
    let count = 0
    for (let i = 0; i < rows.length; i++) {
      const r = rows[i]
      if (!r || !r.length) continue
      if (r.length >= 3 && String(r[1] || '').trim() && /^\d{9,11}$/.test(String(r[2] || '').replace(/\D/g, ''))) {
        sahisRaporlari.push({
          id: `ab_imp_s_${Date.now()}_${i}`,
          sira_no: count + 1,
          ad_soyad: String(r[1] || '').trim(),
          tc_kimlik: String(r[2] || '').replace(/\D/g, ''),
          birim: String(r[3] || '').trim(),
          sorusturma_no: String(r[4] || '').trim(),
          rapor_tarihi: normalizeTrDateStr(String(r[5] || '')),
          kayit_zamani: nowStr,
        })
        count++
      } else {
        const ad = String(r[0] || '').trim()
        const tc = String(r[1] || '').replace(/\D/g, '')
        if (!ad || ad.toLocaleLowerCase('tr-TR').includes('ad soyad') || ad.includes('ADLİ BİLİŞİM')) continue
        if (!tc && ad.length < 2) continue
        sahisRaporlari.push({
          id: `ab_imp_s_${Date.now()}_${i}`,
          sira_no: count + 1,
          ad_soyad: ad,
          tc_kimlik: tc,
          kayit_zamani: nowStr,
        })
        count++
      }
    }
    if (count > 0) summary.push(`TC Şahıs Arşivi ("${tcSheetName}"): ${count} kayıt`)
  }

  // 4. Haftalık İstatistik
  const haftalikSheetName = mapping.haftalik && wb.Sheets[mapping.haftalik] ? mapping.haftalik : null
  if (haftalikSheetName) {
    haftalikDonemler = parseHaftalikSheet(wb.Sheets[haftalikSheetName])
    if (haftalikDonemler.length > 0) {
      let mobilBiten = 0
      let mobilYeni = 0
      let veriBiten = 0
      let veriYeni = 0
      for (const w of haftalikDonemler) {
        const m = calcHareketMobilMateryal(w.hareket)
        const v = calcHareketVeriMateryal(w.hareket)
        mobilBiten += m.biten
        mobilYeni += m.yeni
        veriBiten += v.biten
        veriYeni += v.yeni
      }
      summary.push(
        `Haftalık İstatistik ("${haftalikSheetName}"): ${haftalikDonemler.length} dönem • 📱 MOBİL MATERYAL (Biten: ${formatNumberTr(mobilBiten)} / Yeni: +${formatNumberTr(mobilYeni)}) • 💻 VERİ MATERYAL (Biten: ${formatNumberTr(veriBiten)} / Yeni: +${formatNumberTr(veriYeni)})`
      )
    }
  }

  // 5. Genel İstatistik (Aylık & Yıllık)
  const genelSheetName = mapping.genel && wb.Sheets[mapping.genel] ? mapping.genel : null
  if (genelSheetName) {
    const parsedGenel = parseGenelIstatistikSheet(wb.Sheets[genelSheetName])
    aylikTablolar = parsedGenel.aylikTablolar
    yillikTablo = parsedGenel.yillikTablo
    const aYears = Object.keys(aylikTablolar)
    const yYears = Object.keys(yillikTablo)
    if (aYears.length > 0 || yYears.length > 0) {
      summary.push(
        `Genel İstatistik ("${genelSheetName}"): ${aYears.length} Aylık yıl (${aYears.join(', ') || '—'}), ${yYears.length} Yıllık sütun`
      )
    }
  }

  return { dosyaKayitlari, sahisRaporlari, haftalikDonemler, aylikTablolar, yillikTablo, summary }
}

export async function parseABExcelImport(file: File): Promise<ABExcelImportResult> {
  const insp = await inspectABExcelWorkbook(file)
  return parseABExcelWithMapping(insp.workbook, insp.autoMapping)
}
