import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react'
import {
  Card,
  Tabs,
  Button,
  Space,
  Select,
  Radio,
  Tag,
  Modal,
  Form,
  InputNumber,
  DatePicker,
  Row,
  Col,
  Statistic,
  Table,
  Alert,
  Divider,
  Spin,
  Tooltip,
  message,
} from 'antd'
import {
  DownloadOutlined,
  UploadOutlined,
  EditOutlined,
  PlusOutlined,
  SyncOutlined,
  CalendarOutlined,
  BarChartOutlined,
  FilterOutlined,
  ImportOutlined,
  SafetyCertificateOutlined,
} from '@ant-design/icons'
import { useSearchParams } from 'react-router-dom'
import ReactECharts from 'echarts-for-react'
import axios from 'axios'
import dayjs from 'dayjs'
import { isUserAdmin, useAuthStore } from '../../store'
import ABAdminDataModal from './ABAdminDataModal'
import { setCachedData } from '../../utils/dataCache'
import { useThemeColors } from '../../utils/themeColors'
import ABExcelImportDiffModal from './ABExcelImportDiffModal'
import { applySelectedABDiffs } from './abExcelDiffHelper'
import {
  ABAylikAyVerisi,
  ABAylikTablolar,
  ABDosyaKaydi,
  ABExcelImportResult,
  ABExcelSheetMapping,
  ABExcelSheetRole,
  ABExcelWorkbookInspection,
  ABHaftalikDonem,
  ABYillikKayit,
  ABYillikTablo,
  AB_AY_ISIMLERI,
  AB_COLL_DOSYA,
  AB_COLL_HAFTALIK,
  AB_COLL_SAHIS,
  AB_SUC_UNSURU_SATIRLARI,
  appendABSystemLog,
  calcAyToplamMateryal,
  calcDosyaGenelToplam,
  calcHareketBitenMateryal,
  calcHareketYeniMateryal,
  computeYearlyEvrakFromHaftalik,
  createEmptyAyVerisi,
  createEmptyYilAylikTablo,
  exportABKurumsalExcel,
  formatNumberTr,
  inspectABExcelWorkbook,
  loadABAllData,
  parseABExcelWithMapping,
  parseTrDateMs,
  resolveHaftalikYilAy,
  saveABAylikAndYillik,
  sortAndCascadeHaftalik,
  syncAylikAndYillikFromHaftalik,
  syncYillikFromAylikYear,
  toNum,
} from './abTypesAndHelpers'
import ABHaftalikSyncModal from './ABHaftalikSyncModal'

const { RangePicker } = DatePicker

export default function ABIstatistikRapor() {
  const tc = useThemeColors()
  const user = useAuthStore((s) => s.user)
  const admin = isUserAdmin(user)
  const aktifKullanici = user?.full_name || user?.username || 'Personel'
  const [adminModalOpen, setAdminModalOpen] = useState(false)
  const [searchParams, setSearchParams] = useSearchParams()
  const fileInputRef = useRef<HTMLInputElement | null>(null)

  const initialTab =
    searchParams.get('sekme') === 'yillik'
      ? 'yillik'
      : searchParams.get('sekme') === 'analiz'
        ? 'analiz'
        : 'aylik'
  const [activeTab, setActiveTab] = useState<string>(initialTab)

  const [loading, setLoading] = useState(true)
  const [exporting, setExporting] = useState(false)
  const [dosyalar, setDosyalar] = useState<ABDosyaKaydi[]>([])
  const [haftaliklar, setHaftaliklar] = useState<ABHaftalikDonem[]>([])
  const [aylikTablolar, setAylikTablolar] = useState<ABAylikTablolar>({})
  const [yillikTablo, setYillikTablo] = useState<ABYillikTablo>({})

  // Sekme 1: Aylık Kümülatif Tablo Durumları
  const [seciliYil, setSeciliYil] = useState<string>('2026')
  const [gorunumModu, setGorunumModu] = useState<'kumulatif' | 'net'>('kumulatif')
  const [monthModalOpen, setMonthModalOpen] = useState(false)
  const [editingMonthNum, setEditingMonthNum] = useState<number>(1)
  const [monthEntryMode, setMonthEntryMode] = useState<'kumulatif' | 'ustune_ekle'>('ustune_ekle')
  const [monthForm] = Form.useForm()

  // Yeni Yıl Ekle Modal
  const [newYearModalOpen, setNewYearModalOpen] = useState(false)
  const [newYearVal, setNewYearVal] = useState<number>(new Date().getFullYear() + 1)

  // Haftalıktan Seçili Yıl Karşılaştırma & Eşitleme Modalı
  const [syncModalOpen, setSyncModalOpen] = useState(false)
  const [syncComputedYear, setSyncComputedYear] = useState<Record<string, ABAylikAyVerisi>>({})
  const [syncWeekCount, setSyncWeekCount] = useState<number>(0)

  // Sekme 2: Yıllar Arası Düzenleme Modal
  const [yearEditModalOpen, setYearEditModalOpen] = useState(false)
  const [editingYearKey, setEditingYearKey] = useState<string>('2026')
  const [yearEditForm] = Form.useForm()

  // Sekme 3: İki Tarih Arası Dönem & Birim Analizi
  const [analizRange, setAnalizRange] = useState<[dayjs.Dayjs, dayjs.Dayjs]>([
    dayjs('2026-01-01'),
    dayjs('2026-11-26'),
  ])

  // Excel İçe Aktarım & Karşılaştırmalı Diff Modalı
  const [importModalOpen, setImportModalOpen] = useState(false)
  const [importInspection, setImportInspection] = useState<ABExcelWorkbookInspection | null>(null)

  const refreshData = useCallback(async (force = false) => {
    setLoading(true)
    try {
      const res = await loadABAllData(force)
      setDosyalar(res.dosyalar)
      setHaftaliklar(res.haftaliklar)
      setAylikTablolar(res.aylikTablolar)
      setYillikTablo(res.yillikTablo)
      const aylikYears = Object.keys(res.aylikTablolar).sort((a, b) => Number(b) - Number(a))
      if (aylikYears.length > 0) {
        setSeciliYil((prev) => (res.aylikTablolar[prev] ? prev : aylikYears[0]))
      }
    } finally {
      setLoading(false)
    }
  }, [])

  useEffect(() => {
    refreshData()
  }, [refreshData])

  const aylikYillar = useMemo(() => {
    const curY = String(new Date().getFullYear())
    const haftalikYears = haftaliklar.map((w) => String(w.yil)).filter(Boolean)
    const set = new Set<string>([curY, seciliYil, ...Object.keys(aylikTablolar), ...haftalikYears])
    return Array.from(set).filter(Boolean).sort((a, b) => Number(b) - Number(a))
  }, [aylikTablolar, haftaliklar, seciliYil])

  const tumYillarSirali = useMemo(() => {
    const keys = Object.keys(yillikTablo)
    const set = new Set<string>(keys.length > 0 ? keys : [seciliYil])
    return Array.from(set).filter(Boolean).sort((a, b) => Number(a) - Number(b))
  }, [yillikTablo, seciliYil])

  const aktifYilAylik = useMemo(() => {
    return aylikTablolar[seciliYil] || createEmptyYilAylikTablo()
  }, [aylikTablolar, seciliYil])

  // Aylık Net Artış Hesabı (Her ayın bir önceki girilen aydan farkı)
  const aktifYilNetArtis = useMemo(() => {
    const out: Record<string, ABAylikAyVerisi> = {}
    let prev: ABAylikAyVerisi = createEmptyAyVerisi(false)
    for (let m = 1; m <= 12; m++) {
      const cur = aktifYilAylik[String(m)]
      if (!cur || !cur.girildi) {
        out[String(m)] = createEmptyAyVerisi(false)
        continue
      }
      out[String(m)] = {
        girildi: true,
        bilgisayar_hdd: toNum(cur.bilgisayar_hdd) - toNum(prev.bilgisayar_hdd),
        cd_dvd_disket: toNum(cur.cd_dvd_disket) - toNum(prev.cd_dvd_disket),
        fotograf_kamera: toNum(cur.fotograf_kamera) - toNum(prev.fotograf_kamera),
        hafiza_flash: toNum(cur.hafiza_flash) - toNum(prev.hafiza_flash),
        dvr: toNum(cur.dvr) - toNum(prev.dvr),
        tablet: toNum(cur.tablet) - toNum(prev.tablet),
        sim_kart: toNum(cur.sim_kart) - toNum(prev.sim_kart),
        cep_telefonu: toNum(cur.cep_telefonu) - toNum(prev.cep_telefonu),
        gelen_evrak: toNum(cur.gelen_evrak) - toNum(prev.gelen_evrak),
        giden_evrak: toNum(cur.giden_evrak) - toNum(prev.giden_evrak),
      }
      prev = cur
    }
    return out
  }, [aktifYilAylik])

  // ── Ay Verisi Düzenleme Modalını Aç ──
  const getPreviousEnteredMonth = (monthNum: number): ABAylikAyVerisi => {
    for (let m = monthNum - 1; m >= 1; m--) {
      const r = aktifYilAylik[String(m)]
      if (r && (r.girildi || calcAyToplamMateryal(r) > 0)) return r
    }
    return createEmptyAyVerisi(false)
  }

  const openEditMonthModal = (monthNum: number) => {
    setEditingMonthNum(monthNum)
    const existing = aktifYilAylik[String(monthNum)]
    if (existing && existing.girildi) {
      setMonthEntryMode('kumulatif')
      monthForm.setFieldsValue({
        ...existing,
        girildi: true,
      })
    } else {
      setMonthEntryMode('ustune_ekle')
      monthForm.setFieldsValue({
        ...createEmptyAyVerisi(true),
        girildi: true,
      })
    }
    setMonthModalOpen(true)
  }

  const handleMonthModeChange = (nextMode: 'kumulatif' | 'ustune_ekle') => {
    setMonthEntryMode(nextMode)
    const existing = aktifYilAylik[String(editingMonthNum)]
    const prev = getPreviousEnteredMonth(editingMonthNum)
    if (nextMode === 'kumulatif') {
      monthForm.setFieldsValue({
        ...(existing && existing.girildi ? existing : prev),
        girildi: true,
      })
    } else {
      if (existing && existing.girildi) {
        monthForm.setFieldsValue({
          girildi: true,
          bilgisayar_hdd: Math.max(0, toNum(existing.bilgisayar_hdd) - toNum(prev.bilgisayar_hdd)),
          cd_dvd_disket: Math.max(0, toNum(existing.cd_dvd_disket) - toNum(prev.cd_dvd_disket)),
          fotograf_kamera: Math.max(0, toNum(existing.fotograf_kamera) - toNum(prev.fotograf_kamera)),
          hafiza_flash: Math.max(0, toNum(existing.hafiza_flash) - toNum(prev.hafiza_flash)),
          dvr: Math.max(0, toNum(existing.dvr) - toNum(prev.dvr)),
          tablet: Math.max(0, toNum(existing.tablet) - toNum(prev.tablet)),
          sim_kart: Math.max(0, toNum(existing.sim_kart) - toNum(prev.sim_kart)),
          cep_telefonu: Math.max(0, toNum(existing.cep_telefonu) - toNum(prev.cep_telefonu)),
          gelen_evrak: Math.max(0, toNum(existing.gelen_evrak) - toNum(prev.gelen_evrak)),
          giden_evrak: Math.max(0, toNum(existing.giden_evrak) - toNum(prev.giden_evrak)),
        })
      } else {
        monthForm.setFieldsValue({
          ...createEmptyAyVerisi(true),
          girildi: true,
        })
      }
    }
  }

  // Haftalık İstatistikten İlgili Ayın Net Sayılarını Çek (Dönem BİTİŞ tarihinin ayı/yılı baz alınır)
  const handlePullMonthFromWeekly = () => {
    const mWeeks = haftaliklar.filter((w) => {
      const { yil, ay } = resolveHaftalikYilAy(w)
      return yil === Number(seciliYil) && ay === editingMonthNum
    })
    if (!mWeeks.length) {
      message.info(`${seciliYil} yılı ${editingMonthNum}. ayına ait haftalık dönem kaydı bulunamadı.`)
      return
    }
    let pcHdd = 0
    let hafizaFlash = 0
    let dvr = 0
    let tablet = 0
    let sim = 0
    let tel = 0
    let gelen = 0
    let giden = 0

    for (const w of mWeeks) {
      const h = w.hareket
      const det = w.detay_veri_kirilimi
      pcHdd += toNum(h?.biten_pc_hdd)
      hafizaFlash += toNum(h?.biten_mobil_hafiza) + toNum(h?.biten_veri_hafiza) + toNum(h?.biten_flash_disk)
      tablet += toNum(h?.biten_tablet)
      sim += toNum(h?.biten_sim_kart)
      tel += toNum(h?.biten_cep_telefonu)
      gelen += toNum(h?.yeni_sahis)
      giden += toNum(h?.biten_sahis)

      const detSum =
        toNum(det?.biten_cd_dvd_disket) +
        toNum(det?.biten_fotograf_kamera) +
        toNum(det?.biten_dvr) +
        toNum(det?.biten_mp3_navi_diger)
      dvr += detSum > 0 ? detSum : toNum(h?.biten_diger_veri)
    }

    const prev = getPreviousEnteredMonth(editingMonthNum)
    if (monthEntryMode === 'ustune_ekle') {
      monthForm.setFieldsValue({
        bilgisayar_hdd: pcHdd,
        cd_dvd_disket: 0,
        fotograf_kamera: 0,
        hafiza_flash: hafizaFlash,
        dvr,
        tablet,
        sim_kart: sim,
        cep_telefonu: tel,
        gelen_evrak: gelen,
        giden_evrak: giden,
      })
    } else {
      monthForm.setFieldsValue({
        bilgisayar_hdd: toNum(prev.bilgisayar_hdd) + pcHdd,
        cd_dvd_disket: 0,
        fotograf_kamera: 0,
        hafiza_flash: toNum(prev.hafiza_flash) + hafizaFlash,
        dvr: toNum(prev.dvr) + dvr,
        tablet: toNum(prev.tablet) + tablet,
        sim_kart: toNum(prev.sim_kart) + sim,
        cep_telefonu: toNum(prev.cep_telefonu) + tel,
        gelen_evrak: toNum(prev.gelen_evrak) + gelen,
        giden_evrak: toNum(prev.giden_evrak) + giden,
      })
    }
    message.success(`${mWeeks.length} haftalık dönemden ${editingMonthNum}. ay verileri hesaplandı.`)
  }

  const handleSaveMonth = async () => {
    try {
      const vals = await monthForm.validateFields()
      const prev = getPreviousEnteredMonth(editingMonthNum)
      const isAdd = monthEntryMode === 'ustune_ekle'

      const newMonthRec: ABAylikAyVerisi = {
        girildi: vals.girildi !== false,
        bilgisayar_hdd: (isAdd ? toNum(prev.bilgisayar_hdd) : 0) + toNum(vals.bilgisayar_hdd),
        cd_dvd_disket: 0,
        fotograf_kamera: 0,
        hafiza_flash: (isAdd ? toNum(prev.hafiza_flash) : 0) + toNum(vals.hafiza_flash),
        dvr: (isAdd ? toNum(prev.dvr) : 0) + toNum(vals.dvr),
        tablet: (isAdd ? toNum(prev.tablet) : 0) + toNum(vals.tablet),
        sim_kart: (isAdd ? toNum(prev.sim_kart) : 0) + toNum(vals.sim_kart),
        cep_telefonu: (isAdd ? toNum(prev.cep_telefonu) : 0) + toNum(vals.cep_telefonu),
        gelen_evrak: (isAdd ? toNum(prev.gelen_evrak) : 0) + toNum(vals.gelen_evrak),
        giden_evrak: (isAdd ? toNum(prev.giden_evrak) : 0) + toNum(vals.giden_evrak),
      }

      const nextYearObj: Record<string, ABAylikAyVerisi> = {
        ...aktifYilAylik,
        [String(editingMonthNum)]: newMonthRec,
      }
      const nextAylik: ABAylikTablolar = {
        ...aylikTablolar,
        [seciliYil]: nextYearObj,
      }
      const nextYillik = syncYillikFromAylikYear(nextAylik, yillikTablo, seciliYil)

      await saveABAylikAndYillik(nextAylik, nextYillik)
      setAylikTablolar(nextAylik)
      setYillikTablo(nextYillik)
      setMonthModalOpen(false)
      await appendABSystemLog(
        aktifKullanici,
        'Aylık İstatistik Güncelleme',
        `${seciliYil} yılı ${editingMonthNum}. Ay kümülatif tablosu güncellendi (Toplam: ${calcAyToplamMateryal(newMonthRec)}).`
      )
      message.success(`${seciliYil} yılı ${editingMonthNum}. Ay verisi kaydedildi ve Yıllar Arası Tablo güncellendi.`)
    } catch (err: any) {
      if (err?.errorFields) return
      message.error('Kaydetme sırasında hata oluştu.')
    }
  }

  // Haftalık Kayıtlardan Yılın Gelen/Giden Fiziki Evrak Satırlarını Eşitle
  const handleSyncYearlyEvrakFromWeekly = async () => {
    const computed = computeYearlyEvrakFromHaftalik(haftaliklar, Number(seciliYil))
    const nextYearObj: Record<string, ABAylikAyVerisi> = { ...aktifYilAylik }
    for (let m = 1; m <= 12; m++) {
      const cur = nextYearObj[String(m)] || createEmptyAyVerisi(false)
      const ev = computed[String(m)]
      if (ev && (cur.girildi || ev.aylikGelen > 0 || ev.aylikGiden > 0)) {
        nextYearObj[String(m)] = {
          ...cur,
          gelen_evrak: ev.kumulatifGelen,
          giden_evrak: ev.kumulatifGiden,
        }
      }
    }
    const nextAylik = { ...aylikTablolar, [seciliYil]: nextYearObj }
    await saveABAylikAndYillik(nextAylik, yillikTablo)
    setAylikTablolar(nextAylik)
    message.success(`${seciliYil} yılı Gelen ve Giden Fiziki Evrak sayıları haftalık kayıtlardan eşitlendi.`)
  }

  // Yalnızca Seçili Tek Yıl İçin Haftalık Dönemleri Karşılaştır & Onay Modalını Aç
  const handleSyncAllFromWeekly = () => {
    const yearWeeks = haftaliklar.filter((w) => String(resolveHaftalikYilAy(w).yil) === seciliYil)
    if (!yearWeeks.length) {
      message.info(`${seciliYil} yılına ait haftalık istatistik kaydı bulunamadı.`)
      return
    }
    const { nextAylik } = syncAylikAndYillikFromHaftalik(
      haftaliklar,
      aylikTablolar,
      yillikTablo,
      [seciliYil]
    )
    setSyncComputedYear(nextAylik[seciliYil] || createEmptyYilAylikTablo())
    setSyncWeekCount(yearWeeks.length)
    setSyncModalOpen(true)
  }

  const handleConfirmWeeklySync = async (
    approvedMonths: Record<string, ABAylikAyVerisi>,
    approvedMonthNums: number[]
  ) => {
    const prevYearObj = aylikTablolar[seciliYil] || createEmptyYilAylikTablo()
    const nextYearObj: Record<string, ABAylikAyVerisi> = { ...prevYearObj }
    for (const mNum of approvedMonthNums) {
      const mKey = String(mNum)
      if (approvedMonths[mKey]) {
        nextYearObj[mKey] = { ...approvedMonths[mKey], girildi: true }
      }
    }
    const nextAylik: ABAylikTablolar = {
      ...aylikTablolar,
      [seciliYil]: nextYearObj,
    }
    const nextYillik = syncYillikFromAylikYear(nextAylik, yillikTablo, seciliYil)

    await saveABAylikAndYillik(nextAylik, nextYillik)
    setAylikTablolar(nextAylik)
    setYillikTablo(nextYillik)
    setSyncModalOpen(false)

    await appendABSystemLog(
      aktifKullanici,
      'Aylık & Yıllık İstatistik Eşitleme',
      `${seciliYil} yılı için ${approvedMonthNums.length} ay (${approvedMonthNums.join(', ')}. ay) haftalık karşılaştırma onayıyla güncellendi.`
    )
    message.success(
      `${seciliYil} yılı için seçili ${approvedMonthNums.length} ay onayınızla güncellendi ve ${seciliYil} yıllık sütunu senkronize edildi.`
    )
  }

  // Yeni Yıl Oluşturma (Örn: 2027 — Ocak ayından sıfırdan başlar)
  const handleCreateNewYear = async () => {
    const yStr = String(newYearVal)
    if (!yStr || Number(yStr) < 2013 || Number(yStr) > 2100) {
      message.warning('Geçerli bir yıl giriniz.')
      return
    }
    if (aylikTablolar[yStr]) {
      setSeciliYil(yStr)
      setNewYearModalOpen(false)
      message.info(`${yStr} yılı zaten mevcut, seçildi.`)
      return
    }
    const nextAylik: ABAylikTablolar = {
      ...aylikTablolar,
      [yStr]: createEmptyYilAylikTablo(),
    }
    const nextYillik: ABYillikTablo = {
      ...yillikTablo,
      [yStr]: yillikTablo[yStr] || {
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
      },
    }
    await saveABAylikAndYillik(nextAylik, nextYillik)
    setAylikTablolar(nextAylik)
    setYillikTablo(nextYillik)
    setSeciliYil(yStr)
    setNewYearModalOpen(false)
    message.success(`${yStr} yılı oluşturuldu (Ocak ayından itibaren yeni kümülatif sayaç başlatıldı).`)
  }

  // ── Yıllar Arası Tablo Yıl Düzenleme ──
  const openEditYearModal = (yKey: string) => {
    setEditingYearKey(yKey)
    const rec = yillikTablo[yKey] || {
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
    yearEditForm.setFieldsValue(rec)
    setYearEditModalOpen(true)
  }

  const handleSaveYearRecord = async () => {
    try {
      const vals = await yearEditForm.validateFields()
      const updated: ABYillikKayit = {
        bilgisayar_hdd: toNum(vals.bilgisayar_hdd),
        cd_dvd_disket: toNum(vals.cd_dvd_disket),
        fotograf_kamera: toNum(vals.fotograf_kamera),
        hafiza_flash: toNum(vals.hafiza_flash),
        dvr: toNum(vals.dvr),
        tablet: toNum(vals.tablet),
        sim_kart: toNum(vals.sim_kart),
        cep_telefonu: toNum(vals.cep_telefonu),
        toplam: 0,
        baskanliga_gonderilen:
          vals.baskanliga_gonderilen !== null && vals.baskanliga_gonderilen !== undefined && vals.baskanliga_gonderilen !== ''
            ? toNum(vals.baskanliga_gonderilen)
            : null,
      }
      updated.toplam = AB_SUC_UNSURU_SATIRLARI.reduce((s, r) => s + toNum((updated as any)[r.key]), 0)
      const nextYillik = { ...yillikTablo, [editingYearKey]: updated }
      await saveABAylikAndYillik(aylikTablolar, nextYillik)
      setYillikTablo(nextYillik)
      setYearEditModalOpen(false)
      message.success(`${editingYearKey} yılı genel istatistik kaydı güncellendi.`)
    } catch {
      message.error('Yıl kaydı güncellenemedi.')
    }
  }

  // ── Sekme 3: İki Tarih Arası Dönem & Geçen Yıl Karşılaştırma & Birim Dağılımı ──
  const donemAnalizSonucu = useMemo(() => {
    const [sDj, eDj] = analizRange
    const sMs = sDj.startOf('day').valueOf()
    const eMs = eDj.endOf('day').valueOf()

    // Geçen yılın aynı tarih aralığı
    const prevSMs = sDj.subtract(1, 'year').startOf('day').valueOf()
    const prevEMs = eDj.subtract(1, 'year').endOf('day').valueOf()

    const filterWeeksInRange = (aMs: number, bMs: number) =>
      haftaliklar.filter((w) => {
        const wEnd = parseTrDateMs(w.bitis_tarihi)
        return wEnd >= aMs && wEnd <= bMs
      })

    const curWeeks = filterWeeksInRange(sMs, eMs)
    const prevWeeks = filterWeeksInRange(prevSMs, prevEMs)

    const summarizeWeeks = (list: ABHaftalikDonem[]) => ({
      haftaSayisi: list.length,
      gelenSahis: list.reduce((s, w) => s + toNum(w.hareket?.yeni_sahis), 0),
      bitenSahis: list.reduce((s, w) => s + toNum(w.hareket?.biten_sahis), 0),
      bitenMateryal: list.reduce((s, w) => s + calcHareketBitenMateryal(w.hareket), 0),
      yeniMateryal: list.reduce((s, w) => s + calcHareketYeniMateryal(w.hareket), 0),
      cepTelefonu: list.reduce((s, w) => s + toNum(w.hareket?.biten_cep_telefonu), 0),
      simKart: list.reduce((s, w) => s + toNum(w.hareket?.biten_sim_kart), 0),
      mobilHafiza: list.reduce((s, w) => s + toNum(w.hareket?.biten_mobil_hafiza), 0),
      tablet: list.reduce((s, w) => s + toNum(w.hareket?.biten_tablet), 0),
      pcHdd: list.reduce((s, w) => s + toNum(w.hareket?.biten_pc_hdd), 0),
      flashDisk: list.reduce((s, w) => s + toNum(w.hareket?.biten_flash_disk), 0),
      veriHafiza: list.reduce((s, w) => s + toNum(w.hareket?.biten_veri_hafiza), 0),
      digerVeri: list.reduce((s, w) => s + toNum(w.hareket?.biten_diger_veri), 0),
    })

    const cur = summarizeWeeks(curWeeks)
    const prev = summarizeWeeks(prevWeeks)

    // Birim Dağılımı (Dosya Defterinden)
    const birimMap = new Map<string, { birim: string; dosya: number; materyal: number; biten: number }>()
    dosyalar.forEach((d) => {
      const refMs = parseTrDateMs(d.gelis_tarihi) || parseTrDateMs(d.bitis_tarihi)
      if (refMs && (refMs < sMs || refMs > eMs)) return
      const key = (d.birim || 'Belirtilmemiş').trim()
      const ex = birimMap.get(key) || { birim: key, dosya: 0, materyal: 0, biten: 0 }
      ex.dosya += 1
      ex.materyal += calcDosyaGenelToplam(d)
      if (d.durum === 'bitti' || d.liste_turu === 'biten') ex.biten += 1
      birimMap.set(key, ex)
    })

    return {
      cur,
      prev,
      prevLabel: `${sDj.subtract(1, 'year').format('DD.MM.YYYY')} – ${eDj.subtract(1, 'year').format('DD.MM.YYYY')}`,
      birimList: Array.from(birimMap.values()).sort((a, b) => b.dosya - a.dosya),
    }
  }, [analizRange, haftaliklar, dosyalar])

  // Yıllar Arası Grafik
  const yillikChartOption = useMemo(() => {
    const years = tumYillarSirali
    return {
      backgroundColor: 'transparent',
      tooltip: {
        trigger: 'axis',
        backgroundColor: tc.bgElevated,
        borderColor: tc.border,
        textStyle: { color: tc.text },
      },
      legend: {
        top: 0,
        textStyle: { color: tc.textSecondary, fontSize: 11 },
      },
      grid: { left: 50, right: 20, top: 44, bottom: 28 },
      xAxis: {
        type: 'category',
        data: years,
        axisLabel: { color: tc.textSecondary },
        axisLine: { lineStyle: { color: tc.border } },
      },
      yAxis: {
        type: 'value',
        axisLabel: { color: tc.textSecondary },
        splitLine: { lineStyle: { color: tc.borderSubtle, type: 'dashed' } },
      },
      series: [
        {
          name: 'Cep Telefonu / PDA',
          type: 'bar',
          stack: 'total',
          itemStyle: { color: '#13c2c2' },
          data: years.map((y) => toNum(yillikTablo[y]?.cep_telefonu)),
        },
        {
          name: 'SİM Kart',
          type: 'bar',
          stack: 'total',
          itemStyle: { color: '#1668dc' },
          data: years.map((y) => toNum(yillikTablo[y]?.sim_kart)),
        },
        {
          name: 'Hafıza Kartı & Flash Disk',
          type: 'bar',
          stack: 'total',
          itemStyle: { color: '#722ed1' },
          data: years.map((y) => toNum(yillikTablo[y]?.hafiza_flash)),
        },
        {
          name: 'Bilgisayar & Harddisk',
          type: 'bar',
          stack: 'total',
          itemStyle: { color: '#fa8c16' },
          data: years.map((y) => toNum(yillikTablo[y]?.bilgisayar_hdd)),
        },
        {
          name: 'DVD, CD, Kamera, Ses Kayıt, DVR vb.',
          type: 'bar',
          stack: 'total',
          itemStyle: { color: '#52c41a' },
          data: years.map((y) => toNum(yillikTablo[y]?.dvr)),
        },
        {
          name: 'Tablet',
          type: 'bar',
          stack: 'total',
          itemStyle: { color: '#eb2f96' },
          data: years.map((y) => toNum(yillikTablo[y]?.tablet)),
        },
      ],
    }
  }, [tumYillarSirali, yillikTablo, tc])

  // ── Excel İndir & İçe Aktar ──
  const handleExportExcel = async () => {
    setExporting(true)
    try {
      await exportABKurumsalExcel({
        dosyalar,
        haftaliklar,
        aylikTablolar,
        yillikTablo,
        seciliYil,
      })
      message.success('5 sayfalı kurumsal Adli Bilişim Excel raporu indirildi.')
    } catch (err: any) {
      message.error('Excel oluşturulamadı: ' + (err?.message || ''))
    } finally {
      setExporting(false)
    }
  }

  const handleFileSelect = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0]
    e.target.value = ''
    if (!file) return
    try {
      const insp = await inspectABExcelWorkbook(file)
      if (!insp.sheetNames.length) {
        message.warning('Seçilen Excel dosyasında sayfa bulunamadı.')
        return
      }
      setImportInspection(insp)
      setImportModalOpen(true)
    } catch (err: any) {
      message.error('Excel okunurken hata oluştu: ' + (err?.message || ''))
    }
  }

  const handleApplyDiffImport = async (
    payload: ReturnType<typeof applySelectedABDiffs> & { summary: string[] }
  ) => {
    try {
      if (payload.touched.dosya) {
        await axios.post(`/api/data/${AB_COLL_DOSYA}`, payload.nextDosyalar)
        setCachedData(AB_COLL_DOSYA, payload.nextDosyalar)
        setDosyalar(payload.nextDosyalar)
      }
      if (payload.touched.sahis) {
        await axios.post(`/api/data/${AB_COLL_SAHIS}`, payload.nextSahislar)
      }
      if (payload.touched.haftalik) {
        await axios.post(`/api/data/${AB_COLL_HAFTALIK}`, payload.nextHaftaliklar)
        setCachedData(AB_COLL_HAFTALIK, payload.nextHaftaliklar)
        setHaftaliklar(payload.nextHaftaliklar)
      }
      if (payload.touched.aylikYillik) {
        await saveABAylikAndYillik(payload.nextAylik, payload.nextYillik)
        setAylikTablolar(payload.nextAylik)
        setYillikTablo(payload.nextYillik)
      } else if (payload.touched.haftalik) {
        const { nextAylik, nextYillik } = syncAylikAndYillikFromHaftalik(
          payload.nextHaftaliklar,
          aylikTablolar,
          yillikTablo
        )
        await saveABAylikAndYillik(nextAylik, nextYillik)
        setAylikTablolar(nextAylik)
        setYillikTablo(nextYillik)
      }

      const { added, updated, removed } = payload.stats
      await appendABSystemLog(
        aktifKullanici,
        'Excel Karşılaştırmalı İçe Aktarım',
        `Seçmeli Excel aktarımı tamamlandı (+${added} yeni, ~${updated} güncelleme, -${removed} kaldırma).`
      )

      setImportModalOpen(false)
      setImportInspection(null)
      await refreshData(true)
      message.success(
        `Aktarım tamamlandı: ${added} yeni eklendi, ${updated} güncellendi${removed > 0 ? `, ${removed} kaldırıldı` : ''}.`
      )
    } catch (err: any) {
      message.error('İçe aktarım hatası: ' + (err?.message || ''))
    }
  }

  if (loading) {
    return (
      <div style={{ padding: 48, textAlign: 'center' }}>
        <Spin size="large" tip="Genel istatistik tabloları yükleniyor..." />
      </div>
    )
  }

  const cellStyle: React.CSSProperties = {
    padding: '7px 8px',
    border: `1px solid ${tc.border}`,
    fontSize: 12.5,
  }
  const headStyle: React.CSSProperties = {
    ...cellStyle,
    background: '#0f4c5c',
    color: '#fff',
    fontWeight: 700,
    textAlign: 'center',
  }
  const totalStyle: React.CSSProperties = {
    ...cellStyle,
    background: 'rgba(19, 194, 194, 0.14)',
    fontWeight: 700,
  }

  const activeSourceMap = gorunumModu === 'kumulatif' ? aktifYilAylik : aktifYilNetArtis

  return (
    <div style={{ display: 'flex', flexDirection: 'column', gap: 14 }}>
      <input
        ref={fileInputRef}
        type="file"
        accept=".xlsx,.xls"
        style={{ display: 'none' }}
        onChange={handleFileSelect}
      />

      {/* Üst Başlık & Kurumsal Excel Merkezi */}
      <Card size="small" style={{ borderLeft: '4px solid #13c2c2' }}>
        <div
          style={{
            display: 'flex',
            flexWrap: 'wrap',
            justifyContent: 'space-between',
            alignItems: 'center',
            gap: 10,
          }}
        >
          <div>
            <div style={{ fontSize: 16, fontWeight: 700, color: tc.text }}>
              📊 Adli Bilişim Genel İstatistik ve Kurumsal Raporlama Merkezi
            </div>
            <div style={{ fontSize: 12, color: tc.textSecondary }}>
              1–12. Ay Suç Unsuru Kümülatif Tablosu, 2013–{aylikYillar[0] || '2026'} Yıllar Arası Genel Tablo ve Dönemsel Karşılaştırma
            </div>
          </div>

          <Space wrap>
            {admin && (
              <Button
                danger
                icon={<SafetyCertificateOutlined />}
                onClick={() => setAdminModalOpen(true)}
              >
                Veri Yönetimi (Admin)
              </Button>
            )}
            <Button icon={<PlusOutlined />} onClick={() => setNewYearModalOpen(true)}>
              Yeni Yıl Ekle
            </Button>
            <Button icon={<UploadOutlined />} onClick={() => fileInputRef.current?.click()}>
              Excel&apos;den İçe Aktar
            </Button>
            <Button
              type="primary"
              icon={<DownloadOutlined />}
              loading={exporting}
              style={{ background: '#13c2c2', borderColor: '#13c2c2' }}
              onClick={handleExportExcel}
            >
              5 Sayfalı Kurumsal Excel İndir
            </Button>
          </Space>
        </div>
      </Card>

      <Card size="small">
        <Tabs
          activeKey={activeTab}
          onChange={(k) => {
            setActiveTab(k)
            setSearchParams({ sekme: k }, { replace: true })
          }}
          items={[
            {
              key: 'aylik',
              label: (
                <span>
                  <CalendarOutlined /> Aylık Suç Unsuru Tablosu (1–12. Ay)
                </span>
              ),
              children: (
                <div style={{ display: 'flex', flexDirection: 'column', gap: 12 }}>
                  {/* Yıl Seçimi ve Görünüm Modu */}
                  <div
                    style={{
                      display: 'flex',
                      flexWrap: 'wrap',
                      justifyContent: 'space-between',
                      alignItems: 'center',
                      gap: 10,
                    }}
                  >
                    <Space wrap>
                      <span style={{ fontWeight: 600 }}>İstatistik Yılı:</span>
                      <Select
                        value={seciliYil}
                        onChange={setSeciliYil}
                        style={{ width: 125 }}
                        options={aylikYillar.map((y) => ({ value: y, label: `${y} Yılı` }))}
                      />
                      <Radio.Group
                        value={gorunumModu}
                        onChange={(e) => setGorunumModu(e.target.value)}
                        optionType="button"
                        buttonStyle="solid"
                      >
                        <Radio.Button value="kumulatif">
                          Kümülatif Görünüm (Üstüne Eklenerek)
                        </Radio.Button>
                        <Radio.Button value="net">
                          Aylık Net Artış (Sadece O Ay)
                        </Radio.Button>
                      </Radio.Group>
                    </Space>

                    <Space wrap>
                      <Tooltip
                        title={`Yalnızca ${seciliYil} yılı haftalık dönemlerini mevcut aylık tabloyla karşılaştırır, uyuşmayanları gösterir ve onayınızla aktarır`}
                      >
                        <Button
                          type="primary"
                          icon={<SyncOutlined />}
                          style={{ background: '#13c2c2', borderColor: '#13c2c2' }}
                          onClick={handleSyncAllFromWeekly}
                        >
                          Haftalıktan Eşitle ({seciliYil})
                        </Button>
                      </Tooltip>
                      <Tooltip title="Haftalık İstatistikteki Yeni Gelen ve Biten Şahıs sayılarını toplayarak Gelen/Giden Fiziki Evrak satırlarını günceller">
                        <Button icon={<SyncOutlined />} onClick={handleSyncYearlyEvrakFromWeekly}>
                          Gelen/Giden Evrakı Eşitle
                        </Button>
                      </Tooltip>
                    </Space>
                  </div>

                  <Alert
                    type="info"
                    showIcon
                    message={
                      gorunumModu === 'kumulatif'
                        ? `${seciliYil} Yılı Resmi Kümülatif Görünüm: Her ay bir önceki ayın üstüne eklenerek gitmektedir (Ocak ayında yeni yıl sayacı sıfırdan başlar). Herhangi bir ayın sütun başlığına tıklayarak veri girebilir veya düzenleyebilirsiniz.`
                        : `${seciliYil} Yılı Aylık Net Artış Görünümü: Yalnızca ilgili ay içerisinde eklenen net materyal ve evrak sayılarını gösterir.`
                    }
                  />

                  {/* 1. Ay - 12. Ay Suç Unsuru Tablosu */}
                  <div style={{ overflowX: 'auto' }}>
                    <table style={{ width: '100%', borderCollapse: 'collapse', minWidth: 1080 }}>
                      <thead>
                        <tr>
                          <th style={{ ...headStyle, textAlign: 'left', minWidth: 255 }}>
                            {seciliYil} YILI SUÇ UNSURU
                          </th>
                          {Array.from({ length: 12 }, (_, idx) => {
                            const m = idx + 1
                            const isEntered = !!aktifYilAylik[String(m)]?.girildi
                            return (
                              <th
                                key={m}
                                style={{
                                  ...headStyle,
                                  cursor: 'pointer',
                                  background: isEntered ? '#0f4c5c' : '#334155',
                                }}
                                onClick={() => openEditMonthModal(m)}
                                title={`${m}. Ay (${AB_AY_ISIMLERI[idx]}) verisini girmek veya düzenlemek için tıklayın`}
                              >
                                <div>{m}. AY</div>
                                <div style={{ fontSize: 10, fontWeight: 400, opacity: 0.85 }}>
                                  {AB_AY_ISIMLERI[idx]} ✎
                                </div>
                              </th>
                            )
                          })}
                        </tr>
                      </thead>
                      <tbody>
                        {AB_SUC_UNSURU_SATIRLARI.map((rowDef) => (
                          <tr key={rowDef.key}>
                            <td style={{ ...cellStyle, fontWeight: 600 }}>{rowDef.label}</td>
                            {Array.from({ length: 12 }, (_, idx) => {
                              const m = idx + 1
                              const rec = activeSourceMap[String(m)]
                              const entered = !!aktifYilAylik[String(m)]?.girildi
                              const val = toNum((rec as any)?.[rowDef.key])
                              return (
                                <td
                                  key={m}
                                  style={{
                                    ...cellStyle,
                                    textAlign: 'center',
                                    color: !entered ? tc.textMuted : undefined,
                                    fontWeight: entered && val > 0 ? 600 : 400,
                                  }}
                                >
                                  {entered ? formatNumberTr(val) : '—'}
                                </td>
                              )
                            })}
                          </tr>
                        ))}

                        {/* TOPLAM Satırı */}
                        <tr>
                          <td style={totalStyle}>TOPLAM SUÇ UNSURU</td>
                          {Array.from({ length: 12 }, (_, idx) => {
                            const m = idx + 1
                            const rec = activeSourceMap[String(m)]
                            const entered = !!aktifYilAylik[String(m)]?.girildi
                            return (
                              <td key={m} style={{ ...totalStyle, textAlign: 'center', color: '#13c2c2' }}>
                                {entered ? formatNumberTr(calcAyToplamMateryal(rec)) : '—'}
                              </td>
                            )
                          })}
                        </tr>

                        {/* GELEN FİZİKİ EVRAK */}
                        <tr>
                          <td style={{ ...cellStyle, fontWeight: 700, color: '#1668dc' }}>
                            GELEN FİZİKİ EVRAK ({gorunumModu === 'kumulatif' ? 'Kümülatif' : 'Aylık'})
                          </td>
                          {Array.from({ length: 12 }, (_, idx) => {
                            const m = idx + 1
                            const rec = activeSourceMap[String(m)]
                            const val = toNum(rec?.gelen_evrak)
                            return (
                              <td key={m} style={{ ...cellStyle, textAlign: 'center', fontWeight: 600 }}>
                                {val > 0 ? formatNumberTr(val) : '—'}
                              </td>
                            )
                          })}
                        </tr>

                        {/* GİDEN FİZİKİ EVRAK */}
                        <tr>
                          <td style={{ ...cellStyle, fontWeight: 700, color: '#52c41a' }}>
                            GİDEN FİZİKİ EVRAK ({gorunumModu === 'kumulatif' ? 'Kümülatif' : 'Aylık'})
                          </td>
                          {Array.from({ length: 12 }, (_, idx) => {
                            const m = idx + 1
                            const rec = activeSourceMap[String(m)]
                            const val = toNum(rec?.giden_evrak)
                            return (
                              <td key={m} style={{ ...cellStyle, textAlign: 'center', fontWeight: 600 }}>
                                {val > 0 ? formatNumberTr(val) : '—'}
                              </td>
                            )
                          })}
                        </tr>
                      </tbody>
                    </table>
                  </div>
                </div>
              ),
            },
            {
              key: 'yillik',
              label: (
                <span>
                  <BarChartOutlined /> Yıllar Arası Genel Tablo (2013–{tumYillarSirali[tumYillarSirali.length - 1] || '2026'})
                </span>
              ),
              children: (
                <div style={{ display: 'flex', flexDirection: 'column', gap: 16 }}>
                  <Alert
                    type="info"
                    showIcon
                    message="Yıllar Arası Genel İstatistik Tablosu (2013 – Günümüz)"
                    description="Aylık kümülatif tabloda veri girildikçe ilgili yılın sütunu otomatik güncellenir. Başkanlığa / Bölgeye Gönderilen sayısını veya geçmiş yıl verilerini düzenlemek için ilgili yıl başlığına tıklayabilirsiniz."
                  />

                  <div style={{ overflowX: 'auto' }}>
                    <table style={{ width: '100%', borderCollapse: 'collapse', minWidth: 1150 }}>
                      <thead>
                        <tr>
                          <th style={{ ...headStyle, textAlign: 'left', minWidth: 250 }}>
                            SUÇ UNSURU
                          </th>
                          {tumYillarSirali.map((y) => (
                            <th
                              key={y}
                              style={{ ...headStyle, cursor: 'pointer' }}
                              onClick={() => openEditYearModal(y)}
                              title={`${y} yılı kaydını veya Başkanlığa Gönderilen sayısını düzenle`}
                            >
                              {y} ✎
                            </th>
                          ))}
                          <th style={{ ...headStyle, background: '#1e3a5f' }}>GENEL TOPLAM</th>
                        </tr>
                      </thead>
                      <tbody>
                        {AB_SUC_UNSURU_SATIRLARI.map((rowDef) => {
                          let rowSum = 0
                          return (
                            <tr key={rowDef.key}>
                              <td style={{ ...cellStyle, fontWeight: 600 }}>{rowDef.label}</td>
                              {tumYillarSirali.map((y) => {
                                const v = toNum((yillikTablo[y] as any)?.[rowDef.key])
                                rowSum += v
                                return (
                                  <td key={y} style={{ ...cellStyle, textAlign: 'center' }}>
                                    {formatNumberTr(v)}
                                  </td>
                                )
                              })}
                              <td style={{ ...totalStyle, textAlign: 'center' }}>
                                {formatNumberTr(rowSum)}
                              </td>
                            </tr>
                          )
                        })}

                        {/* Yıllar Arası TOPLAM */}
                        <tr>
                          <td style={totalStyle}>TOPLAM İNCELENEN SUÇ UNSURU</td>
                          {(() => {
                            let grand = 0
                            const cells = tumYillarSirali.map((y) => {
                              const v = toNum(yillikTablo[y]?.toplam)
                              grand += v
                              return (
                                <td key={y} style={{ ...totalStyle, textAlign: 'center', color: '#13c2c2' }}>
                                  {formatNumberTr(v)}
                                </td>
                              )
                            })
                            return (
                              <>
                                {cells}
                                <td style={{ ...totalStyle, textAlign: 'center', fontSize: 13.5, color: '#13c2c2' }}>
                                  {formatNumberTr(grand)}
                                </td>
                              </>
                            )
                          })()}
                        </tr>

                        {/* BAŞKANLIĞA / BÖLGEYE GÖNDERİLEN */}
                        <tr>
                          <td style={{ ...cellStyle, fontWeight: 700, color: '#eb2f96' }}>
                            BAŞKANLIĞA / BÖLGEYE GÖNDERİLEN
                          </td>
                          {(() => {
                            let bSum = 0
                            const cells = tumYillarSirali.map((y) => {
                              const bv = yillikTablo[y]?.baskanliga_gonderilen
                              if (bv !== null && bv !== undefined) bSum += toNum(bv)
                              return (
                                <td key={y} style={{ ...cellStyle, textAlign: 'center', fontWeight: 600 }}>
                                  {bv !== null && bv !== undefined ? formatNumberTr(bv) : '—'}
                                </td>
                              )
                            })
                            return (
                              <>
                                {cells}
                                <td style={{ ...cellStyle, textAlign: 'center', fontWeight: 700, color: '#eb2f96' }}>
                                  {formatNumberTr(bSum)}
                                </td>
                              </>
                            )
                          })()}
                        </tr>
                      </tbody>
                    </table>
                  </div>

                  <Card size="small" title="Yıllara Göre Suç Unsuru Grupları Yığılmalı Grafik">
                    <ReactECharts option={yillikChartOption} style={{ height: 310 }} />
                  </Card>
                </div>
              ),
            },
            {
              key: 'analiz',
              label: (
                <span>
                  <FilterOutlined /> İki Tarih Arası Dönem &amp; Birim Analizi
                </span>
              ),
              children: (
                <div style={{ display: 'flex', flexDirection: 'column', gap: 14 }}>
                  <div style={{ display: 'flex', flexWrap: 'wrap', alignItems: 'center', gap: 10 }}>
                    <span style={{ fontWeight: 600 }}>Analiz Tarih Aralığı:</span>
                    <RangePicker
                      allowClear={false}
                      format="DD.MM.YYYY"
                      value={analizRange}
                      onChange={(vals) => {
                        if (vals && vals[0] && vals[1]) setAnalizRange([vals[0], vals[1]])
                      }}
                    />
                    <Space size={6}>
                      <Button
                        size="small"
                        onClick={() => setAnalizRange([dayjs('2026-01-01'), dayjs('2026-11-26')])}
                      >
                        2026 Yılı (11 Ay)
                      </Button>
                      <Button
                        size="small"
                        onClick={() => setAnalizRange([dayjs('2025-01-01'), dayjs('2025-12-31')])}
                      >
                        2025 Tam Yıl
                      </Button>
                      <Button
                        size="small"
                        onClick={() => setAnalizRange([dayjs().subtract(30, 'day'), dayjs()])}
                      >
                        Son 30 Gün
                      </Button>
                    </Space>
                  </div>

                  {/* Özet Karşılaştırma Kartları */}
                  <Row gutter={[12, 12]}>
                    <Col xs={24} sm={12} md={6}>
                      <Card size="small">
                        <Statistic
                          title="Dönem İçi Gelen Evrak (Yeni Şahıs)"
                          value={donemAnalizSonucu.cur.gelenSahis}
                          valueStyle={{ color: '#1668dc', fontWeight: 700 }}
                        />
                        <div style={{ fontSize: 11, color: tc.textSecondary, marginTop: 4 }}>
                          Geçen Yıl Aynı Dönem: <b>{donemAnalizSonucu.prev.gelenSahis}</b>
                        </div>
                      </Card>
                    </Col>
                    <Col xs={24} sm={12} md={6}>
                      <Card size="small">
                        <Statistic
                          title="Dönem İçi Giden Evrak (Biten Şahıs)"
                          value={donemAnalizSonucu.cur.bitenSahis}
                          valueStyle={{ color: '#52c41a', fontWeight: 700 }}
                        />
                        <div style={{ fontSize: 11, color: tc.textSecondary, marginTop: 4 }}>
                          Geçen Yıl Aynı Dönem: <b>{donemAnalizSonucu.prev.bitenSahis}</b>
                        </div>
                      </Card>
                    </Col>
                    <Col xs={24} sm={12} md={6}>
                      <Card size="small">
                        <Statistic
                          title="Dönem İçi İncelenen (Biten) Materyal"
                          value={donemAnalizSonucu.cur.bitenMateryal}
                          formatter={(v) => formatNumberTr(Number(v))}
                          valueStyle={{ color: '#13c2c2', fontWeight: 700 }}
                        />
                        <div style={{ fontSize: 11, color: tc.textSecondary, marginTop: 4 }}>
                          Geçen Yıl Aynı Dönem: <b>{formatNumberTr(donemAnalizSonucu.prev.bitenMateryal)}</b>
                        </div>
                      </Card>
                    </Col>
                    <Col xs={24} sm={12} md={6}>
                      <Card size="small">
                        <Statistic
                          title="Dönem İçi Yeni Gelen Materyal"
                          value={donemAnalizSonucu.cur.yeniMateryal}
                          formatter={(v) => formatNumberTr(Number(v))}
                          valueStyle={{ color: '#fa8c16', fontWeight: 700 }}
                        />
                        <div style={{ fontSize: 11, color: tc.textSecondary, marginTop: 4 }}>
                          Kapsanan Haftalık Dönem: <b>{donemAnalizSonucu.cur.haftaSayisi}</b> hafta
                        </div>
                      </Card>
                    </Col>
                  </Row>

                  <Row gutter={[16, 16]}>
                    <Col xs={24} lg={12}>
                      <Card
                        size="small"
                        title={`Dönem İçi İncelenen Materyal Kırılımı (Karşılaştırma: ${donemAnalizSonucu.prevLabel})`}
                      >
                        <Table
                          size="small"
                          bordered
                          pagination={false}
                          rowKey="kategori"
                          dataSource={[
                            { kategori: 'Cep Telefonu', buDonem: donemAnalizSonucu.cur.cepTelefonu, gecenYil: donemAnalizSonucu.prev.cepTelefonu },
                            { kategori: 'SİM Kart', buDonem: donemAnalizSonucu.cur.simKart, gecenYil: donemAnalizSonucu.prev.simKart },
                            { kategori: 'Hafıza Kartı (Mobil)', buDonem: donemAnalizSonucu.cur.mobilHafiza, gecenYil: donemAnalizSonucu.prev.mobilHafiza },
                            { kategori: 'Tablet', buDonem: donemAnalizSonucu.cur.tablet, gecenYil: donemAnalizSonucu.prev.tablet },
                            { kategori: 'Bilgisayar ve Harddisk', buDonem: donemAnalizSonucu.cur.pcHdd, gecenYil: donemAnalizSonucu.prev.pcHdd },
                            { kategori: 'Flash Bellek', buDonem: donemAnalizSonucu.cur.flashDisk, gecenYil: donemAnalizSonucu.prev.flashDisk },
                            { kategori: 'Hafıza Kartı (Veri)', buDonem: donemAnalizSonucu.cur.veriHafiza, gecenYil: donemAnalizSonucu.prev.veriHafiza },
                            { kategori: 'DVD, CD, Kamera, DVR vb.', buDonem: donemAnalizSonucu.cur.digerVeri, gecenYil: donemAnalizSonucu.prev.digerVeri },
                          ]}
                          columns={[
                            { title: 'Materyal Kategorisi', dataIndex: 'kategori' },
                            {
                              title: 'Seçili Dönem',
                              dataIndex: 'buDonem',
                              align: 'center',
                              render: (v: number) => <b>{formatNumberTr(v)}</b>,
                            },
                            {
                              title: 'Geçen Yıl Aynı Dönem',
                              dataIndex: 'gecenYil',
                              align: 'center',
                              render: (v: number) => formatNumberTr(v),
                            },
                            {
                              title: 'Fark',
                              key: 'fark',
                              align: 'center',
                              render: (_: any, r: any) => {
                                const diff = r.buDonem - r.gecenYil
                                if (diff === 0) return <Tag>0</Tag>
                                return (
                                  <Tag color={diff > 0 ? 'green' : 'volcano'}>
                                    {diff > 0 ? `+${diff}` : diff}
                                  </Tag>
                                )
                              },
                            },
                          ]}
                        />
                      </Card>
                    </Col>

                    <Col xs={24} lg={12}>
                      <Card size="small" title="Dosya Defterine Göre Talep Eden Birim Dağılımı">
                        <Table
                          size="small"
                          bordered
                          rowKey="birim"
                          pagination={{ pageSize: 8 }}
                          dataSource={donemAnalizSonucu.birimList}
                          columns={[
                            { title: 'Talep Eden Birim', dataIndex: 'birim', render: (v: string) => <b>{v}</b> },
                            { title: 'Dosya Adedi', dataIndex: 'dosya', align: 'center' },
                            { title: 'Tamamlanan', dataIndex: 'biten', align: 'center' },
                            {
                              title: 'Toplam Materyal',
                              dataIndex: 'materyal',
                              align: 'center',
                              render: (v: number) => <Tag color="cyan">{v}</Tag>,
                            },
                          ]}
                        />
                      </Card>
                    </Col>
                  </Row>
                </div>
              ),
            },
          ]}
        />
      </Card>

      {/* ── MODAL 1: Aylık Suç Unsuru Giriş / Düzenleme ── */}
      <Modal
        title={`${seciliYil} Yılı — ${editingMonthNum}. Ay (${AB_AY_ISIMLERI[editingMonthNum - 1]}) Suç Unsuru Verisi`}
        open={monthModalOpen}
        onCancel={() => setMonthModalOpen(false)}
        onOk={handleSaveMonth}
        okText="Kaydet ve Yıllık Tabloyu Eşitle"
        cancelText="İptal"
        width={720}
        destroyOnClose
      >
        <div style={{ display: 'flex', flexWrap: 'wrap', justifyContent: 'space-between', gap: 8, marginBottom: 12 }}>
          <Radio.Group
            value={monthEntryMode}
            onChange={(e) => handleMonthModeChange(e.target.value)}
            optionType="button"
            buttonStyle="solid"
            size="small"
          >
            <Radio.Button value="ustune_ekle">
              Sadece Bu Ayın Sayısını Gir (Önceki Ayın Üstüne Ekler)
            </Radio.Button>
            <Radio.Button value="kumulatif">
              Kümülatif Toplamı Doğrudan Düzenle
            </Radio.Button>
          </Radio.Group>

          <Button size="small" icon={<ImportOutlined />} onClick={handlePullMonthFromWeekly}>
            Haftalık Kayıtlardan Hesapla
          </Button>
        </div>

        <Form form={monthForm} layout="vertical" size="small">
          <Row gutter={12}>
            {AB_SUC_UNSURU_SATIRLARI.map((rowDef) => (
              <Col xs={12} sm={12} key={rowDef.key}>
                <Form.Item name={rowDef.key} label={rowDef.label}>
                  <InputNumber min={0} style={{ width: '100%' }} />
                </Form.Item>
              </Col>
            ))}
          </Row>
          <Divider style={{ margin: '6px 0 10px' }} />
          <Row gutter={12}>
            <Col span={12}>
              <Form.Item name="gelen_evrak" label="Gelen Fiziki Evrak (Şahıs)">
                <InputNumber min={0} style={{ width: '100%' }} />
              </Form.Item>
            </Col>
            <Col span={12}>
              <Form.Item name="giden_evrak" label="Giden Fiziki Evrak (Şahıs)">
                <InputNumber min={0} style={{ width: '100%' }} />
              </Form.Item>
            </Col>
          </Row>
        </Form>
      </Modal>

      {/* ── MODAL 2: Yıllar Arası Tablo Yıl / Başkanlığa Gönderilen Düzenleme ── */}
      <Modal
        title={`${editingYearKey} Yılı Genel İstatistik ve Başkanlığa Gönderilen Düzenle`}
        open={yearEditModalOpen}
        onCancel={() => setYearEditModalOpen(false)}
        onOk={handleSaveYearRecord}
        okText="Kaydet"
        cancelText="İptal"
        width={680}
        destroyOnClose
      >
        <Form form={yearEditForm} layout="vertical" size="small">
          <Row gutter={12}>
            {AB_SUC_UNSURU_SATIRLARI.map((rowDef) => (
              <Col xs={12} sm={12} key={rowDef.key}>
                <Form.Item name={rowDef.key} label={rowDef.label}>
                  <InputNumber min={0} style={{ width: '100%' }} />
                </Form.Item>
              </Col>
            ))}
            <Col span={24}>
              <Divider style={{ margin: '4px 0 10px' }} />
              <Form.Item
                name="baskanliga_gonderilen"
                label="BAŞKANLIĞA / BÖLGEYE GÖNDERİLEN DOSYA-MATERYAL SAYISI"
              >
                <InputNumber min={0} style={{ width: '100%' }} placeholder="Örn: 132" />
              </Form.Item>
            </Col>
          </Row>
        </Form>
      </Modal>

      {/* ── MODAL 3: Yeni İstatistik Yılı Oluştur ── */}
      <Modal
        title="Yeni İstatistik Yılı Ekle"
        open={newYearModalOpen}
        onCancel={() => setNewYearModalOpen(false)}
        onOk={handleCreateNewYear}
        okText="Yılı Oluştur"
        cancelText="İptal"
        width={400}
      >
        <div style={{ marginBottom: 10, fontSize: 13 }}>
          Yeni yıl için Ocak (1. Ay) itibarıyla sıfırdan başlayan 12 aylık kümülatif tablo ve Yıllar Arası Tablo sütunu oluşturulur:
        </div>
        <InputNumber
          min={2013}
          max={2100}
          value={newYearVal}
          onChange={(v) => setNewYearVal(Number(v) || new Date().getFullYear() + 1)}
          style={{ width: '100%' }}
        />
      </Modal>

      {/* ── MODAL 4: 2 Adımlı Excel Sayfa Eşleştirme & Karşılaştırmalı Diff Aktarımı ── */}
      <ABExcelImportDiffModal
        open={importModalOpen}
        inspection={importInspection}
        existingDosyalar={dosyalar}
        existingHaftaliklar={haftaliklar}
        existingAylik={aylikTablolar}
        existingYillik={yillikTablo}
        onClose={() => {
          setImportModalOpen(false)
          setImportInspection(null)
        }}
        onApply={handleApplyDiffImport}
      />
      {/* ── MODAL 5: Seçili Yıl Haftalıktan Aylık Karşılaştırma & Onaylı Eşitleme ── */}
      <ABHaftalikSyncModal
        open={syncModalOpen}
        yil={seciliYil}
        weekCountInYear={syncWeekCount}
        existingYearData={aktifYilAylik}
        computedYearData={syncComputedYear}
        onClose={() => setSyncModalOpen(false)}
        onConfirm={handleConfirmWeeklySync}
      />

      {admin && (
        <ABAdminDataModal
          open={adminModalOpen}
          defaultTab="aylik"
          onClose={() => setAdminModalOpen(false)}
          onDataChanged={() => refreshData(true)}
        />
      )}
    </div>
  )
}
