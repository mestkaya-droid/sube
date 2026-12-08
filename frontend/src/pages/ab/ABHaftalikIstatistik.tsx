import React, { useCallback, useEffect, useMemo, useState } from 'react'
import {
  Card,
  Row,
  Col,
  Button,
  Space,
  Select,
  Input,
  Tag,
  Table,
  Modal,
  Form,
  InputNumber,
  DatePicker,
  Checkbox,
  Divider,
  Alert,
  Popconfirm,
  Tooltip,
  Spin,
  Empty,
  Collapse,
  Segmented,
  message,
} from 'antd'
import {
  PlusOutlined,
  LeftOutlined,
  RightOutlined,
  EditOutlined,
  DeleteOutlined,
  SyncOutlined,
  DownloadOutlined,
  SearchOutlined,
  ImportOutlined,
  CheckCircleOutlined,
  ScanOutlined,
  ControlOutlined,
  SafetyCertificateOutlined,
} from '@ant-design/icons'
import axios from 'axios'
import dayjs from 'dayjs'
import { isUserAdmin, useAuthStore } from '../../store'
import ABAdminDataModal from './ABAdminDataModal'
import { setCachedData } from '../../utils/dataCache'
import { useThemeColors } from '../../utils/themeColors'
import ABStatOCRScanner from './ABStatOCRScanner'
import type { ParsedABStatOCR } from './abStatOcrParser'
import ABHaftalikOCRScanner from './ABHaftalikOCRScanner'
import { ABHaftalikOcrResult, ocrResultToHareket } from './abHaftalikOcrParser'
import {
  ABAylikTablolar,
  ABDosyaKaydi,
  ABHaftalikBoyutGb,
  ABHaftalikDonem,
  ABHaftalikHareket,
  ABYillikTablo,
  AB_AY_ISIMLERI,
  AB_COLL_HAFTALIK,
  appendABSystemLog,
  calcAyToplamMateryal,
  calcHareketBitenMateryal,
  calcHareketYeniMateryal,
  calcIncelenenToplamGb,
  computeHaftalikBalances,
  createEmptyAyVerisi,
  createEmptyBoyutGb,
  createEmptyHareket,
  createEmptyYilAylikTablo,
  ensureMonthlyABExcelBackup,
  exportABKurumsalExcel,
  formatNumberTr,
  loadABAllData,
  parseTrDateMs,
  saveABAylikAndYillik,
  sortAndCascadeHaftalik,
  syncAylikAndYillikFromHaftalik,
  syncYillikFromAylikYear,
  toNum,
} from './abTypesAndHelpers'

export default function ABHaftalikIstatistik() {
  const tc = useThemeColors()
  const user = useAuthStore((s) => s.user)
  const admin = isUserAdmin(user)
  const aktifKullanici = user?.full_name || user?.username || 'Personel'
  const [adminModalOpen, setAdminModalOpen] = useState(false)

  const [loading, setLoading] = useState(true)
  const [saving, setSaving] = useState(false)
  const [dosyalar, setDosyalar] = useState<ABDosyaKaydi[]>([])
  const [haftaliklar, setHaftaliklar] = useState<ABHaftalikDonem[]>([])
  const [aylikTablolar, setAylikTablolar] = useState<ABAylikTablolar>({})
  const [yillikTablo, setYillikTablo] = useState<ABYillikTablo>({})

  // Filtreler & Seçili Dönem
  const [yilFilter, setYilFilter] = useState<string>('TUMU')
  const [ayFilter, setAyFilter] = useState<string>('TUMU')
  const [dateRange, setDateRange] = useState<[dayjs.Dayjs | null, dayjs.Dayjs | null] | null>(null)
  const [gorunumModu, setGorunumModu] = useState<'haftalik' | 'aylik' | 'tarih_araligi'>('haftalik')
  const [searchText, setSearchText] = useState<string>('')
  const [selectedPeriodId, setSelectedPeriodId] = useState<string>('')

  // Yeni Hafta / Düzenle Modal
  const [modalOpen, setModalOpen] = useState(false)
  const [ocrOpen, setOcrOpen] = useState(false)
  const [ocrMode, setOcrMode] = useState<'tablo' | 'polnet'>('tablo')
  const [editingPeriod, setEditingPeriod] = useState<ABHaftalikDonem | null>(null)
  const [form] = Form.useForm()

  // Bekleyen Bakiye Kalibrasyon Modalı
  const [calibrateOpen, setCalibrateOpen] = useState(false)
  const [calibrating, setCalibrating] = useState(false)
  const [calibrateForm] = Form.useForm()

  const refreshAll = useCallback(async (force = false) => {
    setLoading(true)
    try {
      const res = await loadABAllData(force)
      setDosyalar(res.dosyalar)
      setHaftaliklar(res.haftaliklar)
      setAylikTablolar(res.aylikTablolar)
      setYillikTablo(res.yillikTablo)
      if (res.haftaliklar.length > 0) {
        setSelectedPeriodId((prev) =>
          prev && res.haftaliklar.some((w) => w.id === prev) ? prev : res.haftaliklar[0].id
        )
      }
      void ensureMonthlyABExcelBackup({
        dosyalar: res.dosyalar,
        haftaliklar: res.haftaliklar,
        aylikTablolar: res.aylikTablolar,
        yillikTablo: res.yillikTablo,
      })
    } finally {
      setLoading(false)
    }
  }, [])

  useEffect(() => {
    refreshAll()
  }, [refreshAll])

  const availableYears = useMemo(() => {
    const s = new Set<number>()
    haftaliklar.forEach((w) => {
      if (w.yil) s.add(Number(w.yil))
    })
    return Array.from(s).sort((a, b) => b - a)
  }, [haftaliklar])

  const weekMatchesDateRange = useCallback(
    (w: ABHaftalikDonem, range: [dayjs.Dayjs | null, dayjs.Dayjs | null] | null) => {
      if (!range || !range[0] || !range[1]) return true
      const rStart = range[0].startOf('day').valueOf()
      const rEnd = range[1].endOf('day').valueOf()
      const wStart = parseTrDateMs(w.baslangic_tarihi)
      const wEnd = parseTrDateMs(w.bitis_tarihi) || wStart
      if (!wEnd) return false
      if (range[0].isSame(range[1], 'day')) {
        return wStart <= rStart && wEnd >= rStart
      }
      return wEnd > rStart && wEnd <= rEnd
    },
    []
  )

  const filteredWeeks = useMemo(() => {
    const q = searchText.trim().toLocaleLowerCase('tr-TR')
    return haftaliklar.filter((w) => {
      if (yilFilter !== 'TUMU' && String(w.yil) !== yilFilter) return false
      if (ayFilter !== 'TUMU' && String(w.ay) !== ayFilter) return false
      if (dateRange && dateRange[0] && dateRange[1] && !weekMatchesDateRange(w, dateRange)) {
        return false
      }
      if (q) {
        const hay = `${w.donem_etiketi} ${w.not || ''}`.toLocaleLowerCase('tr-TR')
        if (!hay.includes(q)) return false
      }
      return true
    })
  }, [haftaliklar, yilFilter, ayFilter, dateRange, weekMatchesDateRange, searchText])

  const activePeriod = useMemo(() => {
    return (
      filteredWeeks.find((w) => w.id === selectedPeriodId) ||
      haftaliklar.find((w) => w.id === selectedPeriodId) ||
      filteredWeeks[0] ||
      haftaliklar[0] ||
      null
    )
  }, [filteredWeeks, haftaliklar, selectedPeriodId])

  const activeIdxInFiltered = useMemo(() => {
    if (!activePeriod) return -1
    return filteredWeeks.findIndex((w) => w.id === activePeriod.id)
  }, [filteredWeeks, activePeriod])

  // Kronolojik sıralı liste (önceki haftayı bulmak için)
  const chronoWeeks = useMemo(() => {
    return [...haftaliklar].sort((a, b) => {
      const da = parseTrDateMs(a.bitis_tarihi) || a.sira_no
      const db = parseTrDateMs(b.bitis_tarihi) || b.sira_no
      return da - db
    })
  }, [haftaliklar])

  const latestChronoPeriod = useMemo(
    () => (chronoWeeks.length > 0 ? chronoWeeks[chronoWeeks.length - 1] : null),
    [chronoWeeks]
  )

  const availableMonths = useMemo(() => {
    const seen = new Set<string>()
    const list: { yil: number; ay: number }[] = []
    chronoWeeks.forEach((w) => {
      const y = Number(w.yil)
      const m = Number(w.ay)
      if (!y || !m) return
      const key = `${y}-${m}`
      if (!seen.has(key)) {
        seen.add(key)
        list.push({ yil: y, ay: m })
      }
    })
    return list
  }, [chronoWeeks])

  const buildAggregatedPeriod = useCallback(
    (weeks: ABHaftalikDonem[], id: string, noteText: string, customLabel?: string): ABHaftalikDonem => {
      const firstW = weeks[0]
      const lastW = weeks[weeks.length - 1]
      const sumHareket = createEmptyHareket()
      let hasBoyut = false
      const sumBoyut = createEmptyBoyutGb()
      let sumTamamlanan = 0

      weeks.forEach((w) => {
        const h = w.hareket || createEmptyHareket()
        ;(Object.keys(sumHareket) as (keyof ABHaftalikHareket)[]).forEach((k) => {
          sumHareket[k] += toNum(h[k])
        })
        sumTamamlanan += w.alt_ozet?.islemi_tamamlanan ?? calcHareketBitenMateryal(h)
        if (w.boyut_gb) {
          hasBoyut = true
          sumBoyut.toplam_incelenen_gb += toNum(w.boyut_gb.toplam_incelenen_gb)
          sumBoyut.yeni_gelen_gb += toNum(w.boyut_gb.yeni_gelen_gb)
          sumBoyut.imaj_mobil_gb += toNum(w.boyut_gb.imaj_mobil_gb)
          sumBoyut.imaj_hdd_diger_gb += toNum(w.boyut_gb.imaj_hdd_diger_gb)
        }
      })

      return {
        ...lastW,
        id,
        baslangic_tarihi: firstW.baslangic_tarihi,
        bitis_tarihi: lastW.bitis_tarihi,
        donem_etiketi:
          customLabel ||
          (weeks.length === 1
            ? firstW.donem_etiketi
            : `${firstW.baslangic_tarihi} - ${lastW.bitis_tarihi}`),
        not: noteText,
        hareket: sumHareket,
        alt_ozet: {
          islemi_tamamlanan: sumTamamlanan,
          imaji_alinan: lastW.alt_ozet?.imaji_alinan ?? null,
          imaji_alinmayan: lastW.alt_ozet?.imaji_alinmayan ?? null,
        },
        ...(hasBoyut ? { boyut_gb: sumBoyut } : {}),
      }
    },
    []
  )

  const monthlySummary = useMemo(() => {
    if (gorunumModu !== 'aylik' || ayFilter === 'TUMU') return null
    const targetAy = Number(ayFilter)
    const targetYil =
      yilFilter !== 'TUMU'
        ? Number(yilFilter)
        : Number(activePeriod?.yil || filteredWeeks[0]?.yil || availableYears[0] || 0)
    if (!targetYil || !targetAy) return null

    const monthWeeks = chronoWeeks.filter(
      (w) => Number(w.yil) === targetYil && Number(w.ay) === targetAy
    )
    if (monthWeeks.length === 0) return null

    const ayAdi = AB_AY_ISIMLERI[targetAy - 1] || `${targetAy}. Ay`
    const period = buildAggregatedPeriod(
      monthWeeks,
      `monthly_${targetYil}_${targetAy}`,
      `${ayAdi} ${targetYil} (${monthWeeks.length} Haftalık Toplam)`
    )

    return {
      period,
      weekCount: monthWeeks.length,
      yil: targetYil,
      ay: targetAy,
    }
  }, [gorunumModu, ayFilter, yilFilter, activePeriod, filteredWeeks, availableYears, chronoWeeks, buildAggregatedPeriod])

  const rangeSummary = useMemo(() => {
    if (gorunumModu !== 'tarih_araligi' || !dateRange || !dateRange[0] || !dateRange[1]) return null
    const rangeWeeks = chronoWeeks.filter((w) => weekMatchesDateRange(w, dateRange))
    if (rangeWeeks.length === 0) return null
    const rStartStr = dateRange[0].format('DD.MM.YYYY')
    const rEndStr = dateRange[1].format('DD.MM.YYYY')
    const period = buildAggregatedPeriod(
      rangeWeeks,
      `range_${rStartStr}_${rEndStr}`,
      `Seçili Tarih Aralığı (${rangeWeeks.length} Haftalık Toplam)`
    )
    return {
      period,
      weekCount: rangeWeeks.length,
      rStartStr,
      rEndStr,
    }
  }, [gorunumModu, dateRange, chronoWeeks, weekMatchesDateRange, buildAggregatedPeriod])

  const isMonthlyView = Boolean(gorunumModu === 'aylik' && monthlySummary)
  const isRangeView = Boolean(gorunumModu === 'tarih_araligi' && rangeSummary)
  const isAggregatedView = isMonthlyView || isRangeView
  const displayPeriod = isRangeView && rangeSummary
    ? rangeSummary.period
    : isMonthlyView && monthlySummary
      ? monthlySummary.period
      : activePeriod
  const activeMonthIdx = useMemo(() => {
    if (!monthlySummary) return -1
    return availableMonths.findIndex(
      (m) => m.yil === monthlySummary.yil && m.ay === monthlySummary.ay
    )
  }, [availableMonths, monthlySummary])

  const hasNegativeLatestBekleyen = useMemo(() => {
    if (!latestChronoPeriod) return false
    const mb = latestChronoPeriod.mobil?.bekleyen
    const vb = latestChronoPeriod.veri?.bekleyen
    return (
      toNum(latestChronoPeriod.genel_toplam?.bekleyen_sahis) < 0 ||
      toNum(latestChronoPeriod.genel_toplam?.bekleyen_materyal) < 0 ||
      toNum(mb?.cep_telefonu) < 0 ||
      toNum(mb?.sim_kart) < 0 ||
      toNum(mb?.mobil_hafiza_karti) < 0 ||
      toNum(mb?.tablet) < 0 ||
      toNum(vb?.pc_hdd) < 0 ||
      toNum(vb?.flash_disk) < 0 ||
      toNum(vb?.veri_hafiza_karti) < 0 ||
      toNum(vb?.diger_veri) < 0
    )
  }, [latestChronoPeriod])

  const calibrateWatched = Form.useWatch([], calibrateForm)

  const openCalibrateModal = () => {
    if (!latestChronoPeriod) return
    calibrateForm.setFieldsValue({
      bekleyen_sahis: toNum(latestChronoPeriod.genel_toplam?.bekleyen_sahis),
      cep_telefonu: toNum(latestChronoPeriod.mobil?.bekleyen?.cep_telefonu),
      sim_kart: toNum(latestChronoPeriod.mobil?.bekleyen?.sim_kart),
      mobil_hafiza_karti: toNum(latestChronoPeriod.mobil?.bekleyen?.mobil_hafiza_karti),
      tablet: toNum(latestChronoPeriod.mobil?.bekleyen?.tablet),
      pc_hdd: toNum(latestChronoPeriod.veri?.bekleyen?.pc_hdd),
      flash_disk: toNum(latestChronoPeriod.veri?.bekleyen?.flash_disk),
      veri_hafiza_karti: toNum(latestChronoPeriod.veri?.bekleyen?.veri_hafiza_karti),
      diger_veri: toNum(latestChronoPeriod.veri?.bekleyen?.diger_veri),
    })
    setCalibrateOpen(true)
  }

  const handleCalibrateFixNegatives = () => {
    const cur = calibrateForm.getFieldsValue()
    const next: Record<string, number> = {}
    Object.keys(cur).forEach((k) => {
      next[k] = Math.max(0, toNum(cur[k]))
    })
    calibrateForm.setFieldsValue(next)
  }

  const handleCalibrateZeroAll = () => {
    calibrateForm.setFieldsValue({
      bekleyen_sahis: 0,
      cep_telefonu: 0,
      sim_kart: 0,
      mobil_hafiza_karti: 0,
      tablet: 0,
      pc_hdd: 0,
      flash_disk: 0,
      veri_hafiza_karti: 0,
      diger_veri: 0,
    })
  }

  const handleSaveCalibration = async () => {
    if (!chronoWeeks.length || !latestChronoPeriod) return
    setCalibrating(true)
    try {
      const vals = await calibrateForm.validateFields()
      const oldest = chronoWeeks[0]
      const latest = latestChronoPeriod

      const dSahis = toNum(vals.bekleyen_sahis) - toNum(latest.genel_toplam?.bekleyen_sahis)
      const dCep = toNum(vals.cep_telefonu) - toNum(latest.mobil?.bekleyen?.cep_telefonu)
      const dSim = toNum(vals.sim_kart) - toNum(latest.mobil?.bekleyen?.sim_kart)
      const dMhaf = toNum(vals.mobil_hafiza_karti) - toNum(latest.mobil?.bekleyen?.mobil_hafiza_karti)
      const dTab = toNum(vals.tablet) - toNum(latest.mobil?.bekleyen?.tablet)
      const dPc = toNum(vals.pc_hdd) - toNum(latest.veri?.bekleyen?.pc_hdd)
      const dFl = toNum(vals.flash_disk) - toNum(latest.veri?.bekleyen?.flash_disk)
      const dVhaf = toNum(vals.veri_hafiza_karti) - toNum(latest.veri?.bekleyen?.veri_hafiza_karti)
      const dDig = toNum(vals.diger_veri) - toNum(latest.veri?.bekleyen?.diger_veri)

      const curAcilis = oldest.acilis_bakiyesi
      const mBiten = {
        cep_telefonu: toNum(curAcilis?.mobil?.biten?.cep_telefonu),
        sim_kart: toNum(curAcilis?.mobil?.biten?.sim_kart),
        mobil_hafiza_karti: toNum(curAcilis?.mobil?.biten?.mobil_hafiza_karti),
        tablet: toNum(curAcilis?.mobil?.biten?.tablet),
        toplam: 0,
      }
      mBiten.toplam = mBiten.cep_telefonu + mBiten.sim_kart + mBiten.mobil_hafiza_karti + mBiten.tablet

      const mBek = {
        cep_telefonu: toNum(curAcilis?.mobil?.bekleyen?.cep_telefonu) + dCep,
        sim_kart: toNum(curAcilis?.mobil?.bekleyen?.sim_kart) + dSim,
        mobil_hafiza_karti: toNum(curAcilis?.mobil?.bekleyen?.mobil_hafiza_karti) + dMhaf,
        tablet: toNum(curAcilis?.mobil?.bekleyen?.tablet) + dTab,
        toplam: 0,
      }
      mBek.toplam = mBek.cep_telefonu + mBek.sim_kart + mBek.mobil_hafiza_karti + mBek.tablet

      const vBiten = {
        pc_hdd: toNum(curAcilis?.veri?.biten?.pc_hdd),
        flash_disk: toNum(curAcilis?.veri?.biten?.flash_disk),
        veri_hafiza_karti: toNum(curAcilis?.veri?.biten?.veri_hafiza_karti),
        diger_veri: toNum(curAcilis?.veri?.biten?.diger_veri),
        toplam: 0,
      }
      vBiten.toplam = vBiten.pc_hdd + vBiten.flash_disk + vBiten.veri_hafiza_karti + vBiten.diger_veri

      const vBek = {
        pc_hdd: toNum(curAcilis?.veri?.bekleyen?.pc_hdd) + dPc,
        flash_disk: toNum(curAcilis?.veri?.bekleyen?.flash_disk) + dFl,
        veri_hafiza_karti: toNum(curAcilis?.veri?.bekleyen?.veri_hafiza_karti) + dVhaf,
        diger_veri: toNum(curAcilis?.veri?.bekleyen?.diger_veri) + dDig,
        toplam: 0,
      }
      vBek.toplam = vBek.pc_hdd + vBek.flash_disk + vBek.veri_hafiza_karti + vBek.diger_veri

      const bitenSahis = toNum(curAcilis?.genel_toplam?.biten_sahis)
      const bekSahis = toNum(curAcilis?.genel_toplam?.bekleyen_sahis) + dSahis
      const bitenMat = mBiten.toplam + vBiten.toplam
      const bekMat = mBek.toplam + vBek.toplam

      const nextAcilis: NonNullable<ABHaftalikDonem['acilis_bakiyesi']> = {
        mobil: { biten: mBiten, bekleyen: mBek, toplam: mBiten.toplam + mBek.toplam },
        veri: { biten: vBiten, bekleyen: vBek, toplam: vBiten.toplam + vBek.toplam },
        genel_toplam: {
          biten_sahis: bitenSahis,
          bekleyen_sahis: bekSahis,
          toplam_sahis: bitenSahis + bekSahis,
          biten_materyal: bitenMat,
          bekleyen_materyal: bekMat,
          toplam_materyal: bitenMat + bekMat,
        },
      }

      const updatedRaw = haftaliklar.map((w) =>
        w.id === oldest.id ? { ...w, acilis_bakiyesi: nextAcilis } : w
      )
      const cascaded = sortAndCascadeHaftalik(updatedRaw, oldest.id)

      await axios.post(`/api/data/${AB_COLL_HAFTALIK}`, cascaded)
      setCachedData(AB_COLL_HAFTALIK, cascaded)
      setHaftaliklar(cascaded)

      const targetMatToplam =
        toNum(vals.cep_telefonu) +
        toNum(vals.sim_kart) +
        toNum(vals.mobil_hafiza_karti) +
        toNum(vals.tablet) +
        toNum(vals.pc_hdd) +
        toNum(vals.flash_disk) +
        toNum(vals.veri_hafiza_karti) +
        toNum(vals.diger_veri)

      await appendABSystemLog(
        aktifKullanici,
        'Bekleyen Bakiye Kalibrasyonu',
        `${latest.donem_etiketi} sonu bekleyen bakiye ${toNum(vals.bekleyen_sahis)} şahıs / ${targetMatToplam} materyal olarak kalibre edildi.`
      )
      message.success(
        `Bekleyen bakiye kalibre edildi: ${toNum(vals.bekleyen_sahis)} şahıs, ${targetMatToplam} materyal.`
      )
      setCalibrateOpen(false)
    } catch {
      message.error('Kalibrasyon kaydedilirken hata oluştu.')
    } finally {
      setCalibrating(false)
    }
  }

  // Modal için referans önceki dönem bulucu
  const watchedValues = Form.useWatch([], form)

  const referencePrevPeriod = useMemo(() => {
    if (!chronoWeeks.length) return null
    if (editingPeriod) {
      const idx = chronoWeeks.findIndex((w) => w.id === editingPeriod.id)
      return idx > 0 ? chronoWeeks[idx - 1] : null
    }
    const endDateVal = watchedValues?.bitis_tarihi
    if (endDateVal) {
      const targetMs = dayjs(endDateVal).endOf('day').valueOf()
      const earlier = chronoWeeks.filter((w) => (parseTrDateMs(w.bitis_tarihi) || 0) <= targetMs)
      if (earlier.length > 0) return earlier[earlier.length - 1]
    }
    return chronoWeeks[chronoWeeks.length - 1]
  }, [chronoWeeks, editingPeriod, watchedValues?.bitis_tarihi])

  // Modal içi canlı bakiye önizlemesi
  const modalPreview = useMemo(() => {
    const v = watchedValues || {}
    const altDigerToplam =
      toNum(v.detay_cd_dvd) +
      toNum(v.detay_fotograf) +
      toNum(v.detay_dvr) +
      toNum(v.detay_mp3_diger)
    const bitenDiger = altDigerToplam > 0 ? altDigerToplam : toNum(v.biten_diger_veri)

    const h: ABHaftalikHareket = {
      biten_sahis: toNum(v.biten_sahis),
      yeni_sahis: toNum(v.yeni_sahis),
      biten_cep_telefonu: toNum(v.biten_cep_telefonu),
      yeni_cep_telefonu: toNum(v.yeni_cep_telefonu),
      biten_sim_kart: toNum(v.biten_sim_kart),
      yeni_sim_kart: toNum(v.yeni_sim_kart),
      biten_mobil_hafiza: toNum(v.biten_mobil_hafiza),
      yeni_mobil_hafiza: toNum(v.yeni_mobil_hafiza),
      biten_tablet: toNum(v.biten_tablet),
      yeni_tablet: toNum(v.yeni_tablet),
      biten_pc_hdd: toNum(v.biten_pc_hdd),
      yeni_pc_hdd: toNum(v.yeni_pc_hdd),
      biten_flash_disk: toNum(v.biten_flash_disk),
      yeni_flash_disk: toNum(v.yeni_flash_disk),
      biten_veri_hafiza: toNum(v.biten_veri_hafiza),
      yeni_veri_hafiza: toNum(v.yeni_veri_hafiza),
      biten_diger_veri: bitenDiger,
      yeni_diger_veri: toNum(v.yeni_diger_veri),
    }
    const customOpening =
      !referencePrevPeriod && v.devir_bakiyesi_var
        ? ({
            mobil: {
              biten: {
                cep_telefonu: toNum(v.devir_biten_cep),
                sim_kart: toNum(v.devir_biten_sim),
                mobil_hafiza_karti: toNum(v.devir_biten_mhafiza),
                tablet: toNum(v.devir_biten_tablet),
                toplam:
                  toNum(v.devir_biten_cep) +
                  toNum(v.devir_biten_sim) +
                  toNum(v.devir_biten_mhafiza) +
                  toNum(v.devir_biten_tablet),
              },
              bekleyen: {
                cep_telefonu: toNum(v.devir_bek_cep),
                sim_kart: toNum(v.devir_bek_sim),
                mobil_hafiza_karti: toNum(v.devir_bek_mhafiza),
                tablet: toNum(v.devir_bek_tablet),
                toplam:
                  toNum(v.devir_bek_cep) +
                  toNum(v.devir_bek_sim) +
                  toNum(v.devir_bek_mhafiza) +
                  toNum(v.devir_bek_tablet),
              },
              toplam: 0,
            },
            veri: {
              biten: {
                pc_hdd: toNum(v.devir_biten_pc),
                flash_disk: toNum(v.devir_biten_flash),
                veri_hafiza_karti: toNum(v.devir_biten_vhafiza),
                diger_veri: toNum(v.devir_biten_diger),
                toplam:
                  toNum(v.devir_biten_pc) +
                  toNum(v.devir_biten_flash) +
                  toNum(v.devir_biten_vhafiza) +
                  toNum(v.devir_biten_diger),
              },
              bekleyen: {
                pc_hdd: toNum(v.devir_bek_pc),
                flash_disk: toNum(v.devir_bek_flash),
                veri_hafiza_karti: toNum(v.devir_bek_vhafiza),
                diger_veri: toNum(v.devir_bek_diger),
                toplam:
                  toNum(v.devir_bek_pc) +
                  toNum(v.devir_bek_flash) +
                  toNum(v.devir_bek_vhafiza) +
                  toNum(v.devir_bek_diger),
              },
              toplam: 0,
            },
            genel_toplam: {
              biten_sahis: toNum(v.devir_biten_sahis),
              biten_materyal: 0,
              bekleyen_sahis: toNum(v.devir_bek_sahis),
              bekleyen_materyal: 0,
              toplam_sahis: toNum(v.devir_biten_sahis) + toNum(v.devir_bek_sahis),
              toplam_materyal: 0,
            },
          } as any)
        : null

    const effectivePrev = referencePrevPeriod || customOpening
    const calc = computeHaftalikBalances(effectivePrev, h, {
      imaji_alinan: v.imaji_alinan !== undefined && v.imaji_alinan !== null ? toNum(v.imaji_alinan) : null,
      imaji_alinmayan: v.imaji_alinmayan !== undefined && v.imaji_alinmayan !== null ? toNum(v.imaji_alinmayan) : null,
    })
    return { hareket: h, calc, altDigerToplam, customOpening }
  }, [watchedValues, referencePrevPeriod])

  // ── Yeni Dönem veya Düzenleme Modalını Aç ──
  const openNewPeriodModal = () => {
    setEditingPeriod(null)
    form.resetFields()
    const latest = haftaliklar[0]
    const lastEndMs = latest ? parseTrDateMs(latest.bitis_tarihi) : 0
    const startDj = lastEndMs ? dayjs(lastEndMs) : dayjs().subtract(7, 'day')
    const endDj = lastEndMs ? dayjs(lastEndMs).add(7, 'day') : dayjs()

    form.setFieldsValue({
      baslangic_tarihi: startDj,
      bitis_tarihi: endDj,
      not: '',
      aylik_tabloya_ekle: true,
      ...createEmptyHareket(),
      detay_cd_dvd: 0,
      detay_fotograf: 0,
      detay_dvr: 0,
      detay_mp3_diger: 0,
      imaji_alinan: null,
      imaji_alinmayan: null,
      ...createEmptyBoyutGb(),
    })
    setOcrMode('tablo')
    setOcrOpen(true)
    setModalOpen(true)
  }

  const openEditPeriodModal = (period: ABHaftalikDonem) => {
    setEditingPeriod(period)
    form.resetFields()
    const bMs = parseTrDateMs(period.baslangic_tarihi)
    const eMs = parseTrDateMs(period.bitis_tarihi)
    form.setFieldsValue({
      baslangic_tarihi: bMs ? dayjs(bMs) : null,
      bitis_tarihi: eMs ? dayjs(eMs) : null,
      not: period.not || '',
      aylik_tabloya_ekle: true,
      ...(period.hareket || createEmptyHareket()),
      detay_cd_dvd: toNum(period.detay_veri_kirilimi?.biten_cd_dvd_disket),
      detay_fotograf: toNum(period.detay_veri_kirilimi?.biten_fotograf_kamera),
      detay_dvr: toNum(period.detay_veri_kirilimi?.biten_dvr),
      detay_mp3_diger: toNum(period.detay_veri_kirilimi?.biten_mp3_navi_diger),
      imaji_alinan: period.alt_ozet?.imaji_alinan ?? null,
      imaji_alinmayan: period.alt_ozet?.imaji_alinmayan ?? null,
      ...(createEmptyBoyutGb()),
      ...(period.boyut_gb || {}),
    })
    setOcrOpen(false)
    setModalOpen(true)
  }

  // OCR Tarayıcıdan Gelen Verileri Forma Uygula
  const handleOcrComplete = (ocr: ParsedABStatOCR) => {
    const bitenDiger = ocr.detay_fotograf + ocr.detay_cd_dvd + ocr.detay_dvr + ocr.detay_mp3_diger
    form.setFieldsValue({
      biten_pc_hdd: ocr.biten_pc_hdd,
      biten_cep_telefonu: ocr.biten_cep_telefonu,
      biten_mobil_hafiza: ocr.biten_mobil_hafiza,
      biten_sim_kart: ocr.biten_sim_kart,
      biten_flash_disk: ocr.biten_flash_disk,
      biten_diger_veri: bitenDiger,
      detay_fotograf: ocr.detay_fotograf,
      detay_cd_dvd: ocr.detay_cd_dvd,
      detay_dvr: ocr.detay_dvr,
      detay_mp3_diger: ocr.detay_mp3_diger,
      imaji_alinan: ocr.imaji_alinan,
      hard_disk: ocr.gb_hard_disk,
      cep_telefonu_tablet_pc: ocr.gb_cep_telefonu_tablet_pc,
      hafiza_karti: ocr.gb_hafiza_karti,
      sim_kart: ocr.gb_sim_kart,
      fotograf_makinasi: ocr.gb_fotograf_makinasi,
      kamera: ocr.gb_kamera,
      cd_dvd: ocr.gb_cd_dvd,
      flash_bellek: ocr.gb_flash_bellek,
      kart_kopyalama_aparati: ocr.gb_kart_kopyalama_aparati,
      laptop: ocr.gb_laptop,
      diger: ocr.gb_diger,
      imaj_mobil_adet: ocr.imaj_mobil_adet,
      imaj_mobil_gb: ocr.imaj_mobil_gb,
      imaj_hdd_diger_adet: ocr.imaj_hdd_diger_adet,
      imaj_hdd_diger_gb: ocr.imaj_hdd_diger_gb,
      yeni_gelen_kontrol_adet: ocr.yeni_gelen_kontrol_adet,
      yeni_gelen_gb: ocr.yeni_gelen_gb,
    })
  }

  // Dosya Defterinden Tarih Aralığındaki Yeni Gelen & Biten Sayılarını Otomatik Çek
  const handlePullFromDosyaDefteri = () => {
    const startDj = form.getFieldValue('baslangic_tarihi')
    const endDj = form.getFieldValue('bitis_tarihi')
    if (!startDj || !endDj) {
      message.warning('Lütfen önce Başlangıç ve Bitiş tarihini seçin.')
      return
    }
    const sMs = dayjs(startDj).startOf('day').valueOf()
    const eMs = dayjs(endDj).endOf('day').valueOf()

    const gelenRows = dosyalar.filter((d) => {
      const gMs = parseTrDateMs(d.gelis_tarihi)
      return gMs >= sMs && gMs <= eMs
    })
    const bitenRows = dosyalar.filter((d) => {
      if (d.durum !== 'bitti' && d.liste_turu !== 'biten') return false
      const bMs = parseTrDateMs(d.bitis_tarihi)
      return bMs >= sMs && bMs <= eMs
    })

    if (gelenRows.length === 0 && bitenRows.length === 0) {
      message.info('Seçilen tarih aralığında Dosya Defterinde kayıtlı geliş veya bitiş bulunamadı.')
      return
    }

    const sumF = (arr: ABDosyaKaydi[], fn: (r: ABDosyaKaydi) => number) =>
      arr.reduce((acc, item) => acc + fn(item), 0)

    const cdDvd = sumF(bitenRows, (r) => toNum(r.cd_dvd_disket))
    const foto = sumF(bitenRows, (r) => toNum(r.fotograf_makinesi))
    const dvr = sumF(bitenRows, (r) => toNum(r.dvr))
    const mp3 = sumF(bitenRows, (r) => toNum(r.mp3_navigasyon_diger))

    form.setFieldsValue({
      yeni_sahis: gelenRows.length,
      biten_sahis: bitenRows.length,
      yeni_cep_telefonu: sumF(gelenRows, (r) => toNum(r.cep_telefonu)),
      biten_cep_telefonu: sumF(bitenRows, (r) => toNum(r.cep_telefonu)),
      yeni_sim_kart: sumF(gelenRows, (r) => toNum(r.sim_kart)),
      biten_sim_kart: sumF(bitenRows, (r) => toNum(r.sim_kart)),
      yeni_mobil_hafiza: sumF(gelenRows, (r) => toNum(r.mobil_hafiza_karti)),
      biten_mobil_hafiza: sumF(bitenRows, (r) => toNum(r.mobil_hafiza_karti)),
      yeni_tablet: sumF(gelenRows, (r) => toNum(r.tablet)),
      biten_tablet: sumF(bitenRows, (r) => toNum(r.tablet)),
      yeni_pc_hdd: sumF(gelenRows, (r) => toNum(r.pc) + toNum(r.hdd)),
      biten_pc_hdd: sumF(bitenRows, (r) => toNum(r.pc) + toNum(r.hdd)),
      yeni_flash_disk: sumF(gelenRows, (r) => toNum(r.flash_disk)),
      biten_flash_disk: sumF(bitenRows, (r) => toNum(r.flash_disk)),
      yeni_veri_hafiza: sumF(gelenRows, (r) => toNum(r.veri_hafiza_karti)),
      biten_veri_hafiza: sumF(bitenRows, (r) => toNum(r.veri_hafiza_karti)),
      yeni_diger_veri: sumF(
        gelenRows,
        (r) => toNum(r.fotograf_makinesi) + toNum(r.cd_dvd_disket) + toNum(r.dvr) + toNum(r.mp3_navigasyon_diger)
      ),
      biten_diger_veri: cdDvd + foto + dvr + mp3,
      detay_cd_dvd: cdDvd,
      detay_fotograf: foto,
      detay_dvr: dvr,
      detay_mp3_diger: mp3,
    })

    message.success(
      `Dosya Defterinden ${gelenRows.length} yeni gelen ve ${bitenRows.length} tamamlanan dosya sayıları aktarıldı.`
    )
  }

  // OCR Tablo Taraması Sonuçlarını Forma Uygula
  const handleOcrApply = useCallback(
    (ocrData: ABHaftalikOcrResult) => {
      const hareketFields = ocrResultToHareket(ocrData)
      const fields: Record<string, any> = {
        ...hareketFields,
        detay_cd_dvd: 0,
        detay_fotograf: 0,
        detay_dvr: 0,
        detay_mp3_diger: 0,
      }
      if (ocrData.baslangic_tarihi) {
        const bMs = parseTrDateMs(ocrData.baslangic_tarihi)
        if (bMs) fields.baslangic_tarihi = dayjs(bMs)
      }
      if (ocrData.bitis_tarihi) {
        const eMs = parseTrDateMs(ocrData.bitis_tarihi)
        if (eMs) fields.bitis_tarihi = dayjs(eMs)
      }
      form.setFieldsValue(fields)
      message.success(
        `OCR verileri forma aktarıldı (Yeni Gelen: ${ocrData.yeniToplamHesaplanan} mat. / ${ocrData.yeni.sahis} şahıs, Biten: ${ocrData.bitenToplamHesaplanan} mat. / ${ocrData.biten.sahis} şahıs).`
      )
    },
    [form]
  )

  // ── Haftalık Dönemi Kaydet ve Sonraki Dönemleri Zincirleme Hesapla ──
  const handleSavePeriod = async () => {
    try {
      const vals = await form.validateFields()
      setSaving(true)
      const startDj = dayjs(vals.baslangic_tarihi)
      const endDj = dayjs(vals.bitis_tarihi)
      const basStr = startDj.format('DD.MM.YYYY')
      const bitStr = endDj.format('DD.MM.YYYY')
      const yil = endDj.year()
      const ay = endDj.month() + 1

      const altDiger =
        toNum(vals.detay_cd_dvd) +
        toNum(vals.detay_fotograf) +
        toNum(vals.detay_dvr) +
        toNum(vals.detay_mp3_diger)
      const bitenDigerFinal = altDiger > 0 ? altDiger : toNum(vals.biten_diger_veri)

      const hareket: ABHaftalikHareket = {
        biten_sahis: toNum(vals.biten_sahis),
        yeni_sahis: toNum(vals.yeni_sahis),
        biten_cep_telefonu: toNum(vals.biten_cep_telefonu),
        yeni_cep_telefonu: toNum(vals.yeni_cep_telefonu),
        biten_sim_kart: toNum(vals.biten_sim_kart),
        yeni_sim_kart: toNum(vals.yeni_sim_kart),
        biten_mobil_hafiza: toNum(vals.biten_mobil_hafiza),
        yeni_mobil_hafiza: toNum(vals.yeni_mobil_hafiza),
        biten_tablet: toNum(vals.biten_tablet),
        yeni_tablet: toNum(vals.yeni_tablet),
        biten_pc_hdd: toNum(vals.biten_pc_hdd),
        yeni_pc_hdd: toNum(vals.yeni_pc_hdd),
        biten_flash_disk: toNum(vals.biten_flash_disk),
        yeni_flash_disk: toNum(vals.yeni_flash_disk),
        biten_veri_hafiza: toNum(vals.biten_veri_hafiza),
        yeni_veri_hafiza: toNum(vals.yeni_veri_hafiza),
        biten_diger_veri: bitenDigerFinal,
        yeni_diger_veri: toNum(vals.yeni_diger_veri),
      }

      const periodId = editingPeriod?.id || `ab_hafta_${Date.now()}_${endDj.format('YYYYMMDD')}`
      const notText = String(vals.not || '').trim()

      const boyutGb: ABHaftalikBoyutGb = {
        hard_disk: toNum(vals.hard_disk),
        cep_telefonu_tablet_pc: toNum(vals.cep_telefonu_tablet_pc),
        hafiza_karti: toNum(vals.hafiza_karti),
        sim_kart: toNum(vals.sim_kart),
        fotograf_makinasi: toNum(vals.fotograf_makinasi),
        kamera: toNum(vals.kamera),
        cd_dvd: toNum(vals.cd_dvd),
        flash_bellek: toNum(vals.flash_bellek),
        kart_kopyalama_aparati: toNum(vals.kart_kopyalama_aparati),
        laptop: toNum(vals.laptop),
        diger: toNum(vals.diger),
        toplam_incelenen_gb: 0,
        imaj_mobil_adet: toNum(vals.imaj_mobil_adet),
        imaj_mobil_gb: toNum(vals.imaj_mobil_gb),
        imaj_hdd_diger_adet: toNum(vals.imaj_hdd_diger_adet),
        imaj_hdd_diger_gb: toNum(vals.imaj_hdd_diger_gb),
        yeni_gelen_kontrol_adet:
          vals.yeni_gelen_kontrol_adet !== undefined && vals.yeni_gelen_kontrol_adet !== null
            ? toNum(vals.yeni_gelen_kontrol_adet)
            : null,
        yeni_gelen_gb: toNum(vals.yeni_gelen_gb),
      }
      boyutGb.toplam_incelenen_gb = calcIncelenenToplamGb(boyutGb)

      const draftRecord: ABHaftalikDonem = {
        id: periodId,
        sira_no: editingPeriod?.sira_no || haftaliklar.length + 1,
        yil,
        ay,
        baslangic_tarihi: basStr,
        bitis_tarihi: bitStr,
        tarih: bitStr,
        rapor_tarihi: bitStr,
        donem_etiketi: `${basStr} - ${bitStr}`,
        not: notText,
        hareket,
        boyut_gb: boyutGb,
        acilis_bakiyesi: !referencePrevPeriod ? modalPreview.customOpening || null : editingPeriod?.acilis_bakiyesi || null,
        detay_veri_kirilimi: {
          biten_cd_dvd_disket: toNum(vals.detay_cd_dvd),
          biten_fotograf_kamera: toNum(vals.detay_fotograf),
          biten_dvr: toNum(vals.detay_dvr),
          biten_mp3_navi_diger: toNum(vals.detay_mp3_diger),
        },
        ...modalPreview.calc,
        kayit_zamani: new Date().toLocaleString('tr-TR'),
        ekleyen: aktifKullanici,
      }

      const merged = editingPeriod
        ? haftaliklar.map((w) => (w.id === editingPeriod.id ? draftRecord : w))
        : [draftRecord, ...haftaliklar]

      const nextWeeks = sortAndCascadeHaftalik(merged, periodId)

      await axios.post(`/api/data/${AB_COLL_HAFTALIK}`, nextWeeks)
      setCachedData(AB_COLL_HAFTALIK, nextWeeks)
      setHaftaliklar(nextWeeks)
      setSelectedPeriodId(periodId)

      // Aylık Kümülatif ve Yıllar Arası Genel İstatistik Tablosunu Otomatik Güncelle
      if (vals.aylik_tabloya_ekle !== false) {
        const affectedYears = [String(yil)]
        if (editingPeriod?.yil && String(editingPeriod.yil) !== String(yil)) {
          affectedYears.push(String(editingPeriod.yil))
        }
        const { nextAylik, nextYillik } = syncAylikAndYillikFromHaftalik(
          nextWeeks,
          aylikTablolar,
          yillikTablo,
          affectedYears
        )
        await saveABAylikAndYillik(nextAylik, nextYillik)
        setAylikTablolar(nextAylik)
        setYillikTablo(nextYillik)
      }

      await appendABSystemLog(
        aktifKullanici,
        editingPeriod ? 'Haftalık İstatistik Güncelleme' : 'Yeni Haftalık İstatistik',
        `${draftRecord.donem_etiketi} dönemi kaydedildi (Biten: ${calcHareketBitenMateryal(hareket)}, Yeni: ${calcHareketYeniMateryal(hareket)}).`
      )

      message.success(
        editingPeriod
          ? 'Haftalık dönem güncellendi ve kümülatif bakiyeler yeniden hesaplandı.'
          : 'Yeni haftalık istatistik dönemi eklendi ve kümülatif bakiyeler devredildi.'
      )
      setModalOpen(false)
    } catch (err: any) {
      if (err?.errorFields) return
      message.error('Kaydetme hatası: ' + (err?.message || ''))
    } finally {
      setSaving(false)
    }
  }

  const handleDeletePeriod = async (period: ABHaftalikDonem) => {
    try {
      const chrono = [...chronoWeeks]
      const idx = chrono.findIndex((w) => w.id === period.id)
      const nextFollowId = idx >= 0 && idx + 1 < chrono.length ? chrono[idx + 1].id : undefined
      const remaining = haftaliklar.filter((w) => w.id !== period.id)
      const nextWeeks = sortAndCascadeHaftalik(remaining, nextFollowId)

      await axios.post(`/api/data/${AB_COLL_HAFTALIK}`, nextWeeks)
      setCachedData(AB_COLL_HAFTALIK, nextWeeks)
      setHaftaliklar(nextWeeks)
      if (selectedPeriodId === period.id) {
        setSelectedPeriodId(nextWeeks[0]?.id || '')
      }
      // Silinen dönemin yılına ait Aylık & Yıllık İstatistik tablolarını otomatik güncelle
      if (period.yil) {
        const { nextAylik, nextYillik } = syncAylikAndYillikFromHaftalik(
          nextWeeks,
          aylikTablolar,
          yillikTablo,
          [String(period.yil)]
        )
        await saveABAylikAndYillik(nextAylik, nextYillik)
        setAylikTablolar(nextAylik)
        setYillikTablo(nextYillik)
      }
      await appendABSystemLog(
        aktifKullanici,
        'Haftalık İstatistik Silme',
        `${period.donem_etiketi} dönemi silindi.`
      )
      message.success('Dönem silindi; bakiye zinciri ile Aylık & Yıllık İstatistik güncellendi.')
    } catch {
      message.error('Silme işlemi sırasında hata oluştu.')
    }
  }

  if (loading) {
    return (
      <div style={{ padding: 48, textAlign: 'center' }}>
        <Spin size="large" tip="Haftalık istatistik dönemleri yükleniyor..." />
      </div>
    )
  }

  // Kurumsal Tablo Hücresi Stili
  const cellStyle: React.CSSProperties = {
    padding: '6px 10px',
    border: `1px solid ${tc.border}`,
    fontSize: 13,
  }
  const headerCellStyle: React.CSSProperties = {
    ...cellStyle,
    background: '#0f4c5c',
    color: '#ffffff',
    fontWeight: 700,
    textAlign: 'center',
  }
  const subHeaderStyle: React.CSSProperties = {
    ...cellStyle,
    background: tc.bgElevated,
    fontWeight: 700,
    textAlign: 'center',
  }
  const totalRowStyle: React.CSSProperties = {
    ...cellStyle,
    background: 'rgba(19, 194, 194, 0.12)',
    fontWeight: 700,
  }

  return (
    <div style={{ display: 'flex', flexDirection: 'column', gap: 16 }}>
      {/* Üst Araç Çubuğu */}
      <Card size="small" styles={{ body: { padding: '10px 14px' } }}>
        {/* Üst Satır: Dönem Özeti / Görünüm Modu (Sol) + İşlem Butonları (Sağ) */}
        <div
          style={{
            display: 'flex',
            flexWrap: 'wrap',
            justifyContent: 'space-between',
            alignItems: 'center',
            gap: 10,
            paddingBottom: 10,
            borderBottom: `1px solid ${tc.border}`,
          }}
        >
          <Space size={8} wrap align="center">
            <Tag color="cyan" style={{ margin: 0, padding: '4px 10px', fontSize: 13 }}>
              Toplam Dönem: <b>{filteredWeeks.length}</b>
            </Tag>
            {(ayFilter !== 'TUMU' || (dateRange && dateRange[0] && dateRange[1])) && (
              <Segmented
                size="small"
                value={gorunumModu === 'haftalik' ? 'haftalik' : dateRange && dateRange[0] && dateRange[1] ? 'tarih_araligi' : 'aylik'}
                onChange={(v) => setGorunumModu(v as 'haftalik' | 'aylik' | 'tarih_araligi')}
                options={[
                  ...(dateRange && dateRange[0] && dateRange[1]
                    ? [{ label: 'Tarih Aralığı', value: 'tarih_araligi' }]
                    : []),
                  ...(ayFilter !== 'TUMU'
                    ? [{ label: '1 Aylık Özet', value: 'aylik' }]
                    : []),
                  { label: 'Haftalık', value: 'haftalik' },
                ]}
              />
            )}
            {(yilFilter !== 'TUMU' || ayFilter !== 'TUMU' || dateRange || searchText) && (
              <Button
                size="small"
                type="text"
                onClick={() => {
                  setYilFilter('TUMU')
                  setAyFilter('TUMU')
                  setDateRange(null)
                  setSearchText('')
                  setSelectedPeriodId('')
                  setGorunumModu('haftalik')
                }}
              >
                Filtreleri Temizle
              </Button>
            )}
          </Space>

          <Space size={8} wrap>
            {admin && (
              <Button
                danger
                icon={<SafetyCertificateOutlined />}
                onClick={() => setAdminModalOpen(true)}
              >
                Veri Yönetimi (Admin)
              </Button>
            )}
            <Button
              icon={<DownloadOutlined />}
              onClick={() =>
                exportABKurumsalExcel({
                  dosyalar,
                  haftaliklar: filteredWeeks,
                  aylikTablolar,
                  yillikTablo,
                  seciliYil: yilFilter !== 'TUMU' ? yilFilter : String(availableYears[0] || 2026),
                  haftalikLimit: Math.min(filteredWeeks.length || 52, 104),
                })
              }
            >
              Excel&apos;e Aktar
            </Button>
            <Button
              type="primary"
              icon={<PlusOutlined />}
              style={{ background: '#13c2c2', borderColor: '#13c2c2' }}
              onClick={openNewPeriodModal}
            >
              Yeni Haftalık Dönem Gir
            </Button>
          </Space>
        </div>

        {/* Alt Satır: Filtre Kontrolleri */}
        <div
          style={{
            display: 'flex',
            flexWrap: 'wrap',
            alignItems: 'center',
            gap: 8,
            paddingTop: 10,
          }}
        >
          <Select
            value={yilFilter}
            onChange={(v) => {
              setYilFilter(v)
              setSelectedPeriodId('')
            }}
            style={{ width: 125 }}
            options={[
              { value: 'TUMU', label: 'Tüm Yıllar' },
              ...availableYears.map((y) => ({ value: String(y), label: `${y} Yılı` })),
            ]}
          />
          <Select
            value={ayFilter}
            onChange={(v) => {
              setAyFilter(v)
              setDateRange(null)
              setSelectedPeriodId('')
              setGorunumModu(v !== 'TUMU' ? 'aylik' : 'haftalik')
            }}
            style={{ width: 150 }}
            options={[
              { value: 'TUMU', label: 'Tüm Aylar' },
              ...AB_AY_ISIMLERI.map((ad, idx) => ({
                value: String(idx + 1),
                label: `${idx + 1}. Ay (${ad})`,
              })),
            ]}
          />
          <DatePicker.RangePicker
            allowClear
            format="DD.MM.YYYY"
            placeholder={['Başlangıç', 'Bitiş']}
            value={dateRange}
            onChange={(vals) => {
              const nextRange = vals as [dayjs.Dayjs | null, dayjs.Dayjs | null] | null
              setDateRange(nextRange)
              setSelectedPeriodId('')
              if (nextRange && nextRange[0] && nextRange[1]) {
                setGorunumModu('tarih_araligi')
              } else {
                setGorunumModu(ayFilter !== 'TUMU' ? 'aylik' : 'haftalik')
              }
            }}
            style={{ width: 235 }}
          />
          <Input
            allowClear
            placeholder="Tarih aralığı veya not ara..."
            prefix={<SearchOutlined />}
            value={searchText}
            onChange={(e) => setSearchText(e.target.value)}
            style={{ flex: '1 1 200px', minWidth: 180, maxWidth: 320 }}
          />
        </div>
      </Card>

      {/* Seçili Haftalık Dönem Kurumsal 4 Bölmeli Görünüm (Excel Birebir Şablonu) */}
      {!displayPeriod && (
        <Card size="small">
          <Empty description="Henüz haftalık istatistik dönemi girilmedi. İlk dönemi ekleyerek başlayabilirsiniz.">
            <Button
              type="primary"
              icon={<PlusOutlined />}
              style={{ background: '#13c2c2', borderColor: '#13c2c2' }}
              onClick={openNewPeriodModal}
            >
              İlk Haftalık Dönemi Gir
            </Button>
          </Empty>
        </Card>
      )}
      {displayPeriod && (
        <Card
          size="small"
          style={{ borderTop: isRangeView ? '3px solid #1677ff' : isMonthlyView ? '3px solid #722ed1' : '3px solid #13c2c2' }}
          title={
            <div style={{ display: 'flex', flexWrap: 'wrap', alignItems: 'center', gap: 10 }}>
              <span style={{ fontWeight: 700, fontSize: 15 }}>
                📅 {displayPeriod.donem_etiketi} — {isRangeView ? 'Tarih Aralığı Kümülatif İstatistik Kartı' : isMonthlyView ? 'Aylık Kümülatif İstatistik Kartı' : 'Haftalık Kümülatif İstatistik Kartı'}
              </span>
              {!isRangeView && (
                <Tag color="geekblue">{displayPeriod.yil} / {displayPeriod.ay}. Ay</Tag>
              )}
              {isRangeView && rangeSummary && (
                <Tag color="blue" style={{ fontWeight: 700 }}>
                  Tarih Aralığı ({rangeSummary.weekCount} Hafta)
                </Tag>
              )}
              {isMonthlyView && monthlySummary && (
                <Tag color="purple" style={{ fontWeight: 700 }}>
                  1 Aylık Özet ({monthlySummary.weekCount} Hafta)
                </Tag>
              )}
              {displayPeriod.not && (
                <Tag color="gold" style={{ fontWeight: 700 }}>
                  📌 {displayPeriod.not}
                </Tag>
              )}
            </div>
          }
          extra={
            isRangeView ? (
              <Space size={6}>
                <Button
                  size="small"
                  onClick={() => setGorunumModu('haftalik')}
                >
                  Haftalığa Geç
                </Button>
                <Button
                  size="small"
                  onClick={() => {
                    setDateRange(null)
                    setGorunumModu(ayFilter !== 'TUMU' ? 'aylik' : 'haftalik')
                  }}
                >
                  Tarihi Temizle
                </Button>
              </Space>
            ) : isMonthlyView ? (
              <Space size={6}>
                <Tooltip title="Önceki Ay">
                  <Button
                    size="small"
                    icon={<LeftOutlined />}
                    disabled={activeMonthIdx <= 0}
                    onClick={() => {
                      const prevM = availableMonths[activeMonthIdx - 1]
                      if (prevM) {
                        setYilFilter(String(prevM.yil))
                        setAyFilter(String(prevM.ay))
                        setSelectedPeriodId('')
                      }
                    }}
                  >
                    Önceki Ay
                  </Button>
                </Tooltip>
                <Tooltip title="Sonraki Ay">
                  <Button
                    size="small"
                    disabled={activeMonthIdx < 0 || activeMonthIdx >= availableMonths.length - 1}
                    onClick={() => {
                      const nextM = availableMonths[activeMonthIdx + 1]
                      if (nextM) {
                        setYilFilter(String(nextM.yil))
                        setAyFilter(String(nextM.ay))
                        setSelectedPeriodId('')
                      }
                    }}
                  >
                    Sonraki Ay <RightOutlined />
                  </Button>
                </Tooltip>
                <Button
                  size="small"
                  onClick={() => setGorunumModu('haftalik')}
                >
                  Haftalığa Geç
                </Button>
              </Space>
            ) : (
              <Space size={6}>
                <Tooltip title="Daha Eski Dönem">
                  <Button
                    size="small"
                    icon={<LeftOutlined />}
                    disabled={activeIdxInFiltered < 0 || activeIdxInFiltered >= filteredWeeks.length - 1}
                    onClick={() => {
                      const nextP = filteredWeeks[activeIdxInFiltered + 1]
                      if (nextP) setSelectedPeriodId(nextP.id)
                    }}
                  >
                    Önceki Hafta
                  </Button>
                </Tooltip>
                <Tooltip title="Daha Yeni Dönem">
                  <Button
                    size="small"
                    disabled={activeIdxInFiltered <= 0}
                    onClick={() => {
                      const prevP = filteredWeeks[activeIdxInFiltered - 1]
                      if (prevP) setSelectedPeriodId(prevP.id)
                    }}
                  >
                    Sonraki Hafta <RightOutlined />
                  </Button>
                </Tooltip>
                {activePeriod && (
                  <Button
                    size="small"
                    icon={<EditOutlined />}
                    onClick={() => openEditPeriodModal(activePeriod)}
                  >
                    Düzenle
                  </Button>
                )}
              </Space>
            )
          }
        >
          <Row gutter={[16, 16]}>
            {/* SOL SÜTUN: MOBİL + VERİ + GENEL TOPLAM Kümülatif Bakiyeleri */}
            <Col xs={24} lg={13}>
              {/* MOBİL Tablosu */}
              <table style={{ width: '100%', borderCollapse: 'collapse', marginBottom: 12 }}>
                <thead>
                  <tr>
                    <th style={headerCellStyle} colSpan={4}>
                      MOBİL İNCELEME BAKİYESİ (KÜMÜLATİF)
                    </th>
                  </tr>
                  <tr>
                    <th style={{ ...subHeaderStyle, textAlign: 'left' }}>MATERYAL TÜRÜ</th>
                    <th style={subHeaderStyle}>BİTEN</th>
                    <th style={subHeaderStyle}>BEKLEYEN</th>
                    <th style={subHeaderStyle}>TOPLAM</th>
                  </tr>
                </thead>
                <tbody>
                  {[
                    ['Cep Telefonu', displayPeriod.mobil.biten.cep_telefonu, displayPeriod.mobil.bekleyen.cep_telefonu],
                    ['SİM Kart', displayPeriod.mobil.biten.sim_kart, displayPeriod.mobil.bekleyen.sim_kart],
                    ['Hafıza Kartı (Mobil)', displayPeriod.mobil.biten.mobil_hafiza_karti, displayPeriod.mobil.bekleyen.mobil_hafiza_karti],
                    ['Tablet', displayPeriod.mobil.biten.tablet, displayPeriod.mobil.bekleyen.tablet],
                  ].map(([lbl, biten, bek]) => (
                    <tr key={String(lbl)}>
                      <td style={cellStyle}>{lbl}</td>
                      <td style={{ ...cellStyle, textAlign: 'center' }}>{formatNumberTr(Number(biten))}</td>
                      <td style={{ ...cellStyle, textAlign: 'center', color: Number(bek) > 0 ? '#fa8c16' : undefined, fontWeight: Number(bek) > 0 ? 600 : 400 }}>
                        {formatNumberTr(Number(bek))}
                      </td>
                      <td style={{ ...cellStyle, textAlign: 'center', fontWeight: 600 }}>
                        {formatNumberTr(Number(biten) + Number(bek))}
                      </td>
                    </tr>
                  ))}
                  <tr>
                    <td style={totalRowStyle}>MOBİL TOPLAM</td>
                    <td style={{ ...totalRowStyle, textAlign: 'center' }}>
                      {formatNumberTr(displayPeriod.mobil.biten.toplam)}
                    </td>
                    <td style={{ ...totalRowStyle, textAlign: 'center', color: '#fa8c16' }}>
                      {formatNumberTr(displayPeriod.mobil.bekleyen.toplam)}
                    </td>
                    <td style={{ ...totalRowStyle, textAlign: 'center' }}>
                      {formatNumberTr(displayPeriod.mobil.toplam)}
                    </td>
                  </tr>
                </tbody>
              </table>

              {/* VERİ Tablosu */}
              <table style={{ width: '100%', borderCollapse: 'collapse', marginBottom: 12 }}>
                <thead>
                  <tr>
                    <th style={headerCellStyle} colSpan={4}>
                      VERİ İNCELEME BAKİYESİ (KÜMÜLATİF)
                    </th>
                  </tr>
                  <tr>
                    <th style={{ ...subHeaderStyle, textAlign: 'left' }}>MATERYAL TÜRÜ</th>
                    <th style={subHeaderStyle}>BİTEN</th>
                    <th style={subHeaderStyle}>BEKLEYEN</th>
                    <th style={subHeaderStyle}>TOPLAM</th>
                  </tr>
                </thead>
                <tbody>
                  {[
                    ['Bilgisayar ve Harddisk', displayPeriod.veri.biten.pc_hdd, displayPeriod.veri.bekleyen.pc_hdd],
                    ['Flash Bellek', displayPeriod.veri.biten.flash_disk, displayPeriod.veri.bekleyen.flash_disk],
                    ['Hafıza Kartı (Veri)', displayPeriod.veri.biten.veri_hafiza_karti, displayPeriod.veri.bekleyen.veri_hafiza_karti],
                    ['DVD, CD, Kamera, Ses Kayıt Cihazı, DVR vb.', displayPeriod.veri.biten.diger_veri, displayPeriod.veri.bekleyen.diger_veri],
                  ].map(([lbl, biten, bek]) => (
                    <tr key={String(lbl)}>
                      <td style={cellStyle}>{lbl}</td>
                      <td style={{ ...cellStyle, textAlign: 'center' }}>{formatNumberTr(Number(biten))}</td>
                      <td style={{ ...cellStyle, textAlign: 'center', color: Number(bek) > 0 ? '#fa8c16' : undefined, fontWeight: Number(bek) > 0 ? 600 : 400 }}>
                        {formatNumberTr(Number(bek))}
                      </td>
                      <td style={{ ...cellStyle, textAlign: 'center', fontWeight: 600 }}>
                        {formatNumberTr(Number(biten) + Number(bek))}
                      </td>
                    </tr>
                  ))}
                  <tr>
                    <td style={totalRowStyle}>VERİ TOPLAM</td>
                    <td style={{ ...totalRowStyle, textAlign: 'center' }}>
                      {formatNumberTr(displayPeriod.veri.biten.toplam)}
                    </td>
                    <td style={{ ...totalRowStyle, textAlign: 'center', color: '#fa8c16' }}>
                      {formatNumberTr(displayPeriod.veri.bekleyen.toplam)}
                    </td>
                    <td style={{ ...totalRowStyle, textAlign: 'center' }}>
                      {formatNumberTr(displayPeriod.veri.toplam)}
                    </td>
                  </tr>
                </tbody>
              </table>

              {/* GENEL TOPLAM (Şahıs & Materyal) */}
              <table style={{ width: '100%', borderCollapse: 'collapse' }}>
                <thead>
                  <tr>
                    <th style={headerCellStyle} colSpan={4}>
                      GENEL TOPLAM (ŞAHIS VE MATERYAL)
                    </th>
                  </tr>
                  <tr>
                    <th style={{ ...subHeaderStyle, textAlign: 'left' }}>KATEGORİ</th>
                    <th style={subHeaderStyle}>BİTEN</th>
                    <th style={subHeaderStyle}>BEKLEYEN</th>
                    <th style={subHeaderStyle}>TOPLAM</th>
                  </tr>
                </thead>
                <tbody>
                  <tr>
                    <td style={{ ...cellStyle, fontWeight: 700 }}>ŞAHIS SAYISI</td>
                    <td style={{ ...cellStyle, textAlign: 'center', fontWeight: 700 }}>
                      {formatNumberTr(displayPeriod.genel_toplam.biten_sahis)}
                    </td>
                    <td style={{ ...cellStyle, textAlign: 'center', fontWeight: 700, color: '#fa8c16' }}>
                      {formatNumberTr(displayPeriod.genel_toplam.bekleyen_sahis)}
                    </td>
                    <td style={{ ...cellStyle, textAlign: 'center', fontWeight: 700 }}>
                      {formatNumberTr(displayPeriod.genel_toplam.toplam_sahis)}
                    </td>
                  </tr>
                  <tr>
                    <td style={totalRowStyle}>MATERYAL SAYISI</td>
                    <td style={{ ...totalRowStyle, textAlign: 'center', color: '#13c2c2' }}>
                      {formatNumberTr(displayPeriod.genel_toplam.biten_materyal)}
                    </td>
                    <td style={{ ...totalRowStyle, textAlign: 'center', color: '#fa8c16' }}>
                      {formatNumberTr(displayPeriod.genel_toplam.bekleyen_materyal)}
                    </td>
                    <td style={{ ...totalRowStyle, textAlign: 'center' }}>
                      {formatNumberTr(displayPeriod.genel_toplam.toplam_materyal)}
                    </td>
                  </tr>
                </tbody>
              </table>
            </Col>

            {/* SAĞ SÜTUN: Haftalık Biten - Yeni Gelen Hareket Tablosu & Alt Özet */}
            <Col xs={24} lg={11}>
              <table style={{ width: '100%', borderCollapse: 'collapse', marginBottom: 12 }}>
                <thead>
                  <tr>
                    <th style={{ ...headerCellStyle, background: isRangeView ? '#0958d9' : isMonthlyView ? '#391085' : '#1e3a5f' }} colSpan={3}>
                      {displayPeriod.donem_etiketi} TARİHLERİ ARASI BİTEN - GELEN MATERYAL SAYILARI{isRangeView && rangeSummary ? ` (${rangeSummary.weekCount} HAFTA)` : isMonthlyView ? ' (1 AYLIK)' : ''}
                    </th>
                  </tr>
                  <tr>
                    <th style={{ ...subHeaderStyle, textAlign: 'left' }}>ŞAHIS / MATERYAL</th>
                    <th style={subHeaderStyle}>BİTEN</th>
                    <th style={subHeaderStyle}>YENİ GELEN</th>
                  </tr>
                </thead>
                <tbody>
                  <tr style={{ background: 'rgba(22, 104, 220, 0.1)' }}>
                    <td style={{ ...cellStyle, fontWeight: 700 }}>Şahıs Sayısı</td>
                    <td style={{ ...cellStyle, textAlign: 'center', fontWeight: 700, color: '#52c41a' }}>
                      {toNum(displayPeriod.hareket?.biten_sahis)}
                    </td>
                    <td style={{ ...cellStyle, textAlign: 'center', fontWeight: 700, color: '#1668dc' }}>
                      {toNum(displayPeriod.hareket?.yeni_sahis)}
                    </td>
                  </tr>
                  {[
                    ['Cep Telefonu', displayPeriod.hareket?.biten_cep_telefonu, displayPeriod.hareket?.yeni_cep_telefonu],
                    ['SİM Kart', displayPeriod.hareket?.biten_sim_kart, displayPeriod.hareket?.yeni_sim_kart],
                    ['Hafıza Kartı (Mobil)', displayPeriod.hareket?.biten_mobil_hafiza, displayPeriod.hareket?.yeni_mobil_hafiza],
                    ['Tablet', displayPeriod.hareket?.biten_tablet, displayPeriod.hareket?.yeni_tablet],
                    ['Bilgisayar ve Harddisk', displayPeriod.hareket?.biten_pc_hdd, displayPeriod.hareket?.yeni_pc_hdd],
                    ['Flash Bellek', displayPeriod.hareket?.biten_flash_disk, displayPeriod.hareket?.yeni_flash_disk],
                    ['Hafıza Kartı (Veri)', displayPeriod.hareket?.biten_veri_hafiza, displayPeriod.hareket?.yeni_veri_hafiza],
                    ['DVD, CD, Kamera, DVR vb.', displayPeriod.hareket?.biten_diger_veri, displayPeriod.hareket?.yeni_diger_veri],
                  ].map(([lbl, b, y]) => (
                    <tr key={String(lbl)}>
                      <td style={cellStyle}>{lbl}</td>
                      <td style={{ ...cellStyle, textAlign: 'center', fontWeight: Number(b) > 0 ? 700 : 400 }}>
                        {toNum(b)}
                      </td>
                      <td style={{ ...cellStyle, textAlign: 'center', fontWeight: Number(y) > 0 ? 700 : 400 }}>
                        {toNum(y)}
                      </td>
                    </tr>
                  ))}
                  <tr>
                    <td style={totalRowStyle}>DÖNEM MATERYAL TOPLAMI</td>
                    <td style={{ ...totalRowStyle, textAlign: 'center', color: '#52c41a' }}>
                      {calcHareketBitenMateryal(displayPeriod.hareket)}
                    </td>
                    <td style={{ ...totalRowStyle, textAlign: 'center', color: '#1668dc' }}>
                      {calcHareketYeniMateryal(displayPeriod.hareket)}
                    </td>
                  </tr>
                </tbody>
              </table>

              {/* Dönem Alt Özeti Kutusu */}
              <div
                style={{
                  padding: 12,
                  borderRadius: 6,
                  background: tc.bgElevated,
                  border: `1px solid ${tc.border}`,
                  display: 'flex',
                  flexDirection: 'column',
                  gap: 8,
                }}
              >
                <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: 13 }}>
                  <span>Bu Dönem İşlemi Tamamlanan Materyal:</span>
                  <b style={{ color: '#52c41a', fontSize: 15 }}>
                    {displayPeriod.alt_ozet?.islemi_tamamlanan ?? calcHareketBitenMateryal(displayPeriod.hareket)}
                  </b>
                </div>
                <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: 13 }}>
                  <span>{isAggregatedView ? 'Sonraki Döneme Devreden Bekleyen Materyal:' : 'Sonraki Haftaya Devreden Bekleyen Materyal:'}</span>
                  <b style={{ color: '#fa8c16', fontSize: 15 }}>
                    {formatNumberTr(displayPeriod.genel_toplam.bekleyen_materyal)}
                  </b>
                </div>
                <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: 13 }}>
                  <span>{isAggregatedView ? 'Sonraki Döneme Devreden Bekleyen Şahıs:' : 'Sonraki Haftaya Devreden Bekleyen Şahıs:'}</span>
                  <b style={{ color: '#fa8c16', fontSize: 15 }}>
                    {formatNumberTr(displayPeriod.genel_toplam.bekleyen_sahis)}
                  </b>
                </div>
                {(displayPeriod.alt_ozet?.imaji_alinan !== null ||
                  displayPeriod.alt_ozet?.imaji_alinmayan !== null) && (
                  <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: 12, color: tc.textSecondary }}>
                    <span>İmajı Alınan: <b>{displayPeriod.alt_ozet?.imaji_alinan ?? '—'}</b></span>
                    <span>İmajı Alınmayan: <b>{displayPeriod.alt_ozet?.imaji_alinmayan ?? '—'}</b></span>
                  </div>
                )}
                {displayPeriod.boyut_gb && (calcIncelenenToplamGb(displayPeriod.boyut_gb) > 0 || toNum(displayPeriod.boyut_gb.yeni_gelen_gb) > 0 || toNum(displayPeriod.boyut_gb.imaj_mobil_gb) > 0 || toNum(displayPeriod.boyut_gb.imaj_hdd_diger_gb) > 0) && (
                  <div style={{ display: 'flex', flexWrap: 'wrap', justifyContent: 'space-between', gap: 6, fontSize: 12, color: '#13c2c2', borderTop: `1px dashed ${tc.border}`, paddingTop: 6 }}>
                    <span>İncelenen Boyut: <b>{formatNumberTr(calcIncelenenToplamGb(displayPeriod.boyut_gb))} GB</b></span>
                    <span>İmaj Bekleyen Boyut: <b>{formatNumberTr(toNum(displayPeriod.boyut_gb.imaj_mobil_gb) + toNum(displayPeriod.boyut_gb.imaj_hdd_diger_gb))} GB</b></span>
                    <span>Yeni Gelen Boyut: <b>{formatNumberTr(toNum(displayPeriod.boyut_gb.yeni_gelen_gb))} GB</b></span>
                  </div>
                )}
              </div>
            </Col>
          </Row>
        </Card>
      )}

      {/* Tüm Haftalık Dönemler Geçmiş Tablosu */}
      <Card size="small" title="Tüm Haftalık İstatistik Dönemleri Arşivi (Tıklayarak Detayını Görüntüleyin)">
        <Table
          size="small"
          bordered
          rowKey="id"
          dataSource={filteredWeeks}
          onRow={(record) => ({
            onClick: () => setSelectedPeriodId(record.id),
            style: {
              cursor: 'pointer',
              background: record.id === activePeriod?.id ? 'rgba(19, 194, 194, 0.10)' : undefined,
            },
          })}
          pagination={{
            defaultPageSize: 15,
            showSizeChanger: true,
            showTotal: (t) => `Toplam ${t} haftalık dönem`,
          }}
          columns={[
            {
              title: 'Sıra',
              dataIndex: 'sira_no',
              width: 65,
              align: 'center',
            },
            {
              title: 'Dönem Tarih Aralığı',
              dataIndex: 'donem_etiketi',
              width: 210,
              render: (v: string, r: ABHaftalikDonem) => (
                <Space size={6}>
                  {r.id === activePeriod?.id && <CheckCircleOutlined style={{ color: '#13c2c2' }} />}
                  <span style={{ fontWeight: 600 }}>{v}</span>
                </Space>
              ),
            },
            {
              title: 'Haftalık Şahıs (Biten / Yeni)',
              key: 'hsahis',
              width: 170,
              align: 'center',
              render: (_: any, r: ABHaftalikDonem) => (
                <span>
                  <b style={{ color: '#52c41a' }}>{toNum(r.hareket?.biten_sahis)}</b> /{' '}
                  <b style={{ color: '#1668dc' }}>+{toNum(r.hareket?.yeni_sahis)}</b>
                </span>
              ),
            },
            {
              title: 'Haftalık Materyal (Biten / Yeni)',
              key: 'hmat',
              width: 185,
              align: 'center',
              render: (_: any, r: ABHaftalikDonem) => (
                <span>
                  <Tag color="green" style={{ margin: 0 }}>
                    {calcHareketBitenMateryal(r.hareket)} Biten
                  </Tag>{' '}
                  <Tag color="blue" style={{ margin: 0 }}>
                    +{calcHareketYeniMateryal(r.hareket)} Yeni
                  </Tag>
                </span>
              ),
            },
            {
              title: 'Kümülatif Biten',
              key: 'kbiten',
              width: 130,
              align: 'right',
              render: (_: any, r: ABHaftalikDonem) => (
                <b>{formatNumberTr(r.genel_toplam.biten_materyal)}</b>
              ),
            },
            {
              title: 'Bekleyen Devir',
              key: 'kbek',
              width: 140,
              align: 'right',
              render: (_: any, r: ABHaftalikDonem) => (
                <span style={{ color: '#fa8c16', fontWeight: 600 }}>
                  {formatNumberTr(r.genel_toplam.bekleyen_materyal)} mat. ({r.genel_toplam.bekleyen_sahis} şh.)
                </span>
              ),
            },
            {
              title: 'Dönem Notu',
              dataIndex: 'not',
              ellipsis: true,
              render: (v: string) =>
                v ? <Tag color="gold">{v}</Tag> : <span style={{ color: tc.textMuted }}>—</span>,
            },
            {
              title: 'İşlem',
              key: 'act',
              width: 95,
              align: 'center',
              render: (_: any, r: ABHaftalikDonem) => (
                <Space size={4} onClick={(e) => e.stopPropagation()}>
                  <Button size="small" icon={<EditOutlined />} onClick={() => openEditPeriodModal(r)} />
                  <Popconfirm
                    title="Bu haftalık dönem silinsin mi?"
                    description="Sonraki dönemlerin kümülatif bakiyeleri otomatik güncellenecektir."
                    okText="Sil"
                    cancelText="İptal"
                    onConfirm={() => handleDeletePeriod(r)}
                  >
                    <Button size="small" danger icon={<DeleteOutlined />} />
                  </Popconfirm>
                </Space>
              ),
            },
          ]}
        />
      </Card>

      {/* ── MODAL: Yeni Haftalık Dönem Girişi / Düzenleme ── */}
      <Modal
        title={
          editingPeriod
            ? `${editingPeriod.donem_etiketi} — Haftalık İstatistik Düzenle`
            : 'Yeni Haftalık İstatistik Dönemi Girişi (Otomatik Bakiye Devirli)'
        }
        open={modalOpen}
        onCancel={() => setModalOpen(false)}
        onOk={handleSavePeriod}
        confirmLoading={saving}
        okText="Hesapla ve Kaydet"
        cancelText="İptal"
        width={920}
        destroyOnClose
      >
        <Form form={form} layout="vertical" size="small">
          {referencePrevPeriod ? (
            <Alert
              type="info"
              showIcon
              style={{ marginBottom: 12 }}
              message={
                <span>
                  Devralınan Önceki Dönem: <b>{referencePrevPeriod.donem_etiketi}</b> — Devreden Bekleyen:{' '}
                  <b style={{ color: '#fa8c16' }}>
                    {formatNumberTr(referencePrevPeriod.genel_toplam.bekleyen_materyal)} Materyal /{' '}
                    {referencePrevPeriod.genel_toplam.bekleyen_sahis} Şahıs
                  </b>{' '}
                  • Kümülatif Biten:{' '}
                  <b>{formatNumberTr(referencePrevPeriod.genel_toplam.biten_materyal)} Materyal</b>
                </span>
              }
            />
          ) : (
            <div style={{ marginBottom: 12 }}>
              <Form.Item name="devir_bakiyesi_var" valuePropName="checked" style={{ marginBottom: 6 }}>
                <Checkbox>
                  📌 Önceki haftalardan/yıllardan devreden kümülatif başlangıç bakiyesi var (İşaretlenmezse 0&apos;dan başlar)
                </Checkbox>
              </Form.Item>
              {watchedValues?.devir_bakiyesi_var && (
                <Card size="small" style={{ background: tc.bgElevated }}>
                  <div style={{ fontWeight: 600, marginBottom: 8, fontSize: 12 }}>
                    Devreden Kümülatif Başlangıç Bakiyesi (Biten / Bekleyen)
                  </div>
                  <Row gutter={8}>
                    <Col xs={12} sm={6}><Form.Item name="devir_biten_sahis" label="Devir Biten Şahıs"><InputNumber min={0} style={{ width: '100%' }} /></Form.Item></Col>
                    <Col xs={12} sm={6}><Form.Item name="devir_bek_sahis" label="Devir Bekleyen Şahıs"><InputNumber min={0} style={{ width: '100%' }} /></Form.Item></Col>
                    <Col xs={12} sm={6}><Form.Item name="devir_biten_cep" label="Devir Biten Telefon"><InputNumber min={0} style={{ width: '100%' }} /></Form.Item></Col>
                    <Col xs={12} sm={6}><Form.Item name="devir_bek_cep" label="Devir Bek. Telefon"><InputNumber min={0} style={{ width: '100%' }} /></Form.Item></Col>
                    <Col xs={12} sm={6}><Form.Item name="devir_biten_sim" label="Devir Biten SİM"><InputNumber min={0} style={{ width: '100%' }} /></Form.Item></Col>
                    <Col xs={12} sm={6}><Form.Item name="devir_bek_sim" label="Devir Bek. SİM"><InputNumber min={0} style={{ width: '100%' }} /></Form.Item></Col>
                    <Col xs={12} sm={6}><Form.Item name="devir_biten_mhafiza" label="Devir Biten H.Kart(M)"><InputNumber min={0} style={{ width: '100%' }} /></Form.Item></Col>
                    <Col xs={12} sm={6}><Form.Item name="devir_bek_mhafiza" label="Devir Bek. H.Kart(M)"><InputNumber min={0} style={{ width: '100%' }} /></Form.Item></Col>
                    <Col xs={12} sm={6}><Form.Item name="devir_biten_tablet" label="Devir Biten Tablet"><InputNumber min={0} style={{ width: '100%' }} /></Form.Item></Col>
                    <Col xs={12} sm={6}><Form.Item name="devir_bek_tablet" label="Devir Bek. Tablet"><InputNumber min={0} style={{ width: '100%' }} /></Form.Item></Col>
                    <Col xs={12} sm={6}><Form.Item name="devir_biten_pc" label="Devir Biten PC/HDD"><InputNumber min={0} style={{ width: '100%' }} /></Form.Item></Col>
                    <Col xs={12} sm={6}><Form.Item name="devir_bek_pc" label="Devir Bek. PC/HDD"><InputNumber min={0} style={{ width: '100%' }} /></Form.Item></Col>
                    <Col xs={12} sm={6}><Form.Item name="devir_biten_flash" label="Devir Biten Flash"><InputNumber min={0} style={{ width: '100%' }} /></Form.Item></Col>
                    <Col xs={12} sm={6}><Form.Item name="devir_bek_flash" label="Devir Bek. Flash"><InputNumber min={0} style={{ width: '100%' }} /></Form.Item></Col>
                    <Col xs={12} sm={6}><Form.Item name="devir_biten_vhafiza" label="Devir Biten H.Kart(V)"><InputNumber min={0} style={{ width: '100%' }} /></Form.Item></Col>
                    <Col xs={12} sm={6}><Form.Item name="devir_bek_vhafiza" label="Devir Bek. H.Kart(V)"><InputNumber min={0} style={{ width: '100%' }} /></Form.Item></Col>
                    <Col xs={12} sm={6}><Form.Item name="devir_biten_diger" label="Devir Biten DVD/DVR"><InputNumber min={0} style={{ width: '100%' }} /></Form.Item></Col>
                    <Col xs={12} sm={6}><Form.Item name="devir_bek_diger" label="Devir Bek. DVD/DVR"><InputNumber min={0} style={{ width: '100%' }} /></Form.Item></Col>
                  </Row>
                </Card>
              )}
            </div>
          )}

          <Row gutter={12} align="bottom">
            <Col xs={12} sm={6}>
              <Form.Item
                name="baslangic_tarihi"
                label="Başlangıç Tarihi"
                rules={[{ required: true, message: 'Başlangıç seçin' }]}
              >
                <DatePicker format="DD.MM.YYYY" style={{ width: '100%' }} />
              </Form.Item>
            </Col>
            <Col xs={12} sm={6}>
              <Form.Item
                name="bitis_tarihi"
                label="Bitiş Tarihi"
                rules={[{ required: true, message: 'Bitiş seçin' }]}
              >
                <DatePicker format="DD.MM.YYYY" style={{ width: '100%' }} />
              </Form.Item>
            </Col>
            <Col xs={24} sm={6}>
              <Form.Item label="Ekran Görüntüsünden Oku">
                <Button
                  type={ocrOpen ? 'primary' : 'default'}
                  icon={<ScanOutlined />}
                  onClick={() => setOcrOpen((prev) => !prev)}
                  style={{
                    width: '100%',
                    ...(ocrOpen
                      ? { background: '#13c2c2', borderColor: '#13c2c2' }
                      : { borderColor: '#13c2c2', color: '#13c2c2' }),
                  }}
                >
                  {ocrOpen ? 'OCR Tarayıcıyı Gizle' : 'OCR ile Ekran Tara'}
                </Button>
              </Form.Item>
            </Col>
            <Col xs={24} sm={6}>
              <Form.Item label="Dosya Defterinden Aktar">
                <Button
                  icon={<ImportOutlined />}
                  onClick={handlePullFromDosyaDefteri}
                  style={{ width: '100%' }}
                >
                  Defterden Sayıları Çek
                </Button>
              </Form.Item>
            </Col>
          </Row>

          {/* Adli İstatistik OCR Tarama Paneli (2 Mod: Biten-Gelen Excel Tablo / PolNet Ekranı) */}
          {ocrOpen && (
            <div style={{ marginBottom: 10 }}>
              <div
                style={{
                  display: 'flex',
                  alignItems: 'center',
                  justifyContent: 'space-between',
                  flexWrap: 'wrap',
                  gap: 8,
                  marginBottom: 8,
                }}
              >
                <Space size={6} wrap>
                  <Button
                    size="small"
                    type={ocrMode === 'tablo' ? 'primary' : 'default'}
                    style={
                      ocrMode === 'tablo'
                        ? { background: '#13c2c2', borderColor: '#13c2c2' }
                        : undefined
                    }
                    onClick={() => setOcrMode('tablo')}
                  >
                    📊 Biten - Gelen Tablo OCR
                  </Button>
                  <Button
                    size="small"
                    type={ocrMode === 'polnet' ? 'primary' : 'default'}
                    style={
                      ocrMode === 'polnet'
                        ? { background: '#1668dc', borderColor: '#1668dc' }
                        : undefined
                    }
                    onClick={() => setOcrMode('polnet')}
                  >
                    🖥️ PolNet Adli İstatistik OCR
                  </Button>
                </Space>
              </div>

              <ABHaftalikOCRScanner
                key={modalOpen ? `ab-tablo-ocr-${editingPeriod?.id || 'new'}` : 'ab-tablo-ocr-closed'}
                visible={ocrOpen && ocrMode === 'tablo'}
                onScanComplete={handleOcrApply}
              />

              <ABStatOCRScanner
                key={modalOpen ? 'ab-ocr-open' : 'ab-ocr-closed'}
                visible={ocrOpen && ocrMode === 'polnet'}
                onScanComplete={handleOcrComplete}
              />
            </div>
          )}

          {/* OCR Yeni Gelen Kontrol Bandı (Kullanıcı Kontrolüne Bırakılır) */}
          {watchedValues?.yeni_gelen_kontrol_adet !== null &&
            watchedValues?.yeni_gelen_kontrol_adet !== undefined && (
              <Alert
                type="warning"
                showIcon
                style={{ marginBottom: 10 }}
                message={
                  <div style={{ display: 'flex', flexWrap: 'wrap', justifyContent: 'space-between', gap: 8 }}>
                    <span>
                      <b>Yeni Gelen Kontrolü:</b> Ekrandan okunan toplam yeni gelen{' '}
                      <b>{toNum(watchedValues?.yeni_gelen_kontrol_adet)} Adet</b> (
                      <b>{toNum(watchedValues?.yeni_gelen_gb)} GB</b>). Aşağıya girdiğiniz yeni gelen dağılımı:{' '}
                      <b style={{ color: '#1668dc' }}>
                        {calcHareketYeniMateryal(modalPreview.hareket)} Adet
                      </b>
                    </span>
                    <Tag
                      color={
                        toNum(watchedValues?.yeni_gelen_kontrol_adet) ===
                        calcHareketYeniMateryal(modalPreview.hareket)
                          ? 'green'
                          : 'orange'
                      }
                      style={{ margin: 0, fontWeight: 700 }}
                    >
                      {toNum(watchedValues?.yeni_gelen_kontrol_adet) ===
                      calcHareketYeniMateryal(modalPreview.hareket)
                        ? '✓ Toplam Eşit'
                        : `Fark: ${toNum(watchedValues?.yeni_gelen_kontrol_adet) - calcHareketYeniMateryal(modalPreview.hareket)} Adet`}
                    </Tag>
                  </div>
                }
              />
            )}

          {/* ── 1 & 2. SADE 2 KARTLI TABLO DÜZENİ (SOL: ŞAHIS & MOBİL | SAĞ: VERİ) ── */}
          <Row gutter={[14, 12]} style={{ marginBottom: 12 }}>
            {/* SOL KART: ŞAHIS VE MOBİL MATERYAL */}
            <Col xs={24} md={12}>
              <div
                style={{
                  border: `1px solid ${tc.border}`,
                  borderRadius: 8,
                  overflow: 'hidden',
                  background: tc.bgElevated,
                  height: '100%',
                  display: 'flex',
                  flexDirection: 'column',
                }}
              >
                <div
                  style={{
                    padding: '8px 12px',
                    background: 'rgba(19, 194, 194, 0.14)',
                    borderBottom: `1px solid ${tc.border}`,
                    fontWeight: 700,
                    fontSize: 12.5,
                    display: 'flex',
                    justifyContent: 'space-between',
                    alignItems: 'center',
                  }}
                >
                  <span>👤 ŞAHIS VE 📱 MOBİL MATERYAL</span>
                  <span style={{ fontSize: 11, fontWeight: 500, color: tc.textSecondary }}>
                    Haftalık Hareket
                  </span>
                </div>
                <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: 12.5 }}>
                  <thead>
                    <tr style={{ borderBottom: `1px solid ${tc.border}` }}>
                      <th style={{ padding: '6px 10px', textAlign: 'left', fontWeight: 600 }}>Kalem</th>
                      <th style={{ padding: '6px 8px', textAlign: 'center', width: 100, color: '#1668dc', fontWeight: 700 }}>
                        🔵 Yeni Gelen
                      </th>
                      <th style={{ padding: '6px 8px', textAlign: 'center', width: 100, color: '#52c41a', fontWeight: 700 }}>
                        🟢 Biten
                      </th>
                    </tr>
                  </thead>
                  <tbody>
                    {[
                      { label: 'Şahıs Sayısı', yeni: 'yeni_sahis', biten: 'biten_sahis', highlight: true },
                      { label: 'Cep Telefonu', yeni: 'yeni_cep_telefonu', biten: 'biten_cep_telefonu' },
                      { label: 'SİM Kart', yeni: 'yeni_sim_kart', biten: 'biten_sim_kart' },
                      { label: 'Hafıza Kartı (Mobil)', yeni: 'yeni_mobil_hafiza', biten: 'biten_mobil_hafiza' },
                      { label: 'Tablet', yeni: 'yeni_tablet', biten: 'biten_tablet' },
                    ].map((row) => (
                      <tr
                        key={row.yeni}
                        style={{
                          borderBottom: `1px solid ${tc.border}`,
                          background: row.highlight ? 'rgba(22, 104, 220, 0.08)' : undefined,
                        }}
                      >
                        <td style={{ padding: '5px 10px', fontWeight: row.highlight ? 700 : 500 }}>
                          {row.label}
                        </td>
                        <td style={{ padding: '4px 6px' }}>
                          <Form.Item name={row.yeni} style={{ marginBottom: 0 }}>
                            <InputNumber
                              min={0}
                              style={{ width: '100%', borderColor: 'rgba(22, 104, 220, 0.35)' }}
                            />
                          </Form.Item>
                        </td>
                        <td style={{ padding: '4px 6px' }}>
                          <Form.Item name={row.biten} style={{ marginBottom: 0 }}>
                            <InputNumber
                              min={0}
                              style={{ width: '100%', borderColor: 'rgba(82, 196, 26, 0.35)' }}
                            />
                          </Form.Item>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                  <tfoot>
                    <tr style={{ background: 'rgba(19, 194, 194, 0.08)', fontWeight: 700 }}>
                      <td style={{ padding: '6px 10px' }}>MOBİL MATERYAL TOPLAM</td>
                      <td style={{ padding: '6px 8px', textAlign: 'center', color: '#1668dc' }}>
                        +
                        {toNum(modalPreview.hareket.yeni_cep_telefonu) +
                          toNum(modalPreview.hareket.yeni_sim_kart) +
                          toNum(modalPreview.hareket.yeni_mobil_hafiza) +
                          toNum(modalPreview.hareket.yeni_tablet)}
                      </td>
                      <td style={{ padding: '6px 8px', textAlign: 'center', color: '#52c41a' }}>
                        {toNum(modalPreview.hareket.biten_cep_telefonu) +
                          toNum(modalPreview.hareket.biten_sim_kart) +
                          toNum(modalPreview.hareket.biten_mobil_hafiza) +
                          toNum(modalPreview.hareket.biten_tablet)}
                      </td>
                    </tr>
                  </tfoot>
                </table>
              </div>
            </Col>

            {/* SAĞ KART: VERİ MATERYAL */}
            <Col xs={24} md={12}>
              <div
                style={{
                  border: `1px solid ${tc.border}`,
                  borderRadius: 8,
                  overflow: 'hidden',
                  background: tc.bgElevated,
                  height: '100%',
                  display: 'flex',
                  flexDirection: 'column',
                }}
              >
                <div
                  style={{
                    padding: '8px 12px',
                    background: 'rgba(22, 104, 220, 0.14)',
                    borderBottom: `1px solid ${tc.border}`,
                    fontWeight: 700,
                    fontSize: 12.5,
                    display: 'flex',
                    justifyContent: 'space-between',
                    alignItems: 'center',
                  }}
                >
                  <span>💻 VERİ MATERYAL</span>
                  <span style={{ fontSize: 11, fontWeight: 500, color: tc.textSecondary }}>
                    Haftalık Hareket
                  </span>
                </div>
                <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: 12.5 }}>
                  <thead>
                    <tr style={{ borderBottom: `1px solid ${tc.border}` }}>
                      <th style={{ padding: '6px 10px', textAlign: 'left', fontWeight: 600 }}>Kalem</th>
                      <th style={{ padding: '6px 8px', textAlign: 'center', width: 100, color: '#1668dc', fontWeight: 700 }}>
                        🔵 Yeni Gelen
                      </th>
                      <th style={{ padding: '6px 8px', textAlign: 'center', width: 100, color: '#52c41a', fontWeight: 700 }}>
                        🟢 Biten
                      </th>
                    </tr>
                  </thead>
                  <tbody>
                    {[
                      { label: 'Bilgisayar & HDD', yeni: 'yeni_pc_hdd', biten: 'biten_pc_hdd' },
                      { label: 'Flash Bellek', yeni: 'yeni_flash_disk', biten: 'biten_flash_disk' },
                      { label: 'Hafıza Kartı (Veri)', yeni: 'yeni_veri_hafiza', biten: 'biten_veri_hafiza' },
                      {
                        label: 'DVD / CD / Kamera / DVR vb.',
                        yeni: 'yeni_diger_veri',
                        biten: 'biten_diger_veri',
                        bitenDisabled: modalPreview.altDigerToplam > 0,
                      },
                    ].map((row) => (
                      <tr key={row.yeni} style={{ borderBottom: `1px solid ${tc.border}` }}>
                        <td style={{ padding: '5px 10px', fontWeight: 500 }}>
                          {row.label}
                          {row.bitenDisabled && (
                            <Tag color="cyan" style={{ marginLeft: 6, fontSize: 10 }}>Alt kırılımdan</Tag>
                          )}
                        </td>
                        <td style={{ padding: '4px 6px' }}>
                          <Form.Item name={row.yeni} style={{ marginBottom: 0 }}>
                            <InputNumber
                              min={0}
                              style={{ width: '100%', borderColor: 'rgba(22, 104, 220, 0.35)' }}
                            />
                          </Form.Item>
                        </td>
                        <td style={{ padding: '4px 6px' }}>
                          <Form.Item name={row.biten} style={{ marginBottom: 0 }}>
                            <InputNumber
                              min={0}
                              disabled={row.bitenDisabled}
                              style={{ width: '100%', borderColor: 'rgba(82, 196, 26, 0.35)' }}
                            />
                          </Form.Item>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                  <tfoot>
                    <tr style={{ background: 'rgba(22, 104, 220, 0.08)', fontWeight: 700 }}>
                      <td style={{ padding: '6px 10px' }}>VERİ MATERYAL TOPLAM</td>
                      <td style={{ padding: '6px 8px', textAlign: 'center', color: '#1668dc' }}>
                        +
                        {toNum(modalPreview.hareket.yeni_pc_hdd) +
                          toNum(modalPreview.hareket.yeni_flash_disk) +
                          toNum(modalPreview.hareket.yeni_veri_hafiza) +
                          toNum(modalPreview.hareket.yeni_diger_veri)}
                      </td>
                      <td style={{ padding: '6px 8px', textAlign: 'center', color: '#52c41a' }}>
                        {toNum(modalPreview.hareket.biten_pc_hdd) +
                          toNum(modalPreview.hareket.biten_flash_disk) +
                          toNum(modalPreview.hareket.biten_veri_hafiza) +
                          toNum(modalPreview.hareket.biten_diger_veri)}
                      </td>
                    </tr>
                  </tfoot>
                </table>
              </div>
            </Col>
          </Row>

          {/* 3. OPSİYONEL DETAYLAR (ALT KIRILIM, İMAJ & BOYUT GB) — KATLANIR SADE PANEL */}
          <Collapse
            size="small"
            style={{ marginBottom: 12 }}
            items={[
              {
                key: 'alt-kirilim-imaj',
                label: (
                  <span style={{ fontWeight: 600, fontSize: 12.5 }}>
                    📂 Diğer Veri Alt Kırılımı &amp; İmaj Sayıları (Opsiyonel)
                    {modalPreview.altDigerToplam > 0 && (
                      <Tag color="green" style={{ marginLeft: 8 }}>
                        Alt Kırılım: {modalPreview.altDigerToplam}
                      </Tag>
                    )}
                    {(watchedValues?.imaji_alinan !== null && watchedValues?.imaji_alinan !== undefined) && (
                      <Tag color="cyan" style={{ marginLeft: 4 }}>
                        İmajı Alınan: {toNum(watchedValues?.imaji_alinan)}
                      </Tag>
                    )}
                  </span>
                ),
                children: (
                  <div>
                    <Row gutter={10}>
                      <Col xs={12} sm={6}>
                        <Form.Item name="detay_cd_dvd" label="CD/DVD/Disket (Biten)">
                          <InputNumber min={0} style={{ width: '100%' }} />
                        </Form.Item>
                      </Col>
                      <Col xs={12} sm={6}>
                        <Form.Item name="detay_fotograf" label="Fotoğraf Mak./Kamera (Biten)">
                          <InputNumber min={0} style={{ width: '100%' }} />
                        </Form.Item>
                      </Col>
                      <Col xs={12} sm={6}>
                        <Form.Item name="detay_dvr" label="Güvenlik Cihazı DVR (Biten)">
                          <InputNumber min={0} style={{ width: '100%' }} />
                        </Form.Item>
                      </Col>
                      <Col xs={12} sm={6}>
                        <Form.Item name="detay_mp3_diger" label="MP3/Navi/Diğer (Biten)">
                          <InputNumber min={0} style={{ width: '100%' }} />
                        </Form.Item>
                      </Col>
                      <Col xs={12} sm={12}>
                        <Form.Item name="imaji_alinan" label="İmajı Alınan Materyal (Opsiyonel)">
                          <InputNumber min={0} style={{ width: '100%' }} />
                        </Form.Item>
                      </Col>
                      <Col xs={12} sm={12}>
                        <Form.Item name="imaji_alinmayan" label="İmajı Alınmayan Materyal (Opsiyonel)">
                          <InputNumber min={0} style={{ width: '100%' }} />
                        </Form.Item>
                      </Col>
                    </Row>
                  </div>
                ),
              },
              {
                key: 'boyut-gb',
                label: (
                  <span style={{ fontWeight: 600, fontSize: 12.5 }}>
                    💾 Materyal Boyutları (BOYUT - GB) ve İmaj / Yeni Gelen Kontrolü{' '}
                    <Tag color="cyan" style={{ marginLeft: 6 }}>
                      İncelenen:{' '}
                      {formatNumberTr(
                        toNum(watchedValues?.hard_disk) +
                          toNum(watchedValues?.cep_telefonu_tablet_pc) +
                          toNum(watchedValues?.hafiza_karti) +
                          toNum(watchedValues?.sim_kart) +
                          toNum(watchedValues?.fotograf_makinasi) +
                          toNum(watchedValues?.kamera) +
                          toNum(watchedValues?.cd_dvd) +
                          toNum(watchedValues?.flash_bellek) +
                          toNum(watchedValues?.kart_kopyalama_aparati) +
                          toNum(watchedValues?.laptop) +
                          toNum(watchedValues?.diger)
                      )}{' '}
                      GB • Yeni Gelen: {formatNumberTr(toNum(watchedValues?.yeni_gelen_gb))} GB
                    </Tag>
                  </span>
                ),
                children: (
                  <div>
                    <Row gutter={8}>
                      <Col xs={12} sm={6}><Form.Item name="hard_disk" label="Hard Disk (GB)"><InputNumber min={0} step={0.1} style={{ width: '100%' }} /></Form.Item></Col>
                      <Col xs={12} sm={6}><Form.Item name="cep_telefonu_tablet_pc" label="Cep Tel / Tablet (GB)"><InputNumber min={0} step={0.1} style={{ width: '100%' }} /></Form.Item></Col>
                      <Col xs={12} sm={6}><Form.Item name="hafiza_karti" label="Hafıza Kartı (GB)"><InputNumber min={0} step={0.1} style={{ width: '100%' }} /></Form.Item></Col>
                      <Col xs={12} sm={6}><Form.Item name="sim_kart" label="Sim Kart (GB)"><InputNumber min={0} step={0.1} style={{ width: '100%' }} /></Form.Item></Col>
                      <Col xs={12} sm={6}><Form.Item name="fotograf_makinasi" label="Fotoğraf Mak. (GB)"><InputNumber min={0} step={0.1} style={{ width: '100%' }} /></Form.Item></Col>
                      <Col xs={12} sm={6}><Form.Item name="kamera" label="Kamera (GB)"><InputNumber min={0} step={0.1} style={{ width: '100%' }} /></Form.Item></Col>
                      <Col xs={12} sm={6}><Form.Item name="cd_dvd" label="CD/DVD (GB)"><InputNumber min={0} step={0.1} style={{ width: '100%' }} /></Form.Item></Col>
                      <Col xs={12} sm={6}><Form.Item name="flash_bellek" label="Flash Bellek (GB)"><InputNumber min={0} step={0.1} style={{ width: '100%' }} /></Form.Item></Col>
                      <Col xs={12} sm={6}><Form.Item name="kart_kopyalama_aparati" label="Kart Kopyalama ATM (GB)"><InputNumber min={0} step={0.1} style={{ width: '100%' }} /></Form.Item></Col>
                      <Col xs={12} sm={6}><Form.Item name="laptop" label="Laptop (GB)"><InputNumber min={0} step={0.1} style={{ width: '100%' }} /></Form.Item></Col>
                      <Col xs={12} sm={6}><Form.Item name="diger" label="DİĞER (GB)"><InputNumber min={0} step={0.1} style={{ width: '100%' }} /></Form.Item></Col>
                      <Col xs={12} sm={6}><Form.Item name="yeni_gelen_gb" label="Haftalık Yeni Gelen (GB)"><InputNumber min={0} step={0.1} style={{ width: '100%' }} /></Form.Item></Col>
                    </Row>
                    <Divider style={{ margin: '4px 0 8px' }} />
                    <Row gutter={8}>
                      <Col xs={12} sm={5}><Form.Item name="imaj_mobil_adet" label="İmaj Alınan Mobil (Adet)"><InputNumber min={0} style={{ width: '100%' }} /></Form.Item></Col>
                      <Col xs={12} sm={5}><Form.Item name="imaj_mobil_gb" label="İmaj Alınan Mobil (GB)"><InputNumber min={0} step={0.1} style={{ width: '100%' }} /></Form.Item></Col>
                      <Col xs={12} sm={5}><Form.Item name="imaj_hdd_diger_adet" label="İmaj HDD ve Diğer (Adet)"><InputNumber min={0} style={{ width: '100%' }} /></Form.Item></Col>
                      <Col xs={12} sm={5}><Form.Item name="imaj_hdd_diger_gb" label="İmaj HDD ve Diğer (GB)"><InputNumber min={0} step={0.1} style={{ width: '100%' }} /></Form.Item></Col>
                      <Col xs={24} sm={4}><Form.Item name="yeni_gelen_kontrol_adet" label="Yeni Gelen Kontrol (Adet)"><InputNumber min={0} style={{ width: '100%' }} /></Form.Item></Col>
                    </Row>
                  </div>
                ),
              },
            ]}
          />

          <Row gutter={12}>
            <Col xs={24} sm={13}>
              <Form.Item name="not" label="Dönem Notu (Opsiyonel)">
                <Input placeholder="Örn: ARALIK AYI GENEL İSTATİSTİĞE GİRİLDİ." />
              </Form.Item>
            </Col>
            <Col xs={24} sm={11}>
              <Form.Item label="Aylık & Yıllık İstatistik Senkronizasyonu">
                <Form.Item name="aylik_tabloya_ekle" valuePropName="checked" noStyle>
                  <Checkbox>
                    <SyncOutlined /> Aylık &amp; Yıllık İstatistik Tablosuna Otomatik İşle
                  </Checkbox>
                </Form.Item>
              </Form.Item>
            </Col>
          </Row>

          {/* Canlı Hesaplanan Yeni Dönem Sonu Bakiye Önizlemesi */}
          <div
            style={{
              padding: '10px 14px',
              borderRadius: 6,
              background: tc.bgElevated,
              border: `1px solid ${tc.border}`,
              display: 'flex',
              flexWrap: 'wrap',
              justifyContent: 'space-between',
              gap: 10,
              fontSize: 13,
            }}
          >
            <span>
              Bu Hafta Biten:{' '}
              <b style={{ color: '#52c41a' }}>{calcHareketBitenMateryal(modalPreview.hareket)} mat.</b>
            </span>
            <span>
              Yeni Gelen:{' '}
              <b style={{ color: '#1668dc' }}>+{calcHareketYeniMateryal(modalPreview.hareket)} mat.</b>
            </span>
            <span>
              Yeni Kümülatif Biten:{' '}
              <b style={{ color: '#13c2c2' }}>
                {formatNumberTr(modalPreview.calc.genel_toplam.biten_materyal)}
              </b>
            </span>
            <span>
              Yeni Devreden Bekleyen:{' '}
              <b style={{ color: '#fa8c16' }}>
                {formatNumberTr(modalPreview.calc.genel_toplam.bekleyen_materyal)} mat. (
                {modalPreview.calc.genel_toplam.bekleyen_sahis} şahıs)
              </b>
            </span>
          </div>
        </Form>
      </Modal>

      {/* Bekleyen Bakiye Kalibrasyon Modalı */}
      <Modal
        open={calibrateOpen}
        onCancel={() => setCalibrateOpen(false)}
        onOk={handleSaveCalibration}
        confirmLoading={calibrating}
        width={760}
        destroyOnClose
        okText="Bakiyeyi Kalibre Et ve Kaydet"
        cancelText="İptal"
        title={
          <Space>
            <ControlOutlined style={{ color: '#fa8c16' }} />
            <span>Mevcut Bekleyen Bakiyeyi Kalibre Et</span>
            {latestChronoPeriod && (
              <Tag color="cyan">{latestChronoPeriod.donem_etiketi}</Tag>
            )}
          </Space>
        }
      >
        <Alert
          type="info"
          showIcon
          style={{ marginBottom: 14 }}
          message="Geçmiş dönemlerdeki haftalık Yeni Gelen / Biten kayıtlarınız ve Kümülatif Biten sayılarınız değişmez."
          description="Yalnızca açılış devri (2018 başı) otomatik dengelenerek son dönemdeki bekleyen şahıs ve materyal bakiyeleri büronuzdaki gerçek fiili bekleyen sayılara eşitlenir. Bundan sonra gireceğiniz her yeni hafta bu gerçek stok üzerinden devam eder."
        />

        <div
          style={{
            display: 'flex',
            justifyContent: 'flex-end',
            gap: 8,
            marginBottom: 12,
          }}
        >
          <Button size="small" onClick={handleCalibrateFixNegatives}>
            Eksi Değerleri 0 Yap
          </Button>
          <Button size="small" danger onClick={handleCalibrateZeroAll}>
            Tümünü 0 Yap
          </Button>
        </div>

        <Form form={calibrateForm} layout="vertical" size="middle">
          <div
            style={{
              padding: '10px 14px',
              marginBottom: 12,
              borderRadius: 8,
              border: `1px solid ${tc.border}`,
              background: tc.bgElevated,
              display: 'flex',
              alignItems: 'center',
              justifyContent: 'space-between',
              flexWrap: 'wrap',
              gap: 12,
            }}
          >
            <div>
              <div style={{ fontWeight: 700, fontSize: 13 }}>👤 Fiili Bekleyen Şahıs Sayısı</div>
              <div style={{ fontSize: 12, color: tc.textSecondary }}>
                Mevcut hesaplanan:{' '}
                <b
                  style={{
                    color:
                      toNum(latestChronoPeriod?.genel_toplam?.bekleyen_sahis) < 0
                        ? '#ff4d4f'
                        : '#fa8c16',
                  }}
                >
                  {formatNumberTr(toNum(latestChronoPeriod?.genel_toplam?.bekleyen_sahis))}
                </b>
              </div>
            </div>
            <Form.Item name="bekleyen_sahis" style={{ marginBottom: 0 }}>
              <InputNumber min={0} style={{ width: 140 }} />
            </Form.Item>
          </div>

          <Row gutter={12}>
            <Col xs={24} md={12}>
              <div
                style={{
                  border: `1px solid ${tc.border}`,
                  borderRadius: 8,
                  overflow: 'hidden',
                  marginBottom: 12,
                }}
              >
                <div
                  style={{
                    background: '#0f4c5c',
                    color: '#fff',
                    padding: '7px 12px',
                    fontWeight: 700,
                    fontSize: 12.5,
                  }}
                >
                  📱 MOBİL MATERYAL (BEKLEYEN)
                </div>
                <div style={{ padding: '10px 12px', display: 'flex', flexDirection: 'column', gap: 8 }}>
                  {[
                    { name: 'cep_telefonu', label: 'Cep Telefonu', cur: toNum(latestChronoPeriod?.mobil?.bekleyen?.cep_telefonu) },
                    { name: 'sim_kart', label: 'SİM Kart', cur: toNum(latestChronoPeriod?.mobil?.bekleyen?.sim_kart) },
                    { name: 'mobil_hafiza_karti', label: 'Hafıza Kartı (Mobil)', cur: toNum(latestChronoPeriod?.mobil?.bekleyen?.mobil_hafiza_karti) },
                    { name: 'tablet', label: 'Tablet', cur: toNum(latestChronoPeriod?.mobil?.bekleyen?.tablet) },
                  ].map((item) => (
                    <div
                      key={item.name}
                      style={{
                        display: 'flex',
                        alignItems: 'center',
                        justifyContent: 'space-between',
                        gap: 8,
                      }}
                    >
                      <div style={{ fontSize: 13 }}>
                        <div>{item.label}</div>
                        <div style={{ fontSize: 11, color: tc.textSecondary }}>
                          Mevcut:{' '}
                          <span style={{ color: item.cur < 0 ? '#ff4d4f' : tc.textSecondary }}>
                            {formatNumberTr(item.cur)}
                          </span>
                        </div>
                      </div>
                      <Form.Item name={item.name} style={{ marginBottom: 0 }}>
                        <InputNumber min={0} style={{ width: 110 }} />
                      </Form.Item>
                    </div>
                  ))}
                </div>
              </div>
            </Col>

            <Col xs={24} md={12}>
              <div
                style={{
                  border: `1px solid ${tc.border}`,
                  borderRadius: 8,
                  overflow: 'hidden',
                  marginBottom: 12,
                }}
              >
                <div
                  style={{
                    background: '#0f4c5c',
                    color: '#fff',
                    padding: '7px 12px',
                    fontWeight: 700,
                    fontSize: 12.5,
                  }}
                >
                  💻 VERİ MATERYAL (BEKLEYEN)
                </div>
                <div style={{ padding: '10px 12px', display: 'flex', flexDirection: 'column', gap: 8 }}>
                  {[
                    { name: 'pc_hdd', label: 'PC ve HDD', cur: toNum(latestChronoPeriod?.veri?.bekleyen?.pc_hdd) },
                    { name: 'flash_disk', label: 'Flash Disk', cur: toNum(latestChronoPeriod?.veri?.bekleyen?.flash_disk) },
                    { name: 'veri_hafiza_karti', label: 'Hafıza Kartı (Veri)', cur: toNum(latestChronoPeriod?.veri?.bekleyen?.veri_hafiza_karti) },
                    { name: 'diger_veri', label: 'DVD / Kamera / DVR / Diğer', cur: toNum(latestChronoPeriod?.veri?.bekleyen?.diger_veri) },
                  ].map((item) => (
                    <div
                      key={item.name}
                      style={{
                        display: 'flex',
                        alignItems: 'center',
                        justifyContent: 'space-between',
                        gap: 8,
                      }}
                    >
                      <div style={{ fontSize: 13 }}>
                        <div>{item.label}</div>
                        <div style={{ fontSize: 11, color: tc.textSecondary }}>
                          Mevcut:{' '}
                          <span style={{ color: item.cur < 0 ? '#ff4d4f' : tc.textSecondary }}>
                            {formatNumberTr(item.cur)}
                          </span>
                        </div>
                      </div>
                      <Form.Item name={item.name} style={{ marginBottom: 0 }}>
                        <InputNumber min={0} style={{ width: 110 }} />
                      </Form.Item>
                    </div>
                  ))}
                </div>
              </div>
            </Col>
          </Row>

          {/* Canlı Hedef Toplam Özeti */}
          <div
            style={{
              padding: '10px 14px',
              borderRadius: 6,
              background: tc.bgElevated,
              border: `1px solid ${tc.border}`,
              display: 'flex',
              flexWrap: 'wrap',
              justifyContent: 'space-between',
              gap: 10,
              fontSize: 13,
            }}
          >
            <span>
              Hedef Bekleyen Şahıs:{' '}
              <b style={{ color: '#fa8c16' }}>
                {formatNumberTr(toNum(calibrateWatched?.bekleyen_sahis))}
              </b>
            </span>
            <span>
              Hedef Bekleyen Mobil:{' '}
              <b style={{ color: '#13c2c2' }}>
                {formatNumberTr(
                  toNum(calibrateWatched?.cep_telefonu) +
                    toNum(calibrateWatched?.sim_kart) +
                    toNum(calibrateWatched?.mobil_hafiza_karti) +
                    toNum(calibrateWatched?.tablet)
                )}
              </b>
            </span>
            <span>
              Hedef Bekleyen Veri:{' '}
              <b style={{ color: '#13c2c2' }}>
                {formatNumberTr(
                  toNum(calibrateWatched?.pc_hdd) +
                    toNum(calibrateWatched?.flash_disk) +
                    toNum(calibrateWatched?.veri_hafiza_karti) +
                    toNum(calibrateWatched?.diger_veri)
                )}
              </b>
            </span>
            <span>
              Toplam Bekleyen Materyal:{' '}
              <b style={{ color: '#52c41a' }}>
                {formatNumberTr(
                  toNum(calibrateWatched?.cep_telefonu) +
                    toNum(calibrateWatched?.sim_kart) +
                    toNum(calibrateWatched?.mobil_hafiza_karti) +
                    toNum(calibrateWatched?.tablet) +
                    toNum(calibrateWatched?.pc_hdd) +
                    toNum(calibrateWatched?.flash_disk) +
                    toNum(calibrateWatched?.veri_hafiza_karti) +
                    toNum(calibrateWatched?.diger_veri)
                )}
              </b>
            </span>
          </div>
        </Form>
      </Modal>

      {admin && (
        <ABAdminDataModal
          open={adminModalOpen}
          defaultTab="haftalik"
          onClose={() => setAdminModalOpen(false)}
          onDataChanged={() => refreshAll(true)}
        />
      )}
    </div>
  )
}
