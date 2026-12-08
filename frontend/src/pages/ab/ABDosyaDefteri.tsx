import React, { useCallback, useEffect, useMemo, useState } from 'react'
import {
  Card,
  Tabs,
  Table,
  Button,
  Input,
  Select,
  Space,
  Tag,
  Modal,
  Form,
  InputNumber,
  DatePicker,
  AutoComplete,
  Checkbox,
  Row,
  Col,
  Statistic,
  Popconfirm,
  Tooltip,
  Divider,
  Alert,
  message,
} from 'antd'
import {
  PlusOutlined,
  SearchOutlined,
  CheckCircleOutlined,
  EditOutlined,
  DeleteOutlined,
  RollbackOutlined,
  UserAddOutlined,
  CopyOutlined,
  SafetyCertificateOutlined,
  FolderOpenOutlined,
  InboxOutlined,
} from '@ant-design/icons'
import { useSearchParams } from 'react-router-dom'
import axios from 'axios'
import dayjs from 'dayjs'
import { isUserAdmin, useAuthStore } from '../../store'
import ABAdminDataModal from './ABAdminDataModal'
import { ONL_JUDICIAL_UNITS, ONL_REQUESTING_UNITS } from '../../constants'
import { fetchCollectionData, setCachedData } from '../../utils/dataCache'
import { useThemeColors } from '../../utils/themeColors'
import {
  ABDosyaDurumu,
  ABDosyaKaydi,
  ABImajDurumu,
  ABSahisRaporu,
  AB_COLL_DOSYA,
  AB_COLL_SAHIS,
  AB_DURUM_META,
  AB_IMAJ_META,
  AB_VARSAYILAN_BIRIMLER,
  appendABSystemLog,
  calcDosyaGenelToplam,
  calcDosyaMobilToplam,
  calcDosyaVeriToplam,
  formatNumberTr,
  normalizeTrDateStr,
  parseTrDateMs,
  toNum,
} from './abTypesAndHelpers'

const { RangePicker } = DatePicker

export default function ABDosyaDefteri() {
  const tc = useThemeColors()
  const user = useAuthStore((s) => s.user)
  const admin = isUserAdmin(user)
  const aktifKullanici = user?.full_name || user?.username || 'Personel'
  const [adminModalOpen, setAdminModalOpen] = useState(false)
  const [searchParams, setSearchParams] = useSearchParams()

  const initialTab = searchParams.get('sekme') === 'tc'
    ? 'tc'
    : searchParams.get('sekme') === 'biten'
      ? 'biten'
      : 'delil'
  const [activeTab, setActiveTab] = useState<string>(initialTab)

  // ── Dosya Kayıtları (Delil Listesi & Bitenlerin Listesi) ──
  const [dosyalar, setDosyalar] = useState<ABDosyaKaydi[]>([])
  const [loadingDosya, setLoadingDosya] = useState(false)
  const [dosyaSearch, setDosyaSearch] = useState('')
  const [birimFilter, setBirimFilter] = useState<string>('TUMU')
  const [durumFilter, setDurumFilter] = useState<string>('TUMU')
  const [dateRange, setDateRange] = useState<[dayjs.Dayjs | null, dayjs.Dayjs | null] | null>(null)
  const [selectedDosyaIds, setSelectedDosyaIds] = useState<React.Key[]>([])

  // Dosya Ekle/Düzenle Modal
  const [dosyaModalOpen, setDosyaModalOpen] = useState(false)
  const [editingDosya, setEditingDosya] = useState<ABDosyaKaydi | null>(null)
  const [dosyaForm] = Form.useForm()
  const [tcArchiveMatches, setTcArchiveMatches] = useState<ABSahisRaporu[]>([])

  // Hızlı "Bittiye Aktar" Modal
  const [completeModalOpen, setCompleteModalOpen] = useState(false)
  const [completingRecord, setCompletingRecord] = useState<ABDosyaKaydi | null>(null)
  const [completeForm] = Form.useForm()

  // ── TC Şahıs Rapor Arşivi (Sunucu Sayfalamalı — 2.827+ Kayıt) ──
  const [sahisItems, setSahisItems] = useState<ABSahisRaporu[]>([])
  const [sahisTotal, setSahisTotal] = useState(0)
  const [sahisPage, setSahisPage] = useState(1)
  const [sahisPageSize, setSahisPageSize] = useState(25)
  const [sahisLoading, setSahisLoading] = useState(false)
  const [sahisQuery, setSahisQuery] = useState('')
  const [sahisDateRange, setSahisDateRange] = useState<[dayjs.Dayjs | null, dayjs.Dayjs | null] | null>(null)
  const [selectedSahisIds, setSelectedSahisIds] = useState<React.Key[]>([])

  // TC Şahıs Ekle / Düzenle & Toplu Ekle Modalları
  const [sahisModalOpen, setSahisModalOpen] = useState(false)
  const [editingSahis, setEditingSahis] = useState<ABSahisRaporu | null>(null)
  const [sahisForm] = Form.useForm()
  const [bulkSahisOpen, setBulkSahisOpen] = useState(false)
  const [bulkSahisText, setBulkSahisText] = useState('')
  const [bulkSahisTarih, setBulkSahisTarih] = useState<dayjs.Dayjs | null>(dayjs())

  // ── Veri Yükleme ──
  const loadDosyalar = useCallback(async (force = false) => {
    setLoadingDosya(true)
    try {
      const res = await fetchCollectionData<ABDosyaKaydi[]>(AB_COLL_DOSYA, { force })
      if (Array.isArray(res.data)) {
        setDosyalar(res.data)
      }
    } catch {
      message.error('Dosya kayıtları yüklenemedi.')
    } finally {
      setLoadingDosya(false)
    }
  }, [])

  const loadSahisler = useCallback(
    async (page = sahisPage, size = sahisPageSize, q = sahisQuery, range = sahisDateRange) => {
      setSahisLoading(true)
      try {
        const params: Record<string, any> = {
          page,
          size,
          q: q.trim() || undefined,
        }
        if (range && range[0] && range[1]) {
          params.dateCol = 'd1'
          params.from = range[0].format('YYYY-MM-DD')
          params.to = range[1].format('YYYY-MM-DD')
        }
        const res = await axios.get(`/api/query/${AB_COLL_SAHIS}`, { params })
        if (res.data) {
          setSahisItems(Array.isArray(res.data.items) ? res.data.items : [])
          setSahisTotal(toNum(res.data.total))
        }
      } catch {
        message.error('Şahıs rapor arşivi yüklenemedi.')
      } finally {
        setSahisLoading(false)
      }
    },
    [sahisPage, sahisPageSize, sahisQuery, sahisDateRange]
  )

  useEffect(() => {
    loadDosyalar()
  }, [loadDosyalar])

  useEffect(() => {
    const timer = setTimeout(() => {
      loadSahisler(sahisPage, sahisPageSize, sahisQuery, sahisDateRange)
    }, 220)
    return () => clearTimeout(timer)
  }, [sahisPage, sahisPageSize, sahisQuery, sahisDateRange, loadSahisler])

  const handleTabChange = (key: string) => {
    setActiveTab(key)
    setSelectedDosyaIds([])
    setSelectedSahisIds([])
    setSearchParams({ sekme: key }, { replace: true })
  }

  // Özel Eklenen Birimler (ab.sqlite -> ab_ozel_birimler)
  const [customBirimler, setCustomBirimler] = useState<string[]>([])
  const [birimSearchText, setBirimSearchText] = useState('')
  const [sahisBirimSearchText, setSahisBirimSearchText] = useState('')

  useEffect(() => {
    axios
      .get('/api/data/ab_ozel_birimler')
      .then((res) => {
        if (Array.isArray(res.data)) {
          setCustomBirimler(res.data.map((x: any) => String(x || '').trim()).filter(Boolean))
        }
      })
      .catch(() => {})
  }, [])

  const normTrSearch = (s: string) =>
    s
      .toLocaleLowerCase('tr-TR')
      .replace(/ı/g, 'i')
      .replace(/ğ/g, 'g')
      .replace(/ü/g, 'u')
      .replace(/ş/g, 's')
      .replace(/ö/g, 'o')
      .replace(/ç/g, 'c')
      .trim()

  // Birim Seçenekleri (ONL Adli Makamlar + ONL Diğer Birimler + Kullanıcının Eklediği Özel Birimler)
  const { birimOptions, groupedBirimOptions, allBirimNormSet } = useMemo(() => {
    const seen = new Set<string>()
    const addUnique = (src: readonly string[]) => {
      const out: string[] = []
      for (const raw of src) {
        const val = String(raw || '').trim()
        if (!val) continue
        const key = normTrSearch(val)
        if (seen.has(key)) continue
        seen.add(key)
        out.push(val)
      }
      return out
    }

    const adliList = addUnique(ONL_JUDICIAL_UNITS)
    const digerBirimList = addUnique(ONL_REQUESTING_UNITS)
    const ozelList = addUnique(customBirimler)

    const allFlat = [...adliList, ...digerBirimList, ...ozelList].sort((a, b) =>
      a.localeCompare(b, 'tr-TR')
    )

    const groups: Array<{ label: React.ReactNode; options: Array<{ value: string; label: string }> }> = [
      {
        label: <span style={{ fontWeight: 700, color: '#1668dc' }}>⚖️ Adli Makamlar (Gelen Adli Evrak)</span>,
        options: adliList.map((b) => ({ value: b, label: b })),
      },
      {
        label: <span style={{ fontWeight: 700, color: '#13c2c2' }}>🏛️ Emniyet ve Diğer Birimler (Gelen Diğer Birim)</span>,
        options: digerBirimList.map((b) => ({ value: b, label: b })),
      },
    ]
    if (ozelList.length > 0) {
      groups.push({
        label: <span style={{ fontWeight: 700, color: '#52c41a' }}>⭐ Eklenen Birimler</span>,
        options: ozelList.map((b) => ({ value: b, label: b })),
      })
    }

    return { birimOptions: allFlat, groupedBirimOptions: groups, allBirimNormSet: seen }
  }, [customBirimler])

  const handleAddCustomBirim = async (rawName: string, targetForm: 'dosya' | 'sahis') => {
    const clean = String(rawName || '').trim()
    if (!clean) return
    const key = normTrSearch(clean)
    if (!allBirimNormSet.has(key)) {
      const nextList = [...customBirimler, clean]
      setCustomBirimler(nextList)
      try {
        await axios.post('/api/data/ab_ozel_birimler', nextList)
      } catch {
        // yerel listede kalır
      }
      message.success(`"${clean}" birimi listeye eklendi.`)
    }
    if (targetForm === 'dosya') {
      dosyaForm.setFieldValue('birim', clean)
      setBirimSearchText('')
    } else {
      sahisForm.setFieldValue('birim', clean)
      setSahisBirimSearchText('')
    }
  }

  // Aktif Sekmeye Göre Dosya Filtreleme
  const filteredDosyalar = useMemo(() => {
    const isBitenTab = activeTab === 'biten'
    const q = dosyaSearch.trim().toLocaleLowerCase('tr-TR')
    const startMs = dateRange?.[0] ? dateRange[0].startOf('day').valueOf() : 0
    const endMs = dateRange?.[1] ? dateRange[1].endOf('day').valueOf() : 0

    return dosyalar.filter((r) => {
      const belongsBiten = r.liste_turu === 'biten' || r.durum === 'bitti'
      if (isBitenTab !== belongsBiten) return false

      if (birimFilter !== 'TUMU' && r.birim !== birimFilter) return false
      if (durumFilter !== 'TUMU' && r.durum !== durumFilter) return false

      if (startMs && endMs) {
        const refDate = isBitenTab ? (r.bitis_tarihi || r.gelis_tarihi) : r.gelis_tarihi
        const dMs = parseTrDateMs(refDate)
        if (!dMs || dMs < startMs || dMs > endMs) return false
      }

      if (q) {
        const hay = [
          r.birim,
          r.sorusturma_no,
          r.aciklama,
          r.supheli,
          r.tc_kimlik,
          r.evrak_rafi,
          r.personel,
          r.gelis_tarihi,
          r.bitis_tarihi,
        ]
          .filter(Boolean)
          .join(' ')
          .toLocaleLowerCase('tr-TR')
        if (!hay.includes(q)) return false
      }
      return true
    })
  }, [dosyalar, activeTab, dosyaSearch, birimFilter, durumFilter, dateRange])

  // Filtrelenmiş Dosyaların Materyal Toplamları
  const dosyaOzet = useMemo(() => {
    let mobil = 0
    let veri = 0
    for (const r of filteredDosyalar) {
      mobil += calcDosyaMobilToplam(r)
      veri += calcDosyaVeriToplam(r)
    }
    return {
      adet: filteredDosyalar.length,
      mobil,
      veri,
      toplam: mobil + veri,
    }
  }, [filteredDosyalar])

  // ── TC Kimlik Mükerrer / Geçmiş Rapor Kontrolü ──
  const checkTcInArchive = async (tcVal: string) => {
    const clean = String(tcVal || '').replace(/\D/g, '')
    if (clean.length < 11) {
      setTcArchiveMatches([])
      return
    }
    try {
      const res = await axios.get(`/api/query/${AB_COLL_SAHIS}`, {
        params: { page: 1, size: 10, q: clean },
      })
      const items: ABSahisRaporu[] = Array.isArray(res.data?.items) ? res.data.items : []
      setTcArchiveMatches(items.filter((x) => String(x.tc_kimlik || '').trim() === clean))
    } catch {
      setTcArchiveMatches([])
    }
  }

  // ── Yeni / Düzenle Dosya Modal Aç ──
  const openNewDosyaModal = (targetType?: 'delil' | 'biten') => {
    const isBiten = (targetType || (activeTab === 'biten' ? 'biten' : 'delil')) === 'biten'
    setEditingDosya(null)
    setTcArchiveMatches([])
    dosyaForm.resetFields()
    dosyaForm.setFieldsValue({
      liste_turu: isBiten ? 'biten' : 'delil',
      durum: isBiten ? 'bitti' : 'inceleniyor',
      imaj_durumu: isBiten ? 'alindi' : 'belirtilmedi',
      gelis_tarihi: dayjs(),
      bitis_tarihi: isBiten ? dayjs() : null,
      baskanliga_gonderildi: false,
      tc_arsive_ekle: isBiten,
      cep_telefonu: 0,
      sim_kart: 0,
      mobil_hafiza_karti: 0,
      tablet: 0,
      pc: 0,
      hdd: 0,
      flash_disk: 0,
      veri_hafiza_karti: 0,
      fotograf_makinesi: 0,
      cd_dvd_disket: 0,
      dvr: 0,
      mp3_navigasyon_diger: 0,
    })
    setDosyaModalOpen(true)
  }

  const openEditDosyaModal = (rec: ABDosyaKaydi) => {
    setEditingDosya(rec)
    setTcArchiveMatches([])
    if (rec.tc_kimlik) checkTcInArchive(rec.tc_kimlik)
    dosyaForm.setFieldsValue({
      ...rec,
      gelis_tarihi: parseTrDateMs(rec.gelis_tarihi) ? dayjs(parseTrDateMs(rec.gelis_tarihi)) : null,
      bitis_tarihi: parseTrDateMs(rec.bitis_tarihi) ? dayjs(parseTrDateMs(rec.bitis_tarihi)) : null,
      tc_arsive_ekle: false,
    })
    setDosyaModalOpen(true)
  }

  // Canlı modal materyal toplamı
  const watchedFormValues = Form.useWatch([], dosyaForm)
  const modalMobilTop = calcDosyaMobilToplam(watchedFormValues || {})
  const modalVeriTop = calcDosyaVeriToplam(watchedFormValues || {})

  const handleSaveDosya = async () => {
    try {
      const vals = await dosyaForm.validateFields()
      const gelisStr = vals.gelis_tarihi ? dayjs(vals.gelis_tarihi).format('DD.MM.YYYY') : ''
      const bitisStr = vals.bitis_tarihi ? dayjs(vals.bitis_tarihi).format('DD.MM.YYYY') : ''
      const durum: ABDosyaDurumu = vals.durum || 'inceleniyor'
      const listeTuru = durum === 'bitti' ? 'biten' : 'delil'

      const payload: ABDosyaKaydi = {
        id: editingDosya?.id || `ab_dosya_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
        sira_no: editingDosya?.sira_no || dosyalar.length + 1,
        liste_turu: listeTuru,
        gelis_tarihi: gelisStr,
        bitis_tarihi: durum === 'bitti' ? (bitisStr || dayjs().format('DD.MM.YYYY')) : bitisStr,
        tarih: durum === 'bitti' ? (bitisStr || gelisStr) : gelisStr,
        rapor_tarihi: bitisStr || gelisStr,
        birim: String(vals.birim || '').trim(),
        evrak_rafi: String(vals.evrak_rafi || '').trim(),
        sorusturma_no: String(vals.sorusturma_no || '').trim(),
        aciklama: String(vals.aciklama || '').trim(),
        supheli: String(vals.supheli || '').trim(),
        tc_kimlik: String(vals.tc_kimlik || '').replace(/\D/g, '').slice(0, 11),
        personel: String(vals.personel || '').trim(),
        durum,
        imaj_durumu: (vals.imaj_durumu || 'belirtilmedi') as ABImajDurumu,
        baskanliga_gonderildi: !!vals.baskanliga_gonderildi,
        cep_telefonu: toNum(vals.cep_telefonu),
        sim_kart: toNum(vals.sim_kart),
        mobil_hafiza_karti: toNum(vals.mobil_hafiza_karti),
        tablet: toNum(vals.tablet),
        pc: toNum(vals.pc),
        hdd: toNum(vals.hdd),
        flash_disk: toNum(vals.flash_disk),
        veri_hafiza_karti: toNum(vals.veri_hafiza_karti),
        fotograf_makinesi: toNum(vals.fotograf_makinesi),
        cd_dvd_disket: toNum(vals.cd_dvd_disket),
        dvr: toNum(vals.dvr),
        mp3_navigasyon_diger: toNum(vals.mp3_navigasyon_diger),
      }

      if (editingDosya) {
        await axios.put(`/api/collection/${AB_COLL_DOSYA}/${editingDosya.id}`, {
          data: payload,
          kullanici: aktifKullanici,
        })
        const next = dosyalar.map((d) => (d.id === editingDosya.id ? { ...d, ...payload } : d))
        setDosyalar(next)
        setCachedData(AB_COLL_DOSYA, next)
        await appendABSystemLog(
          aktifKullanici,
          'Dosya Güncelleme',
          `${payload.birim} - ${payload.sorusturma_no} (${payload.supheli}) güncellendi.`
        )
        message.success('Dosya kaydı güncellendi.')
      } else {
        const res = await axios.post(`/api/collection/${AB_COLL_DOSYA}`, {
          data: payload,
          kullanici: aktifKullanici,
          prepend: true,
        })
        const saved = res.data?.item || payload
        const next = [saved, ...dosyalar]
        setDosyalar(next)
        setCachedData(AB_COLL_DOSYA, next)
        await appendABSystemLog(
          aktifKullanici,
          'Yeni Dosya Ekleme',
          `${payload.birim} - ${payload.sorusturma_no} (${calcDosyaGenelToplam(payload)} materyal) eklendi.`
        )
        message.success('Yeni dosya ve materyal kaydı eklendi.')
      }

      // Seçildiyse şüpheliyi TC Şahıs Rapor Arşivine de kaydet
      if (vals.tc_arsive_ekle && payload.supheli) {
        await axios.post(`/api/collection/${AB_COLL_SAHIS}`, {
          data: {
            id: `ab_sahis_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
            sira_no: sahisTotal + 1,
            ad_soyad: payload.supheli,
            tc_kimlik: payload.tc_kimlik || '',
            birim: payload.birim || '',
            sorusturma_no: payload.sorusturma_no || '',
            rapor_tarihi: payload.bitis_tarihi || payload.gelis_tarihi || dayjs().format('DD.MM.YYYY'),
          },
          kullanici: aktifKullanici,
          prepend: true,
        })
        loadSahisler(1, sahisPageSize, sahisQuery, sahisDateRange)
      }

      setDosyaModalOpen(false)
    } catch (err: any) {
      if (err?.errorFields) return
      message.error('Kayıt sırasında hata oluştu: ' + (err?.message || ''))
    }
  }

  // ── Hızlı "Bittiye Aktar (Evrak Rafı Ver)" İşlemi ──
  const openCompleteModal = (rec: ABDosyaKaydi) => {
    setCompletingRecord(rec)
    completeForm.setFieldsValue({
      evrak_rafi: rec.evrak_rafi || '',
      bitis_tarihi: dayjs(),
      imaj_durumu: rec.imaj_durumu === 'belirtilmedi' ? 'alindi' : rec.imaj_durumu,
      aciklama: rec.aciklama || 'İnceleme Tamamlandı',
      tc_arsive_ekle: !!rec.supheli,
    })
    setCompleteModalOpen(true)
  }

  const handleConfirmComplete = async () => {
    if (!completingRecord) return
    try {
      const vals = await completeForm.validateFields()
      const bitisStr = vals.bitis_tarihi ? dayjs(vals.bitis_tarihi).format('DD.MM.YYYY') : dayjs().format('DD.MM.YYYY')
      const updated: ABDosyaKaydi = {
        ...completingRecord,
        liste_turu: 'biten',
        durum: 'bitti',
        evrak_rafi: String(vals.evrak_rafi || '').trim(),
        bitis_tarihi: bitisStr,
        rapor_tarihi: bitisStr,
        tarih: bitisStr,
        imaj_durumu: vals.imaj_durumu || 'alindi',
        aciklama: String(vals.aciklama || '').trim(),
      }

      await axios.put(`/api/collection/${AB_COLL_DOSYA}/${completingRecord.id}`, {
        data: updated,
        kullanici: aktifKullanici,
      })

      if (vals.tc_arsive_ekle && completingRecord.supheli) {
        await axios.post(`/api/collection/${AB_COLL_SAHIS}`, {
          data: {
            id: `ab_sahis_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
            sira_no: sahisTotal + 1,
            ad_soyad: completingRecord.supheli,
            tc_kimlik: completingRecord.tc_kimlik || '',
            birim: completingRecord.birim || '',
            sorusturma_no: completingRecord.sorusturma_no || '',
            rapor_tarihi: bitisStr,
          },
          kullanici: aktifKullanici,
          prepend: true,
        })
        loadSahisler(1, sahisPageSize, sahisQuery, sahisDateRange)
      }

      const next = dosyalar.map((d) => (d.id === completingRecord.id ? updated : d))
      setDosyalar(next)
      setCachedData(AB_COLL_DOSYA, next)
      setCompleteModalOpen(false)
      await appendABSystemLog(
        aktifKullanici,
        'Dosya Tamamlama',
        `${updated.birim} - ${updated.sorusturma_no} Bitenlerin Listesine aktarıldı (Raf: ${updated.evrak_rafi || '-'}).`
      )
      message.success('Dosya tamamlanarak Bitenlerin Listesine aktarıldı.')
    } catch (err: any) {
      if (err?.errorFields) return
      message.error('İşlem başarısız: ' + (err?.message || ''))
    }
  }

  const handleReopenDosya = async (rec: ABDosyaKaydi) => {
    try {
      const updated: ABDosyaKaydi = {
        ...rec,
        liste_turu: 'delil',
        durum: 'inceleniyor',
      }
      await axios.put(`/api/collection/${AB_COLL_DOSYA}/${rec.id}`, {
        data: updated,
        kullanici: aktifKullanici,
      })
      const next = dosyalar.map((d) => (d.id === rec.id ? updated : d))
      setDosyalar(next)
      setCachedData(AB_COLL_DOSYA, next)
      message.success('Kayıt tekrar Delil Listesine (İnceleniyor) alındı.')
    } catch {
      message.error('Geri alma işlemi başarısız.')
    }
  }

  const handleDeleteDosya = async (ids: string[]) => {
    if (!ids.length) return
    try {
      await axios.post(`/api/collection/${AB_COLL_DOSYA}/bulk-delete`, {
        ids,
        kullanici: aktifKullanici,
      })
      const idSet = new Set(ids)
      const next = dosyalar.filter((d) => !idSet.has(d.id))
      setDosyalar(next)
      setCachedData(AB_COLL_DOSYA, next)
      setSelectedDosyaIds([])
      message.success(`${ids.length} dosya kaydı silindi.`)
    } catch {
      message.error('Silme işlemi başarısız.')
    }
  }

  // ── TC Şahıs Arşivi Ekle / Düzenle / Toplu Ekle / Sil ──
  const openNewSahisModal = () => {
    setEditingSahis(null)
    sahisForm.resetFields()
    sahisForm.setFieldsValue({ rapor_tarihi: dayjs() })
    setSahisModalOpen(true)
  }

  const openEditSahisModal = (rec: ABSahisRaporu) => {
    setEditingSahis(rec)
    sahisForm.setFieldsValue({
      ...rec,
      rapor_tarihi: parseTrDateMs(rec.rapor_tarihi) ? dayjs(parseTrDateMs(rec.rapor_tarihi)) : null,
    })
    setSahisModalOpen(true)
  }

  const handleSaveSahis = async () => {
    try {
      const vals = await sahisForm.validateFields()
      const tarihStr = vals.rapor_tarihi ? dayjs(vals.rapor_tarihi).format('DD.MM.YYYY') : ''
      const payload: ABSahisRaporu = {
        id: editingSahis?.id || `ab_sahis_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
        sira_no: editingSahis?.sira_no || sahisTotal + 1,
        ad_soyad: String(vals.ad_soyad || '').trim(),
        tc_kimlik: String(vals.tc_kimlik || '').replace(/\D/g, '').slice(0, 11),
        birim: String(vals.birim || '').trim(),
        sorusturma_no: String(vals.sorusturma_no || '').trim(),
        rapor_tarihi: tarihStr,
        aciklama: String(vals.aciklama || '').trim(),
      }

      if (editingSahis) {
        await axios.put(`/api/collection/${AB_COLL_SAHIS}/${editingSahis.id}`, {
          data: payload,
          kullanici: aktifKullanici,
        })
        message.success('Şahıs kaydı güncellendi.')
      } else {
        await axios.post(`/api/collection/${AB_COLL_SAHIS}`, {
          data: payload,
          kullanici: aktifKullanici,
          prepend: true,
        })
        message.success('Şahıs rapor arşivine eklendi.')
      }
      setSahisModalOpen(false)
      loadSahisler(sahisPage, sahisPageSize, sahisQuery, sahisDateRange)
    } catch (err: any) {
      if (err?.errorFields) return
      message.error('Kayıt hatası: ' + (err?.message || ''))
    }
  }

  const handleBulkSahisSave = async () => {
    const lines = bulkSahisText
      .split(/\r?\n/)
      .map((l) => l.trim())
      .filter(Boolean)
    if (!lines.length) {
      message.warning('Lütfen en az bir satır şahıs bilgisi girin.')
      return
    }
    const tarihStr = bulkSahisTarih ? bulkSahisTarih.format('DD.MM.YYYY') : ''
    const items: ABSahisRaporu[] = []

    lines.forEach((line, idx) => {
      // "Ad Soyad \t 12345678901" veya "12345678901 Ad Soyad" veya "Ad Soyad;12345678901" destekler
      const tcMatch = line.match(/\b(\d{11})\b/)
      const tcNo = tcMatch ? tcMatch[1] : ''
      const namePart = line
        .replace(/\b\d{11}\b/, '')
        .replace(/[;\t|,]+/g, ' ')
        .replace(/\s+/g, ' ')
        .trim()
      if (!namePart && !tcNo) return
      items.push({
        id: `ab_sahis_b_${Date.now()}_${idx}`,
        sira_no: sahisTotal + idx + 1,
        ad_soyad: namePart || 'İsimsiz Kayıt',
        tc_kimlik: tcNo,
        rapor_tarihi: tarihStr,
      })
    })

    if (!items.length) {
      message.warning('Geçerli satır ayrıştırılamadı.')
      return
    }

    try {
      await axios.post(`/api/collection/${AB_COLL_SAHIS}/bulk`, {
        items,
        prepend: true,
        kullanici: aktifKullanici,
      })
      message.success(`${items.length} şahıs kaydı arşive eklendi.`)
      setBulkSahisText('')
      setBulkSahisOpen(false)
      setSahisPage(1)
      loadSahisler(1, sahisPageSize, sahisQuery, sahisDateRange)
    } catch (err: any) {
      message.error('Toplu ekleme başarısız: ' + (err?.message || ''))
    }
  }

  const handleDeleteSahis = async (ids: string[]) => {
    if (!ids.length) return
    try {
      await axios.post(`/api/collection/${AB_COLL_SAHIS}/bulk-delete`, {
        ids,
        kullanici: aktifKullanici,
      })
      setSelectedSahisIds([])
      message.success(`${ids.length} şahıs kaydı silindi.`)
      loadSahisler(sahisPage, sahisPageSize, sahisQuery, sahisDateRange)
    } catch {
      message.error('Şahıs silme işlemi başarısız.')
    }
  }

  // ── Tablo Sütunları (Delil Listesi & Bitenlerin Listesi) ──
  const buildDosyaColumns = (isBiten: boolean) => {
    const cols: any[] = [
      {
        title: '#',
        key: 'idx',
        width: 48,
        align: 'center',
        render: (_: any, __: any, index: number) => index + 1,
      },
      {
        title: isBiten ? 'Geliş / Bitiş' : 'Geliş Tarihi',
        key: 'tarih',
        width: 112,
        render: (_: any, r: ABDosyaKaydi) => (
          <div style={{ fontSize: 12 }}>
            <div>{normalizeTrDateStr(r.gelis_tarihi) || '—'}</div>
            {isBiten && r.bitis_tarihi && (
              <div style={{ color: '#52c41a', fontWeight: 600 }}>
                ✓ {normalizeTrDateStr(r.bitis_tarihi)}
              </div>
            )}
          </div>
        ),
      },
      {
        title: 'Birim',
        dataIndex: 'birim',
        key: 'birim',
        width: 150,
        render: (v: string) => <span style={{ fontWeight: 600 }}>{v || '—'}</span>,
      },
    ]

    if (isBiten) {
      cols.push({
        title: 'Evrak Rafı',
        dataIndex: 'evrak_rafi',
        key: 'evrak_rafi',
        width: 90,
        align: 'center',
        render: (v: string) =>
          v ? <Tag color="geekblue" style={{ fontWeight: 700 }}>Raf: {v}</Tag> : <span style={{ color: tc.textMuted }}>—</span>,
      })
    }

    cols.push(
      {
        title: 'Sor. Sayısı',
        dataIndex: 'sorusturma_no',
        key: 'sorusturma_no',
        width: 120,
        render: (v: string) => <span style={{ fontFamily: 'monospace' }}>{v || '—'}</span>,
      },
      {
        title: 'Şüpheli / T.C.',
        key: 'supheli',
        width: 175,
        render: (_: any, r: ABDosyaKaydi) => (
          <div>
            <div style={{ fontWeight: 600 }}>{r.supheli || '—'}</div>
            {r.tc_kimlik && (
              <div style={{ fontSize: 11, color: tc.textSecondary, fontFamily: 'monospace' }}>
                {r.tc_kimlik}
              </div>
            )}
          </div>
        ),
      },
      {
        title: 'Açıklama',
        dataIndex: 'aciklama',
        key: 'aciklama',
        ellipsis: true,
        render: (v: string, r: ABDosyaKaydi) => (
          <div>
            <span>{v || '—'}</span>
            {r.baskanliga_gonderildi && (
              <Tag color="magenta" style={{ marginLeft: 6, fontSize: 10 }}>
                Başkanlığa Gönderildi
              </Tag>
            )}
          </div>
        ),
      },
      {
        title: 'MOBİL',
        children: [
          { title: 'Tel', dataIndex: 'cep_telefonu', width: 52, align: 'center', render: (v: number) => (toNum(v) ? <b>{v}</b> : '·') },
          { title: 'Sim', dataIndex: 'sim_kart', width: 52, align: 'center', render: (v: number) => (toNum(v) ? <b>{v}</b> : '·') },
          { title: 'H.Kart', dataIndex: 'mobil_hafiza_karti', width: 60, align: 'center', render: (v: number) => (toNum(v) ? <b>{v}</b> : '·') },
          { title: 'Tab', dataIndex: 'tablet', width: 52, align: 'center', render: (v: number) => (toNum(v) ? <b>{v}</b> : '·') },
        ],
      },
      {
        title: 'VERİ',
        children: [
          { title: 'PC', dataIndex: 'pc', width: 48, align: 'center', render: (v: number) => (toNum(v) ? <b>{v}</b> : '·') },
          { title: 'HDD', dataIndex: 'hdd', width: 52, align: 'center', render: (v: number) => (toNum(v) ? <b>{v}</b> : '·') },
          { title: 'Flash', dataIndex: 'flash_disk', width: 54, align: 'center', render: (v: number) => (toNum(v) ? <b>{v}</b> : '·') },
          { title: 'H.Kart', dataIndex: 'veri_hafiza_karti', width: 60, align: 'center', render: (v: number) => (toNum(v) ? <b>{v}</b> : '·') },
          { title: 'DVR', dataIndex: 'dvr', width: 52, align: 'center', render: (v: number) => (toNum(v) ? <b>{v}</b> : '·') },
          {
            title: 'Diğer',
            key: 'diger_veri',
            width: 58,
            align: 'center',
            render: (_: any, r: ABDosyaKaydi) => {
              const d = toNum(r.fotograf_makinesi) + toNum(r.cd_dvd_disket) + toNum(r.mp3_navigasyon_diger)
              return d ? <b>{d}</b> : '·'
            },
          },
        ],
      },
      {
        title: 'Toplam',
        key: 'toplam',
        width: 72,
        align: 'center',
        render: (_: any, r: ABDosyaKaydi) => (
          <Tag color="cyan" style={{ fontWeight: 700, margin: 0 }}>
            {calcDosyaGenelToplam(r)}
          </Tag>
        ),
      },
      {
        title: 'Durum',
        key: 'durum',
        width: 120,
        align: 'center',
        render: (_: any, r: ABDosyaKaydi) => {
          const m = AB_DURUM_META[r.durum] || AB_DURUM_META.beklemede
          const im = AB_IMAJ_META[r.imaj_durumu || 'belirtilmedi']
          return (
            <div>
              <Tag color={m.color} style={{ margin: 0 }}>{m.label}</Tag>
              {r.imaj_durumu && r.imaj_durumu !== 'belirtilmedi' && (
                <div style={{ marginTop: 3 }}>
                  <Tag color={im.color} style={{ fontSize: 10, margin: 0 }}>{im.label}</Tag>
                </div>
              )}
            </div>
          )
        },
      },
      {
        title: 'İşlem',
        key: 'actions',
        width: isBiten ? 115 : 145,
        fixed: 'right',
        align: 'center',
        render: (_: any, r: ABDosyaKaydi) => (
          <Space size={4}>
            {!isBiten ? (
              <Tooltip title="İncelemeyi Tamamla & Bitenlerin Listesine Aktar">
                <Button
                  size="small"
                  type="primary"
                  style={{ background: '#52c41a', borderColor: '#52c41a' }}
                  icon={<CheckCircleOutlined />}
                  onClick={() => openCompleteModal(r)}
                />
              </Tooltip>
            ) : (
              <Tooltip title="Delil Listesine (İnceleniyor) Geri Al">
                <Button
                  size="small"
                  icon={<RollbackOutlined />}
                  onClick={() => handleReopenDosya(r)}
                />
              </Tooltip>
            )}
            <Tooltip title="Düzenle">
              <Button size="small" icon={<EditOutlined />} onClick={() => openEditDosyaModal(r)} />
            </Tooltip>
            <Popconfirm
              title="Bu dosya kaydı silinsin mi?"
              okText="Sil"
              cancelText="İptal"
              onConfirm={() => handleDeleteDosya([r.id])}
            >
              <Button size="small" danger icon={<DeleteOutlined />} />
            </Popconfirm>
          </Space>
        ),
      }
    )

    return cols
  }

  // Delil & Biten sekmesi ortak filtre ve tablo alanı
  const renderDosyaTabContent = (isBiten: boolean) => (
    <div style={{ display: 'flex', flexDirection: 'column', gap: 12 }}>
      {/* Üst Filtre ve Aksiyon Çubuğu */}
      <div style={{ display: 'flex', flexWrap: 'wrap', justifyContent: 'space-between', gap: 10 }}>
        <Space wrap>
          <Input
            allowClear
            placeholder="Birim, Sor. No, Şüpheli, T.C., Raf ara..."
            prefix={<SearchOutlined />}
            value={dosyaSearch}
            onChange={(e) => setDosyaSearch(e.target.value)}
            style={{ width: 260 }}
          />
          <Select
            value={birimFilter}
            onChange={setBirimFilter}
            style={{ width: 190 }}
            showSearch
            options={[
              { value: 'TUMU', label: 'Tüm Birimler' },
              ...birimOptions.map((b) => ({ value: b, label: b })),
            ]}
          />
          {!isBiten && (
            <Select
              value={durumFilter}
              onChange={setDurumFilter}
              style={{ width: 155 }}
              options={[
                { value: 'TUMU', label: 'Tüm Durumlar' },
                { value: 'beklemede', label: 'Beklemede' },
                { value: 'inceleniyor', label: 'İnceleniyor' },
                { value: 'iade', label: 'İade / İmaj Alınmadı' },
              ]}
            />
          )}
          <RangePicker
            format="DD.MM.YYYY"
            value={dateRange as any}
            onChange={(vals) => setDateRange(vals as any)}
            placeholder={['Başlangıç Tarihi', 'Bitiş Tarihi']}
          />
        </Space>

        <Space wrap>
          {selectedDosyaIds.length > 0 && (
            <Popconfirm
              title={`Seçili ${selectedDosyaIds.length} kayıt silinsin mi?`}
              okText="Sil"
              cancelText="İptal"
              onConfirm={() => handleDeleteDosya(selectedDosyaIds.map(String))}
            >
              <Button danger icon={<DeleteOutlined />}>
                Seçilenleri Sil ({selectedDosyaIds.length})
              </Button>
            </Popconfirm>
          )}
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
            type="primary"
            icon={<PlusOutlined />}
            style={{ background: '#13c2c2', borderColor: '#13c2c2' }}
            onClick={() => openNewDosyaModal(isBiten ? 'biten' : 'delil')}
          >
            {isBiten ? 'Biten Dosya Kaydı Ekle' : 'Yeni Delil / Dosya Kaydı'}
          </Button>
        </Space>
      </div>

      {/* Özet Şeridi */}
      <Row gutter={[12, 12]}>
        <Col xs={12} md={6}>
          <Card size="small">
            <Statistic title="Listelenen Dosya" value={dosyaOzet.adet} valueStyle={{ fontSize: 18, fontWeight: 700 }} />
          </Card>
        </Col>
        <Col xs={12} md={6}>
          <Card size="small">
            <Statistic
              title="Mobil Materyal Toplamı"
              value={dosyaOzet.mobil}
              valueStyle={{ fontSize: 18, fontWeight: 700, color: '#13c2c2' }}
            />
          </Card>
        </Col>
        <Col xs={12} md={6}>
          <Card size="small">
            <Statistic
              title="Veri Materyal Toplamı"
              value={dosyaOzet.veri}
              valueStyle={{ fontSize: 18, fontWeight: 700, color: '#1668dc' }}
            />
          </Card>
        </Col>
        <Col xs={12} md={6}>
          <Card size="small">
            <Statistic
              title="Genel Materyal Toplamı"
              value={dosyaOzet.toplam}
              valueStyle={{ fontSize: 18, fontWeight: 700, color: '#52c41a' }}
            />
          </Card>
        </Col>
      </Row>

      {/* Kayıt Tablosu */}
      <Table
        size="small"
        bordered
        rowKey="id"
        loading={loadingDosya}
        dataSource={filteredDosyalar}
        columns={buildDosyaColumns(isBiten)}
        scroll={{ x: 1300 }}
        rowSelection={{
          selectedRowKeys: selectedDosyaIds,
          onChange: setSelectedDosyaIds,
        }}
        pagination={{
          defaultPageSize: 20,
          showSizeChanger: true,
          showTotal: (t) => `Toplam ${t} kayıt`,
        }}
      />
    </div>
  )

  return (
    <div style={{ display: 'flex', flexDirection: 'column', gap: 14 }}>
      <Card size="small">
        <Tabs
          activeKey={activeTab}
          onChange={handleTabChange}
          items={[
            {
              key: 'delil',
              label: (
                <span>
                  <FolderOpenOutlined /> Delil Listesi (Aktif / Bekleyen:{' '}
                  <b>{dosyalar.filter((d) => d.liste_turu !== 'biten' && d.durum !== 'bitti').length}</b>)
                </span>
              ),
              children: renderDosyaTabContent(false),
            },
            {
              key: 'biten',
              label: (
                <span>
                  <InboxOutlined /> Bitenlerin Listesi (Evrak Raflı:{' '}
                  <b>{dosyalar.filter((d) => d.liste_turu === 'biten' || d.durum === 'bitti').length}</b>)
                </span>
              ),
              children: renderDosyaTabContent(true),
            },
            {
              key: 'tc',
              label: (
                <span>
                  <SafetyCertificateOutlined /> Rapor Tutulan Şahıslar Arşivi (TC:{' '}
                  <b>{formatNumberTr(sahisTotal)}</b>)
                </span>
              ),
              children: (
                <div style={{ display: 'flex', flexDirection: 'column', gap: 12 }}>
                  <Alert
                    type="info"
                    showIcon
                    message="Rapor Tutulan Şahıslar Arşivi ve İki Tarih Arası Şahıs Sorgulama"
                    description="Rapor tutulan şahıs kayıtları SQLite üzerinde indekslenmektedir. Ad Soyad veya 11 haneli T.C. Kimlik No ile anlık sorgulama yapabilir, iki tarih arasında rapor tutulan şahıs sayısını filtreleyebilirsiniz."
                  />

                  <div style={{ display: 'flex', flexWrap: 'wrap', justifyContent: 'space-between', gap: 10 }}>
                    <Space wrap>
                      <Input
                        allowClear
                        placeholder="Ad Soyad, T.C. Kimlik No, Birim veya Sor. No ara..."
                        prefix={<SearchOutlined />}
                        value={sahisQuery}
                        onChange={(e) => {
                          setSahisQuery(e.target.value)
                          setSahisPage(1)
                        }}
                        style={{ width: 320 }}
                      />
                      <RangePicker
                        format="DD.MM.YYYY"
                        value={sahisDateRange as any}
                        onChange={(vals) => {
                          setSahisDateRange(vals as any)
                          setSahisPage(1)
                        }}
                        placeholder={['Rapor Başlangıç', 'Rapor Bitiş']}
                      />
                      <Tag color="purple" style={{ padding: '4px 10px', fontSize: 13 }}>
                        Eşleşen Şahıs Kaydı: <b>{formatNumberTr(sahisTotal)}</b>
                      </Tag>
                    </Space>

                    <Space wrap>
                      {selectedSahisIds.length > 0 && (
                        <Popconfirm
                          title={`Seçili ${selectedSahisIds.length} şahıs kaydı silinsin mi?`}
                          okText="Sil"
                          cancelText="İptal"
                          onConfirm={() => handleDeleteSahis(selectedSahisIds.map(String))}
                        >
                          <Button danger icon={<DeleteOutlined />}>
                            Seçilenleri Sil ({selectedSahisIds.length})
                          </Button>
                        </Popconfirm>
                      )}
                      <Button icon={<CopyOutlined />} onClick={() => setBulkSahisOpen(true)}>
                        Toplu Yapıştır / Ekle
                      </Button>
                      <Button
                        type="primary"
                        icon={<UserAddOutlined />}
                        style={{ background: '#13c2c2', borderColor: '#13c2c2' }}
                        onClick={openNewSahisModal}
                      >
                        Şahıs Ekle
                      </Button>
                    </Space>
                  </div>

                  <Table
                    size="small"
                    bordered
                    rowKey="id"
                    loading={sahisLoading}
                    dataSource={sahisItems}
                    rowSelection={{
                      selectedRowKeys: selectedSahisIds,
                      onChange: setSelectedSahisIds,
                    }}
                    pagination={{
                      current: sahisPage,
                      pageSize: sahisPageSize,
                      total: sahisTotal,
                      showSizeChanger: true,
                      pageSizeOptions: ['25', '50', '100', '250'],
                      showTotal: (t) => `Toplam ${formatNumberTr(t)} şahıs kaydı`,
                      onChange: (p, ps) => {
                        setSahisPage(p)
                        setSahisPageSize(ps)
                      },
                    }}
                    columns={[
                      {
                        title: 'S.No',
                        key: 'sno',
                        width: 70,
                        align: 'center',
                        render: (_: any, r: ABSahisRaporu, idx: number) =>
                          r.sira_no || (sahisPage - 1) * sahisPageSize + idx + 1,
                      },
                      {
                        title: 'Adı Soyadı',
                        dataIndex: 'ad_soyad',
                        key: 'ad_soyad',
                        render: (v: string) => <span style={{ fontWeight: 600 }}>{v || '—'}</span>,
                      },
                      {
                        title: 'T.C. Kimlik Numarası',
                        dataIndex: 'tc_kimlik',
                        key: 'tc_kimlik',
                        width: 175,
                        align: 'center',
                        render: (v: string) =>
                          v ? (
                            <Tag color="cyan" style={{ fontFamily: 'monospace', fontSize: 13 }}>
                              {v}
                            </Tag>
                          ) : (
                            <span style={{ color: tc.textMuted }}>—</span>
                          ),
                      },
                      {
                        title: 'Gönderen Birim',
                        dataIndex: 'birim',
                        key: 'birim',
                        width: 180,
                        render: (v: string) => v || <span style={{ color: tc.textMuted }}>—</span>,
                      },
                      {
                        title: 'Soruşturma No',
                        dataIndex: 'sorusturma_no',
                        key: 'sorusturma_no',
                        width: 140,
                        render: (v: string) => v || <span style={{ color: tc.textMuted }}>—</span>,
                      },
                      {
                        title: 'Rapor Tarihi',
                        dataIndex: 'rapor_tarihi',
                        key: 'rapor_tarihi',
                        width: 125,
                        align: 'center',
                        render: (v: string) => v || <span style={{ color: tc.textMuted }}>—</span>,
                      },
                      {
                        title: 'İşlem',
                        key: 'act',
                        width: 95,
                        align: 'center',
                        render: (_: any, r: ABSahisRaporu) => (
                          <Space size={4}>
                            <Button size="small" icon={<EditOutlined />} onClick={() => openEditSahisModal(r)} />
                            <Popconfirm
                              title="Bu şahıs kaydı silinsin mi?"
                              okText="Sil"
                              cancelText="İptal"
                              onConfirm={() => handleDeleteSahis([r.id])}
                            >
                              <Button size="small" danger icon={<DeleteOutlined />} />
                            </Popconfirm>
                          </Space>
                        ),
                      },
                    ]}
                  />
                </div>
              ),
            },
          ]}
        />
      </Card>

      {/* ── MODAL 1: Dosya & Materyal Ekle / Düzenle ── */}
      <Modal
        title={editingDosya ? 'Dosya ve Materyal Kaydını Düzenle' : 'Yeni Dosya ve Dijital Materyal Kaydı'}
        open={dosyaModalOpen}
        onCancel={() => setDosyaModalOpen(false)}
        onOk={handleSaveDosya}
        okText="Kaydet"
        cancelText="İptal"
        width={880}
        destroyOnClose
      >
        <Form form={dosyaForm} layout="vertical" size="middle">
          <Row gutter={12}>
            <Col xs={24} sm={8}>
              <Form.Item name="durum" label="Dosya Durumu" rules={[{ required: true }]}>
                <Select
                  options={[
                    { value: 'beklemede', label: 'Beklemede (Delil Listesi)' },
                    { value: 'inceleniyor', label: 'İnceleniyor (Delil Listesi)' },
                    { value: 'bitti', label: 'Tamamlandı (Bitenlerin Listesi)' },
                    { value: 'iade', label: 'İade / İmaj Alınmadı' },
                  ]}
                />
              </Form.Item>
            </Col>
            <Col xs={12} sm={8}>
              <Form.Item name="gelis_tarihi" label="Geliş Tarihi">
                <DatePicker format="DD.MM.YYYY" style={{ width: '100%' }} />
              </Form.Item>
            </Col>
            <Col xs={12} sm={8}>
              <Form.Item name="bitis_tarihi" label="Bitiş / Rapor Tarihi">
                <DatePicker format="DD.MM.YYYY" style={{ width: '100%' }} />
              </Form.Item>
            </Col>

            <Col xs={24} sm={9}>
              <Form.Item
                name="birim"
                label="Talep Eden Birim"
                rules={[{ required: true, message: 'Birim giriniz' }]}
              >
                <Select
                  showSearch
                  allowClear
                  placeholder="Birim seçin veya yeni birim adı yazın..."
                  options={groupedBirimOptions}
                  listHeight={360}
                  searchValue={birimSearchText}
                  onSearch={(val) => setBirimSearchText(val)}
                  onChange={() => setBirimSearchText('')}
                  filterOption={(input, option: any) =>
                    normTrSearch(String(option?.value || '')).includes(normTrSearch(input))
                  }
                  notFoundContent={
                    birimSearchText.trim() ? (
                      <div style={{ padding: '6px 8px', textAlign: 'center' }}>
                        <Button
                          type="primary"
                          size="small"
                          icon={<PlusOutlined />}
                          style={{ background: '#13c2c2', borderColor: '#13c2c2' }}
                          onMouseDown={(e) => e.preventDefault()}
                          onClick={() => handleAddCustomBirim(birimSearchText, 'dosya')}
                        >
                          &ldquo;{birimSearchText.trim()}&rdquo; Birimini Ekle
                        </Button>
                      </div>
                    ) : (
                      <span style={{ color: tc.textMuted, fontSize: 12 }}>Birim bulunamadı</span>
                    )
                  }
                  popupRender={(menu) => (
                    <>
                      {menu}
                      {birimSearchText.trim() && !allBirimNormSet.has(normTrSearch(birimSearchText)) && (
                        <>
                          <Divider style={{ margin: '6px 0' }} />
                          <div style={{ padding: '4px 8px 6px' }}>
                            <Button
                              type="dashed"
                              size="small"
                              block
                              icon={<PlusOutlined />}
                              style={{ borderColor: '#13c2c2', color: '#13c2c2' }}
                              onMouseDown={(e) => e.preventDefault()}
                              onClick={() => handleAddCustomBirim(birimSearchText, 'dosya')}
                            >
                              &ldquo;{birimSearchText.trim()}&rdquo; Birimini Listeye Ekle
                            </Button>
                          </div>
                        </>
                      )}
                    </>
                  )}
                />
              </Form.Item>
            </Col>
            <Col xs={12} sm={8}>
              <Form.Item name="sorusturma_no" label="Soruşturma / Esas Sayısı">
                <Input placeholder="Örn: 2026/2601" />
              </Form.Item>
            </Col>
            <Col xs={12} sm={7}>
              <Form.Item name="evrak_rafi" label="Evrak Rafı (Bitenler)">
                <Input placeholder="Örn: 35" />
              </Form.Item>
            </Col>

            <Col xs={24} sm={9}>
              <Form.Item name="supheli" label="Şüpheli Adı Soyadı">
                <Input placeholder="Ad Soyad" />
              </Form.Item>
            </Col>
            <Col xs={12} sm={8}>
              <Form.Item name="tc_kimlik" label="T.C. Kimlik Numarası">
                <Input
                  maxLength={11}
                  placeholder="11 haneli T.C."
                  onChange={(e) => checkTcInArchive(e.target.value)}
                />
              </Form.Item>
            </Col>
            <Col xs={12} sm={7}>
              <Form.Item name="imaj_durumu" label="İmaj Durumu">
                <Select
                  options={[
                    { value: 'belirtilmedi', label: 'Belirtilmedi' },
                    { value: 'alindi', label: 'İmajı Alındı' },
                    { value: 'alinmadi', label: 'İmajı Alınmadı' },
                  ]}
                />
              </Form.Item>
            </Col>
          </Row>

          {tcArchiveMatches.length > 0 && (
            <Alert
              type="warning"
              showIcon
              style={{ marginBottom: 12 }}
              message={`Bu T.C. Kimlik Numarasına ait Şahıs Rapor Arşivinde ${tcArchiveMatches.length} önceki kayıt bulundu: ${tcArchiveMatches
                .map((m) => `${m.ad_soyad}${m.sorusturma_no ? ` (${m.sorusturma_no})` : ''}`)
                .join(', ')}`}
            />
          )}

          <Row gutter={12}>
            <Col xs={24} sm={14}>
              <Form.Item name="aciklama" label="Açıklama / İşlem Notu">
                <Input placeholder="Örn: Flash Talep Edildi, İnceleme Tamamlandı..." />
              </Form.Item>
            </Col>
            <Col xs={24} sm={10}>
              <Form.Item label="Ek Seçenekler">
                <Space direction="vertical" size={2}>
                  <Form.Item name="baskanliga_gonderildi" valuePropName="checked" noStyle>
                    <Checkbox>Başkanlığa / Bölgeye Gönderildi</Checkbox>
                  </Form.Item>
                  {!editingDosya && (
                    <Form.Item name="tc_arsive_ekle" valuePropName="checked" noStyle>
                      <Checkbox>Şüpheliyi TC Şahıs Rapor Arşivine de ekle</Checkbox>
                    </Form.Item>
                  )}
                </Space>
              </Form.Item>
            </Col>
          </Row>

          <Divider titlePlacement="start" style={{ margin: '6px 0 12px' }}>
            📱 MOBİL MATERYAL SAYILARI
          </Divider>
          <Row gutter={12}>
            <Col xs={12} sm={6}>
              <Form.Item name="cep_telefonu" label="Cep Telefonu / PDA">
                <InputNumber min={0} style={{ width: '100%' }} />
              </Form.Item>
            </Col>
            <Col xs={12} sm={6}>
              <Form.Item name="sim_kart" label="SİM Kart">
                <InputNumber min={0} style={{ width: '100%' }} />
              </Form.Item>
            </Col>
            <Col xs={12} sm={6}>
              <Form.Item name="mobil_hafiza_karti" label="Hafıza Kartı (Mobil)">
                <InputNumber min={0} style={{ width: '100%' }} />
              </Form.Item>
            </Col>
            <Col xs={12} sm={6}>
              <Form.Item name="tablet" label="Tablet">
                <InputNumber min={0} style={{ width: '100%' }} />
              </Form.Item>
            </Col>
          </Row>

          <Divider titlePlacement="start" style={{ margin: '4px 0 12px' }}>
            💻 VERİ MATERYAL SAYILARI
          </Divider>
          <Row gutter={12}>
            <Col xs={12} sm={6}>
              <Form.Item name="pc" label="Bilgisayar / Laptop (PC)">
                <InputNumber min={0} style={{ width: '100%' }} />
              </Form.Item>
            </Col>
            <Col xs={12} sm={6}>
              <Form.Item name="hdd" label="Harddisk (HDD)">
                <InputNumber min={0} style={{ width: '100%' }} />
              </Form.Item>
            </Col>
            <Col xs={12} sm={6}>
              <Form.Item name="flash_disk" label="Flash Bellek">
                <InputNumber min={0} style={{ width: '100%' }} />
              </Form.Item>
            </Col>
            <Col xs={12} sm={6}>
              <Form.Item name="veri_hafiza_karti" label="Hafıza Kartı (Veri)">
                <InputNumber min={0} style={{ width: '100%' }} />
              </Form.Item>
            </Col>
            <Col xs={12} sm={6}>
              <Form.Item name="dvr" label="Güvenlik Kayıt (DVR)">
                <InputNumber min={0} style={{ width: '100%' }} />
              </Form.Item>
            </Col>
            <Col xs={12} sm={6}>
              <Form.Item name="fotograf_makinesi" label="Fotoğraf Mak. / Kamera">
                <InputNumber min={0} style={{ width: '100%' }} />
              </Form.Item>
            </Col>
            <Col xs={12} sm={6}>
              <Form.Item name="cd_dvd_disket" label="CD / DVD / Disket">
                <InputNumber min={0} style={{ width: '100%' }} />
              </Form.Item>
            </Col>
            <Col xs={12} sm={6}>
              <Form.Item name="mp3_navigasyon_diger" label="MP3 / Navigasyon / Diğer">
                <InputNumber min={0} style={{ width: '100%' }} />
              </Form.Item>
            </Col>
          </Row>

          <div
            style={{
              padding: '8px 14px',
              borderRadius: 6,
              background: tc.bgElevated,
              border: `1px solid ${tc.border}`,
              display: 'flex',
              justifyContent: 'space-between',
              fontSize: 13,
            }}
          >
            <span>
              Mobil Toplam: <b style={{ color: '#13c2c2' }}>{modalMobilTop}</b>
            </span>
            <span>
              Veri Toplam: <b style={{ color: '#1668dc' }}>{modalVeriTop}</b>
            </span>
            <span>
              Genel Materyal Toplamı:{' '}
              <b style={{ color: '#52c41a', fontSize: 15 }}>{modalMobilTop + modalVeriTop}</b>
            </span>
          </div>
        </Form>
      </Modal>

      {/* ── MODAL 2: Hızlı "Bittiye Aktar & Evrak Rafı Ata" ── */}
      <Modal
        title="İncelemeyi Tamamla — Bitenlerin Listesine Aktar"
        open={completeModalOpen}
        onCancel={() => setCompleteModalOpen(false)}
        onOk={handleConfirmComplete}
        okText="Tamamla ve Aktar"
        cancelText="İptal"
        width={480}
        destroyOnClose
      >
        {completingRecord && (
          <div style={{ marginBottom: 12, fontSize: 13 }}>
            <b>{completingRecord.birim}</b> — <span>{completingRecord.sorusturma_no}</span> • Şüpheli:{' '}
            <b>{completingRecord.supheli || '—'}</b> ({calcDosyaGenelToplam(completingRecord)} materyal)
          </div>
        )}
        <Form form={completeForm} layout="vertical">
          <Form.Item name="evrak_rafi" label="Evrak Raf Numarası">
            <Input placeholder="Örn: 35" autoFocus />
          </Form.Item>
          <Form.Item name="bitis_tarihi" label="Tamamlanma / Rapor Tarihi">
            <DatePicker format="DD.MM.YYYY" style={{ width: '100%' }} />
          </Form.Item>
          <Form.Item name="imaj_durumu" label="İmaj Durumu">
            <Select
              options={[
                { value: 'alindi', label: 'İmajı Alındı' },
                { value: 'alinmadi', label: 'İmajı Alınmadı' },
              ]}
            />
          </Form.Item>
          <Form.Item name="aciklama" label="Açıklama">
            <Input placeholder="BİTTİ / İnceleme Tamamlandı" />
          </Form.Item>
          {completingRecord?.supheli && (
            <Form.Item name="tc_arsive_ekle" valuePropName="checked">
              <Checkbox>
                Şüpheliyi ({completingRecord.supheli}) TC Şahıs Rapor Arşivine de ekle
              </Checkbox>
            </Form.Item>
          )}
        </Form>
      </Modal>

      {/* ── MODAL 3: Tekil Şahıs Ekle / Düzenle ── */}
      <Modal
        title={editingSahis ? 'Şahıs Rapor Kaydını Düzenle' : 'Rapor Tutulan Şahıs Ekle'}
        open={sahisModalOpen}
        onCancel={() => setSahisModalOpen(false)}
        onOk={handleSaveSahis}
        okText="Kaydet"
        cancelText="İptal"
        width={500}
        destroyOnClose
      >
        <Form form={sahisForm} layout="vertical">
          <Form.Item
            name="ad_soyad"
            label="Adı Soyadı"
            rules={[{ required: true, message: 'Ad Soyad zorunludur' }]}
          >
            <Input placeholder="Ad Soyad" />
          </Form.Item>
          <Form.Item name="tc_kimlik" label="T.C. Kimlik Numarası">
            <Input maxLength={11} placeholder="11 haneli T.C. Kimlik No" />
          </Form.Item>
          <Row gutter={12}>
            <Col span={12}>
              <Form.Item name="birim" label="Gönderen Birim">
                <Select
                  showSearch
                  allowClear
                  placeholder="Birim seçin veya yeni birim yazın..."
                  options={groupedBirimOptions}
                  listHeight={340}
                  searchValue={sahisBirimSearchText}
                  onSearch={(val) => setSahisBirimSearchText(val)}
                  onChange={() => setSahisBirimSearchText('')}
                  filterOption={(input, option: any) =>
                    normTrSearch(String(option?.value || '')).includes(normTrSearch(input))
                  }
                  notFoundContent={
                    sahisBirimSearchText.trim() ? (
                      <div style={{ padding: '6px 8px', textAlign: 'center' }}>
                        <Button
                          type="primary"
                          size="small"
                          icon={<PlusOutlined />}
                          style={{ background: '#13c2c2', borderColor: '#13c2c2' }}
                          onMouseDown={(e) => e.preventDefault()}
                          onClick={() => handleAddCustomBirim(sahisBirimSearchText, 'sahis')}
                        >
                          &ldquo;{sahisBirimSearchText.trim()}&rdquo; Birimini Ekle
                        </Button>
                      </div>
                    ) : (
                      <span style={{ color: tc.textMuted, fontSize: 12 }}>Birim bulunamadı</span>
                    )
                  }
                  popupRender={(menu) => (
                    <>
                      {menu}
                      {sahisBirimSearchText.trim() && !allBirimNormSet.has(normTrSearch(sahisBirimSearchText)) && (
                        <>
                          <Divider style={{ margin: '6px 0' }} />
                          <div style={{ padding: '4px 8px 6px' }}>
                            <Button
                              type="dashed"
                              size="small"
                              block
                              icon={<PlusOutlined />}
                              style={{ borderColor: '#13c2c2', color: '#13c2c2' }}
                              onMouseDown={(e) => e.preventDefault()}
                              onClick={() => handleAddCustomBirim(sahisBirimSearchText, 'sahis')}
                            >
                              &ldquo;{sahisBirimSearchText.trim()}&rdquo; Birimini Listeye Ekle
                            </Button>
                          </div>
                        </>
                      )}
                    </>
                  )}
                />
              </Form.Item>
            </Col>
            <Col span={12}>
              <Form.Item name="sorusturma_no" label="Soruşturma No">
                <Input placeholder="Örn: 2026/2601" />
              </Form.Item>
            </Col>
          </Row>
          <Form.Item name="rapor_tarihi" label="Rapor Tarihi">
            <DatePicker format="DD.MM.YYYY" style={{ width: '100%' }} />
          </Form.Item>
        </Form>
      </Modal>

      {/* ── MODAL 4: Toplu Şahıs Yapıştır / Ekle (Excel TC Sayfasından Kopyala-Yapıştır) ── */}
      <Modal
        title="Excel'den Toplu Şahıs & T.C. Yapıştır"
        open={bulkSahisOpen}
        onCancel={() => setBulkSahisOpen(false)}
        onOk={handleBulkSahisSave}
        okText="Arşive Ekle"
        cancelText="İptal"
        width={600}
      >
        <div style={{ marginBottom: 10, fontSize: 12, color: tc.textSecondary }}>
          Excel&apos;deki <b>Ad Soyad</b> ve <b>T.C. Kimlik</b> sütunlarını kopyalayıp doğrudan aşağıya yapıştırabilirsiniz (her satıra bir kişi).
        </div>
        <div style={{ marginBottom: 10 }}>
          <span style={{ marginRight: 8, fontSize: 13 }}>Varsayılan Rapor Tarihi:</span>
          <DatePicker
            format="DD.MM.YYYY"
            value={bulkSahisTarih}
            onChange={(d) => setBulkSahisTarih(d)}
          />
        </div>
        <Input.TextArea
          rows={10}
          value={bulkSahisText}
          onChange={(e) => setBulkSahisText(e.target.value)}
          placeholder={'Örnek:\nAHMET YILMAZ\t12345678901\nMEHMET KAYA\t10987654321'}
        />
      </Modal>

      {admin && (
        <ABAdminDataModal
          open={adminModalOpen}
          defaultTab="dosya"
          onClose={() => setAdminModalOpen(false)}
          onDataChanged={async () => {
            await loadDosyalar(true)
            await loadSahisler(1, sahisPageSize, sahisQuery, sahisDateRange)
          }}
        />
      )}
    </div>
  )
}
