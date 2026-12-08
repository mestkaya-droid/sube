import React, { useCallback, useEffect, useMemo, useState } from 'react'
import {
  AutoComplete,
  Button,
  Card,
  Col,
  DatePicker,
  Form,
  Input,
  InputNumber,
  Modal,
  Popconfirm,
  Row,
  Segmented,
  Select,
  Space,
  Spin,
  Switch,
  Table,
  Tag,
  Tooltip,
  Upload,
  message,
} from 'antd'
import {
  BarChartOutlined,
  BankOutlined,
  CalendarOutlined,
  DeleteOutlined,
  DownloadOutlined,
  EditOutlined,
  FileTextOutlined,
  NotificationOutlined,
  PlusOutlined,
  SearchOutlined,
  TeamOutlined,
  UploadOutlined,
} from '@ant-design/icons'
import dayjs from 'dayjs'
import { useAuthStore } from '../../store'
import { useThemeColors } from '../../utils/themeColors'
import {
  SIBERAY_AY_ISIMLERI,
  SIBERAY_TOKAT_ILCELERI,
  SIBERAY_VARSAYILAN_KONULAR,
  SIBERAY_VARSAYILAN_TURLER,
  SiberayEtkinlik,
  SiberayOkul,
  SiberayOkulTuru,
  SiberayPeriyotIstatistik,
  buildAylikIstatistik,
  buildGunlukIstatistik,
  buildHaftalikIstatistik,
  cleanSiberayEtkinlikTuru,
  cleanSiberayTurkishText,
  exportSiberayKurumsalExcel,
  formatNumberTr,
  formatSiberayDateDisplay,
  inferSiberayIlce,
  loadSiberayData,
  parseSiberayExcelFile,
  saveSiberayEtkinlikler,
  saveSiberayOkullar,
} from './siberayTypesAndHelpers'

type MainTab = 'etkinlikler' | 'istatistik' | 'okullar'
type StatGranularity = 'gunluk' | 'haftalik' | 'aylik'

export default function AISiberay() {
  const tc = useThemeColors()
  const user = useAuthStore((s) => s.user)
  const aktifKullanici = cleanSiberayTurkishText(user?.full_name || user?.username || '', {
    isCoordinator: true,
  })

  const [loading, setLoading] = useState(true)
  const [saving, setSaving] = useState(false)
  const [etkinlikler, setEtkinlikler] = useState<SiberayEtkinlik[]>([])
  const [okullar, setOkullar] = useState<SiberayOkul[]>([])

  // Sekme & İstatistik Periyodu
  const [activeTab, setActiveTab] = useState<MainTab>('etkinlikler')
  const [statPeriod, setStatPeriod] = useState<StatGranularity>('aylik')

  // Filtreler
  const [yilFilter, setYilFilter] = useState<string>('TUMU')
  const [ayFilter, setAyFilter] = useState<string>('TUMU')
  const [yerFilter, setYerFilter] = useState<string>('TUMU')
  const [turFilter, setTurFilter] = useState<string>('TUMU')
  const [dateRange, setDateRange] = useState<[dayjs.Dayjs | null, dayjs.Dayjs | null] | null>(null)
  const [searchText, setSearchText] = useState<string>('')

  // Okul Rehberi Filtreleri
  const [okulTurFilter, setOkulTurFilter] = useState<string>('TUMU')
  const [okulSearch, setOkulSearch] = useState<string>('')

  // Faaliyet Ekle / Düzenle Modalı
  const [modalOpen, setModalOpen] = useState(false)
  const [modalMultiDay, setModalMultiDay] = useState(false)
  const [editingEvent, setEditingEvent] = useState<SiberayEtkinlik | null>(null)
  const [editForm] = Form.useForm()

  // Okul Ekle/Düzenle Modalı
  const [okulModalOpen, setOkulModalOpen] = useState(false)
  const [editingOkul, setEditingOkul] = useState<SiberayOkul | null>(null)
  const [okulForm] = Form.useForm()

  const refreshAll = useCallback(async (force = false) => {
    setLoading(true)
    try {
      const res = await loadSiberayData(force)
      setEtkinlikler(res.etkinlikler)
      setOkullar(res.okullar)
    } finally {
      setLoading(false)
    }
  }, [])

  useEffect(() => {
    refreshAll()
  }, [refreshAll])

  // Otomatik tamamlama seçenekleri
  const availableYears = useMemo(() => {
    const s = new Set<number>()
    etkinlikler.forEach((e) => {
      const y = Number(String(e.tarih || '').slice(0, 4)) || e.yil
      if (y) s.add(y)
    })
    return Array.from(s).sort((a, b) => b - a)
  }, [etkinlikler])

  const availableTurler = useMemo(() => {
    const s = new Set<string>(SIBERAY_VARSAYILAN_TURLER)
    etkinlikler.forEach((e) => {
      if (e.etkinlik_turu) s.add(e.etkinlik_turu)
    })
    return Array.from(s)
  }, [etkinlikler])

  const egitimKonusuOptions = useMemo(() => {
    const seen = new Set<string>()
    const list: { value: string }[] = []
    SIBERAY_VARSAYILAN_KONULAR.forEach((k) => {
      seen.add(k.toLocaleLowerCase('tr-TR'))
      list.push({ value: k })
    })
    etkinlikler.forEach((e) => {
      if (!e.egitim_konusu) return
      const key = e.egitim_konusu.toLocaleLowerCase('tr-TR')
      if (!seen.has(key)) {
        seen.add(key)
        list.push({ value: e.egitim_konusu })
      }
    })
    return list
  }, [etkinlikler])

  // Filtrelenmiş Etkinlikler
  const filteredEvents = useMemo(() => {
    const q = searchText.trim().toLocaleLowerCase('tr-TR')
    const rStart = dateRange?.[0] ? dateRange[0].startOf('day').format('YYYY-MM-DD') : ''
    const rEnd = dateRange?.[1] ? dateRange[1].endOf('day').format('YYYY-MM-DD') : ''

    return etkinlikler.filter((e) => {
      const y = String(e.tarih || '').slice(0, 4)
      const m = String(Number(String(e.tarih || '').slice(5, 7)))
      if (yilFilter !== 'TUMU' && y !== yilFilter) return false
      if (ayFilter !== 'TUMU' && m !== ayFilter) return false
      if (yerFilter !== 'TUMU') {
        const ey = e.etkinlik_yeri || inferSiberayIlce(e.okul_adi, e.birimler)
        if (ey !== yerFilter) return false
      }
      if (turFilter !== 'TUMU') {
        const et = e.etkinlik_turu || 'Belirtilmedi'
        if (et !== turFilter) return false
      }
      if (rStart && rEnd) {
        const bEnd = e.bitis_tarihi || e.tarih
        if (bEnd < rStart || e.tarih > rEnd) return false
      }
      if (q) {
        const ey = e.etkinlik_yeri || inferSiberayIlce(e.okul_adi, e.birimler)
        const hay = `${e.okul_adi} ${ey} ${e.koordinator} ${e.egitim_konusu || ''} ${e.birimler} ${e.etkinlik_turu} ${formatSiberayDateDisplay(e.tarih, e.bitis_tarihi)}`.toLocaleLowerCase('tr-TR')
        if (!hay.includes(q)) return false
      }
      return true
    })
  }, [etkinlikler, yilFilter, ayFilter, yerFilter, turFilter, dateRange, searchText])

  // KPI Toplamları
  const summaryTotals = useMemo(() => {
    let kisi = 0
    let brosur = 0
    let afis = 0
    filteredEvents.forEach((e) => {
      kisi += Number(e.kisi_sayisi || 0)
      brosur += Number(e.brosur || 0)
      afis += Number(e.afis || 0)
    })
    return { count: filteredEvents.length, kisi, brosur, afis }
  }, [filteredEvents])

  // İstatistik Tabloları (Günlük / Haftalık / Aylık)
  const gunlukStats = useMemo(() => buildGunlukIstatistik(filteredEvents), [filteredEvents])
  const haftalikStats = useMemo(() => buildHaftalikIstatistik(filteredEvents), [filteredEvents])
  const aylikStats = useMemo(() => buildAylikIstatistik(filteredEvents), [filteredEvents])
  const activeStats =
    statPeriod === 'gunluk' ? gunlukStats : statPeriod === 'haftalik' ? haftalikStats : aylikStats

  // Etkinlik Türü ve Koordinatör Kırılımları
  const turBreakdown = useMemo(() => {
    const map = new Map<string, { tur: string; adet: number; kisi: number; brosur: number; afis: number }>()
    filteredEvents.forEach((e) => {
      const tur = e.etkinlik_turu || 'Belirtilmedi'
      const cur = map.get(tur) || { tur, adet: 0, kisi: 0, brosur: 0, afis: 0 }
      cur.adet += 1
      cur.kisi += Number(e.kisi_sayisi || 0)
      cur.brosur += Number(e.brosur || 0)
      cur.afis += Number(e.afis || 0)
      map.set(tur, cur)
    })
    return Array.from(map.values()).sort((a, b) => b.adet - a.adet)
  }, [filteredEvents])

  const koordinatorBreakdown = useMemo(() => {
    const map = new Map<string, { koordinator: string; adet: number; kisi: number }>()
    filteredEvents.forEach((e) => {
      const koor = e.koordinator || 'Belirtilmedi'
      const cur = map.get(koor) || { koordinator: koor, adet: 0, kisi: 0 }
      cur.adet += 1
      cur.kisi += Number(e.kisi_sayisi || 0)
      map.set(koor, cur)
    })
    return Array.from(map.values()).sort((a, b) => b.adet - a.adet)
  }, [filteredEvents])

  // Okul Başına Yapılan Etkinlik Sayısı
  const okulEventCounts = useMemo(() => {
    const m = new Map<string, number>()
    etkinlikler.forEach((e) => {
      const k = e.okul_adi.toLocaleLowerCase('tr-TR')
      m.set(k, (m.get(k) || 0) + 1)
    })
    return m
  }, [etkinlikler])

  const filteredOkullar = useMemo(() => {
    const q = okulSearch.trim().toLocaleLowerCase('tr-TR')
    return okullar.filter((o) => {
      if (okulTurFilter !== 'TUMU' && o.turu !== okulTurFilter) return false
      if (q) {
        const hay = `${o.okul_adi} ${o.adres} ${o.telefon}`.toLocaleLowerCase('tr-TR')
        if (!hay.includes(q)) return false
      }
      return true
    })
  }, [okullar, okulTurFilter, okulSearch])

  // ─── Veri Giriş (Hızlı Form & Modal) Kaydetme ──────────────────────────────
  const buildEventFromValues = (vals: any, existing?: SiberayEtkinlik | null, isMulti?: boolean): SiberayEtkinlik => {
    let tarihIso = dayjs().format('YYYY-MM-DD')
    let bitisIso = tarihIso
    if (isMulti && Array.isArray(vals.tarih_araligi) && vals.tarih_araligi[0]) {
      tarihIso = vals.tarih_araligi[0].format('YYYY-MM-DD')
      bitisIso = (vals.tarih_araligi[1] || vals.tarih_araligi[0]).format('YYYY-MM-DD')
    } else if (vals.tarih) {
      tarihIso = vals.tarih.format('YYYY-MM-DD')
      bitisIso = tarihIso
    }

    const okulAdi = cleanSiberayTurkishText(vals.okul_adi)
    const birimVal = cleanSiberayTurkishText(vals.birimler, { isHyphenSeparated: true })
    const yerVal = vals.etkinlik_yeri
      ? cleanSiberayTurkishText(vals.etkinlik_yeri)
      : inferSiberayIlce(okulAdi, birimVal)

    return {
      id: existing?.id || `siberay_etk_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
      sira_no: existing?.sira_no || etkinlikler.length + 1,
      tarih: tarihIso,
      bitis_tarihi: bitisIso,
      okul_adi: okulAdi,
      etkinlik_yeri: yerVal,
      kisi_sayisi: Number(vals.kisi_sayisi || 0),
      brosur: Number(vals.brosur || 0),
      afis: Number(vals.afis || 0),
      etkinlik_turu: cleanSiberayEtkinlikTuru(vals.etkinlik_turu),
      koordinator: cleanSiberayTurkishText(vals.koordinator, { isCoordinator: true }),
      egitim_konusu: cleanSiberayTurkishText(vals.egitim_konusu),
      birimler: birimVal,
      yil: Number(tarihIso.slice(0, 4)) || new Date().getFullYear(),
      ekleyen: existing?.ekleyen || aktifKullanici || 'Personel',
      kayit_zamani: new Date().toLocaleString('tr-TR'),
    }
  }

  const openNewEventModal = (prefillSchool?: string) => {
    setEditingEvent(null)
    setModalMultiDay(false)
    editForm.setFieldsValue({
      tarih: dayjs(),
      tarih_araligi: [dayjs(), dayjs()],
      okul_adi: prefillSchool || '',
      etkinlik_yeri: prefillSchool ? inferSiberayIlce(prefillSchool) : 'Merkez',
      kisi_sayisi: 0,
      brosur: 0,
      afis: 0,
      etkinlik_turu: 'Konferans',
      koordinator: '',
      egitim_konusu: '',
      birimler: '',
    })
    setModalOpen(true)
  }

  const openEditEventModal = (rec: SiberayEtkinlik) => {
    const isMulti = Boolean(rec.bitis_tarihi && rec.bitis_tarihi !== rec.tarih)
    setEditingEvent(rec)
    setModalMultiDay(isMulti)
    editForm.setFieldsValue({
      tarih: dayjs(rec.tarih),
      tarih_araligi: [dayjs(rec.tarih), dayjs(rec.bitis_tarihi || rec.tarih)],
      okul_adi: rec.okul_adi,
      etkinlik_yeri: rec.etkinlik_yeri || inferSiberayIlce(rec.okul_adi, rec.birimler),
      kisi_sayisi: rec.kisi_sayisi,
      brosur: rec.brosur,
      afis: rec.afis,
      etkinlik_turu: rec.etkinlik_turu,
      koordinator: rec.koordinator,
      egitim_konusu: rec.egitim_konusu || '',
      birimler: rec.birimler,
    })
    setModalOpen(true)
  }

  const handleModalSave = async () => {
    try {
      const vals = await editForm.validateFields()
      setSaving(true)
      const rec = buildEventFromValues(vals, editingEvent, modalMultiDay)
      const updated = editingEvent
        ? etkinlikler.map((x) => (x.id === editingEvent.id ? rec : x))
        : [rec, ...etkinlikler]
      const next = await saveSiberayEtkinlikler(updated)
      setEtkinlikler(next)
      setModalOpen(false)
      message.success(editingEvent ? 'Faaliyet güncellendi.' : 'Yeni faaliyet eklendi.')
    } catch (err: any) {
      if (!err?.errorFields) message.error('Kayıt sırasında hata oluştu.')
    } finally {
      setSaving(false)
    }
  }

  const handleDeleteEvent = async (id: string) => {
    setSaving(true)
    try {
      const next = await saveSiberayEtkinlikler(etkinlikler.filter((e) => e.id !== id))
      setEtkinlikler(next)
      message.success('Faaliyet kaydı silindi.')
    } catch {
      message.error('Silme işlemi başarısız oldu.')
    } finally {
      setSaving(false)
    }
  }

  // Excel İçe Aktar
  const handleExcelUpload = async (file: File) => {
    setSaving(true)
    try {
      const buf = await file.arrayBuffer()
      const parsed = parseSiberayExcelFile(buf)
      if (parsed.etkinlikler.length === 0 && parsed.okullar.length === 0) {
        message.warning('Excel dosyasında uygun SİBERAY faaliyeti veya okul kaydı bulunamadı.')
        return false
      }

      let addedEvents = 0
      if (parsed.etkinlikler.length > 0) {
        const sigSet = new Set(
          etkinlikler.map(
            (e) => `${e.tarih}|${e.okul_adi.toLocaleLowerCase('tr-TR')}|${e.kisi_sayisi}`
          )
        )
        const newOnes = parsed.etkinlikler.filter((e) => {
          const sig = `${e.tarih}|${e.okul_adi.toLocaleLowerCase('tr-TR')}|${e.kisi_sayisi}`
          if (sigSet.has(sig)) return false
          sigSet.add(sig)
          return true
        })
        addedEvents = newOnes.length
        if (newOnes.length > 0) {
          const nextEtk = await saveSiberayEtkinlikler([...newOnes, ...etkinlikler])
          setEtkinlikler(nextEtk)
        }
      }

      let addedSchools = 0
      if (parsed.okullar.length > 0) {
        const schoolSet = new Set(okullar.map((o) => o.okul_adi.toLocaleLowerCase('tr-TR')))
        const newSchools = parsed.okullar.filter((o) => {
          const k = o.okul_adi.toLocaleLowerCase('tr-TR')
          if (schoolSet.has(k)) return false
          schoolSet.add(k)
          return true
        })
        addedSchools = newSchools.length
        if (newSchools.length > 0) {
          const nextOkul = await saveSiberayOkullar([...okullar, ...newSchools])
          setOkullar(nextOkul)
        }
      }

      message.success(
        `Excel Türkçe kurallarına göre işlendi: ${addedEvents} yeni faaliyet, ${addedSchools} yeni okul eklendi.`
      )
    } catch {
      message.error('Excel dosyası okunurken hata oluştu.')
    } finally {
      setSaving(false)
    }
    return false
  }

  // Okul Ekle / Düzenle
  const openOkulModal = (okul?: SiberayOkul) => {
    setEditingOkul(okul || null)
    okulForm.setFieldsValue(
      okul
        ? { turu: okul.turu, okul_adi: okul.okul_adi, adres: okul.adres, telefon: okul.telefon }
        : { turu: 'Lise', okul_adi: '', adres: '', telefon: '' }
    )
    setOkulModalOpen(true)
  }

  const handleOkulSave = async () => {
    try {
      const vals = await okulForm.validateFields()
      setSaving(true)
      const rec: SiberayOkul = {
        id: editingOkul?.id || `siberay_okul_${Date.now()}`,
        sira_no: editingOkul?.sira_no || okullar.length + 1,
        turu: vals.turu as SiberayOkulTuru,
        okul_adi: cleanSiberayTurkishText(vals.okul_adi),
        adres: cleanSiberayTurkishText(vals.adres),
        telefon: String(vals.telefon || '').trim(),
      }
      const list = editingOkul
        ? okullar.map((o) => (o.id === editingOkul.id ? rec : o))
        : [...okullar, rec]
      const next = await saveSiberayOkullar(list)
      setOkullar(next)
      setOkulModalOpen(false)
      message.success(editingOkul ? 'Okul bilgisi güncellendi.' : 'Okul rehbere eklendi.')
    } catch (err: any) {
      if (!err?.errorFields) message.error('Okul kaydedilemedi.')
    } finally {
      setSaving(false)
    }
  }

  const handleDeleteOkul = async (id: string) => {
    const next = await saveSiberayOkullar(okullar.filter((o) => o.id !== id))
    setOkullar(next)
    message.success('Okul rehberden silindi.')
  }

  const hasActiveFilters =
    yilFilter !== 'TUMU' ||
    ayFilter !== 'TUMU' ||
    yerFilter !== 'TUMU' ||
    turFilter !== 'TUMU' ||
    Boolean(dateRange) ||
    Boolean(searchText)

  if (loading) {
    return (
      <div style={{ padding: 64, textAlign: 'center' }}>
        <Spin size="large" />
      </div>
    )
  }

  const eventColumns = [
    {
      title: 'Sıra',
      width: 50,
      align: 'center' as const,
      render: (_: any, __: SiberayEtkinlik, idx: number) => (
        <span style={{ color: tc.textSecondary, fontVariantNumeric: 'tabular-nums' }}>{idx + 1}</span>
      ),
    },
    {
      title: 'TARİH',
      dataIndex: 'tarih',
      width: 108,
      align: 'center' as const,
      sorter: (a: SiberayEtkinlik, b: SiberayEtkinlik) => a.tarih.localeCompare(b.tarih),
      render: (_: string, r: SiberayEtkinlik) => (
        <span style={{ fontWeight: 600, fontVariantNumeric: 'tabular-nums', whiteSpace: 'nowrap' }}>
          {formatSiberayDateDisplay(r.tarih, r.bitis_tarihi)}
        </span>
      ),
    },
    {
      title: 'OKUL / KURUM ADI',
      dataIndex: 'okul_adi',
      width: 280,
      render: (v: string) => (
        <span style={{ fontWeight: 600, lineHeight: 1.4, display: 'inline-block', wordBreak: 'break-word' }}>{v}</span>
      ),
    },
    {
      title: 'ETKİNLİK YERİ',
      dataIndex: 'etkinlik_yeri',
      width: 112,
      align: 'center' as const,
      render: (v: string, r: SiberayEtkinlik) => {
        const yer = v || inferSiberayIlce(r.okul_adi, r.birimler)
        return (
          <Tag color={yer === 'Merkez' ? 'default' : 'blue'} style={{ margin: 0, whiteSpace: 'nowrap' }}>
            {yer === 'Merkez' ? 'Tokat Merkez' : yer}
          </Tag>
        )
      },
    },
    {
      title: 'KİŞİ SAYISI',
      dataIndex: 'kisi_sayisi',
      width: 98,
      align: 'center' as const,
      sorter: (a: SiberayEtkinlik, b: SiberayEtkinlik) => a.kisi_sayisi - b.kisi_sayisi,
      render: (v: number) => (
        <Tag
          color="green"
          style={{ fontWeight: 700, fontSize: 13, margin: 0, minWidth: 44, textAlign: 'center', fontVariantNumeric: 'tabular-nums' }}
        >
          {formatNumberTr(v)}
        </Tag>
      ),
    },
    {
      title: 'BROŞÜR',
      dataIndex: 'brosur',
      width: 78,
      align: 'center' as const,
      sorter: (a: SiberayEtkinlik, b: SiberayEtkinlik) => a.brosur - b.brosur,
      render: (v: number) =>
        v > 0 ? (
          <b style={{ fontVariantNumeric: 'tabular-nums' }}>{formatNumberTr(v)}</b>
        ) : (
          <span style={{ opacity: 0.35 }}>0</span>
        ),
    },
    {
      title: 'AFİŞ',
      dataIndex: 'afis',
      width: 64,
      align: 'center' as const,
      sorter: (a: SiberayEtkinlik, b: SiberayEtkinlik) => a.afis - b.afis,
      render: (v: number) =>
        v > 0 ? (
          <b style={{ fontVariantNumeric: 'tabular-nums', color: '#fa8c16' }}>{formatNumberTr(v)}</b>
        ) : (
          <span style={{ opacity: 0.35 }}>0</span>
        ),
    },
    {
      title: 'ETKİNLİK TÜRÜ',
      dataIndex: 'etkinlik_turu',
      width: 150,
      align: 'center' as const,
      render: (v: string) =>
        v ? (
          <Tag
            style={{ margin: 0, whiteSpace: 'normal', lineHeight: 1.3, height: 'auto', padding: '2px 8px' }}
            color={
              v === 'Konferans'
                ? 'geekblue'
                : v.includes('Stand')
                  ? 'cyan'
                  : v.includes('SMS')
                    ? 'purple'
                    : 'gold'
            }
          >
            {v}
          </Tag>
        ) : (
          <span style={{ opacity: 0.35 }}>—</span>
        ),
    },
    {
      title: 'KOORDİNATÖR',
      dataIndex: 'koordinator',
      width: 165,
      render: (v: string) =>
        v ? <span style={{ fontSize: 13, wordBreak: 'break-word' }}>{v}</span> : <span style={{ opacity: 0.35 }}>—</span>,
    },
    {
      title: 'EĞİTİM KONUSU',
      dataIndex: 'egitim_konusu',
      width: 150,
      render: (v: string) =>
        v ? <span style={{ fontSize: 13, wordBreak: 'break-word' }}>{v}</span> : <span style={{ opacity: 0.35 }}>—</span>,
    },
    {
      title: 'BİRİMLER',
      dataIndex: 'birimler',
      width: 195,
      render: (v: string) =>
        v ? (
          <Tag
            style={{
              margin: 0,
              whiteSpace: 'normal',
              wordBreak: 'break-word',
              lineHeight: 1.35,
              height: 'auto',
              padding: '2px 8px',
              maxWidth: '100%',
            }}
          >
            {v}
          </Tag>
        ) : (
          <span style={{ opacity: 0.35 }}>—</span>
        ),
    },
    {
      title: 'İŞLEM',
      width: 82,
      align: 'center' as const,
      render: (_: any, r: SiberayEtkinlik) => (
        <Space size={4}>
          <Tooltip title="Düzenle">
            <Button size="small" icon={<EditOutlined />} onClick={() => openEditEventModal(r)} />
          </Tooltip>
          <Popconfirm
            title="Bu faaliyet kaydını silmek istediğinize emin misiniz?"
            okText="Sil"
            cancelText="İptal"
            onConfirm={() => handleDeleteEvent(r.id)}
          >
            <Button size="small" danger icon={<DeleteOutlined />} />
          </Popconfirm>
        </Space>
      ),
    },
  ]

  return (
    <div className="fade-in" style={{ display: 'flex', flexDirection: 'column', gap: 12 }}>
      {/* Üst Profesyonel 2 Satırlı Araç Çubuğu */}
      <Card size="small" style={{ borderTop: '3px solid #52c41a' }} styles={{ body: { padding: '10px 14px' } }}>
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
          <Space size={10} wrap align="center">
            <Segmented
              value={activeTab}
              onChange={(v) => setActiveTab(v as MainTab)}
              options={[
                { label: '📋 Veri Girişi & Faaliyetler', value: 'etkinlikler' },
                { label: '📊 İstatistik (Günlük / Haftalık / Aylık)', value: 'istatistik' },
                { label: `🏫 Okul Rehberi (${okullar.length})`, value: 'okullar' },
              ]}
            />
            {hasActiveFilters && activeTab !== 'okullar' && (
              <Button
                size="small"
                type="text"
                onClick={() => {
                  setYilFilter('TUMU')
                  setAyFilter('TUMU')
                  setYerFilter('TUMU')
                  setTurFilter('TUMU')
                  setDateRange(null)
                  setSearchText('')
                }}
              >
                Filtreleri Temizle
              </Button>
            )}
          </Space>

          <Space size={8} wrap>
            <Upload
              accept=".xlsx,.xls,.csv"
              showUploadList={false}
              beforeUpload={(file) => {
                void handleExcelUpload(file)
                return false
              }}
            >
              <Button icon={<UploadOutlined />} loading={saving}>
                Excel&apos;den Yükle
              </Button>
            </Upload>
            <Button
              icon={<DownloadOutlined />}
              onClick={() =>
                exportSiberayKurumsalExcel({
                  etkinlikler: filteredEvents,
                  okullar,
                  filtreAciklama:
                    yilFilter !== 'TUMU'
                      ? `${yilFilter}${ayFilter !== 'TUMU' ? ` / ${SIBERAY_AY_ISIMLERI[Number(ayFilter) - 1]}` : ''}`
                      : undefined,
                })
              }
            >
              Excel&apos;e Aktar
            </Button>
            <Button
              type="primary"
              icon={<PlusOutlined />}
              style={{ background: '#52c41a', borderColor: '#52c41a' }}
              onClick={() => openNewEventModal()}
            >
              Yeni Faaliyet Gir
            </Button>
          </Space>
        </div>

        {/* Alt Satır: Ortak Filtreler */}
        {activeTab !== 'okullar' ? (
          <div style={{ display: 'flex', flexWrap: 'wrap', alignItems: 'center', gap: 8, paddingTop: 10 }}>
            <Select
              value={yilFilter}
              onChange={setYilFilter}
              style={{ width: 125 }}
              options={[
                { value: 'TUMU', label: 'Tüm Yıllar' },
                ...availableYears.map((y) => ({ value: String(y), label: `${y} Yılı` })),
              ]}
            />
            <Select
              value={ayFilter}
              onChange={setAyFilter}
              style={{ width: 150 }}
              options={[
                { value: 'TUMU', label: 'Tüm Aylar' },
                ...SIBERAY_AY_ISIMLERI.map((ad, idx) => ({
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
              onChange={(vals) => setDateRange(vals as [dayjs.Dayjs | null, dayjs.Dayjs | null] | null)}
              style={{ width: 230 }}
            />
            <Select
              value={turFilter}
              onChange={setTurFilter}
              style={{ width: 175 }}
              options={[
                { value: 'TUMU', label: 'Tüm Etkinlik Türleri' },
                ...availableTurler.map((t) => ({ value: t, label: t })),
                { value: 'Belirtilmedi', label: 'Belirtilmedi' },
              ]}
            />
            <Select
              value={yerFilter}
              onChange={setYerFilter}
              style={{ width: 150 }}
              options={[
                { value: 'TUMU', label: 'Tüm İlçeler' },
                ...SIBERAY_TOKAT_ILCELERI.map((ilce) => ({
                  value: ilce,
                  label: ilce === 'Merkez' ? 'Tokat Merkez' : ilce,
                })),
              ]}
            />
            <Input
              allowClear
              placeholder="Okul adı, koordinatör veya birim ara..."
              prefix={<SearchOutlined />}
              value={searchText}
              onChange={(e) => setSearchText(e.target.value)}
              style={{ flex: '1 1 200px', minWidth: 180, maxWidth: 320 }}
            />
          </div>
        ) : (
          <div style={{ display: 'flex', flexWrap: 'wrap', alignItems: 'center', justifyContent: 'space-between', gap: 8, paddingTop: 10 }}>
            <Space wrap>
              <Select
                value={okulTurFilter}
                onChange={setOkulTurFilter}
                style={{ width: 160 }}
                options={[
                  { value: 'TUMU', label: 'Tüm Okul Türleri' },
                  { value: 'İlkokul', label: 'İlkokul' },
                  { value: 'Ortaokul', label: 'Ortaokul' },
                  { value: 'Lise', label: 'Lise' },
                  { value: 'Üniversite', label: 'Üniversite' },
                  { value: 'Diğer', label: 'Diğer' },
                ]}
              />
              <Input
                allowClear
                placeholder="Okul adı, adres veya telefon ara..."
                prefix={<SearchOutlined />}
                value={okulSearch}
                onChange={(e) => setOkulSearch(e.target.value)}
                style={{ width: 280 }}
              />
            </Space>
            <Button icon={<PlusOutlined />} onClick={() => openOkulModal()}>
              Rehbere Okul Ekle
            </Button>
          </div>
        )}
      </Card>

      {/* Özet KPI Kartları */}
      {activeTab !== 'okullar' && (
        <Row gutter={[12, 12]}>
          <Col xs={12} md={6}>
            <Card size="small" styles={{ body: { padding: '12px 16px' } }}>
              <div style={{ fontSize: 12, color: tc.textSecondary }}>Yapılan Etkinlik Sayısı</div>
              <div style={{ fontSize: 24, fontWeight: 800, color: '#52c41a', display: 'flex', alignItems: 'center', gap: 8 }}>
                <CalendarOutlined /> {formatNumberTr(summaryTotals.count)}
              </div>
            </Card>
          </Col>
          <Col xs={12} md={6}>
            <Card size="small" styles={{ body: { padding: '12px 16px' } }}>
              <div style={{ fontSize: 12, color: tc.textSecondary }}>Ulaşılan Kişi Sayısı</div>
              <div style={{ fontSize: 24, fontWeight: 800, color: '#1677ff', display: 'flex', alignItems: 'center', gap: 8 }}>
                <TeamOutlined /> {formatNumberTr(summaryTotals.kisi)}
              </div>
            </Card>
          </Col>
          <Col xs={12} md={6}>
            <Card size="small" styles={{ body: { padding: '12px 16px' } }}>
              <div style={{ fontSize: 12, color: tc.textSecondary }}>Dağıtılan Broşür</div>
              <div style={{ fontSize: 24, fontWeight: 800, color: '#13c2c2', display: 'flex', alignItems: 'center', gap: 8 }}>
                <FileTextOutlined /> {formatNumberTr(summaryTotals.brosur)}
              </div>
            </Card>
          </Col>
          <Col xs={12} md={6}>
            <Card size="small" styles={{ body: { padding: '12px 16px' } }}>
              <div style={{ fontSize: 12, color: tc.textSecondary }}>Asılan Afiş</div>
              <div style={{ fontSize: 24, fontWeight: 800, color: '#fa8c16', display: 'flex', alignItems: 'center', gap: 8 }}>
                <NotificationOutlined /> {formatNumberTr(summaryTotals.afis)}
              </div>
            </Card>
          </Col>
        </Row>
      )}

      {/* SEKME 1: FAALİYET LİSTESİ */}
      {activeTab === 'etkinlikler' && (
        <Card
          size="small"
          styles={{ body: { padding: 0 } }}
          title={
            <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', flexWrap: 'wrap', gap: 8 }}>
              <span style={{ fontWeight: 700 }}>📋 Yapılan SİBERAY Etkinlikleri</span>
              <Tag color="green" style={{ margin: 0, fontWeight: 600 }}>
                {filteredEvents.length} Kayıt
              </Tag>
            </div>
          }
        >
          <Table
            size="middle"
            bordered={false}
            rowKey="id"
            dataSource={filteredEvents}
            columns={eventColumns}
            pagination={{ defaultPageSize: 25, showSizeChanger: true, pageSizeOptions: ['15', '25', '50', '100'], style: { padding: '8px 14px', margin: 0 } }}
            scroll={{ x: 1420 }}
            summary={() => (
              <Table.Summary.Row style={{ background: tc.bgElevated, fontWeight: 700 }}>
                <Table.Summary.Cell index={0} colSpan={4} align="right">
                  FİLTRELENEN TOPLAM ({filteredEvents.length} Etkinlik):
                </Table.Summary.Cell>
                <Table.Summary.Cell index={4} align="center">
                  <span style={{ color: '#52c41a' }}>{formatNumberTr(summaryTotals.kisi)}</span>
                </Table.Summary.Cell>
                <Table.Summary.Cell index={5} align="center">
                  {formatNumberTr(summaryTotals.brosur)}
                </Table.Summary.Cell>
                <Table.Summary.Cell index={6} align="center">
                  {formatNumberTr(summaryTotals.afis)}
                </Table.Summary.Cell>
                <Table.Summary.Cell index={7} colSpan={5} />
              </Table.Summary.Row>
            )}
          />
        </Card>
      )}

      {/* SEKME 2: GÜNLÜK / HAFTALIK / AYLIK İSTATİSTİK */}
      {activeTab === 'istatistik' && (
        <Row gutter={[12, 12]}>
          <Col xs={24} lg={16}>
            <Card
              size="small"
              title={
                <div style={{ display: 'flex', flexWrap: 'wrap', alignItems: 'center', justifyContent: 'space-between', gap: 10 }}>
                  <span style={{ fontWeight: 700 }}>
                    <BarChartOutlined style={{ color: '#52c41a', marginRight: 6 }} />
                    {statPeriod === 'gunluk'
                      ? 'Günlük SİBERAY Faaliyet İstatistiği'
                      : statPeriod === 'haftalik'
                        ? 'Haftalık SİBERAY Faaliyet İstatistiği'
                        : 'Aylık SİBERAY Faaliyet İstatistiği'}
                  </span>
                  <Segmented
                    value={statPeriod}
                    onChange={(v) => setStatPeriod(v as StatGranularity)}
                    options={[
                      { label: 'Günlük', value: 'gunluk' },
                      { label: 'Haftalık', value: 'haftalik' },
                      { label: 'Aylık', value: 'aylik' },
                    ]}
                  />
                </div>
              }
            >
              <Table
                size="small"
                bordered
                rowKey="key"
                dataSource={activeStats}
                pagination={{ defaultPageSize: 15, showSizeChanger: true }}
                expandable={{
                  expandedRowRender: (grp: SiberayPeriyotIstatistik) => (
                    <Table
                      size="small"
                      bordered
                      rowKey="id"
                      pagination={false}
                      dataSource={grp.kayitlar}
                      columns={[
                        {
                          title: 'Tarih',
                          dataIndex: 'tarih',
                          width: 130,
                          render: (_: any, r: SiberayEtkinlik) => formatSiberayDateDisplay(r.tarih, r.bitis_tarihi),
                        },
                        { title: 'Okul Adı', dataIndex: 'okul_adi' },
                        {
                          title: 'Ulaşılan Kişi',
                          dataIndex: 'kisi_sayisi',
                          width: 110,
                          align: 'center',
                          render: (v: number) => <b>{formatNumberTr(v)}</b>,
                        },
                        {
                          title: 'Broşür',
                          dataIndex: 'brosur',
                          width: 85,
                          align: 'center',
                          render: (v: number) => formatNumberTr(v),
                        },
                        {
                          title: 'Afiş',
                          dataIndex: 'afis',
                          width: 75,
                          align: 'center',
                          render: (v: number) => formatNumberTr(v),
                        },
                        { title: 'Tür', dataIndex: 'etkinlik_turu', width: 140 },
                        { title: 'Koordinatör', dataIndex: 'koordinator', width: 170 },
                        { title: 'Eğitim Konusu', dataIndex: 'egitim_konusu', width: 170 },
                      ]}
                    />
                  ),
                }}
                columns={[
                  {
                    title: statPeriod === 'gunluk' ? 'Tarih' : statPeriod === 'haftalik' ? 'Hafta Aralığı' : 'Ay / Yıl',
                    dataIndex: 'etiket',
                    render: (v: string, r: SiberayPeriyotIstatistik) => (
                      <div>
                        <b style={{ fontSize: 13 }}>{v}</b>
                        {r.alt_etiket && (
                          <Tag style={{ marginLeft: 8 }} color="default">
                            {r.alt_etiket}
                          </Tag>
                        )}
                      </div>
                    ),
                  },
                  {
                    title: 'Etkinlik Sayısı',
                    dataIndex: 'etkinlik_sayisi',
                    width: 120,
                    align: 'center',
                    render: (v: number) => <Tag color="geekblue" style={{ fontWeight: 700 }}>{v}</Tag>,
                  },
                  {
                    title: 'Ulaşılan Kişi',
                    dataIndex: 'kisi_sayisi',
                    width: 135,
                    align: 'center',
                    render: (v: number) => <b style={{ color: '#52c41a' }}>{formatNumberTr(v)}</b>,
                  },
                  {
                    title: 'Broşür',
                    dataIndex: 'brosur',
                    width: 110,
                    align: 'center',
                    render: (v: number) => formatNumberTr(v),
                  },
                  {
                    title: 'Afiş',
                    dataIndex: 'afis',
                    width: 90,
                    align: 'center',
                    render: (v: number) => formatNumberTr(v),
                  },
                  {
                    title: 'Tür Dağılımı',
                    render: (_: any, r: SiberayPeriyotIstatistik) => (
                      <Space size={[4, 4]} wrap>
                        {Object.entries(r.turler).map(([tur, cnt]) => (
                          <Tag key={tur} style={{ margin: 0, fontSize: 11 }}>
                            {tur}: <b>{cnt}</b>
                          </Tag>
                        ))}
                      </Space>
                    ),
                  },
                ]}
              />
            </Card>
          </Col>

          <Col xs={24} lg={8}>
            <Space direction="vertical" size={12} style={{ width: '100%' }}>
              <Card size="small" title="Etkinlik Türüne Göre Dağılım">
                <Table
                  size="small"
                  bordered
                  rowKey="tur"
                  pagination={false}
                  dataSource={turBreakdown}
                  columns={[
                    { title: 'Etkinlik Türü', dataIndex: 'tur' },
                    { title: 'Adet', dataIndex: 'adet', width: 65, align: 'center' },
                    {
                      title: 'Kişi',
                      dataIndex: 'kisi',
                      width: 90,
                      align: 'center',
                      render: (v: number) => <b>{formatNumberTr(v)}</b>,
                    },
                    {
                      title: 'Broşür',
                      dataIndex: 'brosur',
                      width: 80,
                      align: 'center',
                      render: (v: number) => formatNumberTr(v),
                    },
                  ]}
                />
              </Card>

              <Card size="small" title="Koordinatör Bazlı Faaliyet Özeti">
                <Table
                  size="small"
                  bordered
                  rowKey="koordinator"
                  pagination={{ pageSize: 8, hideOnSinglePage: true }}
                  dataSource={koordinatorBreakdown}
                  columns={[
                    { title: 'Koordinatör', dataIndex: 'koordinator' },
                    { title: 'Etkinlik', dataIndex: 'adet', width: 75, align: 'center' },
                    {
                      title: 'Ulaşılan Kişi',
                      dataIndex: 'kisi',
                      width: 105,
                      align: 'center',
                      render: (v: number) => <b>{formatNumberTr(v)}</b>,
                    },
                  ]}
                />
              </Card>
            </Space>
          </Col>
        </Row>
      )}

      {/* SEKME 3: GENEL OKUL REHBERİ TABLOSU */}
      {activeTab === 'okullar' && (
        <Card
          size="small"
          title={
            <span>
              <BankOutlined style={{ color: '#52c41a', marginRight: 8 }} />
              Genel Okul Rehberi Tablosu ({filteredOkullar.length} Okul)
            </span>
          }
        >
          <Table
            size="small"
            bordered
            rowKey="id"
            dataSource={filteredOkullar}
            pagination={{ defaultPageSize: 25, showSizeChanger: true, pageSizeOptions: ['25', '50', '100'] }}
            columns={[
              { title: 'S.No', dataIndex: 'sira_no', width: 65, align: 'center' },
              {
                title: 'Türü',
                dataIndex: 'turu',
                width: 110,
                align: 'center',
                render: (v: string) => (
                  <Tag color={v === 'İlkokul' ? 'cyan' : v === 'Ortaokul' ? 'blue' : 'purple'}>
                    {v}
                  </Tag>
                ),
              },
              {
                title: 'Okul Adı',
                dataIndex: 'okul_adi',
                render: (v: string) => <b style={{ fontSize: 13 }}>{v}</b>,
              },
              { title: 'Okul Adresi', dataIndex: 'adres' },
              {
                title: 'Telefon No',
                dataIndex: 'telefon',
                width: 145,
                align: 'center',
                render: (v: string) => v || '—',
              },
              {
                title: 'Yapılan Etkinlik',
                width: 120,
                align: 'center',
                render: (_: any, o: SiberayOkul) => {
                  const cnt = okulEventCounts.get(o.okul_adi.toLocaleLowerCase('tr-TR')) || 0
                  return cnt > 0 ? <Tag color="green">{cnt} Etkinlik</Tag> : <Tag>0</Tag>
                },
              },
              {
                title: 'İşlem',
                width: 170,
                align: 'center',
                render: (_: any, o: SiberayOkul) => (
                  <Space size={4}>
                    <Button
                      size="small"
                      type="primary"
                      ghost
                      icon={<PlusOutlined />}
                      onClick={() => openNewEventModal(o.okul_adi)}
                    >
                      Faaliyet Gir
                    </Button>
                    <Button size="small" icon={<EditOutlined />} onClick={() => openOkulModal(o)} />
                    <Popconfirm
                      title="Bu okulu rehberden silmek istiyor musunuz?"
                      okText="Sil"
                      cancelText="İptal"
                      onConfirm={() => handleDeleteOkul(o.id)}
                    >
                      <Button size="small" danger icon={<DeleteOutlined />} />
                    </Popconfirm>
                  </Space>
                ),
              },
            ]}
          />
        </Card>
      )}

      {/* Faaliyet Ekle / Düzenle Modalı */}
      <Modal
        open={modalOpen}
        title={editingEvent ? 'SİBERAY Faaliyetini Düzenle' : 'Yeni SİBERAY Faaliyeti Gir'}
        onCancel={() => setModalOpen(false)}
        onOk={handleModalSave}
        confirmLoading={saving}
        okText="Kaydet"
        cancelText="İptal"
        width={680}
      >
        <Form form={editForm} layout="vertical">
          <div style={{ display: 'flex', justifyContent: 'flex-end', marginBottom: 8 }}>
            <Space size={8}>
              <span style={{ fontSize: 12, color: tc.textSecondary }}>Çok Günlü Faaliyet (Tarih Aralığı):</span>
              <Switch size="small" checked={modalMultiDay} onChange={setModalMultiDay} />
            </Space>
          </div>
          <Row gutter={12}>
            <Col xs={24} sm={10}>
              {modalMultiDay ? (
                <Form.Item
                  name="tarih_araligi"
                  label="TARİH ARALIĞI"
                  rules={[{ required: true, message: 'Tarih seçin' }]}
                >
                  <DatePicker.RangePicker format="DD.MM.YYYY" style={{ width: '100%' }} />
                </Form.Item>
              ) : (
                <Form.Item
                  name="tarih"
                  label="TARİH"
                  rules={[{ required: true, message: 'Tarih seçin' }]}
                >
                  <DatePicker format="DD.MM.YYYY" style={{ width: '100%' }} />
                </Form.Item>
              )}
            </Col>
            <Col xs={24} sm={14}>
              <Form.Item
                name="etkinlik_turu"
                label="ETKİNLİK TÜRÜ"
              >
                <AutoComplete
                  options={availableTurler.map((t) => ({ value: t }))}
                  placeholder="Konferans, Broşür - Stand Çalışması..."
                />
              </Form.Item>
            </Col>
          </Row>

          <Row gutter={12}>
            <Col xs={24} sm={16}>
              <Form.Item
                name="okul_adi"
                label="OKUL ADI (Veya Kurum)"
                rules={[{ required: true, message: 'Okul veya kurum adı girin' }]}
              >
                <Input
                  allowClear
                  placeholder="Okul veya kurum adı yazın (otomatik Türkçe düzeltilir)..."
                  onChange={(e) => {
                    if (!editingEvent) {
                      editForm.setFieldValue('etkinlik_yeri', inferSiberayIlce(e.target.value))
                    }
                  }}
                />
              </Form.Item>
            </Col>
            <Col xs={24} sm={8}>
              <Form.Item
                name="etkinlik_yeri"
                label="ETKİNLİK YERİ (Tokat / İlçe)"
                rules={[{ required: true, message: 'Etkinlik yeri seçin' }]}
              >
                <Select
                  showSearch
                  optionFilterProp="label"
                  placeholder="İlçe seçin..."
                  options={[
                    ...SIBERAY_TOKAT_ILCELERI.map((ilce) => ({
                      value: ilce,
                      label: ilce === 'Merkez' ? 'Tokat Merkez' : ilce,
                    })),
                    { value: 'İl Dışı', label: 'İl Dışı' },
                  ]}
                />
              </Form.Item>
            </Col>
          </Row>

          <Row gutter={12}>
            <Col xs={8}>
              <Form.Item name="kisi_sayisi" label="ULAŞILAN KİŞİ SAYISI">
                <InputNumber min={0} style={{ width: '100%' }} />
              </Form.Item>
            </Col>
            <Col xs={8}>
              <Form.Item name="brosur" label="BROŞÜR">
                <InputNumber min={0} style={{ width: '100%' }} />
              </Form.Item>
            </Col>
            <Col xs={8}>
              <Form.Item name="afis" label="AFİŞ">
                <InputNumber min={0} style={{ width: '100%' }} />
              </Form.Item>
            </Col>
          </Row>

          <Row gutter={12}>
            <Col xs={24} sm={8}>
              <Form.Item name="koordinator" label="KOORDİNATÖR">
                <Input allowClear placeholder="Koordinatör..." />
              </Form.Item>
            </Col>
            <Col xs={24} sm={8}>
              <Form.Item name="egitim_konusu" label="EĞİTİM KONUSU">
                <AutoComplete
                  options={egitimKonusuOptions}
                  placeholder="Örn: Güvenli İnternet..."
                />
              </Form.Item>
            </Col>
            <Col xs={24} sm={8}>
              <Form.Item name="birimler" label="BİRİMLER">
                <Input allowClear placeholder="Birimler..." />
              </Form.Item>
            </Col>
          </Row>
        </Form>
      </Modal>

      {/* Okul Rehberi Ekle / Düzenle Modalı */}
      <Modal
        open={okulModalOpen}
        title={editingOkul ? 'Okul Bilgisini Düzenle' : 'Rehbere Yeni Okul Ekle'}
        onCancel={() => setOkulModalOpen(false)}
        onOk={handleOkulSave}
        confirmLoading={saving}
        okText="Kaydet"
        cancelText="İptal"
      >
        <Form form={okulForm} layout="vertical">
          <Form.Item name="turu" label="Okul Türü" rules={[{ required: true }]}>
            <Select
              options={[
                { value: 'İlkokul', label: 'İlkokul' },
                { value: 'Ortaokul', label: 'Ortaokul' },
                { value: 'Lise', label: 'Lise' },
                { value: 'Üniversite', label: 'Üniversite' },
                { value: 'Diğer', label: 'Diğer' },
              ]}
            />
          </Form.Item>
          <Form.Item name="okul_adi" label="Okul Adı" rules={[{ required: true, message: 'Okul adı zorunludur' }]}>
            <Input placeholder="Okul adı..." />
          </Form.Item>
          <Form.Item name="adres" label="Okul Adresi">
            <Input placeholder="Mahalle, cadde, sokak, no..." />
          </Form.Item>
          <Form.Item name="telefon" label="Telefon No">
            <Input placeholder="0356 ..." />
          </Form.Item>
        </Form>
      </Modal>
    </div>
  )
}
