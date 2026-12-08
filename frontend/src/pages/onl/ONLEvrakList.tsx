import React, { useState, useEffect, useCallback, useRef } from 'react'
import axios from 'axios'
import {
  Table, Button, Input, Select, Tag, Space, Badge, Modal, Form,
  DatePicker, message, Tooltip, Popconfirm, Timeline, Divider, Radio
} from 'antd'
import {
  SearchOutlined, PlusOutlined, FilterOutlined,
  UserAddOutlined, SendOutlined, CheckCircleOutlined,
  ClockCircleOutlined, FileTextOutlined, EyeOutlined, DeleteOutlined, EditOutlined,
  ScanOutlined, PartitionOutlined, CalendarOutlined, ClearOutlined, CheckOutlined,
  ThunderboltOutlined
} from '@ant-design/icons'
import { useNavigate } from 'react-router-dom'
import dayjs from 'dayjs'
import { useAuthStore, useUsersStore } from '../../store'
import { ONL_REQUESTING_UNITS, ONL_JUDICIAL_UNITS } from '../../constants'
import OCRScanner from '../../components/ocr/OCRScanner'
import type { ParsedEvrakData } from '../../components/ocr/ocrParser'
import { getCachedData, setCachedData, fetchCollectionData, setEditingRecord } from '../../utils/dataCache'
import TablePageSizeControl from '../../components/common/TablePageSizeControl'
import { useCrimeTypes } from '../../hooks/useCrimeTypes'

const { Option } = Select

const mockEvrak: any[] = []

const tipLabel: Record<string, { color: string; label: string }> = {
  adli_evrak:  { color: '#1668dc', label: 'Gelen Adli Evrak' },
  diger_birim: { color: '#722ed1', label: 'Gelen Diğer Birim' },
}

const durumConfig: Record<string, { color: string; label: string }> = {
  beklemede:   { color: '#faad14', label: 'Beklemede' },
  zimmetlendi: { color: '#1668dc', label: 'Zimmetlendi' },
  isleniyor:   { color: '#fa8c16', label: 'İşleniyor' },
  gonderildi:  { color: '#52c41a', label: 'Gönderildi' },
  tamamlandi:  { color: '#52c41a', label: 'Tamamlandı' },
}

async function saveData(data: any[]) {
  try {
    setCachedData('onl_evrak_data', data)
    await axios.post('/api/data/onl_evrak_data', data)
  } catch (err) {
    console.error('Veri kaydedilemedi:', err)
  }
}

function addLog(record: any, action: string, who: string): any {
  const log = record.log || []
  return {
    ...record,
    log: [...log, { zaman: dayjs().format('DD.MM.YYYY HH:mm'), islem: action, personel: who }],
  }
}

function parseEvrakDate(raw: any): dayjs.Dayjs | null {
  if (!raw || raw === '-' || raw === '—') return null
  const datePart = String(raw).trim().split(/\s+/)[0]
  if (!datePart) return null
  const dmy = datePart.match(/^(\d{1,2})[./-](\d{1,2})[./-](\d{4})$/)
  if (dmy) {
    const [, d, m, y] = dmy
    const parsed = dayjs(`${y}-${m.padStart(2, '0')}-${d.padStart(2, '0')}`)
    return parsed.isValid() ? parsed : null
  }
  const ymd = datePart.match(/^(\d{4})[./-](\d{1,2})[./-](\d{1,2})$/)
  if (ymd) {
    const [, y, m, d] = ymd
    const parsed = dayjs(`${y}-${m.padStart(2, '0')}-${d.padStart(2, '0')}`)
    return parsed.isValid() ? parsed : null
  }
  return null
}

function resolveGonderilmeDateStr(e: any): string | null {
  if (e?.gonderilme && e.gonderilme !== '-' && e.gonderilme !== '—') {
    return String(e.gonderilme)
  }
  if ((e?.durum === 'gonderildi' || e?.durum === 'tamamlandi') && Array.isArray(e.log)) {
    for (let i = e.log.length - 1; i >= 0; i--) {
      const islem = String(e.log[i]?.islem || '').toLocaleLowerCase('tr-TR')
      if (islem.includes('gönderildi') || islem.includes('sevk edildi')) {
        return e.log[i]?.zaman || null
      }
    }
  }
  return null
}

export default function ONLEvrakList() {
  const { crimeTypes } = useCrimeTypes()
  const user = useAuthStore(s => s.user)
  const { users } = useUsersStore()
  const userRole = (user as any)?.role || user?.roles?.[0]?.name
  const isChief = userRole === 'chief' || userRole === 'admin'
  const isAdminOrChief = user?.roles?.some((r: any) => ['admin', 'chief', 'buro_amiri'].includes(r.name)) || isChief
  const navigate = useNavigate()

  const [search, setSearch] = useState('')
  const [tipFilter, setTipFilter] = useState<string | undefined>()
  const [durumFilter, setDurumFilter] = useState<string | undefined>()
  const [zimmetFilter, setZimmetFilter] = useState<string | undefined>()
  const [dateFilter, setDateFilter] = useState<string>('Tümü')
  const [dateFilterType, setDateFilterType] = useState<'evrak' | 'yukleme' | 'gonderilme'>('evrak')
  const [customDateRange, setCustomDateRange] = useState<[dayjs.Dayjs, dayjs.Dayjs] | null>(null)

  const [data, setData] = useState<any[]>(() => getCachedData('onl_evrak_data', mockEvrak))

  const isSavingRef = useRef(false)
  const [selectedRowKeys, setSelectedRowKeys] = useState<React.Key[]>([])
  const [pageSize, setPageSize] = useState<number | 'all'>(() => {
    try {
      const saved = localStorage.getItem('onl_evrak_page_size')
      if (saved === 'all') return 'all'
      const num = Number(saved)
      return num > 0 ? num : 15
    } catch {
      return 15
    }
  })
  const [currentPage, setCurrentPage] = useState<number>(1)

  const handlePageSizeChange = (val: number | 'all') => {
    setPageSize(val)
    setCurrentPage(1)
    try {
      localStorage.setItem('onl_evrak_page_size', String(val))
    } catch {}
  }

  useEffect(() => {
    const fetchData = () => {
      if (isSavingRef.current) return
      fetchCollectionData<any[]>('onl_evrak_data').then(res => {
        if (isSavingRef.current) return
        if (Array.isArray(res.data) && res.changed) {
          setData(res.data)
        }
      }).catch(err => console.error("Veri cekilemedi:", err))
    }
    
    fetchData()
    // Resen Çalışmalar <-> Evrak Takip eşleşmesini güvenceye al
    axios.post('/api/onl/sync-resen-links').then(res => {
      if (res.data?.updatedEvrakCount > 0) {
        fetchCollectionData<any[]>('onl_evrak_data', true).then(r => {
          if (Array.isArray(r.data)) setData(r.data)
        }).catch(() => {})
      }
    }).catch(() => {})
    const handleEvrakUpdated = () => {
      fetchCollectionData<any[]>('onl_evrak_data', true).then(res => {
        if (Array.isArray(res.data)) {
          setData(res.data)
        }
      }).catch(() => {})
    }
    window.addEventListener('onl_evrak_updated', handleEvrakUpdated)
    const interval = setInterval(fetchData, 5000)
    return () => {
      clearInterval(interval)
      window.removeEventListener('onl_evrak_updated', handleEvrakUpdated)
    }
  }, [])

  const [isAddOpen, setIsAddOpen] = useState(false)
  const [addForm] = Form.useForm()
  const [zimmetRecord, setZimmetRecord] = useState<any>(null)
  const [zimmetForm] = Form.useForm()
  const [detailRecord, setDetailRecord] = useState<any>(null)
  const [gonderildiRecord, setGonderildiRecord] = useState<any>(null)
  const [gonderildiForm] = Form.useForm()
  const [editRecord, setEditRecord] = useState<any>(null)
  const [editForm] = Form.useForm()
  const [addFormTip, setAddFormTip] = useState<string | undefined>()
  const [isAutoDistributeOpen, setIsAutoDistributeOpen] = useState(false)
  const [autoDistributeForm] = Form.useForm()
  const [autoDistributeMode, setAutoDistributeMode] = useState<'manuel' | 'otomatik'>(() => {
    return (localStorage.getItem('onl_auto_distribute_mode') as 'manuel' | 'otomatik') || 'manuel'
  })
  const [autoDistributePool, setAutoDistributePool] = useState<string[]>(() => {
    try {
      return JSON.parse(localStorage.getItem('onl_auto_distribute_pool') || '[]')
    } catch {
      return []
    }
  })
  const [confirmZimmetRecord, setConfirmZimmetRecord] = useState<any>(null)

  const updateData = (updated: any[]) => { setData(updated); saveData(updated) }

  // OCR tarama sonuçlarını forma uygula
  const handleOcrComplete = useCallback((ocrData: ParsedEvrakData) => {
    // ── Gelen Diğer Birim ──
    if (addFormTip === 'diger_birim') {
      const fields: any = { tip: 'diger_birim' }
      if (ocrData.ebysNo) fields.ebys_no = ocrData.ebysNo
      if (ocrData.sorusturmaNo) fields.evrak_no = ocrData.sorusturmaNo
      if (ocrData.sevkTarihi) {
        const parsed = dayjs(ocrData.sevkTarihi, ['DD.MM.YYYY', 'DD/MM/YYYY'])
        if (parsed.isValid()) fields.tarih = parsed
      }
      if (ocrData.savcilik) {
        const match = ONL_REQUESTING_UNITS.find(
          u => u.toLocaleLowerCase('tr-TR') === ocrData.savcilik!.toLocaleLowerCase('tr-TR')
        )
        fields.gonderen = match || ocrData.savcilik
      }
      addForm.setFieldsValue(fields)
      return
    }

    // ── Gelen Adli Evrak ──
    const fields: any = { tip: 'adli_evrak' }

    // Soruşturma No → Evrak No
    if (ocrData.sorusturmaNo) {
      fields.evrak_no = ocrData.sorusturmaNo
    }

    // Sevk Tarihi → Tarih
    if (ocrData.sevkTarihi) {
      const parsed = dayjs(ocrData.sevkTarihi, ['DD.MM.YYYY', 'DD/MM/YYYY'])
      if (parsed.isValid()) {
        fields.tarih = parsed
      }
    }

    // Savcılık → Talep Eden Birim
    if (ocrData.savcilik) {
      // ONL_JUDICIAL_UNITS listesinde tam eşleşme var mı kontrol et
      const exactMatch = ONL_JUDICIAL_UNITS.find(
        u => u.toLowerCase() === ocrData.savcilik!.toLowerCase()
      )
      if (exactMatch) {
        fields.gonderen = exactMatch
      } else {
        fields.gonderen = ocrData.savcilik
      }
    }

    // EBYS No → ebys_no alanına
    if (ocrData.ebysNo) {
      fields.ebys_no = ocrData.ebysNo
    }

    // Belge Tarihi → Konu alanına (bilgi amaçlı)
    if (ocrData.belgeTarihi) {
      fields.konu = `Belge Tarihi: ${ocrData.belgeTarihi}`
    }

    addForm.setFieldsValue(fields)
    setAddFormTip('adli_evrak')
  }, [addForm, addFormTip])

  // Evrak sil
  const handleDelete = async (id: string) => {
    isSavingRef.current = true
    const deletedRecord = data.find((e: any) => (e.id ?? e.key) === id);
    const updated = data.filter((e: any) => (e.id ?? e.key) !== id);
    setSelectedRowKeys(prev => prev.filter(k => k !== id));
    updateData(updated)
    message.success('Evrak silindi (Bağlantılı kontroller dahil).')
    
    try {
      if (deletedRecord) {
        // Kontrol listesinden bağlantılı kaydı sil
        if (deletedRecord.kontrol_id) {
          await axios.post('/api/kontrol/delete-by-ids', { ids: [deletedRecord.kontrol_id] }).catch(() => {});
          window.dispatchEvent(new Event('onl_kontrol_updated'));
        }

        await axios.post('/api/logs/append', {
          id: String(Math.random()),
          tarih: dayjs().format('DD.MM.YYYY HH:mm:ss'),
          kullanici: user?.full_name || 'Bilinmeyen',
          modul: 'Adli/Diğer Evraklar',
          islem: 'Silme',
          detay: `Evrak No: ${deletedRecord.evrak_no || '-'}, Talep Eden: ${deletedRecord.gonderen || '-'}, Konu: ${deletedRecord.konu || '-'}`
        }).catch(() => {});
      }
    } catch (e) {
    } finally {
      setTimeout(() => { isSavingRef.current = false }, 1500)
    }
  }

  const handleBulkDelete = async (targetKeys: React.Key[]) => {
    if (!targetKeys || targetKeys.length === 0) return
    isSavingRef.current = true
    const keySet = new Set(targetKeys)
    const deletedRecords = data.filter((e: any) => keySet.has(e.id ?? e.key))
    const updated = data.filter((e: any) => !keySet.has(e.id ?? e.key))
    setSelectedRowKeys(prev => prev.filter(k => !keySet.has(k)))
    updateData(updated)

    try {
      const kontrolIds = new Set(deletedRecords.map((r: any) => r.kontrol_id).filter(Boolean))
      if (kontrolIds.size > 0) {
        await axios.post('/api/kontrol/delete-by-ids', { ids: Array.from(kontrolIds) }).catch(() => {})
        window.dispatchEvent(new Event('onl_kontrol_updated'))
      }

      await axios.post('/api/logs/append', {
        id: String(Math.random()),
        tarih: dayjs().format('DD.MM.YYYY HH:mm:ss'),
        kullanici: user?.full_name || 'Bilinmeyen',
        modul: 'Adli/Diğer Evraklar',
        islem: 'Toplu Silme',
        detay: `${deletedRecords.length} adet Gelen Adli/Diğer Birim Evrakı toplu olarak silindi.`
      }).catch(() => {})
    } catch (e) {
    } finally {
      setTimeout(() => { isSavingRef.current = false }, 1500)
    }
    message.success(`${deletedRecords.length} adet evrak başarıyla silindi (Bağlantılı kontroller dahil).`)
  }

  // Evrak düzenle
  const handleEdit = (values: any) => {
    if (!editRecord) return
    updateData(data.map((e: any) =>
      e.id === editRecord.id
        ? addLog({
            ...e,
            ebys_no: values.ebys_no ?? e.ebys_no,
            evrak_no: values.evrak_no || e.evrak_no,
            tarih: values.tarih ? values.tarih.format('DD.MM.YYYY') : e.tarih,
            yukleme_tarihi: e.yukleme_tarihi || e.tarih || dayjs().format('DD.MM.YYYY'),
            tip: values.tip || e.tip,
            gonderen: values.gonderen_diger || values.gonderen || e.gonderen,
            konu: values.konu ?? e.konu,
            suc_konusu: values.suc_konusu ?? e.suc_konusu ?? '',
          }, 'Evrak bilgileri güncellendi', user?.full_name || '?')
        : e
    ))
    message.success('Evrak güncellendi.')
    setEditRecord(null)
    editForm.resetFields()
  }

  // Evrak ekle
  const executeAdd = (values: any) => {
    const personelAdi = user?.full_name || '-'
    // Büro personeli ekliyorsa direkt kendine zimmetlenir
    const autoZimmet = !isAdminOrChief
    const rec = {
      id: String(Math.random()),
      ebys_no: values.ebys_no || null,
      evrak_no: values.evrak_no,
      tarih: values.tarih ? values.tarih.format('DD.MM.YYYY') : dayjs().format('DD.MM.YYYY'),
      yukleme_tarihi: dayjs().format('DD.MM.YYYY'),
      tip: values.tip,
      gonderen: values.gonderen_diger || values.gonderen,
      konu: values.konu || '-',
      suc_konusu: values.suc_konusu || '',
      durum: autoZimmet ? 'zimmetlendi' : 'beklemede',
      atanan_personel: autoZimmet ? personelAdi : null,
      rapor_personel: personelAdi,
      gonderilme: '-',
      log: [
        { zaman: dayjs().format('DD.MM.YYYY HH:mm'), islem: 'Evrak sisteme eklendi', personel: personelAdi },
        ...(autoZimmet
          ? [{ zaman: dayjs().format('DD.MM.YYYY HH:mm'), islem: `${personelAdi} adına otomatik zimmetlendi`, personel: personelAdi }]
          : [])
      ],
    }
    updateData([rec, ...data])
    message.success(autoZimmet ? `Evrak eklendi ve ${personelAdi} adına zimmetlendi.` : 'Evrak eklendi.')
    setIsAddOpen(false)
    addForm.resetFields()
    setAddFormTip(undefined)
  }

  const handleAdd = (values: any) => {
    if (values.ebys_no && values.ebys_no.trim() !== '') {
      const isDuplicate = data.some(e => e.ebys_no === values.ebys_no.trim())
      if (isDuplicate) {
        Modal.confirm({
          title: 'Mükerrer EBYS No Uyarısı',
          content: (
            <span>
              Bu EBYS numarasına (<strong>{values.ebys_no}</strong>) sahip başka bir evrak sistemde zaten kayıtlı.<br/><br/>
              Yine de kaydetmek istiyor musunuz?
            </span>
          ),
          okText: 'Evet, Kaydet',
          cancelText: 'İptal',
          onOk: () => executeAdd(values)
        })
        return
      }
    }
    executeAdd(values)
  }

  // Zimmetle / Yeniden Zimmetle
  const handleZimmet = (values: any) => {
    const yeniPersonel = values.atanan_personel

    if (!yeniPersonel) {
      message.error('Personel seçilemedi.')
      return
    }

    const eskiPersonel = zimmetRecord?.atanan_personel
    const isReassign = eskiPersonel && eskiPersonel !== yeniPersonel
    const logMsg = isReassign
      ? `${eskiPersonel} üzerinden alınarak ${yeniPersonel} adına yeniden zimmetlendi`
      : `${yeniPersonel} adına zimmetlendi`

    updateData(data.map(e =>
      e.id === zimmetRecord.id
        ? addLog({
            ...e,
            atanan_personel: yeniPersonel,
            durum: 'zimmetlendi',
            gonderilme: '-', // yeniden işleme gireceği için sıfırla
          }, logMsg, user?.full_name || '?')
        : e
    ))
    message.success(isReassign
      ? `Evrak ${yeniPersonel} adına yeniden zimmetlendi.`
      : `Evrak ${yeniPersonel} adına zimmetlendi.`)
    setZimmetRecord(null)
    zimmetForm.resetFields()
  }

  // İşleme Al
  const handleIslemAl = (record: any) => {
    updateData(data.map(e =>
      e.id === record.id ? addLog({ ...e, durum: 'isleniyor' }, 'Evrak işleme alındı', user?.full_name || '?') : e
    ))
    message.success('Evrak işleme alındı.')
  }

  // Bağlı Resen Çalışma Numarasını Tespit Et
  const getLinkedResenRaporNo = (r: any): string | null => {
    if (!r) return null
    if (r.resen_aktarildi === false) return null
    if (r.resen_rapor_no && r.resen_rapor_no !== '—' && r.resen_rapor_no !== '-') return String(r.resen_rapor_no).trim()
    if (Array.isArray(r.log) && r.log.length > 0) {
      for (let i = r.log.length - 1; i >= 0; i--) {
        const islem = r.log[i]?.islem
        if (typeof islem === 'string') {
          if (islem.includes('silindi') && islem.includes('Resen Çalışma')) {
            return null
          }
          const m = islem.match(/Resen Çalışma \(([^)]+)\)/)
          if (m && m[1]) return m[1].trim()
        }
      }
    }
    return null
  }

  // Evraktan Resen Çalışma Başlat (Aktar) veya Aç
  const handleStartResenFromEvrak = (record: any) => {
    const linkedResen = getLinkedResenRaporNo(record)
    if (linkedResen) {
      message.loading({ content: `Resen Çalışma (${linkedResen}) açılıyor...`, key: 'resen_open', duration: 1.5 })
      navigate(`/onl/resen?openRapor=${encodeURIComponent(linkedResen)}`)
      return
    }
    if (record?.resen_aktarildi) {
      message.loading({ content: 'İlişkili Resen Çalışma listesi açılıyor...', key: 'resen_open', duration: 1 })
      navigate('/onl/resen')
      return
    }
    if (record.durum === 'zimmetlendi') {
      updateData(data.map(e =>
        e.id === record.id ? addLog({ ...e, durum: 'isleniyor' }, 'Resen Çalışmaya dönüştürüldü (İşleme alındı)', user?.full_name || '?') : e
      ))
    }
    setEditingRecord('onl_resen_from_evrak', record)
    message.loading({ content: 'Evrak Resen Çalışmaya aktarılıyor...', key: 'resen_start', duration: 1 })
    navigate('/onl/resen/new')
  }

  // Gönderildi
  const handleGonderildiSubmit = async (values: any) => {
    if (!gonderildiRecord) return
    const dateStr = values.tarih ? values.tarih.format('DD.MM.YYYY HH:mm') : dayjs().format('DD.MM.YYYY HH:mm')

    // Create Kontrol Edilen record
    const newKontrolId = Math.random().toString(36).substr(2, 9)
    const newKontrol = {
      id: newKontrolId,
      tarih: values.tarih ? values.tarih.format('DD.MM.YYYY') : dayjs().format('DD.MM.YYYY'),
      hesap_sayisi: 1,
      tespit_durumu: values.tespit_durumu,
      sahis_sayisi: values.tespit_durumu === 'Tespitli' ? (values.sahis_sayisi || 0) : 0,
      personel: gonderildiRecord.atanan_personel || user?.full_name || 'Bilinmiyor',
      notlar: `Adli/Diğer Evrak Kaydı: Evrak No: ${gonderildiRecord.evrak_no} - Gönderen: ${gonderildiRecord.gonderen}`
    }

    try {
      // API'den güncel listeyi al, yeni kaydı ekle, API'ye yaz
      const { data: currentKontrol } = await axios.get('/api/data/onl_kontrol_listesi').catch(() => ({ data: [] }))
      const kontrolList: any[] = Array.isArray(currentKontrol) && currentKontrol.length > 0 ? currentKontrol : (() => {
        try { return JSON.parse(localStorage.getItem('onl_kontrol_listesi') || '[]') } catch { return [] }
      })()
      const updatedKontrol = [newKontrol, ...kontrolList]
      localStorage.setItem('onl_kontrol_listesi', JSON.stringify(updatedKontrol))
      await axios.post('/api/data/onl_kontrol_listesi', updatedKontrol).catch(err => console.error('Kontrol kaydı yazılamadı:', err))
      window.dispatchEvent(new Event('onl_kontrol_updated'))
    } catch (e) { console.error(e) }

    updateData(data.map(e =>
      e.id === gonderildiRecord.id
        ? addLog({ ...e, durum: 'gonderildi', gonderilme: dateStr, kontrol_id: newKontrolId, tespit_durumu: values.tespit_durumu, sahis_sayisi: values.tespit_durumu === 'Tespitli' ? values.sahis_sayisi : 0 },
            'Evrak gönderildi / sevk edildi', user?.full_name || '?')
        : e
    ))
    message.success('Evrak gönderildi olarak işaretlendi ve Kontrol Edilenlere eklendi.')
    setGonderildiRecord(null)
  }

  // Tamamla
  const handleTamamla = (record: any) => {
    updateData(data.map(e =>
      e.id === record.id ? addLog({ ...e, durum: 'tamamlandi' }, 'Evrak tamamlandı', user?.full_name || '?') : e
    ))
    message.success('Evrak tamamlandı.')
  }

  // Otomatik Dağıtım Ayarlarını Kaydet
  const handleSaveAutoDistributeSettings = (values: any) => {
    const { seciliPersoneller, dagitimModu } = values
    setAutoDistributePool(seciliPersoneller || [])
    setAutoDistributeMode(dagitimModu)
    localStorage.setItem('onl_auto_distribute_pool', JSON.stringify(seciliPersoneller || []))
    localStorage.setItem('onl_auto_distribute_mode', dagitimModu)
    message.success('Otomatik dağıtım havuzu ayarları kaydedildi.')
    setIsAutoDistributeOpen(false)
  }

  // Evrak Satırındaki Zimmetle İşlemi
  const handleRowZimmetClick = (record: any) => {
    if (record.atanan_personel) {
      setConfirmZimmetRecord(record)
    } else {
      proceedWithZimmet(record)
    }
  }

  const proceedWithZimmet = (record: any) => {
    if (autoDistributeMode === 'otomatik') {
      const secili = autoDistributePool
      if (!secili || secili.length === 0) {
        message.warning('Otomatik dağıtım havuzunda personel yok. Lütfen ayarlardan personel seçin.')
        return
      }
      
      const loadMap: Record<string, number> = {}
      secili.forEach((p: string) => loadMap[p] = 0)
      data.forEach(e => {
        if ((e.durum === 'zimmetlendi' || e.durum === 'isleniyor') && e.atanan_personel && loadMap[e.atanan_personel] !== undefined) {
          loadMap[e.atanan_personel]++
        }
      })
      
      let minLoad = Infinity
      let bestPerson = secili[0]
      secili.forEach((p: string) => {
        if (loadMap[p] < minLoad) {
          minLoad = loadMap[p]
          bestPerson = p
        }
      })

      const eskiPersonel = record.atanan_personel
      const isReassign = eskiPersonel && eskiPersonel !== bestPerson
      const logMsg = isReassign
        ? `${eskiPersonel} üzerinden alınarak ${bestPerson} adına yeniden zimmetlendi (Otomatik)`
        : `${bestPerson} adına zimmetlendi (Otomatik)`

      updateData(data.map(e =>
        e.id === record.id
          ? addLog({
              ...e,
              atanan_personel: bestPerson,
              durum: 'zimmetlendi',
              gonderilme: '-',
            }, logMsg, user?.full_name || '?')
          : e
      ))
      message.success(isReassign
        ? `Evrak otomatik olarak ${bestPerson} adına yeniden zimmetlendi.`
        : `Evrak otomatik olarak ${bestPerson} adına zimmetlendi.`)
    } else {
      setZimmetRecord(record)
      zimmetForm.resetFields()
    }
  }

  // Zimmeti Kaldır İşlemi
  const handleRemoveZimmet = (record: any) => {
    updateData(data.map(e =>
      e.id === record.id
        ? addLog({
            ...e,
            atanan_personel: null,
            durum: 'beklemede',
            gonderilme: '-',
          }, `${record.atanan_personel} üzerinden zimmet kaldırıldı`, user?.full_name || '?')
        : e
    ))
    message.success('Zimmet başarıyla kaldırıldı.')
    setConfirmZimmetRecord(null)
  }

  const filtered = data.filter(e => {
    if (search && !e.evrak_no?.includes(search) && !e.gonderen?.toLowerCase().includes(search.toLowerCase())) return false
    if (tipFilter && e.tip !== tipFilter) return false
    if (durumFilter && e.durum !== durumFilter) return false
    if (zimmetFilter) {
      if (zimmetFilter === '__bos__') {
        if (e.atanan_personel) return false
      } else {
        if (e.atanan_personel !== zimmetFilter) return false
      }
    }

    // Tarih Filtresi
    if (dateFilter !== 'Tümü') {
      if (dateFilter === 'Tarih Seç' && (!customDateRange || !customDateRange[0] || !customDateRange[1])) {
        return true
      }
      const targetDateStr =
        dateFilterType === 'evrak'
          ? e.tarih
          : dateFilterType === 'yukleme'
            ? (e.yukleme_tarihi || e.tarih)
            : resolveGonderilmeDateStr(e)

      const recordDate = parseEvrakDate(targetDateStr)
      if (!recordDate) return false

      const today = dayjs()
      if (dateFilter === 'Günlük') {
        if (!recordDate.isSame(today, 'day')) return false
      } else if (dateFilter === 'Haftalık') {
        if (!recordDate.isSame(today, 'week')) return false
      } else if (dateFilter === 'Aylık') {
        if (!recordDate.isSame(today, 'month')) return false
      } else if (dateFilter === 'Yıllık') {
        if (!recordDate.isSame(today, 'year')) return false
      } else if (dateFilter === 'Tarih Seç' && customDateRange) {
        if (recordDate.isBefore(customDateRange[0], 'day') || recordDate.isAfter(customDateRange[1], 'day')) return false
      }
    }

    return true
  })

  const onlPersonel = users.filter(u =>
    (u.bureau === 'ONL' || u.bureau === 'onl') && u.active
  )

  const columns = [
    { title: 'EBYS No', dataIndex: 'ebys_no', width: 200,
      render: (v: string, record: any) => v 
        ? <a onClick={() => setDetailRecord(record)} style={{ color: '#4096ff', fontFamily: 'monospace', fontSize: 11 }}>{v}</a>
        : <span style={{ color: 'var(--text-muted)', fontSize: 11 }}>-</span> },
    { title: 'Evrak No', dataIndex: 'evrak_no', width: 130,
      render: (v: string, record: any) => 
        <a onClick={() => setDetailRecord(record)} style={{ color: '#4096ff', fontFamily: 'monospace', fontSize: 11 }}>{v}</a> },
    { title: 'Evrak Tarihi', dataIndex: 'tarih', width: 115,
      sorter: (a: any, b: any) => {
        const pt = (val?: string) => {
          if (!val) return 0
          const m = String(val).trim().match(/^(\d{1,2})[./-](\d{1,2})[./-](\d{4})/)
          return m ? new Date(Number(m[3]), Number(m[2]) - 1, Number(m[1])).getTime() : 0
        }
        return pt(a.tarih) - pt(b.tarih)
      },
      sortDirections: ['descend', 'ascend'] as any,
      render: (v: string) => <span style={{ color: 'var(--text-secondary)', fontSize: 12 }}>{v}</span> },
    { title: 'Evrak Yükleme Tarihi', dataIndex: 'yukleme_tarihi', width: 150,
      sorter: (a: any, b: any) => {
        const pt = (val?: string) => {
          if (!val) return 0
          const m = String(val).trim().match(/^(\d{1,2})[./-](\d{1,2})[./-](\d{4})/)
          return m ? new Date(Number(m[3]), Number(m[2]) - 1, Number(m[1])).getTime() : 0
        }
        return pt(a.yukleme_tarihi || a.tarih) - pt(b.yukleme_tarihi || b.tarih)
      },
      sortDirections: ['descend', 'ascend'] as any,
      render: (v: string, r: any) => <span style={{ color: 'var(--text-secondary)', fontSize: 12 }}>{v || r.tarih}</span> },
    { title: 'Tür', dataIndex: 'tip', width: 180,
      render: (v: string) => {
        const t = tipLabel[v] || { color: 'var(--text-secondary)', label: v || '-' }
        return <Tag style={{ background: `${t.color}18`, color: t.color, borderColor: `${t.color}40`, fontSize: 10 }}>{t.label}</Tag>
      } },
    { title: 'Talep Eden Birim', dataIndex: 'gonderen',
      render: (v: string) => <span style={{ color: 'var(--text-primary)', fontSize: 12, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap', maxWidth: 150, display: 'inline-block', verticalAlign: 'middle' }} title={v}>{v}</span> },
    { title: 'Konu', dataIndex: 'konu',
      render: (v: string) => <span style={{ color: 'var(--text-primary)', fontSize: 12, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap', maxWidth: 200, display: 'inline-block', verticalAlign: 'middle' }} title={v}>{v}</span> },
    { title: 'Suç Konusu', dataIndex: 'suc_konusu',
      render: (v: string) => v ? <span style={{ color: 'var(--text-primary)', fontSize: 12, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap', maxWidth: 200, display: 'inline-block', verticalAlign: 'middle' }} title={v}>{v}</span> : <span style={{ color: 'var(--text-muted)', fontSize: 12 }}>-</span> },
    { title: 'Durum', dataIndex: 'durum', width: 130,
      render: (v: string) => {
        const d = durumConfig[v] || { color: 'var(--text-secondary)', label: v }
        return <Badge color={d.color} text={<span style={{ color: 'var(--text-primary)', fontSize: 12 }}>{d.label}</span>} />
      } },
    { title: 'Zimmetli', dataIndex: 'atanan_personel', width: 130,
      render: (v: string) => v
        ? <Tag color="blue" style={{ fontSize: 11 }}>{v}</Tag>
        : <span style={{ color: 'var(--text-muted)', fontSize: 12 }}>-</span> },
    { title: 'Gönderilme', dataIndex: 'gonderilme', width: 140,
      sorter: (a: any, b: any) => {
        const da = parseEvrakDate(resolveGonderilmeDateStr(a))
        const db = parseEvrakDate(resolveGonderilmeDateStr(b))
        return (da ? da.valueOf() : 0) - (db ? db.valueOf() : 0)
      },
      sortDirections: ['descend', 'ascend'] as any,
      render: (v: string, r: any) => {
        const disp = (v && v !== '-' && v !== '—') ? v : (resolveGonderilmeDateStr(r) || '-')
        return <span style={{ color: disp === '-' ? 'var(--text-muted)' : '#52c41a', fontSize: 11 }}>{disp}</span>
      } },
    {
      title: '', key: 'actions', width: 200,
      render: (_: any, record: any) => {
        const isMyRecord = record.atanan_personel === user?.full_name || isChief
        return (
          <Space size={4}>
            <Tooltip title="Detay / İşlem Geçmişi">
              <Button type="text" size="small" icon={<EyeOutlined />} onClick={() => setDetailRecord(record)} />
            </Tooltip>

            {/* Evraktan Resen Çalışma Başlat veya Aç (Zimmetli personel veya Amir/Admin) */}
            {(() => {
              const linkedResen = getLinkedResenRaporNo(record)
              const isTransferred = Boolean(linkedResen || record.resen_aktarildi)
              const canAct = (record.atanan_personel === user?.full_name || isAdminOrChief) && (record.durum !== 'tamamlandi' || isTransferred)
              if (!canAct) return null

              const tooltipTitle = isTransferred
                ? `Resen Çalışmaya Aktarıldı${linkedResen ? ` (${linkedResen})` : ''} — Görüntülemek için tıklayın`
                : 'Resen Çalışma Başlat (Aktar)'

              return (
                <Tooltip title={tooltipTitle}>
                  <Button
                    type="text"
                    size="small"
                    icon={
                      <ThunderboltOutlined
                        style={{
                          color: isTransferred ? '#52c41a' : '#d97706',
                          fontSize: 14,
                        }}
                      />
                    }
                    onClick={() => handleStartResenFromEvrak(record)}
                  />
                </Tooltip>
              )
            })()}

            {isAdminOrChief && (
              <Tooltip title={record.durum === 'beklemede' ? 'Personele Zimmetle' : 'Yeniden Zimmetle / Devret'}>
                <Button type="text" size="small"
                  icon={<UserAddOutlined style={{ color: '#1668dc' }} />}
                  onClick={() => handleRowZimmetClick(record)} />
              </Tooltip>
            )}
            {isChief && !isAdminOrChief && (record.durum === 'beklemede' || record.durum === 'zimmetlendi') && (
              <Tooltip title="Personele Zimmetle">
                <Button type="text" size="small"
                  icon={<UserAddOutlined style={{ color: '#1668dc' }} />}
                  onClick={() => handleRowZimmetClick(record)} />
              </Tooltip>
            )}

            {record.durum === 'zimmetlendi' && record.atanan_personel === user?.full_name && (
              <Tooltip title="İşleme Al">
                <Button type="text" size="small"
                  icon={<ClockCircleOutlined style={{ color: '#fa8c16' }} />}
                  onClick={() => handleIslemAl(record)} />
              </Tooltip>
            )}

            {record.durum === 'isleniyor' && isMyRecord && (
              <Tooltip title="Gönderildi / Sevk Edildi">
                <Button type="text" size="small" icon={<SendOutlined style={{ color: '#52c41a' }} />} onClick={() => { setGonderildiRecord(record); gonderildiForm.resetFields() }} />
              </Tooltip>
            )}

            {record.durum === 'gonderildi' && isMyRecord && (
              <Tooltip title="Tamamlandı Olarak İşaretle">
                <Popconfirm title="Evrakı tamamlandı olarak işaretlemek istediğinizden emin misiniz?"
                  okText="Evet" cancelText="Hayır" onConfirm={() => handleTamamla(record)}>
                  <Button type="text" size="small" icon={<CheckCircleOutlined style={{ color: '#52c41a' }} />} />
                </Popconfirm>
              </Tooltip>
            )}

            {isAdminOrChief && (
              <Popconfirm
                title="Evrakı sil"
                description="Bu evrakı silmek istediğinize emin misiniz?"
                okText="Evet, Sil"
                cancelText="İptal"
                okButtonProps={{ danger: true }}
                onConfirm={() => handleDelete(record.id)}
              >
                <Tooltip title="Sil">
                  <Button type="text" size="small" danger icon={<DeleteOutlined />} />
                </Tooltip>
              </Popconfirm>
            )}

            {(isMyRecord || isAdminOrChief) && record.durum !== 'tamamlandi' && (
              <Tooltip title="Düzenle">
                <Button
                  type="text"
                  size="small"
                  icon={<EditOutlined style={{ color: '#faad14' }} />}
                  onClick={() => {
                    setEditRecord(record)
                    editForm.setFieldsValue({
                      ebys_no: record.ebys_no,
                      evrak_no: record.evrak_no,
                      tarih: record.tarih ? dayjs(record.tarih, 'DD.MM.YYYY') : dayjs(),
                      tip: record.tip,
                      gonderen: record.gonderen,
                      konu: record.konu === '-' ? '' : record.konu,
      suc_konusu: record.suc_konusu || undefined,
                    })
                  }}
                />
              </Tooltip>
            )}
          </Space>
        )
      },
    },
  ]

  const beklemedeCount = filtered.filter(e => e.durum === 'beklemede').length
  const zimmetliCount = filtered.length - beklemedeCount
  const hasActiveFilters = Boolean(search || tipFilter || durumFilter || zimmetFilter)

  return (
    <div className="fade-in">
      {/* ===== Kurumsal Üst Başlık ve Kontrol Paneli ===== */}
      <div
        style={{
          background: 'var(--bg-surface)',
          border: '1px solid var(--border-color)',
          borderTop: '3px solid #1668dc',
          borderRadius: 12,
          padding: '16px 20px',
          marginBottom: 16,
          boxShadow: 'var(--shadow-sm)',
        }}
      >
        {/* 1. Satır: Başlık & İşlem Butonları */}
        <div
          style={{
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'space-between',
            flexWrap: 'wrap',
            gap: 16,
          }}
        >
          <div style={{ display: 'flex', alignItems: 'center', gap: 14, minWidth: 260 }}>
            <div
              style={{
                width: 42,
                height: 42,
                borderRadius: 10,
                background: 'rgba(22, 104, 220, 0.12)',
                border: '1px solid rgba(22, 104, 220, 0.28)',
                display: 'flex',
                alignItems: 'center',
                justifyContent: 'center',
                color: '#1668dc',
                fontSize: 20,
                flexShrink: 0,
              }}
            >
              <FileTextOutlined />
            </div>
            <div>
              <div style={{ display: 'flex', alignItems: 'center', gap: 10, flexWrap: 'wrap' }}>
                <h1
                  style={{
                    margin: 0,
                    fontSize: 19,
                    fontWeight: 700,
                    color: 'var(--text-primary)',
                    letterSpacing: '-0.3px',
                    lineHeight: 1.25,
                    whiteSpace: 'nowrap',
                  }}
                >
                  Gelen Adli &amp; Diğer Birim Evrakları
                </h1>
                <span
                  style={{
                    fontSize: 11.5,
                    fontWeight: 600,
                    padding: '2px 10px',
                    borderRadius: 20,
                    background: 'rgba(22, 104, 220, 0.12)',
                    color: '#1668dc',
                    border: '1px solid rgba(22, 104, 220, 0.25)',
                    whiteSpace: 'nowrap',
                  }}
                >
                  {filtered.length} Kayıt
                </span>
              </div>
              <p
                style={{
                  margin: '3px 0 0 0',
                  fontSize: 12.5,
                  color: 'var(--text-secondary)',
                }}
              >
                Gelen Evrak, Zimmet ve Akıbet Takip Yönetimi
              </p>
            </div>
          </div>

          <div style={{ display: 'flex', alignItems: 'center', gap: 10, flexWrap: 'wrap' }}>
            {isAdminOrChief && (
              <Button
                icon={<PartitionOutlined style={{ color: '#2563eb' }} />}
                onClick={() => {
                  setIsAutoDistributeOpen(true)
                  autoDistributeForm.setFieldsValue({
                    dagitimModu: autoDistributeMode,
                    seciliPersoneller: autoDistributePool.length > 0 ? autoDistributePool : onlPersonel.map(p => p.full_name)
                  })
                }}
                style={{
                  height: 36,
                  borderRadius: 8,
                  background: 'var(--bg-elevated)',
                  borderColor: 'var(--border-color)',
                  color: 'var(--text-primary)',
                  fontWeight: 500,
                  fontSize: 13,
                }}
              >
                Otomatik Dağıtım Ayarları
              </Button>
            )}
            <Button
              type="primary"
              icon={<PlusOutlined />}
              onClick={() => setIsAddOpen(true)}
              style={{
                height: 36,
                borderRadius: 8,
                fontWeight: 600,
                fontSize: 13,
                boxShadow: '0 2px 6px rgba(22, 104, 220, 0.28)',
              }}
            >
              Yeni Evrak Ekle
            </Button>
          </div>
        </div>

        {/* 2. Satır: Tarih Dönem Filtresi & Hızlı Durum Özeti */}
        <div
          style={{
            marginTop: 14,
            paddingTop: 12,
            borderTop: '1px solid var(--border-subtle)',
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'space-between',
            flexWrap: 'wrap',
            gap: 12,
          }}
        >
          <div style={{ display: 'flex', alignItems: 'center', gap: 10, flexWrap: 'wrap' }}>
            <span
              style={{
                display: 'inline-flex',
                alignItems: 'center',
                gap: 6,
                fontSize: 12.5,
                fontWeight: 600,
                color: 'var(--text-secondary)',
              }}
            >
              <CalendarOutlined style={{ color: '#1668dc' }} />
              Dönem Filtresi:
            </span>
            <Space.Compact>
              <Select
                value={dateFilterType}
                onChange={(val) => { setDateFilterType(val); setCurrentPage(1) }}
                style={{ width: 210 }}
              >
                <Option value="evrak">Evrak Tarihine Göre</Option>
                <Option value="yukleme">Yükleme Tarihine Göre</Option>
                <Option value="gonderilme">Gönderilme Tarihine Göre</Option>
              </Select>
              <Radio.Group value={dateFilter} onChange={e => { setDateFilter(e.target.value); setCurrentPage(1) }} buttonStyle="solid">
                <Radio.Button value="Günlük">Günlük</Radio.Button>
                <Radio.Button value="Haftalık">Haftalık</Radio.Button>
                <Radio.Button value="Aylık">Aylık</Radio.Button>
                <Radio.Button value="Yıllık">Yıllık</Radio.Button>
                <Radio.Button value="Tümü">Tümü</Radio.Button>
                <Radio.Button value="Tarih Seç">Tarih Seç</Radio.Button>
              </Radio.Group>
            </Space.Compact>

            {dateFilter === 'Tarih Seç' && (
              <DatePicker.RangePicker
                format="DD.MM.YYYY"
                value={customDateRange}
                onChange={(dates: any) => setCustomDateRange(dates)}
                style={{ width: 240 }}
              />
            )}
          </div>

          <div style={{ display: 'flex', alignItems: 'center', gap: 8, flexWrap: 'wrap' }}>
            <span
              style={{
                display: 'inline-flex',
                alignItems: 'center',
                gap: 6,
                fontSize: 12,
                padding: '3px 10px',
                borderRadius: 6,
                background: 'rgba(22, 104, 220, 0.10)',
                border: '1px solid rgba(22, 104, 220, 0.25)',
                color: '#1668dc',
                fontWeight: 600,
              }}
            >
              <span style={{ width: 6, height: 6, borderRadius: '50%', background: '#1668dc' }} />
              Zimmetli / İşlemde: {zimmetliCount}
            </span>
            <span
              style={{
                display: 'inline-flex',
                alignItems: 'center',
                gap: 6,
                fontSize: 12,
                padding: '3px 10px',
                borderRadius: 6,
                background: 'rgba(250, 173, 20, 0.12)',
                border: '1px solid rgba(250, 173, 20, 0.30)',
                color: '#d48806',
                fontWeight: 600,
              }}
            >
              <span style={{ width: 6, height: 6, borderRadius: '50%', background: '#faad14' }} />
              Beklemede: {beklemedeCount}
            </span>
          </div>
        </div>
      </div>

      <div className="data-table-wrapper">
        <div className="table-toolbar" style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: 12 }}>
          <Space wrap>
            <Input prefix={<SearchOutlined style={{ color: 'var(--text-muted)' }} />}
              placeholder="Evrak no veya birim ara..." value={search}
              onChange={e => setSearch(e.target.value)} style={{ width: 250 }} allowClear />
            <Select placeholder="Evrak Türü" value={tipFilter} onChange={setTipFilter} allowClear style={{ width: 170 }}>
              <Option value="adli_evrak">Gelen Adli Evrak</Option>
              <Option value="diger_birim">Gelen Diger Birim</Option>
            </Select>
            <Select placeholder="Durum" value={durumFilter} onChange={setDurumFilter} allowClear style={{ width: 140 }}>
              {Object.entries(durumConfig).map(([k, v]) => <Option key={k} value={k}>{v.label}</Option>)}
            </Select>
            <Select
              placeholder="Zimmetli"
              value={zimmetFilter}
              onChange={setZimmetFilter}
              allowClear
              style={{ width: 160 }}
              showSearch
              filterOption={(input, option) =>
                String(option?.children ?? '').toLowerCase().includes(input.toLowerCase())
              }
            >
              <Option value="__bos__">❌ Zimmet Yok</Option>
              {onlPersonel.map(p => (
                <Option key={p.full_name} value={p.full_name}>{p.full_name}</Option>
              ))}
            </Select>
            {hasActiveFilters && (
              <Button
                type="text"
                size="small"
                icon={<ClearOutlined />}
                onClick={() => {
                  setSearch('')
                  setTipFilter(undefined)
                  setDurumFilter(undefined)
                  setZimmetFilter(undefined)
                }}
                style={{ color: 'var(--text-secondary)', fontSize: 12 }}
              >
                Filtreleri Temizle
              </Button>
            )}
          </Space>
          
          <div style={{ display: 'flex', alignItems: 'center', gap: 8, flexWrap: 'wrap', marginLeft: 'auto' }}>
            {isAdminOrChief && filtered.length > 0 && (
              <>
                {selectedRowKeys.length > 0 ? (
                  <>
                    <Tag color="red" style={{ margin: 0, fontWeight: 600 }}>
                      {selectedRowKeys.length} evrak seçildi
                    </Tag>
                    <Button
                      size="small"
                      onClick={() => setSelectedRowKeys([])}
                    >
                      Seçimi Kaldır
                    </Button>
                    <Popconfirm
                      title="Seçilen Evrakları Sil"
                      description={`Seçili ${selectedRowKeys.length} adet evrakı (ve bağlantılı kontrollerini) silmek istediğinize emin misiniz?`}
                      onConfirm={() => handleBulkDelete(selectedRowKeys)}
                      okText="Evet, Sil"
                      cancelText="İptal"
                      okButtonProps={{ danger: true }}
                    >
                      <Button size="small" type="primary" danger icon={<DeleteOutlined />}>
                        Seçilenleri Sil ({selectedRowKeys.length})
                      </Button>
                    </Popconfirm>
                  </>
                ) : (
                  <>
                    <Button
                      size="small"
                      icon={<CheckOutlined />}
                      onClick={() => setSelectedRowKeys(filtered.map((r: any) => r.id ?? r.key))}
                    >
                      Tümünü Seç ({filtered.length})
                    </Button>
                    <Popconfirm
                      title="Listelenen Tüm Evrakları Sil"
                      description={`Listelenen ${filtered.length} adet evrakın tamamını silmek istediğinize emin misiniz?`}
                      onConfirm={() => handleBulkDelete(filtered.map((r: any) => r.id ?? r.key))}
                      okText="Evet, Tümünü Sil"
                      cancelText="İptal"
                      okButtonProps={{ danger: true }}
                    >
                      <Button size="small" danger icon={<DeleteOutlined />}>
                        Toplu Sil ({filtered.length})
                      </Button>
                    </Popconfirm>
                  </>
                )}
              </>
            )}
            <TablePageSizeControl
              totalCount={filtered.length}
              pageSize={pageSize}
              onChange={handlePageSizeChange}
              accentColor="#1668dc"
            />
          </div>
        </div>
        <Table
          dataSource={filtered}
          columns={columns}
          rowKey={(r: any) => r.id ?? r.key}
          rowSelection={isAdminOrChief ? {
            selectedRowKeys,
            onChange: (keys) => setSelectedRowKeys(keys),
            preserveSelectedRowKeys: true,
          } : undefined}
          size="small"
          pagination={{
            current: currentPage,
            pageSize: pageSize === 'all' ? Math.max(1, filtered.length) : pageSize,
            showSizeChanger: true,
            pageSizeOptions: ['10', '15', '20', '25', '50', '100', '250', '500'],
            locale: { items_per_page: '/ sayfa' },
            onChange: (page, size) => {
              setCurrentPage(page)
              const currentNumericSize = pageSize === 'all' ? filtered.length : pageSize
              if (size && size !== currentNumericSize) {
                handlePageSizeChange(size)
              }
            },
            showTotal: (t, range) => `Toplam ${t} kayıt (${range[0]}-${range[1]} arası gösteriliyor)`,
          }}
        />
      </div>

      {/* Yeni Evrak Modal */}
      <Modal title="Yeni Evrak Ekle" open={isAddOpen}
        onCancel={() => { setIsAddOpen(false); addForm.resetFields(); setAddFormTip(undefined) }}
        onOk={() => addForm.submit()} okText="Kaydet" cancelText="Iptal"
        width={560}>
        <Form form={addForm} layout="vertical" onFinish={handleAdd}
          onValuesChange={(changed) => {
            if (changed.tip !== undefined) setAddFormTip(changed.tip)
          }}>
          <Form.Item name="tip" label="Evrak Turu" rules={[{ required: true }]}>
            <Select>
              <Option value="adli_evrak">Gelen Adli Evrak</Option>
              <Option value="diger_birim">Gelen Diger Birim</Option>
            </Select>
          </Form.Item>

          {/* OCR TARAMA — Adli Evrak ve Diğer Birim seçildiğinde görünür (farklı kriterlerle) */}
          <OCRScanner
            key={`${isAddOpen ? 'add-open' : 'add-closed'}-${addFormTip || 'none'}`}
            visible={addFormTip === 'adli_evrak' || addFormTip === 'diger_birim'}
            mode={addFormTip === 'diger_birim' ? 'diger' : 'adli'}
            onScanComplete={handleOcrComplete}
          />

          <Form.Item name="ebys_no" label="EBYS No">
            <Input
              placeholder="Örn: 2026.09.28-08.17.12.657-86"
              style={{ fontFamily: 'monospace', fontSize: 12 }}
            />
          </Form.Item>
          <Form.Item name="evrak_no" label="Evrak No" rules={[{ required: true }]}>
            <Input placeholder="Orn: 2026/1234" />
          </Form.Item>
          <Form.Item name="tarih" label="Tarih" rules={[{ required: true }]}>
            <DatePicker format="DD.MM.YYYY" style={{ width: '100%' }} />
          </Form.Item>
          <Form.Item noStyle shouldUpdate={(prev, curr) => prev.tip !== curr.tip || prev.gonderen !== curr.gonderen}>
            {({ getFieldValue }) => {
              const tip = getFieldValue('tip')
              const gonderen = getFieldValue('gonderen')
              return (
                <>
                  <Form.Item name="gonderen" label="Talep Eden Birim" rules={[{ required: true }]}>
                    {tip === 'diger_birim' ? (
                      <Select placeholder="Hangi birim gonderdi?" showSearch allowClear>
                        {ONL_REQUESTING_UNITS.map(u => <Option key={u} value={u}>{u}</Option>)}
                      </Select>
                    ) : tip === 'adli_evrak' ? (
                      <Select placeholder="Hangi makam gonderdi?" showSearch allowClear>
                        {ONL_JUDICIAL_UNITS.map(u => <Option key={u} value={u}>{u}</Option>)}
                      </Select>
                    ) : (
                      <Input placeholder="Hangi birim gonderdi?" />
                    )}
                  </Form.Item>
                  {tip === 'adli_evrak' && gonderen === 'Diger Adli Makam' && (
                    <Form.Item name="gonderen_diger" label="Diger Adli Makam (aciklayin)"
                      rules={[{ required: true, message: 'Lutfen makam adini yazin' }]}>
                      <Input placeholder="Orn: Tokat Bolge Adliye Mahkemesi..." />
                    </Form.Item>
                  )}
                </>
              )
            }}
          </Form.Item>
          <Form.Item name="suc_konusu" label="Suç Konusu">
            <Select showSearch allowClear placeholder="Suç konusu seçiniz" optionFilterProp="children">
              {crimeTypes.map(c => <Select.Option key={c.value} value={c.value}>{c.label}</Select.Option>)}
            </Select>
          </Form.Item>
          <Form.Item name="konu" label="Konu">
            <Input.TextArea rows={3} placeholder="Evrak konusu veya kisa aciklama..." />
          </Form.Item>
        </Form>
      </Modal>

      {/* Zimmet Modal */}
      <Modal
        title={
          <span>
            {zimmetRecord?.atanan_personel
              ? `🔄 Yeniden Zimmetle / Devret — ${zimmetRecord?.evrak_no}`
              : `👤 Personele Zimmetle — ${zimmetRecord?.evrak_no}`}
          </span>
        }
        open={!!zimmetRecord}
        onCancel={() => { setZimmetRecord(null); zimmetForm.resetFields() }}
        onOk={() => zimmetForm.submit()}
        okText={zimmetRecord?.atanan_personel ? 'Yeniden Zimmetle' : 'Zimmetle'}
        cancelText="İptal"
        okButtonProps={{ style: { background: '#1668dc', borderColor: '#1668dc' } }}>
        <Form form={zimmetForm} layout="vertical" onFinish={handleZimmet}>
          <Form.Item name="atanan_personel" label="Zimmetlenecek Personel"
            rules={[{ required: true, message: 'Personel secin' }]}>
            <Select placeholder="Personel secin" showSearch>
              {(onlPersonel.length > 0 ? onlPersonel : users).map(u =>
                <Option key={u.id || u.full_name} value={u.full_name}>{u.full_name}</Option>
              )}
            </Select>
          </Form.Item>
          <Form.Item name="not" label="Not (opsiyonel)">
            <Input.TextArea rows={2} placeholder="Zimmet notu..." />
          </Form.Item>
        </Form>
      </Modal>

      {/* Yeniden Zimmetle / Zimmeti Kaldır Onay Modal */}
      <Modal
        title={<span><UserAddOutlined style={{ color: '#faad14', marginRight: 8 }} /> Yeniden Zimmetle / Devret</span>}
        open={!!confirmZimmetRecord}
        onCancel={() => setConfirmZimmetRecord(null)}
        footer={[
          <Button key="cancel" onClick={() => setConfirmZimmetRecord(null)}>İptal</Button>,
          <Button key="remove" danger onClick={() => handleRemoveZimmet(confirmZimmetRecord)}>Zimmeti Kaldır</Button>,
          <Button key="reassign" type="primary" onClick={() => {
            const rec = confirmZimmetRecord
            setConfirmZimmetRecord(null)
            proceedWithZimmet(rec)
          }}>Evet, Yeniden Dağıt</Button>
        ]}
      >
        <span>
          Bu evrak halihazırda <strong>{confirmZimmetRecord?.atanan_personel}</strong> adlı personele zimmetli.<br/><br/>
          Evrakın zimmetini tamamen kaldırmak veya başka bir personele yeniden dağıtmak istiyor musunuz?
        </span>
      </Modal>

      {/* Detay Modal */}
      <Modal
        title={<span><FileTextOutlined /> Evrak Detayi - {detailRecord?.evrak_no}</span>}
        open={!!detailRecord} onCancel={() => setDetailRecord(null)}
        footer={[
          (() => {
            const linkedResen = getLinkedResenRaporNo(detailRecord)
            const isTransferred = Boolean(linkedResen || detailRecord?.resen_aktarildi)
            const canAct = (detailRecord?.atanan_personel === user?.full_name || isAdminOrChief) && (detailRecord?.durum !== 'tamamlandi' || isTransferred)
            if (!canAct) return null

            return (
              <Button
                key="resen"
                type="primary"
                icon={<ThunderboltOutlined />}
                style={{
                  background: isTransferred ? '#52c41a' : '#d97706',
                  borderColor: isTransferred ? '#52c41a' : '#d97706'
                }}
                onClick={() => {
                  const rec = detailRecord
                  setDetailRecord(null)
                  handleStartResenFromEvrak(rec)
                }}
              >
                {isTransferred ? `Resen Çalışmayı Aç${linkedResen ? ` (${linkedResen})` : ''}` : 'Resen Çalışma Başlat'}
              </Button>
            )
          })(),
          <Button key="kapat" onClick={() => setDetailRecord(null)}>Kapat</Button>
        ]}
        width={560}>
        {detailRecord && (
          <div>
            {(() => {
              const linkedResen = getLinkedResenRaporNo(detailRecord)
              if (!linkedResen && !detailRecord.resen_aktarildi) return null
              return (
                <div
                  style={{
                    background: 'rgba(82, 196, 26, 0.08)',
                    border: '1px solid rgba(82, 196, 26, 0.3)',
                    borderRadius: 8,
                    padding: '10px 14px',
                    display: 'flex',
                    alignItems: 'center',
                    justifyContent: 'space-between',
                    marginBottom: 14,
                  }}
                >
                  <div style={{ display: 'flex', alignItems: 'center', gap: 10 }}>
                    <ThunderboltOutlined style={{ color: '#52c41a', fontSize: 18 }} />
                    <div>
                      <div style={{ fontSize: 12, fontWeight: 600, color: '#52c41a' }}>
                        Resen Çalışmaya Aktarıldı {linkedResen ? `(${linkedResen})` : ''}
                      </div>
                      <div style={{ fontSize: 11, color: 'var(--text-secondary)' }}>
                        Bu evrak Resen Çalışmalar modülüne aktarılmıştır.
                      </div>
                    </div>
                  </div>
                  {linkedResen && (
                    <Button
                      type="primary"
                      size="small"
                      style={{ background: '#52c41a', borderColor: '#52c41a' }}
                      onClick={() => {
                        setDetailRecord(null)
                        navigate(`/onl/resen?openRapor=${encodeURIComponent(linkedResen)}`)
                      }}
                    >
                      Resen Çalışmayı Aç
                    </Button>
                  )}
                </div>
              )
            })()}
            <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 8, marginBottom: 16 }}>
              {[
                ...(detailRecord.ebys_no ? [{ label: 'EBYS No', value: detailRecord.ebys_no }] : []),
                { label: 'Evrak No', value: detailRecord.evrak_no },
                { label: 'Tarih', value: detailRecord.tarih },
                { label: 'Tur', value: tipLabel[detailRecord.tip]?.label },
                { label: 'Durum', value: durumConfig[detailRecord.durum]?.label },
                { label: 'Gonderen', value: detailRecord.gonderen },
                { label: 'Zimmetli', value: detailRecord.atanan_personel || '-' },
                { label: 'Gonderilme', value: detailRecord.gonderilme },
                { label: 'Ekleyen', value: detailRecord.rapor_personel },
              ].map(item => (
                <div key={item.label} style={{ background: 'var(--bg-base)', borderRadius: 6, padding: '8px 12px', border: '1px solid var(--border-subtle)' }}>
                  <div style={{ color: 'var(--text-tertiary)', fontSize: 10, marginBottom: 2 }}>{item.label}</div>
                  <div style={{ color: 'var(--text-primary)', fontSize: 12, fontWeight: 500 }}>{item.value || '-'}</div>
                </div>
              ))}
            </div>
            {detailRecord.konu && detailRecord.konu !== '-' && (
              <div style={{ background: 'var(--bg-base)', borderRadius: 6, padding: '8px 12px', border: '1px solid var(--border-subtle)', marginBottom: 16 }}>
                <div style={{ color: 'var(--text-tertiary)', fontSize: 10, marginBottom: 2 }}>Konu</div>
                <div style={{ color: 'var(--text-primary)', fontSize: 12 }}>{detailRecord.konu}</div>
              </div>
            )}
            <Divider style={{ borderColor: 'var(--border-subtle)', margin: '12px 0' }}>Islem Gecmisi</Divider>
            <Timeline items={(detailRecord.log || []).map((l: any) => ({
              color: l.islem?.includes('silindi') ? 'red' : l.islem?.includes('gonderildi') ? 'green' : l.islem?.includes('tamamlandi') ? 'green' : l.islem?.includes('zimmet') ? 'blue' : 'gray',
              children: (
                <div>
                  <div style={{ color: 'var(--text-primary)', fontSize: 12 }}>{l.islem}</div>
                  <div style={{ color: 'var(--text-tertiary)', fontSize: 10 }}>{l.zaman} - {l.personel}</div>
                </div>
              ),
            }))} />
          </div>
        )}
      </Modal>

      {/* Gönderildi Modal */}
      <Modal
        title={<span style={{ color: 'var(--text-primary)' }}>Gönderilme Tarihi & Tespit Durumu</span>}
        open={!!gonderildiRecord}
        onCancel={() => setGonderildiRecord(null)}
        footer={null}
        width={420}
      >
        <Form form={gonderildiForm} layout="vertical" onFinish={handleGonderildiSubmit}>
          <p style={{ color: 'var(--text-secondary)', fontSize: 12, marginBottom: 16 }}>
            Evrakı gönderildi olarak işaretliyorsunuz. Lütfen tespit bilgisini girin. Boş bırakılan tarih şu anki zaman olarak atanır.
          </p>

          <Form.Item name="tespit_durumu" label={<span style={{ color: 'var(--text-primary)' }}>Tespit Durumu</span>} rules={[{ required: true, message: 'Tespit durumu seçin' }]}>
            <Select placeholder="Seçiniz">
              <Option value="Tespitli">Tespitli (Suç unsuru bulundu)</Option>
              <Option value="Tespitsiz">Tespitsiz (Suç unsuruna rastlanmadı)</Option>
            </Select>
          </Form.Item>

          <Form.Item
            noStyle
            shouldUpdate={(prev, curr) => prev.tespit_durumu !== curr.tespit_durumu}
          >
            {({ getFieldValue }) =>
              getFieldValue('tespit_durumu') === 'Tespitli' ? (
                <Form.Item name="sahis_sayisi" label={<span style={{ color: 'var(--text-primary)' }}>Tespit Edilen Şahıs Sayısı</span>} rules={[{ required: true, message: 'Şahıs sayısını girin' }]}>
                  <Input type="number" min={1} style={{ width: '100%', background: 'var(--bg-base)', color: 'var(--text-primary)', borderColor: 'var(--border-color)' }} placeholder="Örn: 1" />
                </Form.Item>
              ) : null
            }
          </Form.Item>

          <Form.Item name="tarih" label={<span style={{ color: 'var(--text-primary)' }}>Gönderilme Tarihi / Saati (Opsiyonel)</span>}>
            <DatePicker showTime format="DD.MM.YYYY HH:mm" style={{ width: '100%', background: 'var(--bg-base)', color: 'var(--text-primary)', borderColor: 'var(--border-color)' }} placeholder="Tarih ve Saat Seçin" />
          </Form.Item>

          <div style={{ textAlign: 'right', marginTop: 24 }}>
            <Space>
              <Button onClick={() => setGonderildiRecord(null)}>İptal</Button>
              <Button type="primary" htmlType="submit" style={{ background: '#52c41a', borderColor: '#52c41a' }}>
                Onayla ve İşaretle
              </Button>
            </Space>
          </div>
        </Form>
      </Modal>

      {/* Düzenleme Modalı */}
      <Modal
        title={<span style={{ color: 'var(--text-primary)' }}>✏️ Evrak Düzenle — {editRecord?.evrak_no}</span>}
        open={!!editRecord}
        onCancel={() => { setEditRecord(null); editForm.resetFields() }}
        onOk={() => editForm.submit()}
        okText="Güncelle"
        cancelText="İptal"
        okButtonProps={{ style: { background: '#faad14', borderColor: '#faad14' } }}
        width={520}
      >
        <Form form={editForm} layout="vertical" onFinish={handleEdit} style={{ marginTop: 16 }}>
          <Form.Item name="ebys_no" label="EBYS No">
            <Input
              placeholder="Örn: 2026.09.28-08.17.12.657-86"
              style={{ fontFamily: 'monospace', fontSize: 12 }}
            />
          </Form.Item>
          
          <Form.Item name="evrak_no" label="Evrak No" rules={[{ required: true }]}>
            <Input placeholder="Örn: 2026/1234" />
          </Form.Item>
          
          <Form.Item name="tarih" label="Tarih" rules={[{ required: true }]}>
            <DatePicker format="DD.MM.YYYY" style={{ width: '100%' }} placeholder="Tarih seç" />
          </Form.Item>
          
          {/* Evrak Türü arka planda çalışması için var ancak ekranda gizli */}
          <Form.Item name="tip" hidden>
            <Input />
          </Form.Item>

          <Form.Item noStyle shouldUpdate={(prev, curr) => prev.tip !== curr.tip}>
            {({ getFieldValue }) => {
              const tip = getFieldValue('tip')
              return (
                <Form.Item name="gonderen" label="Talep Eden Birim" rules={[{ required: true }]}>
                  {tip === 'adli_evrak' ? (
                    <Select placeholder="Hangi birim gönderdi?" showSearch allowClear>
                      {ONL_JUDICIAL_UNITS.map(u => <Option key={u} value={u}>{u}</Option>)}
                    </Select>
                  ) : tip === 'diger_birim' ? (
                    <Select placeholder="Hangi birim gönderdi?" showSearch allowClear>
                      {ONL_REQUESTING_UNITS.map(u => <Option key={u} value={u}>{u}</Option>)}
                    </Select>
                  ) : (
                    <Input placeholder="Hangi birim gönderdi?" />
                  )}
                </Form.Item>
              )
            }}
          </Form.Item>
          
          <Form.Item name="suc_konusu" label="Suç Konusu">
            <Select showSearch allowClear placeholder="Suç konusu seçiniz" optionFilterProp="children">
              {crimeTypes.map(c => <Select.Option key={c.value} value={c.value}>{c.label}</Select.Option>)}
            </Select>
          </Form.Item>
          <Form.Item name="konu" label="Konu">
            <Input.TextArea rows={3} placeholder="Evrak konusu veya kisa aciklama..." />
          </Form.Item>
        </Form>
      </Modal>

      {/* Otomatik Dağıtım Ayarları Modal */}
      <Modal title={<span><PartitionOutlined style={{ color: '#1668dc', marginRight: 8 }} />Otomatik Dağıtım Ayarları</span>}
        open={isAutoDistributeOpen}
        onCancel={() => setIsAutoDistributeOpen(false)}
        onOk={() => autoDistributeForm.submit()} okText="Ayarları Kaydet" cancelText="İptal"
        width={500}>
        <div style={{ marginBottom: 16, color: 'var(--text-secondary)', fontSize: 13, background: 'var(--bg-surface)', padding: 12, borderRadius: 6 }}>
          Bu ayarlar, evrak satırındaki "Personele Zimmetle" butonuna tıklandığında nasıl davranılacağını belirler. 
        </div>
        <Form form={autoDistributeForm} layout="vertical" onFinish={handleSaveAutoDistributeSettings}>
          <Form.Item name="dagitimModu" label="Dağıtım Modu">
            <Radio.Group>
              <Radio value="manuel">Manuel (Her defasında personel seçilir)</Radio>
              <Radio value="otomatik">Otomatik (Zimmetle'ye basınca anında havuzdan atar)</Radio>
            </Radio.Group>
          </Form.Item>

          <Form.Item noStyle shouldUpdate={(prev, curr) => prev.dagitimModu !== curr.dagitimModu}>
            {({ getFieldValue }) => {
              const mod = getFieldValue('dagitimModu')
              return (
                <div style={{ opacity: mod === 'otomatik' ? 1 : 0.5, transition: '0.3s', pointerEvents: mod === 'otomatik' ? 'auto' : 'none' }}>
                  <Form.Item name="seciliPersoneller" label="Otomatik Dağıtım Havuzundaki Personeller" 
                             rules={[{ required: mod === 'otomatik', message: 'Otomatik mod için havuz seçin' }]}>
                    <Select mode="multiple" placeholder="Personel seçin" allowClear style={{ width: '100%' }}>
                      {onlPersonel.map(u => (
                        <Option key={u.id} value={u.full_name}>{u.full_name}</Option>
                      ))}
                    </Select>
                  </Form.Item>
                  <div style={{ color: 'var(--text-secondary)', fontSize: 12, marginTop: -16, marginBottom: 16 }}>
                    Yük dengelemesi bu havuzdaki personeller arasında yapılır.
                  </div>
                </div>
              )
            }}
          </Form.Item>
        </Form>
      </Modal>
    </div>
  )
}
