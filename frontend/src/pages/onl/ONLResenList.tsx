import React, { useState, useEffect, useRef, useMemo, useCallback } from 'react'
import axios from 'axios'
import dayjs from 'dayjs'
import {
  Table, Button, Input, Select, Tag, Space, Tooltip,
  Upload, Modal, message, notification, Progress, Alert, Spin, Form, Divider, Popconfirm, Checkbox, Radio, DatePicker, Switch, InputNumber,
  Tabs, Badge, Image, Timeline
} from 'antd'
import {
  SearchOutlined, PlusOutlined, UploadOutlined,
  FilterOutlined, ExportOutlined, EditOutlined,
  EyeOutlined, CheckCircleOutlined, WarningOutlined,
  FileTextOutlined, FilePdfOutlined, DeleteOutlined, UpOutlined, DownOutlined,
  FileExcelOutlined, FolderOpenOutlined, CloudUploadOutlined,
  FolderOutlined, CheckOutlined, ClearOutlined, SyncOutlined,
  ExclamationCircleOutlined, TableOutlined, AppstoreOutlined, CalendarOutlined
} from '@ant-design/icons'
import { useNavigate, useSearchParams } from 'react-router-dom'
import { parsePdfText } from '../../utils/pdfParser'
import { parseResenReportFile, parseResenReportText, uploadCompressedPdf, ParsedResenReport } from '../../utils/resenReportParser'
import { resolveGonderilenBirim } from '../../utils/birimResolver'
import { getFilesFromDropEvent, getDetailedDropResult } from '../../utils/fileDropHelper'
import {
  parseExcelWorkbookData, parseExcelFileObject, ParsedResenRow, cleanGonderilenBirim
} from '../../utils/resenExcelParser'
import { useAuthStore, useUsersStore } from '../../store'
import { ONL_SENT_UNITS, PLATFORMS } from '../../constants'
import { getCachedData, setCachedData, fetchCollectionData, setEditingRecord } from '../../utils/dataCache'
import TablePageSizeControl from '../../components/common/TablePageSizeControl'
import * as XLSX from 'xlsx'
import isBetween from 'dayjs/plugin/isBetween'
import isSameOrAfter from 'dayjs/plugin/isSameOrAfter'
import isSameOrBefore from 'dayjs/plugin/isSameOrBefore'

dayjs.extend(isBetween)
dayjs.extend(isSameOrAfter)
dayjs.extend(isSameOrBefore)

const { RangePicker } = DatePicker
const { Option } = Select

const TARGET_FIELDS = [
  { key: 'rapor_tarihi', label: 'Tarih' },
  { key: 'rapor_no', label: 'Rapor No' },
  { key: 'platform', label: 'Platform' },
  { key: 'kullanici', label: 'Kullanıcı Adı' },
  { key: 'url', label: 'URL' },
  { key: 'supheli', label: 'Adı Soyadı' },
  { key: 'tc_kimlik', label: 'TC Kimlik No' },
  { key: 'adres', label: 'Adres' },
  { key: 'suc_konusu', label: 'Suç Konusu' },
  { key: 'gonderilen_birim', label: 'Gönderildiği Birim' },
]

const mockData: any[] = []

const akibetColor: Record<string, string> = {
  'Gözaltı': 'orange', 'Tutuklu': 'red', 'Adli Kontrol': 'purple',
  'Serbest': 'default', 'İdari Para Cezası': 'gold', 'Devam Ediyor': 'blue',
  'Gönderildi': 'green',
}

import { useCrimeTypes } from '../../hooks/useCrimeTypes'

/**
 * Kaydın işlem geçmişini döndürür. Eğer log dizisi boşsa (eski veya log tutulmamış kayıtlar),
 * kaydın mevcut alanlarından geriye dönük mantıklı işlem adımlarını akıllıca üretir.
 */
export function getRecordLogList(record: any, currentUser?: string): any[] {
  if (!record) return []

  const yukleyenKisi = record.ekleyen || record.yukleyen || record.kaydeden || currentUser || 'Bilinmeyen'

  if (Array.isArray(record.log) && record.log.length > 0) {
    return record.log.map((l: any) => {
      // "Sistem / İçe Aktarma" veya "Sistem" ibaresini gerçek yükleyen kullanıcı ile dinamik eşle
      if (!l.personel || l.personel === 'Sistem / İçe Aktarma' || l.personel === 'Sistem') {
        return {
          ...l,
          personel: yukleyenKisi,
        }
      }
      return l
    })
  }

  const logs: any[] = []
  const tarih = record.yukleme_tarihi || record.rapor_tarihi || dayjs().format('DD.MM.YYYY')

  // 1. Evrak yükleme / sisteme giriş
  logs.push({
    zaman: tarih,
    islem: record._kaynak ? `Evrak sisteme yüklendi (${record._kaynak})` : 'Resen Çalışma / Rapor sisteme yüklendi',
    personel: yukleyenKisi,
  })

  // 2. Zimmet durumu
  if (record.personel && record.personel !== '—') {
    logs.push({
      zaman: tarih,
      islem: `Personele zimmetlendi: ${record.personel}`,
      personel: record.personel,
    })
  }

  // 3. EBYS
  if (record.ebys_no && record.ebys_no !== '—') {
    logs.push({
      zaman: tarih,
      islem: `Giden Evrak EBYS No atandı: ${record.ebys_no}`,
      personel: record.personel || yukleyenKisi,
    })
  }

  // 4. Adli Akıbet
  if (record.adli_akibet && record.adli_akibet !== '—') {
    logs.push({
      zaman: tarih,
      islem: `Adli Akıbet durumu: ${record.adli_akibet}`,
      personel: record.personel || yukleyenKisi,
    })
  }

  return logs
}

export default function ONLResenList() {
  const { crimeTypes } = useCrimeTypes()
  const navigate = useNavigate()
  const user = useAuthStore(s => s.user)
  const { users } = useUsersStore()
  const onlPersonel = users.filter(u => (u.bureau === 'ONL' || u.bureau === 'onl') && u.active)
  const [search, setSearch] = useState('')
  const [debouncedSearch, setDebouncedSearch] = useState('')
  const [sucFilter, setSucFilter] = useState<string | undefined>()
  const [olayDurumuFilter, setOlayDurumuFilter] = useState<string | undefined>()
  const [personelFilter, setPersonelFilter] = useState<string | undefined>()
  const [bolgeFilter, setBolgeFilter] = useState<string | undefined>()
  const [period, setPeriod] = useState('tumu')
  const [dateFilterType, setDateFilterType] = useState<'evrak' | 'yukleme'>('evrak')
  const [customRange, setCustomRange] = useState<any>(null)
  const [sortField, setSortField] = useState<'d1' | 'd2' | undefined>(undefined)
  const [sortOrder, setSortOrder] = useState<'asc' | 'desc'>('asc')
  
  const [data, setData] = useState<any[]>([])
  const [totalCount, setTotalCount] = useState<number>(0)
  const [tespitliCount, setTespitliCount] = useState<number>(0)
  const [tespitsizCount, setTespitsizCount] = useState<number>(0)
  const [loading, setLoading] = useState<boolean>(true)
  const isSavingRef = useRef(false)
  const [detailRecord, setDetailRecord] = useState<any>(null)
  const [searchParams] = useSearchParams()
  const openRaporParam = searchParams.get('openRapor') || searchParams.get('search')

  // URL'den belirli bir rapor numarası ile gelinmişse otomatik filtrele ve detay modalını aç
  useEffect(() => {
    if (!openRaporParam) return
    const cleanRapor = openRaporParam.trim()
    setSearch(cleanRapor)
    setDebouncedSearch(cleanRapor)

    const matched = data.find((r: any) =>
      r.rapor_no === cleanRapor ||
      (r.rapor_no && r.rapor_no.toLowerCase().includes(cleanRapor.toLowerCase())) ||
      (r.ebys_no && r.ebys_no.includes(cleanRapor))
    )
    if (matched) {
      setDetailRecord(matched)
    } else {
      axios.get('/api/collection/onl_resen_data').then(res => {
        const all = Array.isArray(res.data) ? res.data : []
        const m = all.find((r: any) =>
          r.rapor_no === cleanRapor ||
          (r.rapor_no && r.rapor_no.toLowerCase().includes(cleanRapor.toLowerCase())) ||
          (r.ebys_no && r.ebys_no.includes(cleanRapor))
        )
        if (m) setDetailRecord(m)
      }).catch(() => {})
    }
  }, [openRaporParam, data.length])

  // Eğer açılan detay kaydında işlem geçmişi (log) henüz yoksa veya eski sistem etiketi kalmışsa, veritabanına mühürle
  useEffect(() => {
    if (detailRecord) {
      const currentUserName = user?.full_name || 'Bilinmeyen'
      const synLogs = getRecordLogList(detailRecord, currentUserName)
      const hasOldSystemLabel = Array.isArray(detailRecord.log) && detailRecord.log.some((l: any) => l.personel === 'Sistem / İçe Aktarma' || l.personel === 'Sistem')
      const isLogEmpty = !detailRecord.log || detailRecord.log.length === 0

      if (isLogEmpty || hasOldSystemLabel) {
        const yukleyenKisi = detailRecord.ekleyen || currentUserName
        axios.put(`/api/collection/onl_resen_data/${detailRecord.id}`, {
          data: { log: synLogs, ekleyen: yukleyenKisi },
          kullanici: currentUserName
        }).then(() => {
          setDetailRecord((prev: any) => (prev && prev.id === detailRecord.id ? { ...prev, log: synLogs, ekleyen: yukleyenKisi } : prev))
          setData((prevData: any[]) => prevData.map((d: any) => (d.id === detailRecord.id ? { ...d, log: synLogs, ekleyen: yukleyenKisi } : d)))
        }).catch(() => {})
      }
    }
  }, [detailRecord?.id, user?.full_name])

  // Mükerrer kontrolü için veritabanındaki tüm tekil değerler (modal açılınca yüklenir)
  const [dbDistinctValues, setDbDistinctValues] = useState<{ kullanici: Set<string>; tc_kimlik: Set<string> }>({
    kullanici: new Set(),
    tc_kimlik: new Set(),
  })

  const [selectedRowKeys, setSelectedRowKeys] = useState<React.Key[]>([])
  const [pageSize, setPageSize] = useState<number | 'all'>(() => {
    try {
      const saved = localStorage.getItem('onl_resen_page_size')
      if (saved === 'all') return 'all'
      const num = Number(saved)
      return num > 0 ? num : 15
    } catch {
      return 15
    }
  })
  const [currentPage, setCurrentPage] = useState<number>(1)

  // Arama girdisini debounce et (kullanıcı yazarken gereksiz ağ isteklerini önler)
  useEffect(() => {
    const t = setTimeout(() => {
      setDebouncedSearch(search)
      setCurrentPage(1)
    }, 250)
    return () => clearTimeout(t)
  }, [search])

  // Filtreler değişince 1. sayfaya dön
  useEffect(() => {
    setCurrentPage(1)
  }, [sucFilter, olayDurumuFilter, personelFilter, bolgeFilter, period, dateFilterType, customRange])

  const buildQueryParams = useCallback(() => {
    const f: Array<{ field: string; op: string; value?: any }> = []
    if (sucFilter) f.push({ field: 'suc_konusu', op: 'eq', value: sucFilter })
    if (olayDurumuFilter === 'onemli') f.push({ field: 'onemli_olay', op: 'truthy' })
    if (olayDurumuFilter === 'normal') f.push({ field: 'onemli_olay', op: 'falsy' })
    if (personelFilter) f.push({ field: 'personel', op: 'eq', value: personelFilter })

    let from: number | undefined
    let to: number | undefined
    const now = dayjs()
    if (period === 'gunluk') {
      from = now.startOf('day').valueOf()
      to = now.endOf('day').valueOf()
    } else if (period === 'haftalik') {
      from = now.startOf('week').valueOf()
      to = now.endOf('week').valueOf()
    } else if (period === 'aylik') {
      from = now.startOf('month').valueOf()
      to = now.endOf('month').valueOf()
    } else if (period === 'yillik') {
      from = now.startOf('year').valueOf()
      to = now.endOf('year').valueOf()
    } else if (period === 'ozel' && customRange && customRange[0] && customRange[1]) {
      from = customRange[0].startOf('day').valueOf()
      to = customRange[1].endOf('day').valueOf()
    }

    const dateCol = dateFilterType === 'evrak' ? 'd1' : 'd2'

    return {
      q: debouncedSearch.trim() || undefined,
      tag: bolgeFilter || undefined,
      f: f.length > 0 ? JSON.stringify(f) : undefined,
      dateCol: period !== 'tumu' ? dateCol : undefined,
      from,
      to,
      sort: sortField || 'ord',
      order: sortOrder || 'asc',
    }
  }, [debouncedSearch, sucFilter, olayDurumuFilter, personelFilter, bolgeFilter, period, dateFilterType, customRange, sortField, sortOrder])

  const lastEtagRef = useRef<string | null>(null)
  const fetchPageData = useCallback(async (opts?: { force?: boolean }) => {
    if (isSavingRef.current) return
    try {
      const qp = buildQueryParams()
      const numericSize = pageSize === 'all' ? 1000 : pageSize
      const params: any = {
        ...qp,
        page: currentPage,
        size: numericSize,
        groupBy: 'tespit_durumu',
      }
      const headers: Record<string, string> = {}
      if (!opts?.force && lastEtagRef.current) {
        headers['If-None-Match'] = lastEtagRef.current
      }
      const res = await axios.get('/api/query/onl_resen_data', {
        params,
        headers,
        validateStatus: (s) => (s >= 200 && s < 300) || s === 304,
      })
      if (res.status === 304) {
        setLoading(false)
        return
      }
      const etag = res.headers['etag'] || res.headers['ETag']
      if (etag) lastEtagRef.current = etag

      const items = Array.isArray(res.data?.items) ? res.data.items : []
      const total = Number(res.data?.total) || 0
      const groups = res.data?.groups || {}
      const tCount = Number(groups.Tespitli) || 0
      const tsCount = total - tCount

      setData(items)
      setTotalCount(total)
      setTespitliCount(tCount)
      setTespitsizCount(tsCount)
    } catch (err) {
      console.error('Veri çekilemedi:', err)
    } finally {
      setLoading(false)
    }
  }, [buildQueryParams, currentPage, pageSize])

  useEffect(() => {
    setLoading(true)
    fetchPageData({ force: true })
  }, [fetchPageData])

  useEffect(() => {
    const interval = setInterval(() => {
      fetchPageData()
    }, 5000)
    return () => clearInterval(interval)
  }, [fetchPageData])

  const isAdminOrChief = user?.roles?.some((r: any) => ['admin', 'chief', 'buro_amiri'].includes(r.name)) || false

  const handlePageSizeChange = (val: number | 'all') => {
    setPageSize(val)
    setCurrentPage(1)
    try {
      localStorage.setItem('onl_resen_page_size', String(val))
    } catch {}
  }

  const handleDelete = async (id: any) => {
    isSavingRef.current = true
    const deletedRecord = data.find((d: any) => (d.id ?? d.key) === id)
    try {
      await axios.delete(`/api/collection/onl_resen_data/${id}`, { data: { kullanici: user?.full_name } })
      if (deletedRecord) {
        if (deletedRecord._pdf_url && String(deletedRecord._pdf_url).startsWith('/api/onl/pdf/')) {
          axios.delete(deletedRecord._pdf_url).catch(() => {})
        }
        if (deletedRecord.kontrol_id) {
          await axios.post('/api/kontrol/delete-by-ids', { ids: [deletedRecord.kontrol_id] }).catch(() => {})
          window.dispatchEvent(new Event('onl_kontrol_updated'))
        }

        await axios.post('/api/logs/append', {
          id: String(Math.random()),
          tarih: dayjs().format('DD.MM.YYYY HH:mm:ss'),
          kullanici: user?.full_name || 'Bilinmeyen',
          modul: 'Resen Çalışmalar',
          islem: 'Silme',
          detay: `Tarih: ${deletedRecord.rapor_tarihi || '-'}; Şüpheli: ${deletedRecord.supheli || '-'}; Konu: ${deletedRecord.suc_konusu || '-'}`
        }).catch(() => {})
      }
      setSelectedRowKeys(prev => prev.filter(k => k !== id))
      window.dispatchEvent(new Event('onl_istihbarat_updated'))
      window.dispatchEvent(new Event('onl_evrak_updated'))
      message.success('Kayıt silindi (Bağlantılı kontroller dahil).')
      await fetchPageData({ force: true })
    } catch (e: any) {
      message.error('Silme başarısız: ' + (e.message || ''))
    } finally {
      setTimeout(() => { isSavingRef.current = false }, 1000)
    }
  }

  const handleBulkDelete = async (targetKeys: React.Key[]) => {
    if (!targetKeys || targetKeys.length === 0) return
    isSavingRef.current = true
    setLoading(true)
    try {
      const res = await axios.post('/api/collection/onl_resen_data/bulk-delete', {
        ids: targetKeys,
        returning: ['_pdf_url', 'kontrol_id'],
        kullanici: user?.full_name,
      })

      const infoList = Array.isArray(res.data?.info) ? res.data.info : []
      infoList.forEach((rec: any) => {
        if (rec._pdf_url && String(rec._pdf_url).startsWith('/api/onl/pdf/')) {
          axios.delete(rec._pdf_url).catch(() => {})
        }
      })

      const kontrolIds = new Set(infoList.map((r: any) => r.kontrol_id).filter(Boolean))
      if (kontrolIds.size > 0) {
        await axios.post('/api/kontrol/delete-by-ids', { ids: Array.from(kontrolIds) }).catch(() => {})
        window.dispatchEvent(new Event('onl_kontrol_updated'))
      }

      await axios.post('/api/logs/append', {
        id: String(Math.random()),
        tarih: dayjs().format('DD.MM.YYYY HH:mm:ss'),
        kullanici: user?.full_name || 'Bilinmeyen',
        modul: 'Resen Çalışmalar',
        islem: 'Toplu Silme',
        detay: `${targetKeys.length} adet Resen Çalışma kaydı toplu olarak silindi.`
      }).catch(() => {})

      setSelectedRowKeys([])
      window.dispatchEvent(new Event('onl_istihbarat_updated'))
      window.dispatchEvent(new Event('onl_evrak_updated'))
      message.success(`${targetKeys.length} kayıt başarıyla silindi (Bağlantılı kontroller dahil).`)
      await fetchPageData({ force: true })
    } catch (e: any) {
      message.error('Silme işleminde hata: ' + (e.message || ''))
    } finally {
      setLoading(false)
      setTimeout(() => { isSavingRef.current = false }, 1000)
    }
  }

  // Excel Import State
  const [excelModalVisible, setExcelModalVisible] = useState(false)
  const [excelRawData, setExcelRawData] = useState<any[]>([])
  const [excelHeaders, setExcelHeaders] = useState<string[]>([])
  const [excelMapping, setExcelMapping] = useState<Record<string, string>>({})

  // Excel Export State
  const AVAILABLE_EXPORT_COLUMNS = [
    { key: 'rapor_tarihi', label: 'Evrak Tarihi', selected: true },
    { key: 'yukleme_tarihi', label: 'Evrak Yükleme Tarihi', selected: true },
    { key: 'rapor_no', label: 'Rapor No', selected: true },
    { key: 'platform', label: 'Platform', selected: true },
    { key: 'kullanici', label: 'Kullanıcı Adı', selected: true },
    { key: 'url', label: 'URL', selected: true },
    { key: 'supheli', label: 'Adı Soyadı', selected: true },
    { key: 'tc_kimlik', label: 'TC Kimlik No', selected: true },
    { key: 'adres', label: 'Adres', selected: true },
    { key: 'suc_konusu', label: 'Suç Konusu', selected: true },
    { key: 'gonderilen_birim', label: 'Gönderildiği Birim', selected: true },
  ];
  const [exportModalVisible, setExportModalVisible] = useState(false);
  const [exportColumns, setExportColumns] = useState(AVAILABLE_EXPORT_COLUMNS);

  const moveColumn = (index: number, direction: number) => {
    const newCols = [...exportColumns];
    const temp = newCols[index];
    newCols[index] = newCols[index + direction];
    newCols[index + direction] = temp;
    setExportColumns(newCols);
  };


  const handleExcelImport = (file: File) => {
    const reader = new FileReader()
    reader.onload = (e) => {
      try {
        const data = new Uint8Array(e.target?.result as ArrayBuffer)
        const workbook = XLSX.read(data, { type: 'array' })
        const firstSheetName = workbook.SheetNames[0]
        const worksheet = workbook.Sheets[firstSheetName]
        const jsonData = XLSX.utils.sheet_to_json(worksheet, { header: 1 }) as any[][]
        
        if (jsonData.length < 2) {
          message.error('Excel dosyası boş veya başlık satırı yok.')
          return
        }

        const headers = jsonData[0] as string[]
        const rows = jsonData.slice(1).map(row => {
          const obj: any = {}
          headers.forEach((h, i) => obj[h] = row[i])
          return obj
        })

        setExcelHeaders(headers)
        setExcelRawData(rows)

        const initialMapping: Record<string, string> = {}
        let perfectMatch = true
        headers.forEach(h => {
          const matchedTarget = TARGET_FIELDS.find(t => t.label.toLowerCase() === h.trim().toLowerCase())
          if (matchedTarget) {
            initialMapping[h] = matchedTarget.key
          } else {
            perfectMatch = false
          }
        })

        setExcelMapping(initialMapping)
        setExcelModalVisible(true) // Eşleşse de eşleşmese de sor dediniz, emin olmak için
      } catch (err) {
        message.error('Excel dosyası okunurken hata oluştu.')
      }
    }
    reader.readAsArrayBuffer(file)
  }

  const executeExcelImport = async () => {
    const newRecords = excelRawData.map(row => {
      const record: any = {
        id: Math.random(),
        rapor_tarihi: new Date().toLocaleDateString('tr-TR'),
        rapor_no: 'RPR-' + new Date().getFullYear() + '-' + Math.floor(Math.random() * 9000 + 1000),
        platform: '—',
        kullanici: '—',
        url: '—',
        supheli: '—',
        tc_kimlik: '',
        adres: '—',
        suc_konusu: '—',
        tespit_durumu: 'Tespitsiz',
        gonderilen_birim: '—',
        sahis_sayisi: 0,
        personel: user?.full_name || '—',
        _kaynak: 'Excel İçe Aktarım',
      }
      
      Object.keys(excelMapping).forEach(header => {
        const targetKey = excelMapping[header]
        if (targetKey && row[header] !== undefined && row[header] !== null) {
           record[targetKey] = targetKey === 'gonderilen_birim'
             ? cleanGonderilenBirim(row[header])
             : String(row[header])
        }
      })
      
      if (record.tc_kimlik || (record.supheli && record.supheli !== '—')) {
        record.tespit_durumu = 'Tespitli'
        record.sahis_sayisi = 1
      }
      return record
    })
    
    isSavingRef.current = true
    setLoading(true)
    try {
      await axios.post('/api/collection/onl_resen_data/bulk', { items: newRecords, prepend: true, kullanici: user?.full_name })
      message.success(`${newRecords.length} kayıt Excel'den başarıyla aktarıldı.`)
      setExcelModalVisible(false)
      setExcelRawData([])
      await fetchPageData({ force: true })
    } catch (err: any) {
      message.error('Excel aktarımı başarısız: ' + (err.message || ''))
    } finally {
      setLoading(false)
      setTimeout(() => { isSavingRef.current = false }, 1000)
    }
  }

  // ─── Toplu Excel Aktarım (Klasör & Ağ Kaynağı) State & Mantığı ────────────
  const [bulkExcelModal, setBulkExcelModal] = useState(false)
  const [pdfModal, setPdfModal] = useState(false)
  
  useEffect(() => {
    if (bulkExcelModal || pdfModal) {
      axios.get('/api/query/onl_resen_data/values', { params: { fields: 'kullanici,tc_kimlik' } })
        .then(res => {
          setDbDistinctValues({
            kullanici: new Set(res.data?.kullanici || []),
            tc_kimlik: new Set(res.data?.tc_kimlik || []),
          })
        })
        .catch(() => {})
    }
  }, [bulkExcelModal, pdfModal])
  const [bulkExcelActiveTab, setBulkExcelActiveTab] = useState<'picker' | 'network'>('picker')
  const [bulkExcelNetworkPath, setBulkExcelNetworkPath] = useState('')
  const [bulkExcelProcessing, setBulkExcelProcessing] = useState(false)
  const [bulkExcelProgress, setBulkExcelProgress] = useState<{
    active: boolean
    total: number
    current: number
    fileName: string
  }>({ active: false, total: 0, current: 0, fileName: '' })
  const [bulkExcelFilesScanned, setBulkExcelFilesScanned] = useState<number>(0)
  const [bulkExcelResults, setBulkExcelResults] = useState<any[]>([])
  const [bulkExcelWarnings, setBulkExcelWarnings] = useState<string[]>([])
  const [bulkExcelDuplicates, setBulkExcelDuplicates] = useState<number>(0)
  const [bulkExcelFilter, setBulkExcelFilter] = useState<'all' | 'mukerrer' | 'tespitli' | 'tespitsiz'>('all')
  const [isBulkExcelDragOver, setIsBulkExcelDragOver] = useState(false)
  const bulkExcelFileInputRef = useRef<HTMLInputElement>(null)
  const bulkExcelQueueRef = useRef<File[]>([])
  const bulkExcelTimeoutRef = useRef<any>(null)

  const annotateBulkExcelDuplicates = (rows: any[]) => {
    const isValidCheckVal = (val: any) => {
      if (!val) return false
      const s = String(val).trim().toLowerCase()
      return s !== '' && s !== '—' && s !== '-' && s !== 'yok' && s !== 'tespitsiz' && s !== 'bilinmiyor'
    }

    const existingKullaniciSet = dbDistinctValues.kullanici
    const existingTcSet = dbDistinctValues.tc_kimlik

    const batchKullaniciSet = new Set<string>()
    const batchTcSet = new Set<string>()
    let dupCount = 0

    const annotated = rows.map(r => {
      const reasons: string[] = []
      const rKullanici = isValidCheckVal(r.kullanici) ? String(r.kullanici).trim().toLowerCase() : ''
      const rTc = isValidCheckVal(r.tc_kimlik) ? String(r.tc_kimlik).trim().toLowerCase() : ''

      if (rKullanici && existingKullaniciSet.has(rKullanici)) {
        reasons.push(`Kullanıcı Adı sistemde kayıtlı (${r.kullanici})`)
      } else if (rKullanici && batchKullaniciSet.has(rKullanici)) {
        reasons.push(`Kullanıcı Adı yüklenen listede tekrar ediyor (${r.kullanici})`)
      }

      if (rTc && existingTcSet.has(rTc)) {
        reasons.push(`TC Kimlik No sistemde kayıtlı (${r.tc_kimlik})`)
      } else if (rTc && batchTcSet.has(rTc)) {
        reasons.push(`TC Kimlik No yüklenen listede tekrar ediyor (${r.tc_kimlik})`)
      }

      if (rKullanici) batchKullaniciSet.add(rKullanici)
      if (rTc) batchTcSet.add(rTc)

      const isDup = reasons.length > 0
      if (isDup) dupCount++

      return {
        ...r,
        _mukerrer: isDup,
        _mukerrer_neden: reasons.join(' • '),
      }
    })

    return { annotated, dupCount }
  }

  const removeBulkExcelRow = (rowId: any) => {
    setBulkExcelResults(prev => {
      const next = prev.filter(r => r.id !== rowId)
      const { annotated, dupCount } = annotateBulkExcelDuplicates(next)
      setBulkExcelDuplicates(dupCount)
      if (dupCount === 0 && bulkExcelFilter === 'mukerrer') {
        setBulkExcelFilter('all')
      }
      return annotated
    })
  }

  const removeAllBulkExcelDuplicates = () => {
    setBulkExcelResults(prev => {
      const removedCount = prev.filter(r => r._mukerrer).length
      const next = prev.filter(r => !r._mukerrer)
      const { annotated, dupCount } = annotateBulkExcelDuplicates(next)
      setBulkExcelDuplicates(dupCount)
      setBulkExcelFilter('all')
      if (removedCount > 0) {
        message.success(`${removedCount} adet mükerrer kayıt listeden çıkarıldı.`)
      }
      return annotated
    })
  }

  const processBulkExcelFiles = async (files: File[]) => {
    if (!files || files.length === 0) return
    const seenFileKeys = new Set<string>()
    const excelFiles = files.filter(f => {
      const lower = f.name.toLowerCase()
      if (!(lower.endsWith('.xlsx') || lower.endsWith('.xls')) || f.name.startsWith('~$')) return false
      const fileKey = `${(f as any).webkitRelativePath || f.name}_${f.size}_${f.lastModified}`
      if (seenFileKeys.has(fileKey)) return false
      seenFileKeys.add(fileKey)
      return true
    })

    if (excelFiles.length === 0) {
      message.warning('Seçilen klasörde/öğelerde geçerli Excel (.xlsx, .xls) dosyası bulunamadı.')
      return
    }

    setBulkExcelProcessing(true)
    setBulkExcelProgress({ active: true, total: excelFiles.length, current: 0, fileName: '' })
    setBulkExcelFilesScanned(prev => prev + excelFiles.length)

    const allExtractedRows: ParsedResenRow[] = []
    const warnings: string[] = []

    for (let i = 0; i < excelFiles.length; i++) {
      const file = excelFiles[i]
      setBulkExcelProgress({ active: true, total: excelFiles.length, current: i + 1, fileName: file.name })
      try {
        const res = await parseExcelFileObject(file, user?.full_name)
        if (res.rows && res.rows.length > 0) {
          allExtractedRows.push(...res.rows)
        } else if (res.warning) {
          warnings.push(`${file.name}: ${res.warning}`)
        } else if (res.error) {
          warnings.push(`${file.name}: ${res.error}`)
        }
      } catch (err: any) {
        warnings.push(`${file.name}: ${err?.message || 'Okuma hatası'}`)
      }
    }

    // Mükerrer kontrolü
    let currentDupCount = 0
    setBulkExcelResults(prev => {
      const combined = [...prev, ...allExtractedRows]
      const { annotated, dupCount } = annotateBulkExcelDuplicates(combined)
      currentDupCount = dupCount
      setBulkExcelDuplicates(dupCount)
      return annotated
    })
    setBulkExcelWarnings(prev => [...prev, ...warnings])
    setBulkExcelProgress({ active: false, total: 0, current: 0, fileName: '' })
    setBulkExcelProcessing(false)

    notification.success({
      message: 'Toplu Excel İncelemesi Tamamlandı',
      description: (
        <div style={{ fontSize: 13, marginTop: 4 }}>
          <div>Toplam <strong>{excelFiles.length}</strong> adet Excel dosyası incelendi.</div>
          <div>Toplam <strong>{allExtractedRows.length}</strong> adet yeni kayıt hazırlandı.</div>
          {currentDupCount > 0 && (
            <div style={{ color: '#f85149', marginTop: 4 }}>
              ⚠️ {currentDupCount} adet mükerrer kayıt tespit edildi (tabloda kırmızı ile işaretlendi).
            </div>
          )}
        </div>
      ),
      placement: 'topRight',
      duration: 5,
    })
  }

  const queueExcelForProcessing = (file: File) => {
    const lower = file.name.toLowerCase()
    if ((lower.endsWith('.xlsx') || lower.endsWith('.xls')) && !file.name.startsWith('~$')) {
      bulkExcelQueueRef.current.push(file)
      if (bulkExcelTimeoutRef.current) clearTimeout(bulkExcelTimeoutRef.current)
      bulkExcelTimeoutRef.current = setTimeout(() => {
        const filesToProcess = [...bulkExcelQueueRef.current]
        bulkExcelQueueRef.current = []
        processBulkExcelFiles(filesToProcess)
      }, 150)
    }
  }

  const handleScanNetworkFolder = async () => {
    if (!bulkExcelNetworkPath.trim()) {
      message.warning('Lütfen bir klasör veya ağ yolu (örn. \\\\sunucu\\paylasim\\resen) giriniz.')
      return
    }

    setBulkExcelProcessing(true)
    setBulkExcelProgress({ active: true, total: 0, current: 0, fileName: 'Ağ/klasör taranıyor...' })

    try {
      const res = await axios.post('/api/onl/scan-excel-folder', { folderPath: bulkExcelNetworkPath.trim() })
      const { files, totalFound } = res.data

      if (!files || files.length === 0) {
        message.warning('Belirtilen ağ veya yerel klasörde Excel dosyası bulunamadı.')
        setBulkExcelProcessing(false)
        setBulkExcelProgress({ active: false, total: 0, current: 0, fileName: '' })
        return
      }

      setBulkExcelProgress({ active: true, total: files.length, current: 0, fileName: '' })
      setBulkExcelFilesScanned(files.length)

      const allExtractedRows: ParsedResenRow[] = []
      const warnings: string[] = []

      for (let i = 0; i < files.length; i++) {
        const f = files[i]
        setBulkExcelProgress({ active: true, total: files.length, current: i + 1, fileName: f.name })
        if (f.error) {
          warnings.push(`${f.name}: ${f.error}`)
          continue
        }
        try {
          const binaryStr = atob(f.base64)
          const len = binaryStr.length
          const bytes = new Uint8Array(len)
          for (let j = 0; j < len; j++) {
            bytes[j] = binaryStr.charCodeAt(j)
          }
          const parseRes = parseExcelWorkbookData(bytes, f.name, user?.full_name)
          if (parseRes.rows && parseRes.rows.length > 0) {
            allExtractedRows.push(...parseRes.rows)
          } else if (parseRes.warning) {
            warnings.push(`${f.name}: ${parseRes.warning}`)
          } else if (parseRes.error) {
            warnings.push(`${f.name}: ${parseRes.error}`)
          }
        } catch (e: any) {
          warnings.push(`${f.name}: ${e?.message || 'Ayrıştırma hatası'}`)
        }
      }

      setBulkExcelResults(prev => {
        const combined = [...prev, ...allExtractedRows]
        const { annotated, dupCount } = annotateBulkExcelDuplicates(combined)
        setBulkExcelDuplicates(dupCount)
        return annotated
      })
      setBulkExcelWarnings(prev => [...prev, ...warnings])

      notification.success({
        message: 'Ağ / Klasör Taraması Tamamlandı',
        description: `${totalFound} dosya incelendi, ${allExtractedRows.length} kayıt hazırlandı.`
      })
    } catch (err: any) {
      message.error(err?.response?.data?.error || err?.message || 'Klasör taranırken bir hata oluştu.')
    } finally {
      setBulkExcelProcessing(false)
      setBulkExcelProgress({ active: false, total: 0, current: 0, fileName: '' })
    }
  }

  const executeBulkExcelImport = async () => {
    if (bulkExcelResults.length === 0) {
      message.warning('İçe aktarılacak kayıt bulunmuyor.')
      return
    }

    isSavingRef.current = true
    setBulkExcelProcessing(true)

    try {
      const newRecords = bulkExcelResults.map(({ _mukerrer, _mukerrer_neden, ...r }) => ({
        ...r,
        gonderilen_birim: cleanGonderilenBirim(r.gonderilen_birim),
        yukleme_tarihi: dayjs().format('DD.MM.YYYY'),
        kontrol_id: r.tespit_durumu === 'Tespitli' ? Math.random().toString(36).substr(2, 9) : undefined
      }))

      const tespitliRecords = newRecords.filter(r => r.tespit_durumu === 'Tespitli' && r.kontrol_id)
      const newKontrolEntries = tespitliRecords.map(r => ({
        id: r.kontrol_id,
        tarih: r.rapor_tarihi || dayjs().format('DD.MM.YYYY'),
        hesap_sayisi: 1,
        tespit_durumu: 'Tespitli',
        sahis_sayisi: r.sahis_sayisi || 1,
        personel: r.personel || user?.full_name || 'Bilinmiyor',
        notlar: `Toplu Excel Resen Kaydı: ${r.kullanici || 'Bilinmiyor'} - ${r.suc_konusu || ''} (${r._kaynak || ''})`
      }))

      const logEntry = {
        id: String(Math.random()),
        tarih: dayjs().format('DD.MM.YYYY HH:mm:ss'),
        kullanici: user?.full_name || 'Bilinmeyen',
        modul: 'Resen Çalışmalar',
        islem: 'Toplu Excel İçe Aktarma',
        detay: `${newRecords.length} adet kayıt aktarıldı. (Tespitli: ${tespitliRecords.length})`
      }

      // Önce sunucudan güncel veriyi çekip birleştir veya atomik endpoint'i kullan
      let finalUpdated: any[] = [...newRecords, ...data]
      try {
        const atomicRes = await axios.post('/api/onl/bulk-import-resen', {
          newRecords,
          newKontrolEntries,
          logEntry,
        })
        if (atomicRes.data && Array.isArray(atomicRes.data.data)) {
          finalUpdated = atomicRes.data.data
        }
      } catch {
        // Sunucu henüz yeniden başlatılmadıysa bulk endpoint üzerinden ekle
        await axios.post('/api/collection/onl_resen_data/bulk', {
          items: newRecords,
          prepend: true,
          kullanici: user?.full_name || 'Bilinmeyen',
        }).catch(() => {})

        if (newKontrolEntries.length > 0) {
          await axios.post('/api/collection/onl_kontrol_listesi/bulk', {
            items: newKontrolEntries,
            prepend: true,
          }).catch(() => {})
        }

        await axios.post('/api/logs/append', logEntry).catch(() => {})
      }

      window.dispatchEvent(new Event('onl_kontrol_updated'))
      if (period !== 'tumu') setPeriod('tumu')
      message.success(`${newRecords.length} adet kayıt Resen Çalışmalara başarıyla eklendi!`)
      setBulkExcelModal(false)
      setBulkExcelResults([])
      setBulkExcelWarnings([])
      setBulkExcelFilesScanned(0)
      setBulkExcelDuplicates(0)
      setBulkExcelFilter('all')
      await fetchPageData({ force: true })
    } catch (err: any) {
      message.error('Veriler kaydedilirken bir hata oluştu: ' + (err?.response?.data?.error || err?.message || ''))
    } finally {
      setBulkExcelProcessing(false)
      setTimeout(() => { isSavingRef.current = false }, 2000)
    }
  }

  
  // Tespit Toggle State
  const [tespitModalOpen, setTespitModalOpen] = useState(false)
  const [tespitTargetRecord, setTespitTargetRecord] = useState<any>(null)
  const [tespitSahisSayisi, setTespitSahisSayisi] = useState<number | null>(1)

  const handleTespitToggle = (checked: boolean, r: any) => {
    if (!checked) {
      updateTespitDurumu(r.id, 'Tespitsiz', 0)
    } else {
      setTespitTargetRecord(r)
      setTespitSahisSayisi(r.sahis_sayisi || 1)
      setTespitModalOpen(true)
    }
  }

  const updateTespitDurumu = async (id: any, durumu: string, sahis: number) => {
    const r = data.find((d: any) => d.id === id)
    const newKontrolId = r?.kontrol_id || (durumu === 'Tespitli' ? Math.random().toString(36).substr(2, 9) : undefined)
    const patch: any = { tespit_durumu: durumu, sahis_sayisi: sahis }
    if (newKontrolId && !r?.kontrol_id) patch.kontrol_id = newKontrolId

    // Optimistik güncelleme
    setData(prev => prev.map(d => d.id === id ? { ...d, ...patch } : d))
    try {
      await axios.put(`/api/collection/onl_resen_data/${id}`, { data: patch, kullanici: user?.full_name })
      if (r) {
        const kontrolRes = await axios.get('/api/data/onl_kontrol_listesi').catch(() => ({ data: [] }))
        let kontrolList = Array.isArray(kontrolRes.data) ? kontrolRes.data : []
        if (!r.kontrol_id && durumu === 'Tespitli') {
          const nk = {
            id: newKontrolId,
            tarih: r.rapor_tarihi || dayjs().format('DD.MM.YYYY'),
            hesap_sayisi: 1,
            tespit_durumu: durumu,
            sahis_sayisi: sahis,
            personel: r.personel || user?.full_name || 'Bilinmiyor',
            notlar: `Resen Çalışma Kaydı: ${r.kullanici || 'Bilinmiyor'} - ${r.suc_konusu || ''}`,
          }
          kontrolList = [nk, ...kontrolList]
        } else {
          kontrolList = kontrolList.map((k: any) => {
            if (k.id === r.kontrol_id) {
              return { ...k, tespit_durumu: durumu, sahis_sayisi: sahis }
            }
            return k
          })
        }
        await axios.post('/api/data/onl_kontrol_listesi', kontrolList).catch(() => {})
        window.dispatchEvent(new Event('onl_kontrol_updated'))
      }
    } catch (e) {
      fetchPageData({ force: true })
    }
    message.success(`Kayıt ${durumu} olarak güncellendi.`)
    setTespitModalOpen(false)
  }

  // PDF Modal state (Araştırma Raporu & OCR destekli)
  // (pdfModal state'i yukarıda, Toplu Excel Aktarım bölümünün başında tanımlıdır)
  const [processingFiles, setProcessingFiles] = useState(false)
  const [showValidationErrors, setShowValidationErrors] = useState(false)
  const [pdfViewMode, setPdfViewMode] = useState<'table' | 'card'>('table')
  const [bulkSucKonusu, setBulkSucKonusu] = useState<string | undefined>()
  const [bulkGonderilenBirim, setBulkGonderilenBirim] = useState<string | undefined>()
  const [parsedResults, setParsedResults] = useState<
    Array<{ file: string; parsed: ParsedResenReport; editing: boolean; form: any; rawFile?: File }>
  >([])
  const [pdfPreviewState, setPdfPreviewState] = useState<{
    open: boolean
    title: string
    pdfUrl?: string
    rawFile?: File
    legacyPreview?: string | string[]
    rawText?: string
  }>({ open: false, title: '' })
  const [previewObjectUrl, setPreviewObjectUrl] = useState<string>('')

  useEffect(() => {
    if (pdfPreviewState.open && pdfPreviewState.rawFile) {
      const url = URL.createObjectURL(pdfPreviewState.rawFile)
      setPreviewObjectUrl(url)
      return () => {
        URL.revokeObjectURL(url)
        setPreviewObjectUrl('')
      }
    } else {
      setPreviewObjectUrl('')
    }
  }, [pdfPreviewState.open, pdfPreviewState.rawFile])

  const openPdfPreview = (opts: {
    title: string
    pdfUrl?: string
    rawFile?: File
    legacyPreview?: string | string[]
    previewUrl?: string
    rawText?: string
  }) => {
    setPdfPreviewState({ open: true, ...opts })
    if (!opts.pdfUrl && !opts.rawFile && !opts.legacyPreview && opts.previewUrl) {
      axios.get(opts.previewUrl).then(res => {
        if (res.data?.preview) {
          setPdfPreviewState(prev => prev.open ? { ...prev, legacyPreview: res.data.preview } : prev)
        }
      }).catch(() => {})
    }
  }
  const [batchProgress, setBatchProgress] = useState<{
    active: boolean
    total: number
    current: number
    fileName: string
    stepMsg?: string
  }>({ active: false, total: 0, current: 0, fileName: '', stepMsg: '' })
  const [pdfActiveTab, setPdfActiveTab] = useState<'picker' | 'network'>('picker')
  const [pdfNetworkPath, setPdfNetworkPath] = useState('')
  const [isPdfDragOver, setIsPdfDragOver] = useState(false)
  const pdfFileInputRef = useRef<HTMLInputElement | null>(null)

  const uploadQueueRef = useRef<File[]>([])
  const uploadTimeoutRef = useRef<any>(null)

  // Klasör veya dosya adından (örn: "(3) Serpil YILMAZER (Serpil Yılmazer @serpilyilmazer57 (id100008009912907)"
  // veya "859569-Ali İnal @ali.inal.171032 (id100093236413990) İsimli FacebookHesabı...") yedek bilgi çıkarır
  const extractMetadataFromNames = (fileName: string, folderName?: string) => {
    let ad_soyad = ''
    let kullanici = ''
    let platform = ''
    let url = ''

    const cleanFolder = String(folderName || '').replace(/^\(\d+\)\s*/, '').trim()
    const cleanFile = String(fileName || '').replace(/\.(pdf|docx|udf)$/i, '').trim()

    // 1. Dosya adından: "859569-Ali İnal @ali.inal.171032 (id1000...) İsimli FacebookHesabı..."
    const fileMatch = cleanFile.match(/^(?:\d+[-_\s]+)?(.+?)\s+[İiIı]simli\s+(Facebook|Instagram|X|Twitter|TikTok|YouTube|Telegram|LinkedIn)/i)
    if (fileMatch) {
      kullanici = fileMatch[1].trim()
      const rawPlat = fileMatch[2].toLowerCase()
      if (rawPlat.includes('facebook')) platform = 'Facebook'
      else if (rawPlat.includes('instagram')) platform = 'Instagram'
      else if (rawPlat === 'x' || rawPlat.includes('twitter')) platform = 'Twitter / X'
      else if (rawPlat.includes('tiktok')) platform = 'TikTok'
      else if (rawPlat.includes('youtube')) platform = 'YouTube'
      else if (rawPlat.includes('telegram')) platform = 'Telegram'
      else if (rawPlat.includes('linkedin')) platform = 'LinkedIn'
    }

    // 2. Klasör adından: "Adnan TAŞPINAR (Adnan Taşpınar (id100089717514604)" veya "Ali ÖZTÜRK - Kadim Rehberlik"
    if (cleanFolder) {
      const parenIdx = cleanFolder.indexOf('(')
      if (parenIdx > 0) {
        const beforeParen = cleanFolder.slice(0, parenIdx).trim()
        let insideParen = cleanFolder.slice(parenIdx + 1).trim()
        if (insideParen.endsWith(')') && !insideParen.endsWith('))')) {
          const openCount = (insideParen.match(/\(/g) || []).length
          const closeCount = (insideParen.match(/\)/g) || []).length
          if (closeCount > openCount) {
            insideParen = insideParen.slice(0, -1).trim()
          }
        }
        if (beforeParen.split(/\s+/).length >= 2) {
          ad_soyad = beforeParen
        }
        if (!kullanici && insideParen) {
          kullanici = insideParen
        }
      } else if (cleanFolder.includes(' - ')) {
        const parts = cleanFolder.split(' - ')
        if (parts[0].trim().split(/\s+/).length >= 2) {
          ad_soyad = parts[0].trim()
        }
        if (!kullanici && parts[1]) {
          kullanici = parts.slice(1).join(' - ').trim()
        }
      } else if (!kullanici) {
        kullanici = cleanFolder
      }
    }

    // 3. ID veya @handle üzerinden Platform ve URL çıkarımı
    const combined = `${cleanFolder} ${cleanFile}`
    const idMatch = combined.match(/\(id(\d{7,})\)/i)
    const handleMatch = combined.match(/@([\w.]{3,})/)

    if (idMatch) {
      if (!platform) platform = 'Facebook'
      if (platform === 'Facebook') {
        url = handleMatch
          ? `https://www.facebook.com/${handleMatch[1]}`
          : `https://www.facebook.com/profile.php?id=${idMatch[1]}`
      }
    } else if (handleMatch) {
      if (!platform) platform = 'Facebook'
      if (platform === 'Facebook') url = `https://www.facebook.com/${handleMatch[1]}`
      else if (platform === 'Instagram') url = `https://www.instagram.com/${handleMatch[1]}`
      else if (platform === 'X (Twitter)') url = `https://x.com/${handleMatch[1]}`
      else if (platform === 'TikTok') url = `https://www.tiktok.com/@${handleMatch[1]}`
    }

    return { ad_soyad, kullanici, platform, url }
  }

  const base64ToFile = (base64: string, fileName: string, mimeType: string): File => {
    const binaryStr = atob(base64)
    const len = binaryStr.length
    const bytes = new Uint8Array(len)
    for (let j = 0; j < len; j++) {
      bytes[j] = binaryStr.charCodeAt(j)
    }
    return new File([bytes], fileName, { type: mimeType })
  }

  const extractTextFromDocxOrUdf = async (file: File): Promise<string> => {
    const lower = file.name.toLowerCase()
    const arrayBuffer = await file.arrayBuffer()
    if (lower.endsWith('.udf')) {
      const JSZip = (await import('jszip')).default
      const zip = await JSZip.loadAsync(arrayBuffer)
      const contentXml = zip.file('content.xml')
      if (contentXml) {
        const xmlStr = await contentXml.async('string')
        return xmlStr.replace(/<[^>]+>/g, '\n').replace(/[ \t]+/g, ' ').trim()
      }
      return ''
    } else {
      const mammoth = await import('mammoth')
      const res = await mammoth.extractRawText({ arrayBuffer })
      return res.value || ''
    }
  }

  type BatchTaskItem =
    | { kind: 'pdf'; file: File; folderName?: string }
    | { kind: 'docx'; file: File; folderName?: string }
    | { kind: 'missing_folder'; folderName: string; seenFiles: string[] }

  const handleScanNetworkPdfFolder = async () => {
    if (!pdfNetworkPath.trim()) {
      message.warning('Lütfen bir klasör veya ağ yolu (örn. \\\\sunucu\\paylasim\\pdf) giriniz.')
      return
    }

    setBatchProgress({ active: true, total: 0, current: 0, fileName: 'Ağ/klasör taranıyor...', stepMsg: 'Klasördeki PDF dosyaları listeleniyor...' })
    setProcessingFiles(true)

    try {
      const res = await axios.post('/api/onl/scan-pdf-folder', { folderPath: pdfNetworkPath.trim() })
      const { files } = res.data

      if (!files || files.length === 0) {
        message.warning('Belirtilen ağ veya yerel klasörde PDF dosyası bulunamadı.')
        setProcessingFiles(false)
        setBatchProgress({ active: false, total: 0, current: 0, fileName: '', stepMsg: '' })
        return
      }

      const convertedFiles: File[] = []
      for (const f of files) {
        if (f.error) continue
        try {
          const fileObj = base64ToFile(f.base64, f.name, 'application/pdf')
          convertedFiles.push(fileObj)
        } catch (e) {
          console.error(`${f.name} dönüştürülemedi:`, e)
        }
      }

      if (convertedFiles.length === 0) {
        message.warning('Dosyalar işlenemedi.')
        setProcessingFiles(false)
        setBatchProgress({ active: false, total: 0, current: 0, fileName: '', stepMsg: '' })
        return
      }

      await processBatchFiles(convertedFiles)
    } catch (err: any) {
      message.error(err?.response?.data?.error || err?.message || 'Klasör taranırken bir hata oluştu.')
      setProcessingFiles(false)
      setBatchProgress({ active: false, total: 0, current: 0, fileName: '', stepMsg: '' })
    }
  }

  // Sürükle-bırak ile bırakılan klasör ve dosyaları eksiksiz (260 karakter uzun yol kurtarma dahil) işle
  const handleDropPdfFoldersOrFiles = async (e: React.DragEvent<HTMLElement>) => {
    e.preventDefault()
    e.stopPropagation()
    setIsPdfDragOver(false)
    if (processingFiles) return

    const dropResult = await getDetailedDropResult(e)
    const { rootStatuses, networkHints } = dropResult

    if (rootStatuses.length === 0) {
      message.warning('Sürüklenen öğeler okunamadı.')
      return
    }

    // Tarayıcının PDF bulamadığı klasörleri kontrol et (Windows 260 karakter MAX_PATH sınırı veya sadece .docx olanlar)
    const missingFolderNames = rootStatuses
      .filter(r => r.isDirectory && r.pdfFiles.length === 0)
      .map(r => r.rootName)

    if (missingFolderNames.length > 0) {
      setProcessingFiles(true)
      setBatchProgress({
        active: true,
        total: rootStatuses.length,
        current: 0,
        fileName: 'Klasörler kontrol ediliyor...',
        stepMsg: `${missingFolderNames.length} klasör uzun dosya yolu (260+ karakter) desteğinde taranıyor...`
      })

      try {
        const res = await axios.post('/api/onl/recover-dropped-folders', {
          allFolderNames: rootStatuses.map(r => r.rootName),
          missingFolderNames,
          networkHints,
        })

        if (res.data?.recovered && Array.isArray(res.data.recovered)) {
          for (const rec of res.data.recovered) {
            const targetRoot = rootStatuses.find(r => r.rootName === rec.folderName)
            if (!targetRoot) continue

            if (Array.isArray(rec.otherFiles) && targetRoot.seenFileNames.length === 0) {
              targetRoot.seenFileNames.push(...rec.otherFiles)
            }

            if (rec.status === 'pdf_recovered' && Array.isArray(rec.files)) {
              for (const f of rec.files) {
                const fileObj = base64ToFile(f.base64, f.name, 'application/pdf')
                ;(fileObj as any).rootFolderName = targetRoot.rootName
                targetRoot.pdfFiles.push(fileObj)
              }
            } else if (rec.status === 'docx_recovered' && Array.isArray(rec.files) && targetRoot.docxFiles.length === 0) {
              for (const f of rec.files) {
                const fileObj = base64ToFile(f.base64, f.name, 'application/vnd.openxmlformats-officedocument.wordprocessingml.document')
                ;(fileObj as any).rootFolderName = targetRoot.rootName
                targetRoot.docxFiles.push(fileObj)
              }
            }
          }
        }
      } catch (err) {
        console.warn('Uzun yollu klasör kurtarma isteği başarısız oldu:', err)
      }
    }

    const tasks: BatchTaskItem[] = []
    for (const root of rootStatuses) {
      if (root.pdfFiles.length > 0) {
        for (const pf of root.pdfFiles) {
          tasks.push({ kind: 'pdf', file: pf, folderName: root.isDirectory ? root.rootName : (pf as any).rootFolderName })
        }
      } else if (root.docxFiles.length > 0) {
        for (const df of root.docxFiles) {
          tasks.push({ kind: 'docx', file: df, folderName: root.isDirectory ? root.rootName : (df as any).rootFolderName })
        }
      } else if (root.isDirectory) {
        tasks.push({ kind: 'missing_folder', folderName: root.rootName, seenFiles: root.seenFileNames })
      }
    }

    if (tasks.length === 0) {
      setProcessingFiles(false)
      setBatchProgress({ active: false, total: 0, current: 0, fileName: '', stepMsg: '' })
      message.warning('Sürüklenen klasörlerde/dosyalarda geçerli PDF veya rapor bulunamadı.')
      return
    }

    await executeBatchTasks(tasks)
  }

  // Toplu PDF İşleme (Araştırma Raporu Çözümleyici + Otomatik Tesseract OCR + Word/Klasör Yedek Desteği)
  const processBatchFiles = async (files: File[]) => {
    if (!files || files.length === 0) return

    // Klasör Seç (webkitRelativePath) ile seçildiyse alt klasör bazında grupla
    const hasRelativePaths = files.some(f => !!(f as any).webkitRelativePath && String((f as any).webkitRelativePath).split('/').length >= 3)

    if (hasRelativePaths) {
      const folderMap = new Map<string, { pdfs: File[]; docxs: File[]; others: string[] }>()
      for (const f of files) {
        const rel = String((f as any).webkitRelativePath || '')
        const parts = rel.split('/').filter(Boolean)
        // parts[0] = seçilen ana klasör, parts[1] = kişi klasörü (veya doğrudan dosya)
        const subFolder = parts.length >= 3 ? parts[1] : parts[0]
        if (!folderMap.has(subFolder)) {
          folderMap.set(subFolder, { pdfs: [], docxs: [], others: [] })
        }
        const group = folderMap.get(subFolder)!
        const name = f.name || ''
        if (name.startsWith('~$') || name === 'Thumbs.db' || name === 'desktop.ini') continue
        const lower = name.toLowerCase().trim()
        if (lower.endsWith('.pdf') || f.type === 'application/pdf') {
          ;(f as any).rootFolderName = subFolder
          group.pdfs.push(f)
        } else if (lower.endsWith('.docx') || lower.endsWith('.udf')) {
          ;(f as any).rootFolderName = subFolder
          group.docxs.push(f)
        } else {
          group.others.push(name)
        }
      }

      const tasks: BatchTaskItem[] = []
      for (const [folderName, group] of folderMap.entries()) {
        if (group.pdfs.length > 0) {
          for (const pf of group.pdfs) tasks.push({ kind: 'pdf', file: pf, folderName })
        } else if (group.docxs.length > 0) {
          for (const df of group.docxs) tasks.push({ kind: 'docx', file: df, folderName })
        } else {
          tasks.push({ kind: 'missing_folder', folderName, seenFiles: group.others })
        }
      }
      if (tasks.length > 0) {
        await executeBatchTasks(tasks)
        return
      }
    }

    const tasks: BatchTaskItem[] = []
    for (const f of files) {
      const lower = f.name.toLowerCase().trim()
      const folderName = (f as any).rootFolderName
      if (lower.endsWith('.pdf') || f.type === 'application/pdf') {
        tasks.push({ kind: 'pdf', file: f, folderName })
      } else if ((lower.endsWith('.docx') || lower.endsWith('.udf')) && !f.name.startsWith('~$')) {
        tasks.push({ kind: 'docx', file: f, folderName })
      }
    }

    if (tasks.length === 0) {
      message.warning('Seçilen klasörde/öğelerde geçerli PDF veya rapor bulunamadı.')
      return
    }

    await executeBatchTasks(tasks)
  }

  const executeBatchTasks = async (tasks: BatchTaskItem[]) => {
    setBatchProgress({ active: true, total: tasks.length, current: 0, fileName: '', stepMsg: 'Hazırlanıyor...' })
    setProcessingFiles(true)

    let textSuccessCount = 0
    let ocrSuccessCount = 0
    let docxSuccessCount = 0
    let errorCount = 0

    const newResults: Array<{ file: string; parsed: ParsedResenReport; editing: boolean; form: any; rawFile?: File }> = []

    for (let i = 0; i < tasks.length; i++) {
      const task = tasks[i]
      const displayFileName = task.kind === 'missing_folder' ? `📁 ${task.folderName}` : task.file.name

      setBatchProgress({
        active: true,
        total: tasks.length,
        current: i + 1,
        fileName: displayFileName,
        stepMsg: task.kind === 'pdf'
          ? 'PDF metin katmanı inceleniyor...'
          : task.kind === 'docx'
            ? 'Word/UDF raporu çözümleniyor...'
            : 'Klasör bilgisi kontrol ediliyor...'
      })

      try {
        if (task.kind === 'missing_folder') {
          errorCount++
          const nameMeta = extractMetadataFromNames('', task.folderName)
          const hasIdentity = !!(nameMeta.ad_soyad.trim())
          newResults.push({
            file: `📁 ${task.folderName} (Klasörde PDF Yok)`,
            parsed: {
              source: 'none',
              usedOcr: false,
              rawText: `⚠️ Bu klasörün içinde PDF veya Word (.docx) araştırma raporu bulunamadı.\nKlasör Adı: ${task.folderName}\nKlasördeki Dosyalar: ${task.seenFiles.length > 0 ? task.seenFiles.join(', ') : 'Boş klasör veya erişilemeyen dosya yolu'}`,
              errorMsg: 'Klasörde PDF yok'
            },
            editing: true,
            form: {
              rapor_no: 'RPR-' + new Date().getFullYear() + '-' + Math.floor(Math.random() * 9000 + 1000),
              rapor_tarihi: dayjs().format('DD.MM.YYYY'),
              platform: nameMeta.platform || '',
              kullanici: nameMeta.kullanici || '',
              url: nameMeta.url || '',
              suc_konusu: bulkSucKonusu || '',
              tespit_durumu: hasIdentity ? 'Tespitli' : 'Tespitsiz',
              sahis_sayisi: hasIdentity ? 1 : 0,
              ad_soyad: nameMeta.ad_soyad || '',
              tc_kimlik: '',
              dogum_tarihi: '',
              adres: '',
              gonderilen_birim: bulkGonderilenBirim || '',
            }
          })
          continue
        }

        let parsed: ParsedResenReport

        if (task.kind === 'docx') {
          const rawText = await extractTextFromDocxOrUdf(task.file)
          const fields = rawText ? parseResenReportText(rawText) : {}
          parsed = {
            ...fields,
            rawText,
            usedOcr: false,
            source: rawText.trim().length > 20 ? 'text' : 'none',
          }
          if (parsed.source !== 'none') docxSuccessCount++
          else errorCount++
        } else {
          // _preview veritabanı şişmesini önlemek için toplu aktarımda includePreview: false
          parsed = await parseResenReportFile(
            task.file,
            (msg) => {
              setBatchProgress({
                active: true,
                total: tasks.length,
                current: i + 1,
                fileName: task.file.name,
                stepMsg: msg
              })
            },
            { includePreview: false }
          )

          if (parsed.source === 'none') {
            errorCount++
          } else if (parsed.usedOcr) {
            ocrSuccessCount++
          } else {
            textSuccessCount++
          }
        }

        // Eski İstihbarat Notu formatındaki PDF'ler ve dosya/klasör adı için yedek (fallback) çıkarım
        const fallback = parsed.rawText ? parsePdfText(parsed.rawText) : null
        const nameMeta = extractMetadataFromNames(task.file.name, task.folderName)

        const kullanici = parsed.kullanici || fallback?.kullanici || nameMeta.kullanici || ''
        const platform = parsed.platform || fallback?.platform || nameMeta.platform || ''
        const ad_soyad = parsed.ad_soyad || fallback?.ad_soyad || (parsed.tespit_durumu !== 'Tespitsiz' ? nameMeta.ad_soyad : '') || ''
        const tc_kimlik = parsed.tc_kimlik || fallback?.tc_kimlik || ''
        const url = parsed.url || fallback?.url || nameMeta.url || ''
        const adres = parsed.adres || fallback?.adres || ''
        const dogum_tarihi = parsed.dogum_tarihi || fallback?.dogum_tarihi || ''
        const rapor_tarihi = parsed.rapor_tarihi || fallback?.rapor_tarihi || dayjs().format('DD.MM.YYYY')
        const rapor_no = parsed.rapor_no || ('RPR-' + new Date().getFullYear() + '-' + Math.floor(Math.random() * 9000 + 1000))
        const suc_konusu = parsed.suc_konusu || fallback?.suc_konusu || bulkSucKonusu || ''
        const autoBirim = resolveGonderilenBirim(adres) || bulkGonderilenBirim || ''

        const hasIdentity = !!(ad_soyad.trim() || tc_kimlik.trim())
        const tespit_durumu: 'Tespitli' | 'Tespitsiz' =
          parsed.tespit_durumu === 'Tespitsiz' && !tc_kimlik.trim()
            ? 'Tespitsiz'
            : (hasIdentity || parsed.tespit_durumu === 'Tespitli')
              ? 'Tespitli'
              : 'Tespitsiz'
        const sahis_sayisi = tespit_durumu === 'Tespitli' ? (parsed.sahis_sayisi || 1) : 0

        newResults.push({
          file: task.file.name,
          parsed,
          editing: parsed.source === 'none',
          rawFile: task.kind === 'pdf' ? task.file : undefined,
          form: {
            rapor_no,
            rapor_tarihi,
            platform,
            kullanici,
            url,
            suc_konusu,
            tespit_durumu,
            sahis_sayisi,
            ad_soyad: tespit_durumu === 'Tespitsiz' && !tc_kimlik.trim() && !parsed.ad_soyad ? '' : ad_soyad,
            tc_kimlik,
            dogum_tarihi,
            adres,
            gonderilen_birim: autoBirim,
          }
        })
      } catch (err) {
        errorCount++
        console.error(`${displayFileName} okunamadı:`, err)
      }
    }

    if (newResults.length > 0) {
      setParsedResults(prev => {
        const merged = [...prev, ...newResults]
        if (merged.length > 2) setPdfViewMode('table')
        return merged
      })
    }

    setBatchProgress({ active: false, total: 0, current: 0, fileName: '', stepMsg: '' })
    setProcessingFiles(false)

    // Profesyonel Özet Bildirimi
    notification.success({
      message: 'Araştırma Raporu Analizi Tamamlandı',
      description: (
        <div style={{ fontSize: 13, marginTop: 4 }}>
          <div style={{ marginBottom: 6 }}>
            Toplam <strong>{tasks.length}</strong> adet klasör/rapor incelendi.
          </div>
          <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap' }}>
            {textSuccessCount > 0 && <Tag color="success">✅ {textSuccessCount} PDF Metin</Tag>}
            {ocrSuccessCount > 0 && <Tag color="processing">🔍 {ocrSuccessCount} OCR ile Çözümlendi</Tag>}
            {docxSuccessCount > 0 && <Tag color="cyan">📄 {docxSuccessCount} Word/UDF Raporu</Tag>}
            {errorCount > 0 && <Tag color="error">⚠️ {errorCount} PDF Eksik / Okunamadı</Tag>}
          </div>
        </div>
      ),
      placement: 'topRight',
      duration: 6,
    })
  }

  // Ant Design beforeUpload her dosyayı tekil gönderdiği için kuyrukta toplayıp topluca işletiyoruz
  const queueFileForProcessing = (file: File) => {
    uploadQueueRef.current.push(file)
    if (uploadTimeoutRef.current) clearTimeout(uploadTimeoutRef.current)
    uploadTimeoutRef.current = setTimeout(() => {
      const filesToProcess = [...uploadQueueRef.current]
      uploadQueueRef.current = []
      processBatchFiles(filesToProcess)
    }, 200)
  }

  // Form alanı güncelle
  const updateForm = (idx: number, field: string, value: any) => {
    setParsedResults(prev =>
      prev.map((r, i) => {
        if (i !== idx) return r
        const newForm = { ...r.form, [field]: value }
        
        if (field === 'adres' && value) {
          const birim = resolveGonderilenBirim(value)
          if (birim) newForm.gonderilen_birim = birim
        }
        if ((field === 'ad_soyad' || field === 'tc_kimlik') && String(value || '').trim() !== '') {
          newForm.tespit_durumu = 'Tespitli'
          if (!newForm.sahis_sayisi || newForm.sahis_sayisi < 1) newForm.sahis_sayisi = 1
        }
        if (field === 'tespit_durumu') {
          newForm.sahis_sayisi = value === 'Tespitli' ? (newForm.sahis_sayisi || 1) : 0
        }
        
        return { ...r, form: newForm }
      })
    )
  }

  const removeParsedResult = (idx: number) => {
    setParsedResults(prev => prev.filter((_, i) => i !== idx))
  }

  // Toplu alan atama yardımcıları (Suç Konusu & Gönderilen Birim)
  const applyBulkField = (field: 'suc_konusu' | 'gonderilen_birim', value: string | undefined, onlyEmpty: boolean) => {
    if (!value) {
      message.warning('Lütfen önce uygulanacak değeri seçin.')
      return
    }
    let count = 0
    setParsedResults(prev =>
      prev.map(r => {
        const currentVal = String(r.form[field] || '').trim()
        if (onlyEmpty && currentVal !== '') return r
        count++
        return { ...r, form: { ...r.form, [field]: value } }
      })
    )
    message.success(`${count} kayda "${value}" uygulandı.`)
  }

  // Bir alanın 해당 kayıt için zorunlu olup olmadığını ve boş kalıp kalmadığını kontrol eder
  const isFieldRequiredForRecord = (form: any, key: string): boolean => {
    const baseRequired = ['rapor_no', 'rapor_tarihi', 'platform', 'kullanici', 'url', 'suc_konusu']
    if (baseRequired.includes(key)) return true
    if (form.tespit_durumu === 'Tespitli') {
      return ['ad_soyad', 'tc_kimlik', 'adres', 'gonderilen_birim'].includes(key)
    }
    return false
  }

  const isFieldInvalid = (form: any, key: string): boolean => {
    if (!showValidationErrors) return false
    if (!isFieldRequiredForRecord(form, key)) return false
    return !form[key] || String(form[key]).trim() === ''
  }

  // Kaydet
  const handleSave = () => {
    let hasError = false
    const ALL_CHECK_KEYS = [
      'rapor_no', 'rapor_tarihi', 'platform', 'kullanici', 'url', 'suc_konusu',
      'ad_soyad', 'tc_kimlik', 'adres', 'gonderilen_birim'
    ]

    for (let i = 0; i < parsedResults.length; i++) {
      const form = parsedResults[i].form
      for (const key of ALL_CHECK_KEYS) {
        if (isFieldRequiredForRecord(form, key)) {
          if (!form[key] || String(form[key]).trim() === '') {
            hasError = true
          }
        }
      }
    }

    if (hasError) {
      setShowValidationErrors(true)
      message.error('Lütfen kırmızı ile işaretlenmiş zorunlu alanları doldurun! (Tespitsiz raporlarda kimlik/adres zorunlu değildir)')
      return
    }

    // 2. Mükerrer kayıt uyarısı (Sadece Kullanıcı Adı ve TC Kimlik No kontrolü)
    const duplicateWarnings: string[] = []
    
    parsedResults.forEach(r => {
      const kullaniciStr = (r.form.kullanici || '').toLowerCase().trim()
      const tcStr = (r.form.tc_kimlik || '').toLowerCase().trim()
      if (kullaniciStr && kullaniciStr !== '—' && dbDistinctValues.kullanici.has(kullaniciStr)) {
        duplicateWarnings.push(`Kullanıcı Adı: ${r.form.kullanici}`)
      }
      if (tcStr && tcStr !== '—' && dbDistinctValues.tc_kimlik.has(tcStr)) {
        duplicateWarnings.push(`TC Kimlik No: ${r.form.tc_kimlik}`)
      }
    })

    const executeFinalSave = async () => {
      setProcessingFiles(true)
      const newKontrolRecords: any[] = []
      const newRecords: any[] = []

      for (let i = 0; i < parsedResults.length; i++) {
        const r = parsedResults[i]
        const isTespitli = r.form.tespit_durumu === 'Tespitli'
        const kontrolId = Math.random().toString(36).substr(2, 9)
        const tespitDurumu = isTespitli ? 'Tespitli' : 'Tespitsiz'
        const sahisSayisi = isTespitli ? (Number(r.form.sahis_sayisi) || 1) : 0
        const finalRaporNo = (r.form.rapor_no && String(r.form.rapor_no).trim())
          ? String(r.form.rapor_no).trim()
          : ('RPR-' + new Date().getFullYear() + '-' + Math.floor(Math.random() * 9000 + 1000))

        let pdfUrl: string | undefined
        let thumbBase64: string | undefined = r.parsed.thumbBase64
        let pageCount: number | undefined = r.parsed.pageCount

        if (r.rawFile) {
          setBatchProgress({
            active: true,
            total: parsedResults.length,
            current: i + 1,
            fileName: r.file,
            stepMsg: 'PDF çözünürlüğü optimize edilip tüm sayfalar arşivleniyor...'
          })
          try {
            const uploaded = await uploadCompressedPdf(r.rawFile, finalRaporNo)
            pdfUrl = uploaded.pdfUrl
            if (uploaded.thumbBase64) thumbBase64 = uploaded.thumbBase64
            if (uploaded.pageCount) pageCount = uploaded.pageCount
          } catch (err) {
            console.warn('PDF sunucuya yüklenemedi:', err)
          }
        }

        newKontrolRecords.push({
           id: kontrolId,
           tarih: r.form.rapor_tarihi || dayjs().format('DD.MM.YYYY'),
           hesap_sayisi: 1,
           tespit_durumu: tespitDurumu,
           sahis_sayisi: sahisSayisi,
           personel: user?.full_name || 'Bilinmiyor',
           notlar: `Resen Çalışma Kaydı (Toplu PDF): ${r.form.kullanici || 'Bilinmiyor'} - ${r.form.suc_konusu || ''} (${r.file})`,
        })

        const whoStr = user?.full_name || 'Bilinmeyen'
        const assignedPerson = user?.full_name || '—'
        const initialLog: any[] = [
          {
            zaman: dayjs().format('DD.MM.YYYY'),
            islem: r.file ? `Evrak sisteme yüklendi (${r.file})` : 'Resen Çalışma sisteme yüklendi',
            personel: whoStr,
          }
        ]
        if (assignedPerson && assignedPerson !== '—') {
          initialLog.push({
            zaman: dayjs().format('DD.MM.YYYY'),
            islem: `Personele zimmetlendi: ${assignedPerson}`,
            personel: whoStr,
          })
          initialLog.push({
            zaman: dayjs().format('DD.MM.YYYY'),
            islem: `Adli Akıbet durumu: Devam Ediyor`,
            personel: whoStr,
          })
        }

        newRecords.push({
          id: Math.random(),
          rapor_no: finalRaporNo,
          rapor_tarihi: r.form.rapor_tarihi || dayjs().format('DD.MM.YYYY'),
          yukleme_tarihi: dayjs().format('DD.MM.YYYY'),
          platform: r.form.platform || '—',
          kullanici: r.form.kullanici || '—',
          url: r.form.url || '—',
          suc_konusu: r.form.suc_konusu || '—',
          supheli: isTespitli ? (r.form.ad_soyad || '—') : (r.form.ad_soyad || '—'),
          tc_kimlik: r.form.tc_kimlik || '',
          adres: r.form.adres || '',
          dogum_tarihi: r.form.dogum_tarihi || '',
          gonderilen_birim: r.form.gonderilen_birim || '—',
          adli_akibet: 'Devam Ediyor',
          tespit_durumu: tespitDurumu,
          sahis_sayisi: sahisSayisi,
          personel: assignedPerson,
          _kaynak: r.file,
          _pdf_url: pdfUrl,
          _thumb: thumbBase64,
          _page_count: pageCount,
          kontrol_id: kontrolId,
          ekleyen: whoStr,
          log: initialLog,
        })
      }

      setBatchProgress({ active: false, total: 0, current: 0, fileName: '', stepMsg: '' })
      setProcessingFiles(false)

      try {
        await axios.post('/api/onl/bulk-import-resen', {
          newRecords,
          newKontrolEntries: newKontrolRecords,
          logEntry: {
            id: String(Math.random()),
            tarih: dayjs().format('DD.MM.YYYY HH:mm:ss'),
            kullanici: user?.full_name || 'Bilinmeyen',
            modul: 'Resen Çalışmalar',
            islem: 'Toplu PDF İçe Aktarma',
            detay: `${newRecords.length} adet PDF Araştırma Raporu aktarıldı. (Tespitli: ${newRecords.filter(r => r.tespit_durumu === 'Tespitli').length}, Tespitsiz: ${newRecords.filter(r => r.tespit_durumu !== 'Tespitli').length})`
          }
        })
        window.dispatchEvent(new Event('onl_kontrol_updated'))

        // Varsa eşleşen açık İstihbarat Notlarını da otomatik güncelle / 'Gönderildi' yap
        try {
          for (const rec of newRecords) {
            await axios.post('/api/onl/complete-istihbarat-from-resen', {
              tc_kimlik: rec.tc_kimlik,
              kullanici: rec.kullanici,
              kaynakDosya: rec._kaynak,
              resenRaporNo: rec.rapor_no,
              gonderilenBirim: rec.gonderilen_birim,
              ebysNo: rec.ebys_no,
              personel: rec.personel || user?.full_name,
              kullaniciAdi: user?.full_name,
            }).catch(() => {})
          }
          window.dispatchEvent(new Event('onl_istihbarat_updated'))
        } catch (linkErr) {
          console.warn('Toplu içe aktarma istihbarat senkronizasyon hatası:', linkErr)
        }

        // Varsa eşleşen açık Evrak Takip kayıtlarını da otomatik güncelle / 'Gönderildi' yap
        try {
          for (const rec of newRecords) {
            if (rec.ebys_no && rec.ebys_no !== '—' && rec.ebys_no !== '-') {
              await axios.post('/api/onl/complete-evrak-from-resen', {
                ebysNo: rec.ebys_no,
                resenRaporNo: rec.rapor_no,
                gonderilenBirim: rec.gonderilen_birim,
                personel: rec.personel || user?.full_name,
                kullaniciAdi: user?.full_name,
              }).catch(() => {})
            }
          }
          window.dispatchEvent(new Event('onl_evrak_updated'))
        } catch (evrakErr) {
          console.warn('Toplu içe aktarma evrak senkronizasyon hatası:', evrakErr)
        }

        message.success(`${newRecords.length} adet PDF raporu Resen Çalışmalara başarıyla eklendi!`)
        setPdfModal(false)
        setParsedResults([])
        setShowValidationErrors(false)
        await fetchPageData({ force: true })
      } catch (e) {
        console.error('Toplu PDF kayıt hatası:', e)
        message.error('Kayıt sırasında bir hata oluştu.')
      }
      return
      /* eski fallback kodları atlandı */
      try {
        const kontrolRes = await axios.get('/api/data/onl_kontrol_listesi').catch(() => ({ data: [] }))
        let kontrolList = Array.isArray(kontrolRes.data) ? kontrolRes.data : []
        if (kontrolList.length === 0) {
           try { kontrolList = JSON.parse(localStorage.getItem('onl_kontrol_listesi') || '[]') } catch {}
        }
        kontrolList = [...newKontrolRecords, ...kontrolList]
        localStorage.setItem('onl_kontrol_listesi', JSON.stringify(kontrolList))
        await axios.post('/api/data/onl_kontrol_listesi', kontrolList).catch(() => {})
        window.dispatchEvent(new Event('onl_kontrol_updated'))

        // Sistem Günlüğüne (system_logs) kaydet
        const tespitliCount = newRecords.filter(r => r.tespit_durumu === 'Tespitli').length
        const tespitsizCount = newRecords.length - tespitliCount
        const logRes = await axios.get('/api/data/system_logs').catch(() => ({ data: [] }))
        const logs = Array.isArray(logRes.data) ? logRes.data : []
        logs.unshift({
          id: String(Math.random()),
          tarih: dayjs().format('DD.MM.YYYY HH:mm:ss'),
          kullanici: user?.full_name || 'Bilinmeyen',
          modul: 'Resen Çalışmalar',
          islem: 'Toplu PDF İçe Aktarma',
          detay: `${newRecords.length} adet PDF Araştırma Raporu aktarıldı. (Tespitli: ${tespitliCount}, Tespitsiz: ${tespitsizCount})`
        })
        await axios.post('/api/data/system_logs', logs.slice(0, 1000)).catch(() => {})
      } catch (e) {
        console.error('Toplu PDF kayıt senkronizasyon hatası:', e)
      }

      message.success(`${newRecords.length} adet PDF raporu Resen Çalışmalara başarıyla eklendi!`)
      setPdfModal(false)
      setParsedResults([])
      setShowValidationErrors(false)
    }

    if (duplicateWarnings.length > 0) {
      const uniqueWarnings = Array.from(new Set(duplicateWarnings))
      Modal.confirm({
        title: 'Mükerrer Kayıt Uyarısı',
        content: (
          <div>
            <p>Yüklemek istediğiniz kayıtlarda daha önce sisteme girilmiş şu bilgiler bulundu:</p>
            <ul style={{ paddingLeft: 20, margin: '10px 0', color: '#faad14' }}>
              {uniqueWarnings.slice(0, 6).map(w => <li key={w}>{w}</li>)}
              {uniqueWarnings.length > 6 && <li>... ve {uniqueWarnings.length - 6} daha</li>}
            </ul>
            <p>Yine de kaydetmek istiyor musunuz?</p>
          </div>
        ),
        okText: 'Yine de Kaydet',
        cancelText: 'İptal',
        onOk: executeFinalSave
      })
    } else {
      executeFinalSave()
    }
  }

  const exportExcel = () => {
    setExportModalVisible(true)
  }

  const executeExport = async () => {
    const hide = message.loading('Veriler dışa aktarılıyor...', 0)
    try {
      const qp = buildQueryParams()
      const res = await axios.get('/api/query/onl_resen_data', {
        params: { ...qp, page: 1, size: Math.max(1, totalCount || 10000) },
      })
      const rows = Array.isArray(res.data?.items) ? res.data.items : []
      const wb = XLSX.utils.book_new()
      const selectedCols = exportColumns.filter(c => c.selected)

      const formatted = rows.map(d => {
        const row: any = {}
        selectedCols.forEach(col => {
          if (col.key === 'yukleme_tarihi') {
            row[col.label] = d.yukleme_tarihi || d.rapor_tarihi
          } else {
            row[col.label] = d[col.key] || '—'
          }
        })
        return row
      })

      const ws = XLSX.utils.json_to_sheet(formatted)
      XLSX.utils.book_append_sheet(wb, ws, "Resen Calismalar")
      XLSX.writeFile(wb, `resen_calismalar_${dayjs().format('DD_MM_YYYY')}.xlsx`)
      setExportModalVisible(false)
      message.success(`${rows.length} kayıt başarıyla Excel'e aktarıldı.`)
    } catch (e: any) {
      message.error('Excel aktarımı başarısız: ' + (e.message || ''))
    } finally {
      hide()
    }
  }

  const handleTableChange = (pagination: any, filters: any, sorter: any) => {
    if (sorter && sorter.field) {
      const field = sorter.field === 'yukleme_tarihi' ? 'd2' : 'd1'
      const order = sorter.order === 'descend' ? 'desc' : 'asc'
      if (sortField !== field || sortOrder !== order) {
        setSortField(field)
        setSortOrder(order)
        setCurrentPage(1)
      }
    } else if (sortField) {
      setSortField(undefined)
      setSortOrder('asc')
      setCurrentPage(1)
    }
  }

  const columns: any = useMemo(() => [
    {
      title: 'Evrak Tarihi',
      dataIndex: 'rapor_tarihi',
      width: 95,
      sorter: true,
      sortOrder: sortField === 'd1' ? (sortOrder === 'asc' ? 'ascend' : 'descend') : null,
      render: (v: string) => <span style={{ color: 'var(--text-secondary)', fontSize: 12, whiteSpace: 'nowrap' }}>{v}</span>,
    },
    {
      title: 'Evrak Yükleme Tarihi',
      dataIndex: 'yukleme_tarihi',
      width: 105,
      sorter: true,
      sortOrder: sortField === 'd2' ? (sortOrder === 'asc' ? 'ascend' : 'descend') : null,
      render: (v: string, r: any) => <span style={{ color: 'var(--text-secondary)', fontSize: 12, whiteSpace: 'nowrap' }}>{v || r.rapor_tarihi}</span>,
    },
    {
      title: 'Rapor No',
      dataIndex: 'rapor_no',
      width: 125,
      render: (v: string, r: any) => (
        <span
          style={{
            color: '#4096ff',
            fontFamily: 'monospace',
            fontSize: 11,
            fontWeight: 600,
            cursor: 'pointer',
            overflow: 'hidden',
            textOverflow: 'ellipsis',
            whiteSpace: 'nowrap',
            display: 'inline-block',
            maxWidth: 115,
            verticalAlign: 'middle',
          }}
          title={v}
          onClick={() => setDetailRecord(r)}
        >
          {v}
        </span>
      ),
    },
    {
      title: 'Platform',
      dataIndex: 'platform',
      width: 90,
      render: (v: string) => <Tag style={{ fontSize: 11, whiteSpace: 'nowrap' }}>{v}</Tag>,
    },
    {
      title: 'Kullanıcı Adı',
      dataIndex: 'kullanici',
      width: 115,
      render: (v: string) => (
        <span
          style={{
            color: 'var(--text-primary)',
            fontSize: 12,
            fontFamily: 'monospace',
            overflow: 'hidden',
            textOverflow: 'ellipsis',
            whiteSpace: 'nowrap',
            maxWidth: 105,
            display: 'inline-block',
            verticalAlign: 'middle',
          }}
          title={v}
        >
          {v}
        </span>
      ),
    },
    {
      title: 'URL',
      dataIndex: 'url',
      width: 105,
      render: (v: string) => (
        <span
          style={{
            color: 'var(--text-primary)',
            fontSize: 12,
            fontFamily: 'monospace',
            overflow: 'hidden',
            textOverflow: 'ellipsis',
            whiteSpace: 'nowrap',
            maxWidth: 95,
            display: 'inline-block',
            verticalAlign: 'middle',
          }}
          title={v}
        >
          {v}
        </span>
      ),
    },
    {
      title: 'Adı Soyadı',
      dataIndex: 'supheli',
      width: 115,
      render: (v: string) => (
        <span
          style={{
            color: 'var(--text-primary)',
            fontSize: 12,
            overflow: 'hidden',
            textOverflow: 'ellipsis',
            whiteSpace: 'nowrap',
            maxWidth: 105,
            display: 'inline-block',
            verticalAlign: 'middle',
          }}
          title={v || ''}
        >
          {v || '—'}
        </span>
      ),
    },
    {
      title: 'TC Kimlik No',
      dataIndex: 'tc_kimlik',
      width: 105,
      render: (v: string) => (
        <span
          style={{
            color: 'var(--text-primary)',
            fontSize: 12,
            fontFamily: 'monospace',
            whiteSpace: 'nowrap',
          }}
        >
          {v || '—'}
        </span>
      ),
    },
    {
      title: 'Adres',
      dataIndex: 'adres',
      width: 130,
      render: (v: string) => (
        <span
          style={{
            color: 'var(--text-primary)',
            fontSize: 12,
            overflow: 'hidden',
            textOverflow: 'ellipsis',
            whiteSpace: 'nowrap',
            maxWidth: 120,
            display: 'inline-block',
            verticalAlign: 'middle',
          }}
          title={v || ''}
        >
          {v || '—'}
        </span>
      ),
    },
    {
      title: 'Suç Konusu',
      dataIndex: 'suc_konusu',
      width: 135,
      render: (v: string, r: any) => (
        <div style={{ display: 'flex', flexDirection: 'column', gap: 4 }}>
          <span
            style={{
              color: 'var(--text-primary)',
              fontSize: 12,
              overflow: 'hidden',
              textOverflow: 'ellipsis',
              whiteSpace: 'nowrap',
              maxWidth: 125,
              display: 'inline-block',
              verticalAlign: 'middle',
            }}
            title={v}
          >
            {v || '—'}
          </span>
          {r.onemli_olay && r.olay_adi && (
            <Tag color="error" style={{ width: 'fit-content', fontSize: 10, padding: '0 4px', lineHeight: '18px' }}>🚨 {r.olay_adi}</Tag>
          )}
        </div>
      ),
    },
    {
      title: 'T. Durumu',
      dataIndex: 'tespit_durumu',
      width: 90,
      align: 'center' as const,
      render: (v: string, r: any) => {
        const isTespitli = v === 'Tespitli' || (!v && (r.sahis_sayisi > 0 || (r.supheli && r.supheli !== '—') || (r.tc_kimlik && r.tc_kimlik !== '—')));
        return (
          <Space>
            <Tooltip title={isTespitli ? 'Tespitli' : 'Tespitsiz'}>
              <div style={{ width: 12, height: 12, borderRadius: '50%', background: isTespitli ? '#2ea043' : '#f85149' }} />
            </Tooltip>
            <Switch
              size="small"
              checked={isTespitli}
              onChange={(checked) => handleTespitToggle(checked, r)}
              style={{ background: isTespitli ? '#2ea043' : '#f85149' }}
            />
          </Space>
        )
      }
    },
    {
      title: 'Gönderildiği Birim',
      dataIndex: 'gonderilen_birim',
      width: 135,
      render: (v: string) => {
        const val = cleanGonderilenBirim(v)
        return (
          <span
            style={{
              color: 'var(--text-secondary)',
              fontSize: 12,
              overflow: 'hidden',
              textOverflow: 'ellipsis',
              whiteSpace: 'nowrap',
              maxWidth: 125,
              display: 'inline-block',
              verticalAlign: 'middle',
            }}
            title={val}
          >
            {val}
          </span>
        )
      },
    },
    {
      title: 'Evrak / İşlem',
      key: 'actions',
      width: 145,
      render: (_: any, r: any) => {
        const hasPdf = !!(r._pdf_url || r._preview || r._preview_url)
        const thumbSrc = r._thumb || (Array.isArray(r._preview) ? r._preview[0] : r._preview)
        return (
          <Space size={4} align="center">
            {hasPdf && (
              <Tooltip title={`Evrak Önizleme (${r._page_count ? `${r._page_count} Sayfa` : 'Tüm Sayfalar'})`}>
                {thumbSrc ? (
                  <div
                    onClick={() => openPdfPreview({
                      title: `${r.rapor_no || 'Evrak'} — ${r._kaynak || 'Araştırma Raporu'}`,
                      pdfUrl: r._pdf_url,
                      legacyPreview: r._preview,
                      previewUrl: r._preview_url,
                    })}
                    style={{
                      width: 28,
                      height: 28,
                      borderRadius: 6,
                      overflow: 'hidden',
                      border: '1px solid #3b82f688',
                      cursor: 'pointer',
                      position: 'relative',
                      flexShrink: 0,
                    }}
                  >
                    <img src={thumbSrc} alt="PDF" loading="lazy" decoding="async" style={{ width: '100%', height: '100%', objectFit: 'cover' }} />
                  </div>
                ) : (
                  <Button
                    type="text"
                    size="small"
                    icon={<FilePdfOutlined style={{ color: '#f85149' }} />}
                    onClick={() => openPdfPreview({
                      title: `${r.rapor_no || 'Evrak'} — ${r._kaynak || 'Araştırma Raporu'}`,
                      pdfUrl: r._pdf_url,
                      legacyPreview: r._preview,
                      previewUrl: r._preview_url,
                    })}
                  />
                )}
              </Tooltip>
            )}
            <Tooltip title="Görüntüle">
              <Button type="text" size="small" icon={<EyeOutlined />} onClick={() => setDetailRecord(r)} />
            </Tooltip>
            <Tooltip title="Düzenle">
              <Button type="text" size="small" icon={<EditOutlined />} onClick={() => {
                setEditingRecord('onl_resen_editing', r)
                navigate(`/onl/resen/${r.id}/edit`)
              }} />
            </Tooltip>
          {isAdminOrChief && (
            <Popconfirm
              title="Kaydı sil"
              description="Bu kaydı silmek istediğinize emin misiniz?"
              onConfirm={() => handleDelete(r.id)}
              okText="Evet, Sil"
              cancelText="İptal"
              okButtonProps={{ danger: true }}
            >
              <Tooltip title="Sil">
                <Button type="text" size="small" danger icon={<DeleteOutlined />} />
              </Tooltip>
            </Popconfirm>
          )}
        </Space>
        )
      },
    },
  ], [sortField, sortOrder, isAdminOrChief, data])

  const hasActiveFilters = Boolean(search || sucFilter || olayDurumuFilter || personelFilter || bolgeFilter || (period !== 'tumu'))

  return (
    <div className="fade-in">
      {/* ===== Kurumsal Üst Başlık ve Kontrol Paneli ===== */}
      <div
        style={{
          background: 'var(--bg-surface)',
          border: '1px solid var(--border-color)',
          borderTop: '3px solid #8c6e4b',
          borderRadius: 12,
          padding: '16px 20px',
          marginBottom: 16,
          boxShadow: 'var(--shadow-sm)',
        }}
      >
        {/* 1. Satır: Başlık & Aksiyon Butonları */}
        <div
          style={{
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'space-between',
            flexWrap: 'wrap',
            gap: 16,
          }}
        >
          {/* Sol: İkon + Başlık + Alt Başlık */}
          <div style={{ display: 'flex', alignItems: 'center', gap: 14, minWidth: 260 }}>
            <div
              style={{
                width: 42,
                height: 42,
                borderRadius: 10,
                background: 'rgba(140, 110, 75, 0.12)',
                border: '1px solid rgba(140, 110, 75, 0.28)',
                display: 'flex',
                alignItems: 'center',
                justifyContent: 'center',
                color: '#8c6e4b',
                fontSize: 20,
                flexShrink: 0,
              }}
            >
              <SearchOutlined />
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
                  Resen Çalışmalar ve Akıbetleri
                </h1>
                <span
                  style={{
                    fontSize: 11.5,
                    fontWeight: 600,
                    padding: '2px 10px',
                    borderRadius: 20,
                    background: 'rgba(140, 110, 75, 0.12)',
                    color: '#8c6e4b',
                    border: '1px solid rgba(140, 110, 75, 0.25)',
                    whiteSpace: 'nowrap',
                  }}
                >
                  {totalCount} Kayıt
                </span>
              </div>
              <p
                style={{
                  margin: '3px 0 0 0',
                  fontSize: 12.5,
                  color: 'var(--text-secondary)',
                }}
              >
                Siber Devriye ve Açık Kaynak Araştırma Raporları Yönetimi
              </p>
            </div>
          </div>

          {/* Sağ: Gruplandırılmış İşlem Butonları */}
          <div style={{ display: 'flex', alignItems: 'center', gap: 10, flexWrap: 'wrap' }}>
            {/* Grup 1: Excel İşlemleri */}
            <div
              style={{
                display: 'inline-flex',
                alignItems: 'center',
                gap: 6,
                background: 'var(--bg-elevated)',
                padding: '4px 6px',
                borderRadius: 9,
                border: '1px solid var(--border-color)',
              }}
            >
              <Button
                size="small"
                icon={<ExportOutlined style={{ color: '#16a34a' }} />}
                onClick={exportExcel}
                style={{
                  height: 30,
                  padding: '0 10px',
                  borderRadius: 6,
                  background: 'var(--bg-surface)',
                  borderColor: 'var(--border-color)',
                  color: 'var(--text-primary)',
                  fontWeight: 500,
                  fontSize: 12.5,
                }}
              >
                Excel'e Aktar
              </Button>
              <Upload
                accept=".xlsx, .xls"
                showUploadList={false}
                beforeUpload={(file) => {
                  handleExcelImport(file)
                  return false
                }}
              >
                <Button
                  size="small"
                  icon={<UploadOutlined style={{ color: '#2563eb' }} />}
                  style={{
                    height: 30,
                    padding: '0 10px',
                    borderRadius: 6,
                    background: 'var(--bg-surface)',
                    borderColor: 'var(--border-color)',
                    color: 'var(--text-primary)',
                    fontWeight: 500,
                    fontSize: 12.5,
                  }}
                >
                  Excel'den Al
                </Button>
              </Upload>
              <Button
                size="small"
                icon={<FileExcelOutlined style={{ color: '#0891b2' }} />}
                onClick={() => {
                  setBulkExcelModal(true)
                  setBulkExcelResults([])
                  setBulkExcelWarnings([])
                  setBulkExcelFilesScanned(0)
                  setBulkExcelDuplicates(0)
                }}
                style={{
                  height: 30,
                  padding: '0 10px',
                  borderRadius: 6,
                  background: 'var(--bg-surface)',
                  borderColor: 'var(--border-color)',
                  color: 'var(--text-primary)',
                  fontWeight: 500,
                  fontSize: 12.5,
                }}
              >
                Toplu Excel Aktar
              </Button>
            </div>

            {/* Grup 2: Rapor Kayıt & PDF İşlemleri */}
            <Button
              icon={<FilePdfOutlined />}
              onClick={() => { setPdfModal(true); setParsedResults([]); setShowValidationErrors(false) }}
              style={{
                height: 36,
                borderRadius: 8,
                background: 'rgba(140, 110, 75, 0.08)',
                borderColor: 'rgba(140, 110, 75, 0.45)',
                color: '#8c6e4b',
                fontWeight: 600,
                fontSize: 13,
              }}
            >
              PDF ile Toplu Aktar
            </Button>
            <Button
              type="primary"
              icon={<PlusOutlined />}
              onClick={() => navigate('/onl/resen/new')}
              style={{
                height: 36,
                borderRadius: 8,
                background: 'linear-gradient(135deg, #9a7b56 0%, #785d3c 100%)',
                borderColor: '#785d3c',
                color: '#fff',
                fontWeight: 600,
                fontSize: 13,
                boxShadow: '0 2px 6px rgba(140, 110, 75, 0.28)',
              }}
            >
              Yeni Kayıt (Araştırma Raporu)
            </Button>
          </div>
        </div>

        {/* 2. Satır: Tarih Dönem Filtresi & Hızlı İstatistik Özeti */}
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
              <CalendarOutlined style={{ color: '#8c6e4b' }} />
              Dönem Filtresi:
            </span>
            <Space.Compact>
              <Select value={dateFilterType} onChange={setDateFilterType} style={{ width: 170 }}>
                <Option value="evrak">Evrak Tarihine Göre</Option>
                <Option value="yukleme">Yükleme Tarihine Göre</Option>
              </Select>
              <Radio.Group value={period} onChange={e => setPeriod(e.target.value)} buttonStyle="solid">
                <Radio.Button value="gunluk">Günlük</Radio.Button>
                <Radio.Button value="haftalik">Haftalık</Radio.Button>
                <Radio.Button value="aylik">Aylık</Radio.Button>
                <Radio.Button value="yillik">Yıllık</Radio.Button>
                <Radio.Button value="tumu">Tümü</Radio.Button>
                <Radio.Button value="ozel">Tarih Seç</Radio.Button>
              </Radio.Group>
            </Space.Compact>
            {period === 'ozel' && (
              <RangePicker
                format="DD.MM.YYYY"
                value={customRange}
                onChange={(dates) => setCustomRange(dates)}
                style={{
                  background: 'var(--bg-surface)',
                  color: 'var(--text-primary)',
                  borderColor: 'var(--border-color)',
                }}
              />
            )}
          </div>

          {/* Sağ: Hızlı Durum Özeti Rozetleri */}
          <div style={{ display: 'flex', alignItems: 'center', gap: 8, flexWrap: 'wrap' }}>
            <span
              style={{
                display: 'inline-flex',
                alignItems: 'center',
                gap: 6,
                fontSize: 12,
                padding: '3px 10px',
                borderRadius: 6,
                background: 'rgba(34, 197, 94, 0.10)',
                border: '1px solid rgba(34, 197, 94, 0.25)',
                color: '#16a34a',
                fontWeight: 600,
              }}
            >
              <span style={{ width: 6, height: 6, borderRadius: '50%', background: '#16a34a' }} />
              Tespitli: {tespitliCount}
            </span>
            <span
              style={{
                display: 'inline-flex',
                alignItems: 'center',
                gap: 6,
                fontSize: 12,
                padding: '3px 10px',
                borderRadius: 6,
                background: 'var(--bg-elevated)',
                border: '1px solid var(--border-color)',
                color: 'var(--text-secondary)',
                fontWeight: 600,
              }}
            >
              <span style={{ width: 6, height: 6, borderRadius: '50%', background: 'var(--text-secondary)' }} />
              Tespitsiz: {tespitsizCount}
            </span>
          </div>
        </div>
      </div>

      <div className="data-table-wrapper">
        <div className="table-toolbar">
          <Space wrap>
            <Input
              prefix={<SearchOutlined style={{ color: 'var(--text-muted)' }} />}
              placeholder="Rapor no, kullanıcı, suç konusu..."
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              style={{ width: 280 }}
              allowClear
            />
            <Select
              placeholder="Suç Konusu"
              value={sucFilter}
              onChange={setSucFilter}
              allowClear
              showSearch
              style={{ width: 180 }}
            >
              {crimeTypes.map(c => (
                <Option key={c.value} value={c.value}>{c.label}</Option>
              ))}
            </Select>
            <Select
              placeholder="Olay Durumu"
              value={olayDurumuFilter}
              onChange={setOlayDurumuFilter}
              allowClear
              style={{ width: 140 }}
            >
              <Option value="tumu">Tümü</Option>
              <Option value="onemli">Önemli Olaylar</Option>
              <Option value="normal">Diğer Olaylar</Option>
            </Select>
            <Select
              placeholder="Personel"
              value={personelFilter}
              onChange={setPersonelFilter}
              allowClear
              showSearch
              style={{ width: 180 }}
              filterOption={(input, option) =>
                String(option?.children ?? '').toLowerCase().includes(input.toLowerCase())
              }
            >
              {onlPersonel.map(p => (
                <Option key={p.full_name} value={p.full_name}>{p.full_name}</Option>
              ))}
            </Select>
            <Select
              placeholder="Bölge (İl İçi/Dışı)"
              value={bolgeFilter}
              onChange={setBolgeFilter}
              allowClear
              style={{ width: 140 }}
            >
              <Option value="il_ici">İl İçi</Option>
              <Option value="il_disi">İl Dışı</Option>
            </Select>
            {hasActiveFilters && (
              <Button
                type="text"
                size="small"
                icon={<ClearOutlined />}
                onClick={() => {
                  setSearch('')
                  setSucFilter(undefined)
                  setOlayDurumuFilter(undefined)
                  setPersonelFilter(undefined)
                  setBolgeFilter(undefined)
                }}
                style={{ color: 'var(--text-secondary)', fontSize: 12 }}
              >
                Filtreleri Temizle
              </Button>
            )}
          </Space>
          <div style={{ display: 'flex', alignItems: 'center', gap: 8, flexWrap: 'wrap', marginLeft: 'auto' }}>
            {isAdminOrChief && totalCount > 0 && (
              <>
                {selectedRowKeys.length > 0 ? (
                  <>
                    <Tag color="red" style={{ margin: 0, fontWeight: 600 }}>
                      {selectedRowKeys.length} kayıt seçildi
                    </Tag>
                    <Button
                      size="small"
                      onClick={() => setSelectedRowKeys([])}
                    >
                      Seçimi Kaldır
                    </Button>
                    <Popconfirm
                      title="Seçilen Kayıtları Sil"
                      description={`Seçili ${selectedRowKeys.length} adet kaydı (ve bağlantılı kontrollerini) silmek istediğinize emin misiniz?`}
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
                      onClick={async () => {
                        try {
                          const res = await axios.get('/api/query/onl_resen_data/ids', { params: buildQueryParams() })
                          if (Array.isArray(res.data)) {
                            setSelectedRowKeys(res.data)
                          }
                        } catch {
                          setSelectedRowKeys(data.map((r: any) => r.id ?? r.key))
                        }
                      }}
                    >
                      Tümünü Seç ({totalCount})
                    </Button>
                    <Popconfirm
                      title="Listelenen Tüm Kayıtları Sil"
                      description={`Listelenen ${totalCount} adet kaydın tamamını silmek istediğinize emin misiniz?`}
                      onConfirm={async () => {
                        try {
                          const res = await axios.get('/api/query/onl_resen_data/ids', { params: buildQueryParams() })
                          if (Array.isArray(res.data) && res.data.length > 0) {
                            handleBulkDelete(res.data)
                          }
                        } catch {}
                      }}
                      okText="Evet, Tümünü Sil"
                      cancelText="İptal"
                      okButtonProps={{ danger: true }}
                    >
                      <Button size="small" danger icon={<DeleteOutlined />}>
                        Toplu Sil ({totalCount})
                      </Button>
                    </Popconfirm>
                  </>
                )}
              </>
            )}
            <TablePageSizeControl
              totalCount={totalCount}
              pageSize={pageSize}
              onChange={handlePageSizeChange}
              accentColor="#8c6e4b"
            />
          </div>
        </div>

        <Table
          dataSource={data}
          columns={columns}
          loading={loading}
          onChange={handleTableChange}
          rowKey={(r: any) => r.id ?? r.key}
          rowSelection={isAdminOrChief ? {
            selectedRowKeys,
            onChange: (keys) => setSelectedRowKeys(keys),
            preserveSelectedRowKeys: true,
          } : undefined}
          size="small"
          scroll={{ x: 'max-content' }}
          pagination={{
            current: currentPage,
            pageSize: pageSize === 'all' ? Math.max(1, totalCount) : pageSize,
            total: totalCount,
            showSizeChanger: true,
            pageSizeOptions: ['10', '15', '20', '25', '50', '100', '250', '500'],
            locale: { items_per_page: '/ sayfa' },
            onChange: (page, size) => {
              setCurrentPage(page)
              const currentNumericSize = pageSize === 'all' ? totalCount : pageSize
              if (size && size !== currentNumericSize) {
                handlePageSizeChange(size)
              }
            },
            showTotal: (t, range) => `Toplam ${t} kayıt (${range[0]}-${range[1]} arası gösteriliyor)`,
          }}
        />
      </div>

      {/* ===== Tespit Durumu Güncelleme Modal ===== */}
      <Modal
        title={<span style={{ color: 'var(--text-primary)' }}>🟢 Tespitli — Şahıs Sayısı</span>}
        open={tespitModalOpen}
        onCancel={() => setTespitModalOpen(false)}
        onOk={() => updateTespitDurumu(tespitTargetRecord?.id, 'Tespitli', tespitSahisSayisi || 1)}
        okText="Kaydet"
        cancelText="İptal"
        styles={{
          body: { background: 'var(--bg-surface)', padding: 24, paddingBottom: 0 },
          header: { background: 'var(--bg-surface)', borderBottom: '1px solid var(--border-color)' },
          content: { background: 'var(--bg-surface)', border: '1px solid var(--border-color)' },
          footer: { borderTop: 'none', background: 'var(--bg-surface)', padding: 16 }
        }}
      >
        <div style={{ color: 'var(--text-primary)', marginBottom: 16 }}>
          Lütfen tespit edilen şahıs sayısını giriniz:
        </div>
        <InputNumber
          style={{ width: '100%', background: 'var(--bg-base)', borderColor: 'var(--border-color)', color: 'var(--text-primary)' }}
          min={1}
          value={tespitSahisSayisi}
          onChange={setTespitSahisSayisi}
          autoFocus
        />
      </Modal>

      {/* ===== PDF Toplu Aktarım Modal (Araştırma Raporu & OCR Destekli) ===== */}
      <Modal
        title={
          <div style={{ display: 'flex', alignItems: 'center', gap: 10 }}>
            <FileTextOutlined style={{ color: '#8c6e4b', fontSize: 18 }} />
            <span style={{ color: 'var(--text-primary)', fontWeight: 600 }}>
              Resen Araştırma Raporu — Toplu PDF Aktarımı (OCR Destekli)
            </span>
          </div>
        }
        open={pdfModal}
        onCancel={() => {
          if (!processingFiles) {
            setPdfModal(false)
            setParsedResults([])
            setShowValidationErrors(false)
          }
        }}
        width={1180}
        footer={
          parsedResults.length > 0 ? (
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: 8 }}>
              <div style={{ color: 'var(--text-secondary)', fontSize: 12 }}>
                💡 <strong>Tespitsiz</strong> raporlarda Ad Soyad, TC Kimlik, Adres ve Gönderilen Birim alanları zorunlu değildir.
              </div>
              <Space>
                <Button onClick={() => { setParsedResults([]); setShowValidationErrors(false) }} disabled={processingFiles}>
                  Temizle
                </Button>
                <Button
                  type="primary"
                  icon={<CheckCircleOutlined />}
                  style={{ background: '#8c6e4b', borderColor: '#8c6e4b' }}
                  onClick={handleSave}
                  disabled={processingFiles}
                >
                  {parsedResults.length} Kaydı Resen Çalışmalara Ekle
                </Button>
              </Space>
            </div>
          ) : (
            <Button onClick={() => setPdfModal(false)} disabled={processingFiles}>Kapat</Button>
          )
        }
        styles={{
          body: { background: 'var(--bg-surface)', border: '1px solid var(--border-color)', maxHeight: '78vh', overflowY: 'auto' },
          header: { background: 'var(--bg-surface)', borderBottom: '1px solid var(--border-subtle)' }
        }}
      >
        <div style={{ padding: '8px 0' }}>
          {/* Upload alanı */}
          {batchProgress.active ? (
            <div style={{
              textAlign: 'center',
              padding: '24px 20px',
              background: 'var(--bg-base)',
              border: '1px solid var(--border-color)',
              borderRadius: 8,
              marginBottom: 16
            }}>
              <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'center', gap: 10, marginBottom: 12 }}>
                <Spin size="small" />
                <span style={{ color: '#58a6ff', fontWeight: 600, fontSize: 14 }}>
                  PDF Araştırma Raporları Çözümleniyor ({batchProgress.current} / {batchProgress.total || 1})
                </span>
              </div>
              <Progress
                percent={Math.round((batchProgress.current / (batchProgress.total || 1)) * 100)}
                strokeColor={{ '0%': '#108ee9', '100%': '#52c41a' }}
                status="active"
              />
              <div style={{ color: 'var(--text-secondary)', fontSize: 12, marginTop: 8, whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis' }}>
                Okunan dosya: <span style={{ color: 'var(--text-primary)', fontWeight: 600 }}>{batchProgress.fileName}</span>
                {batchProgress.stepMsg && (
                  <span style={{ color: '#58a6ff', marginLeft: 8 }}>• {batchProgress.stepMsg}</span>
                )}
              </div>
            </div>
          ) : (
            <>
              <Tabs
                activeKey={pdfActiveTab}
                onChange={(k) => setPdfActiveTab(k as any)}
                type="card"
                items={[
                  {
                    key: 'picker',
                    label: (
                      <span>
                        <FolderOpenOutlined style={{ marginRight: 6 }} />
                        Klasör Seç / Sürükle Bırak (Yerel / Ağ Sürücüsü)
                      </span>
                    ),
                    children: (
                      <div>
                        <div style={{ marginBottom: 12, display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: 8 }}>
                          <Upload
                            multiple
                            directory
                            showUploadList={false}
                            beforeUpload={(file) => {
                              queueFileForProcessing(file as unknown as File)
                              return false
                            }}
                          >
                            <Button type="primary" icon={<FolderOpenOutlined />} style={{ background: '#8c6e4b', borderColor: '#8c6e4b' }}>
                              📁 Klasör Seç (İç içe tüm alt klasörleri tarar)
                            </Button>
                          </Upload>
                          <span style={{ color: 'var(--text-secondary)', fontSize: 12 }}>
                            Ağ sürücüleri (Z:\, paylaşılan klasörler) veya yerel diskten klasör seçebilirsiniz. Taranmış PDF'ler otomatik OCR ile okunur.
                          </span>
                        </div>

                        <input
                          ref={pdfFileInputRef}
                          type="file"
                          multiple
                          accept=".pdf,.docx,.udf"
                          style={{ display: 'none' }}
                          onChange={(e) => {
                            const selected = e.target.files ? Array.from(e.target.files) : []
                            if (selected.length > 0) {
                              processBatchFiles(selected)
                            }
                            e.target.value = ''
                          }}
                        />

                        <div
                          onClick={() => pdfFileInputRef.current?.click()}
                          onDragOver={(e) => {
                            e.preventDefault()
                            e.stopPropagation()
                            if (!isPdfDragOver) setIsPdfDragOver(true)
                          }}
                          onDragLeave={(e) => {
                            e.preventDefault()
                            e.stopPropagation()
                            setIsPdfDragOver(false)
                          }}
                          onDrop={handleDropPdfFoldersOrFiles}
                          style={{
                            background: isPdfDragOver ? 'rgba(22, 104, 220, 0.12)' : 'var(--bg-base)',
                            border: isPdfDragOver ? '1.5px dashed #1668dc' : '1.5px dashed var(--border-color)',
                            borderRadius: 8,
                            padding: '24px 16px',
                            marginBottom: 14,
                            textAlign: 'center',
                            cursor: 'pointer',
                            transition: 'all 0.2s ease'
                          }}
                        >
                          <p style={{ fontSize: 30, margin: '0 0 6px' }}>📂</p>
                          <p style={{ color: 'var(--text-primary)', fontWeight: 600, fontSize: 14, margin: 0 }}>
                            Klasörleri veya Araştırma Raporu PDF Dosyalarını Buraya Sürükleyip Bırakın
                          </p>
                          <p style={{ color: 'var(--text-secondary)', fontSize: 12, margin: '6px 0 0' }}>
                            İç içe tüm klasörler (260+ karakter uzun yollar dahil) taranır • Taranmış PDF'ler otomatik OCR ile çözümlenir
                          </p>
                        </div>
                      </div>
                    )
                  },
                  {
                    key: 'network',
                    label: (
                      <span>
                        <CloudUploadOutlined style={{ marginRight: 6 }} />
                        Doğrudan Ağ / Klasör Yolu Gir (UNC & Sunucu)
                      </span>
                    ),
                    children: (
                      <div style={{ background: 'var(--bg-base)', padding: 16, borderRadius: 8, border: '1px solid var(--border-color)', marginBottom: 14 }}>
                        <div style={{ color: 'var(--text-primary)', fontSize: 13, marginBottom: 8 }}>
                          Ağ paylaşım yolunu (UNC) veya bilgisayardaki tam klasör yolunu girerek iç içe tüm PDF'leri taratabilirsiniz:
                        </div>
                        <Space.Compact style={{ width: '100%', marginBottom: 10 }}>
                          <Input
                            placeholder="Örn: \\192.168.1.50\paylasim\arastirma_raporlari veya D:\Arsiv\2026_PDF"
                            value={pdfNetworkPath}
                            onChange={(e) => setPdfNetworkPath(e.target.value)}
                            onPressEnter={handleScanNetworkPdfFolder}
                            style={{ background: 'var(--bg-surface)', borderColor: 'var(--border-color)', color: 'var(--text-primary)' }}
                          />
                          <Button
                            type="primary"
                            icon={<SearchOutlined />}
                            onClick={handleScanNetworkPdfFolder}
                            loading={processingFiles}
                            style={{ background: '#8c6e4b', borderColor: '#8c6e4b' }}
                          >
                            Taramayı Başlat
                          </Button>
                        </Space.Compact>
                        <div style={{ color: 'var(--text-secondary)', fontSize: 12 }}>
                          💡 Sunucunun veya bu bilgisayarın erişebildiği tüm yerel ve paylaşılan ağ klasörleri recursive (iç içe) taranır.
                        </div>
                      </div>
                    )
                  }
                ]}
              />
            </>
          )}

          {/* OCR bilgi kutusu */}
          {parsedResults.length === 0 && !batchProgress.active && (
            <div style={{ padding: 12, background: 'rgba(22,104,220,0.08)', border: '1px solid rgba(22,104,220,0.2)', borderRadius: 6, fontSize: 12, color: 'var(--text-secondary)', marginBottom: 12 }}>
              <strong style={{ color: '#4096ff' }}>Otomatik Çıkarılacak Alanlar (Metin + OCR): </strong>
              Rapor No (`RAPOR-YYYY-...`), Rapor Tarihi, Platform, Kullanıcı Adı, URL, Tespit Durumu (Tespitli/Tespitsiz), Ad Soyad, TC Kimlik No, Doğum Tarihi, Adres ve Otomatik Gönderilen Birim
            </div>
          )}

          {/* Çözümlenen Sonuçlar Özet + Toplu Atama + Görünüm Seçici Çubuğu */}
          {parsedResults.length > 0 && !batchProgress.active && (
            <>
              <div style={{
                background: 'rgba(56, 139, 253, 0.08)',
                border: '1px solid rgba(56, 139, 253, 0.25)',
                borderRadius: 8,
                padding: '10px 14px',
                marginBottom: 10,
                display: 'flex',
                justifyContent: 'space-between',
                alignItems: 'center',
                flexWrap: 'wrap',
                gap: 8
              }}>
                <div style={{ display: 'flex', alignItems: 'center', gap: 6, flexWrap: 'wrap' }}>
                  <span style={{ color: 'var(--text-primary)', fontWeight: 600, fontSize: 13 }}>📊 Analiz Özeti:</span>
                  <Tag color="blue">{parsedResults.length} Rapor Hazır</Tag>
                  <Tag color="success">
                    {parsedResults.filter(r => r.parsed.source === 'text').length} Metin Katmanı
                  </Tag>
                  {parsedResults.some(r => r.parsed.usedOcr) && (
                    <Tag color="processing">
                      🔍 {parsedResults.filter(r => r.parsed.usedOcr).length} OCR ile Okundu
                    </Tag>
                  )}
                  <Tag color="green">
                    🟢 {parsedResults.filter(r => r.form.tespit_durumu === 'Tespitli').length} Tespitli
                  </Tag>
                  <Tag color="default">
                    ⚪ {parsedResults.filter(r => r.form.tespit_durumu !== 'Tespitli').length} Tespitsiz
                  </Tag>
                </div>

                <Space size={8}>
                  <Radio.Group
                    size="small"
                    value={pdfViewMode}
                    onChange={(e) => setPdfViewMode(e.target.value)}
                    buttonStyle="solid"
                  >
                    <Radio.Button value="table">
                      <TableOutlined /> Tablo Görünümü
                    </Radio.Button>
                    <Radio.Button value="card">
                      <AppstoreOutlined /> Kart Görünümü
                    </Radio.Button>
                  </Radio.Group>
                  <Button
                    size="small"
                    danger
                    type="link"
                    icon={<DeleteOutlined />}
                    onClick={() => { setParsedResults([]); setShowValidationErrors(false) }}
                    style={{ padding: '0 4px' }}
                  >
                    Listeyi Temizle
                  </Button>
                </Space>
              </div>

              {/* Toplu Alan Atama Çubuğu (Suç Konusu & Gönderilen Birim) */}
              <div style={{
                background: 'var(--bg-base)',
                border: '1px solid var(--border-color)',
                borderRadius: 8,
                padding: '10px 14px',
                marginBottom: 14,
                display: 'flex',
                alignItems: 'center',
                justifyContent: 'space-between',
                flexWrap: 'wrap',
                gap: 10
              }}>
                <div style={{ display: 'flex', alignItems: 'center', gap: 6, flexWrap: 'wrap', flex: 1 }}>
                  <span style={{ color: 'var(--text-primary)', fontSize: 12, fontWeight: 600 }}>⚡ Toplu Suç Konusu:</span>
                  <Select
                    size="small"
                    placeholder="Suç konusu seçin..."
                    value={bulkSucKonusu}
                    onChange={setBulkSucKonusu}
                    style={{ width: 250 }}
                    showSearch
                    allowClear
                    dropdownMatchSelectWidth={false}
                  >
                    {crimeTypes.map(c => (
                      <Option key={c.value} value={c.value}>{c.label}</Option>
                    ))}
                  </Select>
                  <Button size="small" onClick={() => applyBulkField('suc_konusu', bulkSucKonusu, true)}>
                    Boş Olanlara Uygula
                  </Button>
                  <Button size="small" type="primary" ghost onClick={() => applyBulkField('suc_konusu', bulkSucKonusu, false)}>
                    Tümüne Uygula
                  </Button>
                </div>

                <div style={{ display: 'flex', alignItems: 'center', gap: 6, flexWrap: 'wrap' }}>
                  <span style={{ color: 'var(--text-primary)', fontSize: 12, fontWeight: 600 }}>🏛️ Toplu Birim:</span>
                  <Select
                    size="small"
                    placeholder="Gönderilen birim seçin..."
                    value={bulkGonderilenBirim}
                    onChange={setBulkGonderilenBirim}
                    style={{ width: 200 }}
                    showSearch
                    allowClear
                    dropdownMatchSelectWidth={false}
                  >
                    {ONL_SENT_UNITS.map(u => (
                      <Option key={u} value={u}>{u}</Option>
                    ))}
                  </Select>
                  <Button size="small" onClick={() => applyBulkField('gonderilen_birim', bulkGonderilenBirim, true)}>
                    Boşlara
                  </Button>
                  <Button size="small" type="primary" ghost onClick={() => applyBulkField('gonderilen_birim', bulkGonderilenBirim, false)}>
                    Tümüne
                  </Button>
                </div>
              </div>
            </>
          )}

          {/* GÖRÜNÜM 1: KOMPAKT TABLO GÖRÜNÜMÜ */}
          {parsedResults.length > 0 && !batchProgress.active && pdfViewMode === 'table' && (
            <Table
              dataSource={parsedResults.map((item, index) => ({ ...item, _idx: index }))}
              rowKey={(r) => `${r.file}_${r._idx}`}
              size="small"
              scroll={{ x: 1450, y: 420 }}
              pagination={{ pageSize: 15, size: 'small', showTotal: (t) => `Toplam ${t} PDF raporu` }}
              expandable={{
                rowExpandable: (r) => !!r.parsed.rawText,
                expandedRowRender: (r) => (
                  <div style={{ padding: '4px 8px' }}>
                    <div style={{ color: 'var(--text-secondary)', fontSize: 11, marginBottom: 4 }}>
                      <strong>Kaynak Dosya:</strong> {r.file} • <strong>Okuma Kaynağı:</strong> {r.parsed.usedOcr ? 'OCR + Metin' : 'Metin Katmanı'}
                    </div>
                    <pre style={{ color: 'var(--text-secondary)', fontSize: 10, maxHeight: 140, overflow: 'auto', background: 'var(--bg-base)', padding: 8, borderRadius: 4, margin: 0, whiteSpace: 'pre-wrap', wordBreak: 'break-word' }}>
                      {r.parsed.rawText.slice(0, 2000)}{r.parsed.rawText.length > 2000 ? '...' : ''}
                    </pre>
                  </div>
                )
              }}
              columns={[
                {
                  title: 'Dosya / Önizleme',
                  dataIndex: 'file',
                  width: 195,
                  fixed: 'left',
                  render: (file: string, r: any) => (
                    <div style={{ display: 'flex', alignItems: 'center', gap: 8, fontSize: 11 }}>
                      {r.rawFile && (
                        <Tooltip title={`PDF Önizle (${r.parsed.pageCount ? `${r.parsed.pageCount} Sayfa` : 'Tüm Sayfalar'})`}>
                          <div
                            onClick={() => openPdfPreview({
                              title: file,
                              rawFile: r.rawFile,
                              rawText: r.parsed.rawText,
                            })}
                            style={{
                              width: 34,
                              height: 42,
                              borderRadius: 6,
                              overflow: 'hidden',
                              border: '1px solid #3b82f688',
                              background: 'var(--bg-base)',
                              cursor: 'pointer',
                              display: 'flex',
                              alignItems: 'center',
                              justifyContent: 'center',
                              flexShrink: 0,
                              position: 'relative',
                            }}
                          >
                            {r.parsed.thumbBase64 ? (
                              <img src={r.parsed.thumbBase64} alt="PDF" style={{ width: '100%', height: '100%', objectFit: 'cover' }} />
                            ) : (
                              <FilePdfOutlined style={{ color: '#f85149', fontSize: 16 }} />
                            )}
                            {r.parsed.pageCount && (
                              <span style={{
                                position: 'absolute',
                                bottom: 0,
                                right: 0,
                                left: 0,
                                background: 'rgba(0,0,0,0.72)',
                                color: '#fff',
                                fontSize: 8.5,
                                textAlign: 'center',
                                lineHeight: '12px',
                              }}>
                                {r.parsed.pageCount} syf
                              </span>
                            )}
                          </div>
                        </Tooltip>
                      )}
                      <div style={{ minWidth: 0, flex: 1 }}>
                        <div style={{ color: 'var(--text-primary)', fontWeight: 600, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap', maxWidth: 135 }} title={file}>
                          {file}
                        </div>
                        <div style={{ display: 'flex', alignItems: 'center', gap: 4, marginTop: 2, flexWrap: 'wrap' }}>
                          <Tag
                            color={r.parsed.source === 'none' ? 'error' : r.parsed.usedOcr ? 'processing' : 'success'}
                            style={{ fontSize: 9, lineHeight: '14px', padding: '0 4px', margin: 0 }}
                          >
                            {r.parsed.source === 'none' ? 'Okunamadı' : r.parsed.usedOcr ? 'OCR' : 'Metin'}
                          </Tag>
                          {r.rawFile && (
                            <Button
                              size="small"
                              type="link"
                              icon={<EyeOutlined />}
                              onClick={() => openPdfPreview({
                                title: file,
                                rawFile: r.rawFile,
                                rawText: r.parsed.rawText,
                              })}
                              style={{ fontSize: 10, padding: '0 2px', height: 16, lineHeight: '14px' }}
                            >
                              Önizle
                            </Button>
                          )}
                        </div>
                      </div>
                    </div>
                  )
                },
                {
                  title: 'Rapor No *',
                  key: 'rapor_no',
                  width: 155,
                  render: (_: any, r: any) => (
                    <Input
                      size="small"
                      status={isFieldInvalid(r.form, 'rapor_no') ? 'error' : undefined}
                      value={r.form.rapor_no}
                      placeholder="RAPOR-2026-..."
                      onChange={(e) => updateForm(r._idx, 'rapor_no', e.target.value)}
                      style={{ fontSize: 11, fontFamily: 'monospace' }}
                    />
                  )
                },
                {
                  title: 'Tarih *',
                  key: 'rapor_tarihi',
                  width: 105,
                  render: (_: any, r: any) => (
                    <Input
                      size="small"
                      status={isFieldInvalid(r.form, 'rapor_tarihi') ? 'error' : undefined}
                      value={r.form.rapor_tarihi}
                      placeholder="GG.AA.YYYY"
                      onChange={(e) => updateForm(r._idx, 'rapor_tarihi', e.target.value)}
                      style={{ fontSize: 11 }}
                    />
                  )
                },
                {
                  title: 'Platform *',
                  key: 'platform',
                  width: 120,
                  render: (_: any, r: any) => (
                    <Select
                      size="small"
                      status={isFieldInvalid(r.form, 'platform') ? 'error' : undefined}
                      value={r.form.platform || undefined}
                      placeholder="Platform"
                      onChange={(val) => updateForm(r._idx, 'platform', val || '')}
                      style={{ width: '100%', fontSize: 11 }}
                      showSearch
                      dropdownMatchSelectWidth={false}
                    >
                      {PLATFORMS.map(p => (
                        <Option key={p} value={p}>{p}</Option>
                      ))}
                    </Select>
                  )
                },
                {
                  title: 'Kullanıcı / Hesap *',
                  key: 'kullanici',
                  width: 150,
                  render: (_: any, r: any) => (
                    <Input
                      size="small"
                      status={isFieldInvalid(r.form, 'kullanici') ? 'error' : undefined}
                      value={r.form.kullanici}
                      placeholder="Kullanıcı adı"
                      onChange={(e) => updateForm(r._idx, 'kullanici', e.target.value)}
                      style={{ fontSize: 11 }}
                    />
                  )
                },
                {
                  title: 'URL *',
                  key: 'url',
                  width: 160,
                  render: (_: any, r: any) => (
                    <Input
                      size="small"
                      status={isFieldInvalid(r.form, 'url') ? 'error' : undefined}
                      value={r.form.url}
                      placeholder="https://..."
                      onChange={(e) => updateForm(r._idx, 'url', e.target.value)}
                      style={{ fontSize: 11 }}
                    />
                  )
                },
                {
                  title: 'Suç Konusu *',
                  key: 'suc_konusu',
                  width: 190,
                  render: (_: any, r: any) => (
                    <Select
                      size="small"
                      status={isFieldInvalid(r.form, 'suc_konusu') ? 'error' : undefined}
                      value={r.form.suc_konusu || undefined}
                      placeholder="Suç konusu seçin..."
                      onChange={(val) => updateForm(r._idx, 'suc_konusu', val || '')}
                      style={{ width: '100%', fontSize: 11 }}
                      showSearch
                      allowClear
                      dropdownMatchSelectWidth={false}
                    >
                      {crimeTypes.map(c => (
                        <Option key={c.value} value={c.value}>{c.label}</Option>
                      ))}
                    </Select>
                  )
                },
                {
                  title: 'Tespit',
                  key: 'tespit_durumu',
                  width: 95,
                  align: 'center',
                  render: (_: any, r: any) => {
                    const isTespitli = r.form.tespit_durumu === 'Tespitli'
                    return (
                      <Tooltip title={isTespitli ? 'Tespitli (Kimlik/Adres zorunlu)' : 'Tespitsiz (Kimlik/Adres zorunlu değil)'}>
                        <Switch
                          size="small"
                          checked={isTespitli}
                          checkedChildren="Tespit"
                          unCheckedChildren="Yok"
                          onChange={(checked) => updateForm(r._idx, 'tespit_durumu', checked ? 'Tespitli' : 'Tespitsiz')}
                          style={{ background: isTespitli ? '#2ea043' : 'var(--text-tertiary)' }}
                        />
                      </Tooltip>
                    )
                  }
                },
                {
                  title: 'Ad Soyad',
                  key: 'ad_soyad',
                  width: 140,
                  render: (_: any, r: any) => (
                    <Input
                      size="small"
                      status={isFieldInvalid(r.form, 'ad_soyad') ? 'error' : undefined}
                      value={r.form.ad_soyad}
                      placeholder={r.form.tespit_durumu === 'Tespitli' ? 'Ad Soyad *' : '(Tespitsiz)'}
                      onChange={(e) => updateForm(r._idx, 'ad_soyad', e.target.value)}
                      style={{ fontSize: 11 }}
                    />
                  )
                },
                {
                  title: 'TC Kimlik No',
                  key: 'tc_kimlik',
                  width: 125,
                  render: (_: any, r: any) => (
                    <Input
                      size="small"
                      status={isFieldInvalid(r.form, 'tc_kimlik') ? 'error' : undefined}
                      value={r.form.tc_kimlik}
                      placeholder={r.form.tespit_durumu === 'Tespitli' ? '11 Hane *' : '(Tespitsiz)'}
                      onChange={(e) => updateForm(r._idx, 'tc_kimlik', e.target.value)}
                      style={{ fontSize: 11, fontFamily: 'monospace' }}
                    />
                  )
                },
                {
                  title: 'Adres (İl/İlçe)',
                  key: 'adres',
                  width: 150,
                  render: (_: any, r: any) => (
                    <Input
                      size="small"
                      status={isFieldInvalid(r.form, 'adres') ? 'error' : undefined}
                      value={r.form.adres}
                      placeholder={r.form.tespit_durumu === 'Tespitli' ? 'Adres *' : '(Tespitsiz)'}
                      onChange={(e) => updateForm(r._idx, 'adres', e.target.value)}
                      style={{ fontSize: 11 }}
                    />
                  )
                },
                {
                  title: 'Gönderilen Birim',
                  key: 'gonderilen_birim',
                  width: 170,
                  render: (_: any, r: any) => (
                    <Select
                      size="small"
                      status={isFieldInvalid(r.form, 'gonderilen_birim') ? 'error' : undefined}
                      value={r.form.gonderilen_birim || undefined}
                      placeholder={r.form.tespit_durumu === 'Tespitli' ? 'Birim Seçin *' : '(Opsiyonel)'}
                      onChange={(val) => updateForm(r._idx, 'gonderilen_birim', val || '')}
                      style={{ width: '100%', fontSize: 11 }}
                      showSearch
                      allowClear
                      dropdownMatchSelectWidth={false}
                    >
                      {ONL_SENT_UNITS.map(u => (
                        <Option key={u} value={u}>{u}</Option>
                      ))}
                    </Select>
                  )
                },
                {
                  title: '',
                  key: 'remove',
                  width: 45,
                  fixed: 'right',
                  align: 'center',
                  render: (_: any, r: any) => (
                    <Tooltip title="Listeden Çıkar">
                      <Button
                        size="small"
                        type="text"
                        danger
                        icon={<DeleteOutlined />}
                        onClick={() => removeParsedResult(r._idx)}
                      />
                    </Tooltip>
                  )
                }
              ]}
            />
          )}

          {/* GÖRÜNÜM 2: DETAYLI KART GÖRÜNÜMÜ */}
          {parsedResults.length > 0 && !batchProgress.active && pdfViewMode === 'card' && parsedResults.map((r, idx) => {
            const isTespitli = r.form.tespit_durumu === 'Tespitli'
            return (
              <div key={idx} style={{ background: 'var(--bg-elevated)', border: `1px solid ${r.parsed.source === 'none' ? '#faad14' : 'var(--border-color)'}`, borderRadius: 8, padding: 16, marginBottom: 12 }}>
                <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: 8, marginBottom: 12, flexWrap: 'wrap' }}>
                  <div style={{ display: 'flex', alignItems: 'center', gap: 10, flexWrap: 'wrap' }}>
                    {r.rawFile && (
                      <Tooltip title="Tüm sayfaları önizlemek için tıklayın">
                        <div
                          onClick={() => openPdfPreview({
                            title: r.file,
                            rawFile: r.rawFile,
                            rawText: r.parsed.rawText,
                          })}
                          style={{
                            width: 38,
                            height: 48,
                            borderRadius: 6,
                            overflow: 'hidden',
                            border: '1px solid #3b82f688',
                            background: 'var(--bg-base)',
                            cursor: 'pointer',
                            display: 'flex',
                            alignItems: 'center',
                            justifyContent: 'center',
                            flexShrink: 0,
                          }}
                        >
                          {r.parsed.thumbBase64 ? (
                            <img src={r.parsed.thumbBase64} alt="PDF" style={{ width: '100%', height: '100%', objectFit: 'cover' }} />
                          ) : (
                            <FilePdfOutlined style={{ color: '#f85149', fontSize: 18 }} />
                          )}
                        </div>
                      </Tooltip>
                    )}
                    <FileTextOutlined style={{ color: r.parsed.source === 'none' ? '#faad14' : '#52c41a' }} />
                    <span style={{ color: 'var(--text-primary)', fontWeight: 600, fontSize: 13 }}>{r.file}</span>
                    {r.parsed.source === 'none' ? (
                      <Tag icon={<WarningOutlined />} color="error">Okunamadı — Manuel Giriş</Tag>
                    ) : r.parsed.usedOcr ? (
                      <Tag icon={<CheckCircleOutlined />} color="processing">OCR ile Çözümlendi</Tag>
                    ) : (
                      <Tag icon={<CheckCircleOutlined />} color="success">Metin Katmanından Okundu</Tag>
                    )}
                    {r.rawFile && (
                      <Button
                        size="small"
                        type="primary"
                        ghost
                        icon={<EyeOutlined />}
                        onClick={() => openPdfPreview({
                          title: r.file,
                          rawFile: r.rawFile,
                          rawText: r.parsed.rawText,
                        })}
                        style={{ fontSize: 11 }}
                      >
                        PDF Önizle{r.parsed.pageCount ? ` (${r.parsed.pageCount} Sayfa)` : ''}
                      </Button>
                    )}
                  </div>

                  <Space size={10}>
                    <span style={{ fontSize: 12, color: 'var(--text-primary)' }}>Kişi Tespiti:</span>
                    <Switch
                      size="small"
                      checked={isTespitli}
                      checkedChildren="Tespitli"
                      unCheckedChildren="Tespitsiz"
                      onChange={(checked) => updateForm(idx, 'tespit_durumu', checked ? 'Tespitli' : 'Tespitsiz')}
                      style={{ background: isTespitli ? '#2ea043' : 'var(--text-tertiary)' }}
                    />
                    <Button
                      size="small"
                      type="text"
                      danger
                      icon={<DeleteOutlined />}
                      onClick={() => removeParsedResult(idx)}
                    >
                      Kaldır
                    </Button>
                  </Space>
                </div>

                {r.parsed.errorMsg && (
                  <Alert
                    type="warning"
                    message={r.parsed.errorMsg}
                    style={{ marginBottom: 12, fontSize: 12 }}
                    showIcon
                  />
                )}

                {/* Alan önizleme / düzenleme */}
                <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '8px 16px' }}>
                  {[
                    { key: 'rapor_no', label: 'Rapor No' },
                    { key: 'rapor_tarihi', label: 'Rapor Tarihi' },
                    { key: 'kullanici', label: 'Kullanıcı / Hesap' },
                    { key: 'platform', label: 'Platform' },
                    { key: 'url', label: 'URL / Site' },
                    { key: 'suc_konusu', label: 'Suç Konusu' },
                    { key: 'ad_soyad', label: 'Ad Soyad' },
                    { key: 'tc_kimlik', label: 'TC Kimlik No' },
                    { key: 'adres', label: 'İl / İlçe (Adres)' },
                    { key: 'gonderilen_birim', label: 'Gönderilen Birim' },
                  ].map(({ key, label }) => {
                    const req = isFieldRequiredForRecord(r.form, key)
                    const isError = isFieldInvalid(r.form, key)
                    return (
                      <div key={key}>
                        <div style={{ color: isError ? '#f85149' : 'var(--text-secondary)', fontSize: 11, marginBottom: 2 }}>
                          {label} {req ? <span style={{ color: '#f85149' }}>*</span> : <span style={{ color: 'var(--text-muted)' }}>(Tespitsiz - Opsiyonel)</span>}
                        </div>
                        {key === 'suc_konusu' ? (
                          <Select
                            size="small"
                            status={isError ? 'error' : undefined}
                            value={r.form[key] || undefined}
                            placeholder="Suç konusu seçin..."
                            onChange={(val) => updateForm(idx, key, val || '')}
                            style={{ width: '100%' }}
                            showSearch
                            allowClear
                            dropdownMatchSelectWidth={false}
                          >
                            {crimeTypes.map(c => (
                              <Option key={c.value} value={c.value}>{c.label}</Option>
                            ))}
                          </Select>
                        ) : key === 'gonderilen_birim' ? (
                          <Select
                            size="small"
                            status={isError ? 'error' : undefined}
                            value={r.form[key] || undefined}
                            placeholder={req ? 'Birim Seçiniz' : '(Tespitsiz - Opsiyonel)'}
                            onChange={(val) => updateForm(idx, key, val || '')}
                            style={{ width: '100%' }}
                            showSearch
                            allowClear
                            dropdownMatchSelectWidth={false}
                          >
                            {ONL_SENT_UNITS.map(u => (
                              <Option key={u} value={u}>{u}</Option>
                            ))}
                          </Select>
                        ) : key === 'platform' ? (
                          <Select
                            size="small"
                            status={isError ? 'error' : undefined}
                            value={r.form[key] || undefined}
                            placeholder="Platform seçin..."
                            onChange={(val) => updateForm(idx, key, val || '')}
                            style={{ width: '100%' }}
                            showSearch
                            dropdownMatchSelectWidth={false}
                          >
                            {PLATFORMS.map(p => (
                              <Option key={p} value={p}>{p}</Option>
                            ))}
                          </Select>
                        ) : (
                          <Input
                            size="small"
                            status={isError ? 'error' : undefined}
                            value={r.form[key]}
                            placeholder={req ? '(bulunamadı - giriniz)' : '(Tespitsiz - boş bırakılabilir)'}
                            onChange={(e) => updateForm(idx, key, e.target.value)}
                            style={{
                              background: 'var(--bg-base)',
                              borderColor: isError ? '#f85149' : (r.form[key] ? 'var(--border-color)' : (req ? '#faad1460' : 'var(--border-subtle)')),
                              color: 'var(--text-primary)',
                              fontSize: 12
                            }}
                          />
                        )}
                      </div>
                    )
                  })}
                </div>

                {/* Ham metin görüntüle */}
                {r.parsed.rawText && (
                  <details style={{ marginTop: 10 }}>
                    <summary style={{ color: 'var(--text-muted)', fontSize: 11, cursor: 'pointer' }}>Ham PDF / OCR metnini göster</summary>
                    <pre style={{ color: 'var(--text-secondary)', fontSize: 10, maxHeight: 120, overflow: 'auto', background: 'var(--bg-base)', padding: 8, borderRadius: 4, marginTop: 6, whiteSpace: 'pre-wrap', wordBreak: 'break-word' }}>
                      {r.parsed.rawText.slice(0, 1500)}{r.parsed.rawText.length > 1500 ? '...' : ''}
                    </pre>
                  </details>
                )}
              </div>
            )
          })}
        </div>
      </Modal>

      <Modal
        title="Sütun Eşleştirme (Excel'den İçe Aktar)"
        open={excelModalVisible}
        onCancel={() => {
          setExcelModalVisible(false)
          setExcelRawData([])
        }}
        onOk={executeExcelImport}
        okText="Verileri Aktar"
        cancelText="İptal"
        width={600}
      >
        <p>Excel dosyanızdaki sütun başlıklarını sistemdeki alanlarla eşleştirin:</p>
        <div style={{ maxHeight: 400, overflow: 'auto', background: 'var(--bg-base)', padding: 12, borderRadius: 8 }}>
          {excelHeaders.map(header => {
            const isUnmapped = !excelMapping[header];
            return (
              <div key={header} style={{ display: 'flex', alignItems: 'center', marginBottom: 12 }}>
                <div style={{ flex: 1, color: isUnmapped ? '#f85149' : 'var(--text-primary)', fontSize: 13, fontWeight: 500, display: 'flex', alignItems: 'center', gap: 6 }}>
                  {isUnmapped && <WarningOutlined />}
                  {header}
                </div>
                <div style={{ flex: 1 }}>
                  <Select
                    showSearch
                    allowClear
                    status={isUnmapped ? 'error' : undefined}
                    style={{ width: '100%' }}
                    placeholder="Sistem Alanı Seçin (Eşleşmedi)"
                    value={excelMapping[header]}
                    onChange={(val) => setExcelMapping(prev => ({ ...prev, [header]: val }))}
                  >
                    {TARGET_FIELDS.map(f => (
                      <Option key={f.key} value={f.key}>{f.label}</Option>
                    ))}
                  </Select>
                </div>
              </div>
            )
          })}
        </div>
        <p style={{ marginTop: 12, color: 'var(--text-secondary)', fontSize: 12 }}>
          Not: Eşleştirilmeyen sütunlardaki veriler içe aktarılmaz.
        </p>
      </Modal>

      <Modal
        title="Excel'e Aktar (Kolon Seçimi)"
        open={exportModalVisible}
        onCancel={() => setExportModalVisible(false)}
        onOk={executeExport}
        okText="Dışa Aktar"
        cancelText="İptal"
      >
        <div style={{ marginBottom: 16 }}>Dışa aktarmak istediğiniz kolonları seçin ve sağdaki oklarla sıralamasını değiştirin:</div>
        <div style={{ maxHeight: 400, overflow: 'auto', paddingRight: 8 }}>
          {exportColumns.map((col, index) => (
            <div key={col.key} style={{ display: 'flex', alignItems: 'center', marginBottom: 8, padding: '8px', background: 'var(--bg-base)', borderRadius: 6, border: '1px solid var(--border-color)' }}>
              <Checkbox
                checked={col.selected}
                onChange={(e) => {
                  const newCols = [...exportColumns];
                  newCols[index].selected = e.target.checked;
                  setExportColumns(newCols);
                }}
              >
                <span style={{ color: 'var(--text-primary)' }}>{col.label}</span>
              </Checkbox>
              <div style={{ flex: 1 }} />
              <Button size="small" type="text" icon={<UpOutlined />} disabled={index === 0} onClick={() => moveColumn(index, -1)} style={{ color: index === 0 ? 'var(--text-muted)' : 'var(--text-secondary)' }} />
              <Button size="small" type="text" icon={<DownOutlined />} disabled={index === exportColumns.length - 1} onClick={() => moveColumn(index, 1)} style={{ color: index === exportColumns.length - 1 ? 'var(--text-muted)' : 'var(--text-secondary)', marginLeft: 4 }} />
            </div>
          ))}
        </div>
      </Modal>

      {/* ===== Toplu Excel Aktarım Modalı (Klasör & Ağ Kaynağı) ===== */}
      <Modal
        title={
          <div style={{ display: 'flex', alignItems: 'center', gap: 10 }}>
            <FileExcelOutlined style={{ color: '#06b6d4', fontSize: 20 }} />
            <span style={{ color: 'var(--text-primary)', fontWeight: 600, fontSize: 16 }}>
              Resen Çalışmalar — Toplu Excel Aktarımı (Klasör & Ağ Kaynağı)
            </span>
          </div>
        }
        open={bulkExcelModal}
        onCancel={() => {
          if (!bulkExcelProcessing) {
            setBulkExcelModal(false)
          }
        }}
        width={960}
        footer={
          bulkExcelResults.length > 0 ? (
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
              <div style={{ color: 'var(--text-secondary)', fontSize: 13 }}>
                Seçilen kayıtlardan <strong>{bulkExcelResults.filter(r => r.tespit_durumu === 'Tespitli').length}</strong> tanesi tespitli olup Kontrol Edilenler listesine de işlenecektir.
              </div>
              <Space>
                <Button
                  onClick={() => {
                    setBulkExcelResults([])
                    setBulkExcelWarnings([])
                    setBulkExcelFilesScanned(0)
                    setBulkExcelDuplicates(0)
                  }}
                  icon={<ClearOutlined />}
                  disabled={bulkExcelProcessing}
                >
                  Temizle
                </Button>
                <Button
                  type="primary"
                  icon={<CheckOutlined />}
                  style={{ background: '#0e7490', borderColor: '#0e7490' }}
                  onClick={executeBulkExcelImport}
                  loading={bulkExcelProcessing}
                >
                  {bulkExcelResults.length} Kaydı Resen Çalışmalara Ekle
                </Button>
              </Space>
            </div>
          ) : (
            <Button onClick={() => setBulkExcelModal(false)}>Kapat</Button>
          )
        }
        styles={{
          body: { background: 'var(--bg-surface)', border: '1px solid var(--border-color)', maxHeight: '78vh', overflowY: 'auto' },
          header: { background: 'var(--bg-surface)', borderBottom: '1px solid var(--border-subtle)' }
        }}
      >
        <div style={{ padding: '4px 0' }}>
          {/* İlerleme Durumu */}
          {bulkExcelProgress.active ? (
            <div style={{
              textAlign: 'center',
              padding: '28px 20px',
              background: 'var(--bg-base)',
              border: '1px solid var(--border-color)',
              borderRadius: 8,
              marginBottom: 16
            }}>
              <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'center', gap: 10, marginBottom: 12 }}>
                <Spin size="small" />
                <span style={{ color: '#06b6d4', fontWeight: 600, fontSize: 15 }}>
                  Excel Dosyaları Çözümleniyor ({bulkExcelProgress.current} / {bulkExcelProgress.total || bulkExcelFilesScanned})
                </span>
              </div>
              <Progress
                percent={bulkExcelProgress.total ? Math.round((bulkExcelProgress.current / bulkExcelProgress.total) * 100) : 50}
                strokeColor={{ '0%': '#0891b2', '100%': '#10b981' }}
                status="active"
              />
              <div style={{ color: 'var(--text-secondary)', fontSize: 12, marginTop: 10, whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis' }}>
                Okunan dosya: <span style={{ color: 'var(--text-primary)', fontWeight: 500 }}>{bulkExcelProgress.fileName}</span>
              </div>
            </div>
          ) : (
            <>
              {/* Sekmeler: Klasör Seçici vs Doğrudan Ağ Yolu */}
              <Tabs
                activeKey={bulkExcelActiveTab}
                onChange={(key) => setBulkExcelActiveTab(key as any)}
                type="card"
                items={[
                  {
                    key: 'picker',
                    label: (
                      <span>
                        <FolderOpenOutlined style={{ marginRight: 6 }} />
                        Klasör Seç / Sürükle Bırak (Yerel / Ağ Sürücüsü)
                      </span>
                    ),
                    children: (
                      <div>
                        <div style={{ marginBottom: 12, display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: 8 }}>
                          <Upload
                            multiple
                            directory
                            accept=".xlsx, .xls"
                            showUploadList={false}
                            beforeUpload={(file) => {
                              queueExcelForProcessing(file as unknown as File)
                              return false
                            }}
                          >
                            <Button type="primary" icon={<FolderOpenOutlined />} style={{ background: '#0e7490', borderColor: '#0e7490' }}>
                              📁 Klasör Seç (İç içe tüm alt klasörleri tarar)
                            </Button>
                          </Upload>
                          <span style={{ color: 'var(--text-secondary)', fontSize: 12 }}>
                            Ağ sürücüleri (Z:\, paylaşılan klasörler) veya yerel diskten klasör seçebilirsiniz.
                          </span>
                        </div>

                        <input
                          ref={bulkExcelFileInputRef}
                          type="file"
                          multiple
                          accept=".xlsx,.xls"
                          style={{ display: 'none' }}
                          onChange={(e) => {
                            const selected = e.target.files ? Array.from(e.target.files) : []
                            if (selected.length > 0) {
                              processBulkExcelFiles(selected)
                            }
                            e.target.value = ''
                          }}
                        />

                        <div
                          onClick={() => bulkExcelFileInputRef.current?.click()}
                          onDragOver={(e) => {
                            e.preventDefault()
                            e.stopPropagation()
                            if (!isBulkExcelDragOver) setIsBulkExcelDragOver(true)
                          }}
                          onDragLeave={(e) => {
                            e.preventDefault()
                            e.stopPropagation()
                            setIsBulkExcelDragOver(false)
                          }}
                          onDrop={async (e) => {
                            e.preventDefault()
                            e.stopPropagation()
                            setIsBulkExcelDragOver(false)
                            if (bulkExcelTimeoutRef.current) {
                              clearTimeout(bulkExcelTimeoutRef.current)
                              bulkExcelTimeoutRef.current = null
                            }
                            bulkExcelQueueRef.current = []
                            const files = await getFilesFromDropEvent(e)
                            const excelFiles = files.filter(f => {
                              const l = f.name.toLowerCase()
                              return (l.endsWith('.xlsx') || l.endsWith('.xls')) && !f.name.startsWith('~$')
                            })
                            if (excelFiles.length === 0) {
                              message.warning('Sürüklenen klasörlerde Excel (.xlsx, .xls) dosyası bulunamadı.')
                              return
                            }
                            await processBulkExcelFiles(excelFiles)
                          }}
                          style={{
                            background: isBulkExcelDragOver ? 'rgba(14, 116, 144, 0.14)' : 'var(--bg-base)',
                            border: isBulkExcelDragOver ? '1.5px dashed #06b6d4' : '1.5px dashed var(--border-color)',
                            borderRadius: 8,
                            padding: '24px 16px',
                            marginBottom: 16,
                            textAlign: 'center',
                            cursor: 'pointer',
                            transition: 'all 0.2s ease',
                          }}
                        >
                          <p style={{ fontSize: 32, margin: '0 0 8px' }}>📂</p>
                          <p style={{ color: 'var(--text-primary)', fontWeight: 600, fontSize: 14, margin: 0 }}>
                            Klasörü veya Excel Dosyalarını Buraya Sürükleyip Bırakın (veya Tıklayıp Seçin)
                          </p>
                          <p style={{ color: 'var(--text-secondary)', fontSize: 12, margin: '6px 0 0' }}>
                            İç içe klasörler otomatik taranır • Başlık satırları (S.NO, TARİH, Rapor No vb.) nerede olursa olsun otomatik bulunur
                          </p>
                        </div>
                      </div>
                    )
                  },
                  {
                    key: 'network',
                    label: (
                      <span>
                        <CloudUploadOutlined style={{ marginRight: 6 }} />
                        Doğrudan Ağ / Klasör Yolu Gir (UNC & Sunucu)
                      </span>
                    ),
                    children: (
                      <div style={{ background: 'var(--bg-base)', padding: 16, borderRadius: 8, border: '1px solid var(--border-color)', marginBottom: 16 }}>
                        <div style={{ color: 'var(--text-primary)', fontSize: 13, marginBottom: 8 }}>
                          Ağ paylaşım yolunu (UNC) veya bilgisayardaki tam klasör yolunu girerek iç içe tüm Excel dosyalarını taratabilirsiniz:
                        </div>
                        <Space.Compact style={{ width: '100%', marginBottom: 10 }}>
                          <Input
                            placeholder="Örn: \\192.168.1.50\paylasim\resen_raporlar veya D:\Arsiv\2026_Resen"
                            value={bulkExcelNetworkPath}
                            onChange={(e) => setBulkExcelNetworkPath(e.target.value)}
                            onPressEnter={handleScanNetworkFolder}
                            style={{ background: 'var(--bg-surface)', borderColor: 'var(--border-color)', color: 'var(--text-primary)' }}
                          />
                          <Button
                            type="primary"
                            icon={<SearchOutlined />}
                            onClick={handleScanNetworkFolder}
                            loading={bulkExcelProcessing}
                            style={{ background: '#0e7490', borderColor: '#0e7490' }}
                          >
                            Taramayı Başlat
                          </Button>
                        </Space.Compact>
                        <div style={{ color: 'var(--text-secondary)', fontSize: 12 }}>
                          💡 Sunucunun veya bu bilgisayarın erişebildiği tüm yerel ve paylaşılan ağ klasörleri recursive (iç içe) taranır.
                        </div>
                      </div>
                    )
                  }
                ]}
              />
            </>
          )}

          {/* Sonuç Özeti Kartları */}
          {bulkExcelResults.length > 0 && !bulkExcelProgress.active && (
            <div style={{
              background: 'var(--bg-base)',
              border: '1px solid rgba(6, 182, 212, 0.25)',
              borderRadius: 8,
              padding: '12px 16px',
              marginBottom: 14,
              display: 'flex',
              justifyContent: 'space-between',
              alignItems: 'center',
              flexWrap: 'wrap',
              gap: 10
            }}>
              <div style={{ display: 'flex', alignItems: 'center', gap: 10, flexWrap: 'wrap' }}>
                <span style={{ color: 'var(--text-primary)', fontWeight: 600, fontSize: 14 }}>
                  📊 Aktarım Özeti:
                </span>
                <Tag color="cyan" style={{ fontSize: 12, padding: '2px 8px' }}>
                  📄 {bulkExcelFilesScanned} Dosya Tarandı
                </Tag>
                <Tooltip title="Tüm kayıtları listele">
                  <Tag
                    color="blue"
                    onClick={() => setBulkExcelFilter('all')}
                    style={{
                      fontSize: 12,
                      padding: '2px 8px',
                      cursor: 'pointer',
                      boxShadow: bulkExcelFilter === 'all' ? '0 0 0 2px #3b82f6' : undefined,
                      fontWeight: bulkExcelFilter === 'all' ? 700 : 400,
                    }}
                  >
                    📋 {bulkExcelResults.length} Kayıt Hazır
                  </Tag>
                </Tooltip>
                <Tooltip title="Sadece tespitli kayıtları filtrele">
                  <Tag
                    color="success"
                    onClick={() => setBulkExcelFilter(prev => prev === 'tespitli' ? 'all' : 'tespitli')}
                    style={{
                      fontSize: 12,
                      padding: '2px 8px',
                      cursor: 'pointer',
                      boxShadow: bulkExcelFilter === 'tespitli' ? '0 0 0 2px #22c55e' : undefined,
                      fontWeight: bulkExcelFilter === 'tespitli' ? 700 : 400,
                    }}
                  >
                    🟢 {bulkExcelResults.filter(r => r.tespit_durumu === 'Tespitli').length} Tespitli
                  </Tag>
                </Tooltip>
                <Tooltip title="Sadece tespitsiz kayıtları filtrele">
                  <Tag
                    color="default"
                    onClick={() => setBulkExcelFilter(prev => prev === 'tespitsiz' ? 'all' : 'tespitsiz')}
                    style={{
                      fontSize: 12,
                      padding: '2px 8px',
                      cursor: 'pointer',
                      boxShadow: bulkExcelFilter === 'tespitsiz' ? '0 0 0 2px var(--text-secondary)' : undefined,
                      fontWeight: bulkExcelFilter === 'tespitsiz' ? 700 : 400,
                    }}
                  >
                    ⚪ {bulkExcelResults.filter(r => r.tespit_durumu === 'Tespitsiz').length} Tespitsiz
                  </Tag>
                </Tooltip>
                {bulkExcelDuplicates > 0 && (
                  <>
                    <Tooltip title={bulkExcelFilter === 'mukerrer' ? 'Tüm kayıtları görmek için tıklayın' : 'Sadece mükerrer kayıtları listelemek için tıklayın'}>
                      <Tag
                        color="error"
                        icon={<ExclamationCircleOutlined />}
                        onClick={() => setBulkExcelFilter(prev => prev === 'mukerrer' ? 'all' : 'mukerrer')}
                        style={{
                          fontSize: 12,
                          padding: '2px 8px',
                          fontWeight: 600,
                          cursor: 'pointer',
                          boxShadow: bulkExcelFilter === 'mukerrer' ? '0 0 0 2px #f85149' : undefined,
                        }}
                      >
                        {bulkExcelDuplicates} Mükerrer Kayıt {bulkExcelFilter === 'mukerrer' ? '(Filtreli ✕)' : ''}
                      </Tag>
                    </Tooltip>
                    <Button
                      size="small"
                      danger
                      type="primary"
                      ghost
                      icon={<DeleteOutlined />}
                      onClick={removeAllBulkExcelDuplicates}
                    >
                      Mükerrerleri Sil ({bulkExcelDuplicates})
                    </Button>
                  </>
                )}
              </div>
              <Button
                size="small"
                danger
                type="link"
                icon={<DeleteOutlined />}
                onClick={() => {
                  setBulkExcelResults([])
                  setBulkExcelWarnings([])
                  setBulkExcelFilesScanned(0)
                  setBulkExcelDuplicates(0)
                  setBulkExcelFilter('all')
                }}
              >
                Listeyi Temizle
              </Button>
            </div>
          )}

          {/* Uyarılı / Uyumsuz Dosya Varsa Bilgilendirme */}
          {bulkExcelWarnings.length > 0 && !bulkExcelProgress.active && (
            <div style={{
              background: 'rgba(250, 173, 20, 0.08)',
              border: '1px solid rgba(250, 173, 20, 0.25)',
              borderRadius: 6,
              padding: '10px 14px',
              marginBottom: 14,
              fontSize: 12
            }}>
              <div style={{ color: '#faad14', fontWeight: 600, marginBottom: 4 }}>
                ⚠️ Bazı dosyalarda başlık satırı bulunamadı veya atlandı ({bulkExcelWarnings.length}):
              </div>
              <details>
                <summary style={{ color: 'var(--text-secondary)', cursor: 'pointer' }}>Atlanan / uyarı veren dosyaları göster</summary>
                <ul style={{ margin: '6px 0 0', paddingLeft: 20, color: 'var(--text-primary)', maxHeight: 120, overflowY: 'auto' }}>
                  {bulkExcelWarnings.map((w, idx) => (
                    <li key={idx}>{w}</li>
                  ))}
                </ul>
              </details>
            </div>
          )}

          {/* Önizleme Tablosu */}
          {bulkExcelResults.length > 0 && !bulkExcelProgress.active && (() => {
            const displayedRows = bulkExcelResults.filter(r => {
              if (bulkExcelFilter === 'mukerrer') return !!r._mukerrer
              if (bulkExcelFilter === 'tespitli') return r.tespit_durumu === 'Tespitli'
              if (bulkExcelFilter === 'tespitsiz') return r.tespit_durumu === 'Tespitsiz'
              return true
            })
            return (
            <div style={{ marginTop: 8 }}>
              <div style={{ color: 'var(--text-secondary)', fontSize: 12, marginBottom: 8, display: 'flex', justifyContent: 'space-between', flexWrap: 'wrap', gap: 8 }}>
                <span>
                  {bulkExcelFilter === 'mukerrer'
                    ? `⚠️ Sadece Mükerrer Kayıtlar Gösteriliyor (${displayedRows.length} / ${bulkExcelResults.length} kayıt)`
                    : bulkExcelFilter === 'tespitli'
                      ? `🟢 Sadece Tespitli Kayıtlar Gösteriliyor (${displayedRows.length} / ${bulkExcelResults.length} kayıt)`
                      : bulkExcelFilter === 'tespitsiz'
                        ? `⚪ Sadece Tespitsiz Kayıtlar Gösteriliyor (${displayedRows.length} / ${bulkExcelResults.length} kayıt)`
                        : `Çözümlenen Kayıtların Önizlemesi (${bulkExcelResults.length} kayıt)`}
                  {bulkExcelFilter !== 'all' && (
                    <Button
                      type="link"
                      size="small"
                      onClick={() => setBulkExcelFilter('all')}
                      style={{ fontSize: 12, padding: '0 6px' }}
                    >
                      Tümünü Göster
                    </Button>
                  )}
                  {bulkExcelDuplicates > 0 && bulkExcelFilter === 'all' && (
                    <span style={{ color: '#f85149', fontWeight: 600, marginLeft: 8 }}>
                      • Mükerrer kayıtları filtrelemek için yukarıdaki "{bulkExcelDuplicates} Mükerrer Kayıt" etiketine tıklayabilirsiniz.
                    </span>
                  )}
                </span>
                <span>Toplam {bulkExcelResults.length} kayıt aktarılmayı bekliyor</span>
              </div>
              <Table
                dataSource={displayedRows}
                rowKey={(r) => `${r._kaynak}_${r._satir}_${r.id}`}
                size="small"
                scroll={{ x: 1180, y: 340 }}
                pagination={{ pageSize: 10, size: 'small', showTotal: (t) => `Toplam ${t} kayıt` }}
                onRow={(r: any) => ({
                  style: r._mukerrer
                    ? {
                        background: 'rgba(248, 81, 73, 0.16)',
                        boxShadow: 'inset 3px 0 0 #f85149',
                      }
                    : undefined,
                })}
                columns={[
                  {
                    title: 'Kaynak Dosya / Durum',
                    dataIndex: '_kaynak',
                    width: 170,
                    render: (text, r: any) => (
                      <div style={{ fontSize: 11 }}>
                        <span style={{ color: r._mukerrer ? '#ff7b72' : 'var(--text-secondary)', fontWeight: r._mukerrer ? 600 : 400 }} title={`${text} (Satır: ${r._satir})`}>
                          {text} <br/><span style={{ color: r._mukerrer ? '#ff7b72cc' : 'var(--text-tertiary)' }}>Satır: {r._satir}</span>
                        </span>
                        {r._mukerrer && (
                          <div style={{ marginTop: 3 }}>
                            <Tooltip title={r._mukerrer_neden || 'Sistemde zaten kayıtlı'}>
                              <Tag color="error" icon={<ExclamationCircleOutlined />} style={{ fontSize: 9.5, lineHeight: '15px', padding: '0 5px', margin: 0 }}>
                                MÜKERRER
                              </Tag>
                            </Tooltip>
                          </div>
                        )}
                      </div>
                    )
                  },
                  {
                    title: 'Rapor No',
                    dataIndex: 'rapor_no',
                    width: 125,
                    render: (t, r: any) => (
                      <Tooltip title={r._mukerrer ? r._mukerrer_neden : undefined}>
                        <span style={{ fontFamily: 'monospace', color: r._mukerrer ? '#ff7b72' : '#58a6ff', fontSize: 11, fontWeight: 600 }}>
                          {t}
                        </span>
                      </Tooltip>
                    )
                  },
                  {
                    title: 'Tarih',
                    dataIndex: 'rapor_tarihi',
                    width: 95,
                    render: (t, r: any) => <span style={{ fontSize: 11, color: r._mukerrer ? '#ff7b72' : 'var(--text-secondary)' }}>{t}</span>
                  },
                  {
                    title: 'Platform',
                    dataIndex: 'platform',
                    width: 100,
                    render: (t, r: any) => <Tag color={r._mukerrer ? 'error' : undefined} style={{ fontSize: 10 }}>{t}</Tag>
                  },
                  {
                    title: 'Kullanıcı Adı',
                    dataIndex: 'kullanici',
                    width: 140,
                    render: (t, r: any) => (
                      <span style={{ fontFamily: 'monospace', fontSize: 11, color: r._mukerrer ? '#ff7b72' : 'var(--text-primary)', display: 'inline-block', maxWidth: 130, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }} title={t}>
                        {t}
                      </span>
                    )
                  },
                  {
                    title: 'Şüpheli',
                    dataIndex: 'supheli',
                    width: 130,
                    render: (t, r: any) => (
                      <div style={{ fontSize: 11 }}>
                        <div style={{ color: r._mukerrer ? '#ff7b72' : (t !== '—' ? 'var(--text-primary)' : 'var(--text-tertiary)'), fontWeight: t !== '—' ? 500 : 400 }}>{t}</div>
                        {r.tc_kimlik && <div style={{ color: r._mukerrer ? '#ff7b72cc' : 'var(--text-secondary)', fontFamily: 'monospace', fontSize: 10 }}>TC: {r.tc_kimlik}</div>}
                      </div>
                    )
                  },
                  {
                    title: 'Suç Konusu',
                    dataIndex: 'suc_konusu',
                    width: 150,
                    render: (t, r: any) => (
                      <span style={{ fontSize: 11, color: r._mukerrer ? '#ff7b72' : 'var(--text-primary)', display: 'inline-block', maxWidth: 140, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }} title={t}>
                        {t}
                      </span>
                    )
                  },
                  {
                    title: 'Tespit',
                    dataIndex: 'tespit_durumu',
                    width: 90,
                    render: (t) => (
                      <Tag color={t === 'Tespitli' ? 'green' : 'default'} style={{ fontSize: 10 }}>
                        {t}
                      </Tag>
                    )
                  },
                  {
                    title: 'Gönderilen Birim',
                    dataIndex: 'gonderilen_birim',
                    width: 130,
                    render: (t, r: any) => {
                      const val = cleanGonderilenBirim(t)
                      return (
                        <span style={{ fontSize: 11, color: r._mukerrer ? '#ff7b72cc' : 'var(--text-secondary)', display: 'inline-block', maxWidth: 120, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }} title={val}>
                          {val}
                        </span>
                      )
                    }
                  },
                  {
                    title: 'Personel',
                    dataIndex: 'personel',
                    width: 110,
                    render: (t, r: any) => <span style={{ fontSize: 11, color: r._mukerrer ? '#ff7b72cc' : 'var(--text-secondary)' }}>{t}</span>
                  },
                  {
                    title: 'Sil',
                    key: 'remove',
                    width: 50,
                    fixed: 'right',
                    align: 'center',
                    render: (_: any, r: any) => (
                      <Tooltip title={r._mukerrer ? 'Mükerrer kaydı listeden sil' : 'Kaydı listeden sil'}>
                        <Button
                          size="small"
                          type="text"
                          danger
                          icon={<DeleteOutlined />}
                          onClick={() => removeBulkExcelRow(r.id)}
                        />
                      </Tooltip>
                    )
                  }
                ]}
              />
            </div>
            )
          })()}
        </div>
      </Modal>

      {/* ===== Çok Sayfalı PDF / Evrak Önizleme Modalı ===== */}
      <Modal
        open={pdfPreviewState.open}
        onCancel={() => setPdfPreviewState(prev => ({ ...prev, open: false }))}
        width={960}
        zIndex={1200}
        style={{ top: 20 }}
        title={
          <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', paddingRight: 28 }}>
            <div style={{ display: 'flex', alignItems: 'center', gap: 10 }}>
              <FilePdfOutlined style={{ color: '#f85149', fontSize: 18 }} />
              <span style={{ color: 'var(--text-primary)', fontWeight: 700, fontSize: 14 }}>
                {pdfPreviewState.title || 'Evrak Önizleme'}
              </span>
            </div>
            {(previewObjectUrl || pdfPreviewState.pdfUrl) && (
              <Button
                size="small"
                type="primary"
                ghost
                icon={<ExportOutlined />}
                onClick={() => window.open(previewObjectUrl || pdfPreviewState.pdfUrl, '_blank')}
              >
                Yeni Sekmede Aç / İndir
              </Button>
            )}
          </div>
        }
        footer={
          <Button onClick={() => setPdfPreviewState(prev => ({ ...prev, open: false }))}>
            Kapat
          </Button>
        }
      >
        {(previewObjectUrl || pdfPreviewState.pdfUrl) ? (
          <div style={{ height: '78vh', background: 'var(--bg-base)', borderRadius: 8, overflow: 'hidden', border: '1px solid var(--border-color)' }}>
            <iframe
              src={previewObjectUrl || pdfPreviewState.pdfUrl}
              title="PDF Önizleme"
              style={{ width: '100%', height: '100%', border: 'none' }}
            />
          </div>
        ) : pdfPreviewState.legacyPreview ? (
          <div style={{ maxHeight: '78vh', overflowY: 'auto', background: 'var(--bg-base)', padding: 16, borderRadius: 8, border: '1px solid var(--border-color)', textAlign: 'center' }}>
            <Image.PreviewGroup>
              {(Array.isArray(pdfPreviewState.legacyPreview)
                ? pdfPreviewState.legacyPreview
                : [pdfPreviewState.legacyPreview]
              ).map((src, idx) => (
                <div key={idx} style={{ marginBottom: 16 }}>
                  <div style={{ color: 'var(--text-secondary)', fontSize: 12, marginBottom: 6 }}>Sayfa {idx + 1}</div>
                  <Image
                    src={src}
                    style={{ maxWidth: '100%', borderRadius: 6, border: '1px solid var(--border-color)' }}
                  />
                </div>
              ))}
            </Image.PreviewGroup>
          </div>
        ) : (
          <div style={{ padding: 32, textAlign: 'center', color: 'var(--text-secondary)' }}>
            Önizlenecek PDF bulunamadı.
          </div>
        )}
      </Modal>

      {/* ===== Kayıt Detayı ve İşlem Geçmişi (Tarihçe) Modalı ===== */}
      <Modal
        title={<span><FileTextOutlined style={{ marginRight: 8 }} /> Kayıt Detayı - {detailRecord?.rapor_no}</span>}
        open={!!detailRecord}
        onCancel={() => setDetailRecord(null)}
        footer={[<Button key="kapat" onClick={() => setDetailRecord(null)}>Kapat</Button>]}
        width={560}
      >
        {detailRecord && (
          <div>
            <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 8, marginBottom: 16 }}>
              {[
                { label: 'Rapor No', value: detailRecord.rapor_no },
                { label: 'Rapor Tarihi', value: detailRecord.rapor_tarihi },
                { label: 'Platform', value: detailRecord.platform },
                { label: 'Kullanıcı/Hesap', value: detailRecord.kullanici },
                { label: 'Ad Soyad', value: detailRecord.supheli },
                { label: 'TC Kimlik', value: detailRecord.tc_kimlik },
                { label: 'URL', value: detailRecord.url },
                { label: 'İl/İlçe (Adres)', value: detailRecord.adres },
                { label: 'Suç Konusu', value: detailRecord.suc_konusu },
                { label: 'Gönderen Birim', value: detailRecord.gonderilen_birim },
                { label: 'Zimmetli Personel', value: detailRecord.personel },
                { label: 'Adli Akıbet', value: detailRecord.adli_akibet },
                { label: 'İPC Durumu', value: detailRecord.ipc_durumu },
                { label: 'İPC Tutarı', value: detailRecord.ipc_tutari },
                { label: 'Ele Geçen Malzeme', value: detailRecord.ele_gecen_malzeme },
                { label: 'Tespit Durumu', value: detailRecord.tespit_durumu },
                { label: 'Şahıs Sayısı', value: detailRecord.sahis_sayisi },
                { label: 'EBYS No', value: detailRecord.ebys_no },
              ].map(item => (
                <div key={item.label} style={{ background: 'var(--bg-base)', borderRadius: 6, padding: '8px 12px', border: '1px solid var(--border-subtle)', overflow: 'hidden' }}>
                  <div style={{ color: 'var(--text-tertiary)', fontSize: 10, marginBottom: 2 }}>{item.label}</div>
                  <Tooltip title={item.value || '-'} placement="topLeft">
                    <div style={{ color: 'var(--text-primary)', fontSize: 12, fontWeight: 500, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>
                      {item.value || '-'}
                    </div>
                  </Tooltip>
                </div>
              ))}
            </div>
            {detailRecord.aciklama && detailRecord.aciklama !== '-' && (
              <div style={{ background: 'var(--bg-base)', borderRadius: 6, padding: '8px 12px', border: '1px solid var(--border-subtle)', marginBottom: 16 }}>
                <div style={{ color: 'var(--text-tertiary)', fontSize: 10, marginBottom: 2 }}>Açıklama</div>
                <div style={{ color: 'var(--text-primary)', fontSize: 12 }}>{detailRecord.aciklama}</div>
              </div>
            )}
            <Divider style={{ borderColor: 'var(--border-subtle)', margin: '14px 0 16px 0' }}>
              <span style={{ fontWeight: 600, fontSize: 13, color: 'var(--text-primary)' }}>
                📋 İşlem Geçmişi ({getRecordLogList(detailRecord, user?.full_name).length})
              </span>
            </Divider>
            <Timeline items={getRecordLogList(detailRecord, user?.full_name).map((l: any, idx: number) => {
              let color = 'blue';
              if (l.islem?.includes('silindi')) color = 'red';
              else if (l.islem?.includes('gonderildi') || l.islem?.includes('tamamlandi') || l.islem?.includes('Akıbet')) color = 'green';
              else if (l.islem?.includes('devredildi') || l.islem?.includes('yeniden')) color = 'orange';
              else if (l.islem?.includes('zimmet')) color = 'blue';
              else if (l.islem?.includes('yüklendi') || l.islem?.includes('kaydedildi') || l.islem?.includes('İçe Aktarma')) color = 'cyan';
              else if (l.islem?.includes('EBYS')) color = 'purple';
              return {
                key: idx,
                color,
                children: (
                  <div style={{ marginBottom: 6 }}>
                    <div style={{ color: 'var(--text-primary)', fontSize: 12, fontWeight: 600, lineHeight: 1.4 }}>
                      {l.islem}
                    </div>
                    <div style={{ color: 'var(--text-tertiary)', fontSize: 11, marginTop: 2, display: 'flex', alignItems: 'center', gap: 12 }}>
                      <span>🕒 {l.zaman}</span>
                      <span>👤 {l.personel || '—'}</span>
                    </div>
                  </div>
                ),
              };
            })} />
            {getRecordLogList(detailRecord, user?.full_name).length === 0 && (
              <div style={{ color: 'var(--text-secondary)', fontSize: 12, textAlign: 'center', margin: '20px 0' }}>İşlem geçmişi bulunmuyor.</div>
            )}
          </div>
        )}
      </Modal>
    </div>
  )
}
