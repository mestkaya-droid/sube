import React, { useState, useEffect, useRef, useCallback } from 'react'
import axios from 'axios'
import dayjs from 'dayjs'
import {
  Table, Button, Input, Select, Tag, Space, Tooltip,
  Upload, Modal, message, notification, Progress, Alert, Spin, Form, Divider, Popconfirm, Checkbox, Radio, DatePicker, Timeline,
  Tabs, Switch, Image
} from 'antd'
import {
  SearchOutlined, PlusOutlined, UploadOutlined,
  FilterOutlined, ExportOutlined, EditOutlined,
  EyeOutlined, CheckCircleOutlined, WarningOutlined,
  FileTextOutlined, FilePdfOutlined, DeleteOutlined, PartitionOutlined,
  UserAddOutlined, UpOutlined, DownOutlined,
  FolderOpenOutlined, CloudUploadOutlined,
  TableOutlined, AppstoreOutlined, CalendarOutlined, ClearOutlined, CheckOutlined,
  ThunderboltOutlined
} from '@ant-design/icons'
import { useNavigate } from 'react-router-dom'
import { parsePdfText } from '../../utils/pdfParser'
import { parseResenReportFile, parseResenReportText, uploadCompressedPdf, ParsedResenReport } from '../../utils/resenReportParser'
import { resolveGonderilenBirim } from '../../utils/birimResolver'
import { getDetailedDropResult } from '../../utils/fileDropHelper'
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
    islem: record._kaynak ? `Evrak sisteme yüklendi (${record._kaynak})` : 'İstihbarat Notu / Rapor sisteme yüklendi',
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

export default function ONLIstihbaratList() {
  const { crimeTypes } = useCrimeTypes()
  const navigate = useNavigate()
  const user = useAuthStore(s => s.user)
  const { users } = useUsersStore()
  const onlPersonel = users.filter(u => (u.bureau === 'ONL' || u.bureau === 'onl') && u.active)
  const [search, setSearch] = useState('')
  const [sucFilter, setSucFilter] = useState<string | undefined>()
  const [olayDurumuFilter, setOlayDurumuFilter] = useState<string | undefined>()
  const [personelFilter, setPersonelFilter] = useState<string | undefined>()
  const [period, setPeriod] = useState('tumu')
  const [dateFilterType, setDateFilterType] = useState<'evrak' | 'yukleme'>('evrak')
  const [customRange, setCustomRange] = useState<any>(null)
  const [data, setData] = useState<any[]>([])
  const [totalCount, setTotalCount] = useState<number>(0)
  const [tespitliCount, setTespitliCount] = useState<number>(0)
  const [tespitsizCount, setTespitsizCount] = useState<number>(0)
  const [loading, setLoading] = useState<boolean>(true)
  const [debouncedSearch, setDebouncedSearch] = useState('')
  const [sortField, setSortField] = useState<string>('ord')
  const [sortOrder, setSortOrder] = useState<string>('asc')

  const [isAutoDistributeOpen, setIsAutoDistributeOpen] = useState(false)
  const [autoDistributeForm] = Form.useForm()
  const [autoDistributeMode, setAutoDistributeMode] = useState<'manuel' | 'otomatik'>(() => {
    return (localStorage.getItem('onl_istihbarat_auto_distribute_mode') as 'manuel' | 'otomatik') || 'manuel'
  })
  const [autoDistributePool, setAutoDistributePool] = useState<string[]>(() => {
    try {
      return JSON.parse(localStorage.getItem('onl_istihbarat_auto_distribute_pool') || '[]')
    } catch {
      return []
    }
  })
  const [autoDistributeDateRange, setAutoDistributeDateRange] = useState<any[] | null>(() => {
    try {
      const saved = localStorage.getItem('onl_istihbarat_auto_distribute_date_range')
      if (saved) {
        const parsed = JSON.parse(saved)
        return [dayjs(parsed[0]), dayjs(parsed[1])]
      }
      return [dayjs().subtract(7, 'day'), dayjs()]
    } catch { return [dayjs().subtract(7, 'day'), dayjs()] }
  })

  const isSavingRef = useRef(false)
  const [selectedRowKeys, setSelectedRowKeys] = useState<React.Key[]>([])
  const [pageSize, setPageSize] = useState<number | 'all'>(() => {
    try {
      const saved = localStorage.getItem('onl_istihbarat_page_size')
      if (saved === 'all') return 'all'
      const num = Number(saved)
      return num > 0 ? num : 15
    } catch {
      return 15
    }
  })
  const [currentPage, setCurrentPage] = useState<number>(1)

  // Arama girdisini debounce et
  useEffect(() => {
    const t = setTimeout(() => {
      setDebouncedSearch(search)
      setCurrentPage(1)
    }, 250)
    return () => clearTimeout(t)
  }, [search])

  useEffect(() => {
    setCurrentPage(1)
  }, [sucFilter, olayDurumuFilter, personelFilter, period, dateFilterType, customRange])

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
      f: f.length > 0 ? JSON.stringify(f) : undefined,
      dateCol: period !== 'tumu' ? dateCol : undefined,
      from,
      to,
      sort: sortField || 'ord',
      order: sortOrder || 'asc',
    }
  }, [debouncedSearch, sucFilter, olayDurumuFilter, personelFilter, period, dateFilterType, customRange, sortField, sortOrder])

  const lastEtagRef = useRef<string | null>(null)
  const inFlightRef = useRef<boolean>(false)

  const fetchPageData = useCallback(async (opts?: { force?: boolean }) => {
    if (isSavingRef.current) return
    if (inFlightRef.current && !opts?.force) return
    inFlightRef.current = true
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
      const res = await axios.get('/api/query/onl_istihbarat_data', {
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
      inFlightRef.current = false
      setLoading(false)
    }
  }, [buildQueryParams, currentPage, pageSize])

  useEffect(() => {
    setLoading(true)
    fetchPageData({ force: true })
    // Resen Çalışmalar <-> İstihbarat Notları eşleşmesini arka planda güvenceye al
    axios.post('/api/onl/sync-resen-links')
      .then(res => {
        if (res.data?.updatedIstCount > 0) {
          fetchPageData({ force: true })
        }
      })
      .catch(() => {})
  }, [fetchPageData])

  useEffect(() => {
    const interval = setInterval(() => {
      fetchPageData()
    }, 5000)
    return () => clearInterval(interval)
  }, [fetchPageData])

  useEffect(() => {
    const handleRefresh = () => fetchPageData({ force: true })
    window.addEventListener('onl_istihbarat_updated', handleRefresh)
    return () => window.removeEventListener('onl_istihbarat_updated', handleRefresh)
  }, [fetchPageData])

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

  const handleStartResenFromIstihbarat = (r: any) => {
    const linkedResen = getLinkedResenRaporNo(r)
    if (linkedResen) {
      message.loading({ content: `Resen Çalışma (${linkedResen}) açılıyor...`, key: 'resen_open', duration: 1.5 })
      navigate(`/onl/resen?openRapor=${encodeURIComponent(linkedResen)}`)
      return
    }
    if (r?.resen_aktarildi) {
      message.loading({ content: 'İlişkili Resen Çalışma listesi açılıyor...', key: 'resen_open', duration: 1 })
      navigate('/onl/resen')
      return
    }
    setEditingRecord('onl_resen_from_istihbarat', r)
    message.loading({ content: 'Resen Çalışma formu açılıyor...', key: 'resen_start', duration: 1 })
    navigate('/onl/resen/new')
  }

  const handlePageSizeChange = (val: number | 'all') => {
    setPageSize(val)
    setCurrentPage(1)
    try {
      localStorage.setItem('onl_istihbarat_page_size', String(val))
    } catch {}
  }

  const isAdminOrChief = user?.roles?.some((r: any) => ['admin', 'chief', 'buro_amiri'].includes(r.name)) || false;

  const handleDelete = async (id: any) => {
    isSavingRef.current = true;
    const deletedRecord = data.find((d: any) => (d.id ?? d.key) === id);
    try {
      await axios.delete(`/api/collection/onl_istihbarat_data/${id}`, { data: { kullanici: user?.full_name } });
      if (deletedRecord) {
        if (deletedRecord._pdf_url && String(deletedRecord._pdf_url).startsWith('/api/onl/pdf/')) {
          axios.delete(deletedRecord._pdf_url).catch(() => {});
        }
        if (deletedRecord.kontrol_id) {
          await axios.post('/api/kontrol/delete-by-ids', { ids: [deletedRecord.kontrol_id] }).catch(() => {});
          window.dispatchEvent(new Event('onl_kontrol_updated'));
        }

        await axios.post('/api/logs/append', {
          id: String(Math.random()),
          tarih: dayjs().format('DD.MM.YYYY HH:mm:ss'),
          kullanici: user?.full_name || 'Bilinmeyen',
          modul: 'Gelen İstihbarat Notları',
          islem: 'Silme',
          detay: `Tarih: ${deletedRecord.rapor_tarihi || '-'}, Şüpheli: ${deletedRecord.supheli || '-'}, Konu: ${deletedRecord.suc_konusu || '-'}`
        }).catch(() => {});
      }
      setSelectedRowKeys(prev => prev.filter(k => k !== id));
      message.success('Kayıt silindi (Bağlantılı kontroller dahil).');
      fetchPageData({ force: true });
    } catch (e: any) {
      message.error('Silinemedi: ' + (e.response?.data?.error || e.message));
    } finally {
      setTimeout(() => { isSavingRef.current = false; }, 500);
    }
  };

  const handleBulkDelete = async (targetKeys: React.Key[]) => {
    if (!targetKeys || targetKeys.length === 0) return;
    isSavingRef.current = true;
    try {
      const res = await axios.post('/api/collection/onl_istihbarat_data/bulk-delete', {
        ids: targetKeys,
        returning: ['_pdf_url', 'kontrol_id'],
        kullanici: user?.full_name,
      });

      const infoList: Array<{ id: any; _pdf_url?: string; kontrol_id?: string }> = res.data?.info || [];
      const kontrolIdsToDelete = new Set(infoList.map(x => x.kontrol_id).filter(Boolean));

      for (const it of infoList) {
        if (it._pdf_url && String(it._pdf_url).startsWith('/api/onl/pdf/')) {
          axios.delete(it._pdf_url).catch(() => {});
        }
      }

      if (kontrolIdsToDelete.size > 0) {
        await axios.post('/api/kontrol/delete-by-ids', { ids: Array.from(kontrolIdsToDelete) }).catch(() => {});
        window.dispatchEvent(new Event('onl_kontrol_updated'));
      }

      await axios.post('/api/logs/append', {
        id: String(Math.random()),
        tarih: dayjs().format('DD.MM.YYYY HH:mm:ss'),
        kullanici: user?.full_name || 'Bilinmeyen',
        modul: 'Gelen İstihbarat Notları',
        islem: 'Toplu Silme',
        detay: `${targetKeys.length} adet Gelen İstihbarat Notu kaydı toplu olarak silindi.`
      }).catch(() => {});

      setSelectedRowKeys([]);
      message.success(`${targetKeys.length} kayıt başarıyla silindi (Bağlantılı kontroller dahil).`);
      fetchPageData({ force: true });
    } catch (e: any) {
      message.error('Toplu silme başarısız: ' + (e.response?.data?.error || e.message));
    } finally {
      setTimeout(() => { isSavingRef.current = false; }, 500);
    }
  };

  const [detailRecord, setDetailRecord] = useState<any>(null)
  const [zimmetRecord, setZimmetRecord] = useState<any>(null)
  const [zimmetForm] = Form.useForm()

  // Eğer açılan detay kaydında işlem geçmişi (log) henüz yoksa veya eski sistem etiketi kalmışsa, veritabanına mühürle
  useEffect(() => {
    if (detailRecord) {
      const currentUserName = user?.full_name || 'Bilinmeyen';
      const synLogs = getRecordLogList(detailRecord, currentUserName);
      const hasOldSystemLabel = Array.isArray(detailRecord.log) && detailRecord.log.some((l: any) => l.personel === 'Sistem / İçe Aktarma' || l.personel === 'Sistem');
      const isLogEmpty = !detailRecord.log || detailRecord.log.length === 0;

      if (isLogEmpty || hasOldSystemLabel) {
        const yukleyenKisi = detailRecord.ekleyen || currentUserName;
        axios.put(`/api/collection/onl_istihbarat_data/${detailRecord.id}`, {
          data: { log: synLogs, ekleyen: yukleyenKisi },
          kullanici: currentUserName
        }).then(() => {
          setDetailRecord((prev: any) => (prev && prev.id === detailRecord.id ? { ...prev, log: synLogs, ekleyen: yukleyenKisi } : prev));
          setData((prevData: any[]) => prevData.map((d: any) => (d.id === detailRecord.id ? { ...d, log: synLogs, ekleyen: yukleyenKisi } : d)));
        }).catch(() => {});
      }
    }
  }, [detailRecord?.id, user?.full_name]);

  // Excel Export State
  const AVAILABLE_EXPORT_COLUMNS = [
    { key: 'rapor_no', label: 'Rapor No', selected: true },
    { key: 'rapor_tarihi', label: 'Evrak Tarihi', selected: true },
    { key: 'yukleme_tarihi', label: 'Evrak Yükleme Tarihi', selected: true },
    { key: 'platform', label: 'Platform', selected: true },
    { key: 'kullanici', label: 'Kullanıcı', selected: true },
    { key: 'url', label: 'URL', selected: true },
    { key: 'suc_konusu', label: 'Suç Konusu', selected: true },
    { key: 'supheli', label: 'Adı Soyadı', selected: true },
    { key: 'tc_kimlik', label: 'TC Kimlik No', selected: true },
    { key: 'ebys_no', label: 'EBYS No', selected: true },
    { key: 'adli_akibet', label: 'Adli Akıbet', selected: true },
    { key: 'gonderilen_birim', label: 'Gönderildiği Birim', selected: true },
    { key: 'personel', label: 'Personel', selected: true },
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

  const handleZimmet = async (values: any) => {
    try {
      const now = dayjs().format('DD.MM.YYYY HH:mm');
      const who = user?.full_name || 'Bilinmeyen';
      const eskiPersonel = zimmetRecord?.personel;
      const yeniPersonel = values.personel;
      const isReassign = eskiPersonel && eskiPersonel !== '—' && eskiPersonel !== yeniPersonel;
      const islemText = isReassign
        ? `Personel devredildi / yeniden zimmetlendi: ${eskiPersonel} ➔ ${yeniPersonel}`
        : `Personele zimmetlendi: ${yeniPersonel}`;

      const currentLogs = getRecordLogList(zimmetRecord, who);
      const updatedLog = [
        ...currentLogs,
        { zaman: now, islem: islemText, personel: who }
      ];

      await axios.put(`/api/collection/onl_istihbarat_data/${zimmetRecord.id}`, {
        data: { 
          personel: values.personel,
          log: updatedLog
        },
        kullanici: who,
      });
      message.success('Personel ataması başarılı.');
      if (detailRecord && detailRecord.id === zimmetRecord.id) {
        setDetailRecord({ ...detailRecord, personel: values.personel, log: updatedLog });
      }
      setZimmetRecord(null);
      fetchPageData({ force: true });
    } catch (err: any) {
      message.error('Atama başarısız: ' + (err?.response?.data?.error || err.message));
    }
  };

  const proceedWithZimmet = async (record: any) => {
    if (autoDistributeMode === 'otomatik') {
      const secili = autoDistributePool;
      if (!secili || secili.length === 0) {
        message.warning('Otomatik dağıtım havuzunda personel yok. Lütfen ayarlardan personel seçin.');
        return;
      }
      let loadMap: Record<string, number> = {};
      try {
        const groupRes = await axios.get('/api/query/onl_istihbarat_data/group?field=personel');
        if (groupRes.data) loadMap = groupRes.data;
      } catch {}

      let minLoad = Infinity;
      let bestPerson = secili[0];
      secili.forEach((p: string) => {
        const count = Number(loadMap[p]) || 0;
        if (count < minLoad) {
          minLoad = count;
          bestPerson = p;
        }
      });
      
      const eskiPersonel = record.personel;
      const isReassign = eskiPersonel && eskiPersonel !== '—' && eskiPersonel !== bestPerson;
      const now = dayjs().format('DD.MM.YYYY HH:mm');
      const who = user?.full_name || 'Bilinmeyen';
      const islemText = isReassign
        ? `Otomatik dağıtım: Personel devredildi (${eskiPersonel} ➔ ${bestPerson})`
        : `Otomatik dağıtım: Personele zimmetlendi (${bestPerson})`;

      const currentLogs = getRecordLogList(record, who);
      const updatedLog = [
        ...currentLogs,
        { zaman: now, islem: islemText, personel: who }
      ];

      try {
        await axios.put(`/api/collection/onl_istihbarat_data/${record.id}`, {
          data: { 
            personel: bestPerson,
            log: updatedLog
          },
          kullanici: who,
        });
        message.success(isReassign ? `Kayıt otomatik olarak ${bestPerson} adına yeniden zimmetlendi.` : `Kayıt otomatik olarak ${bestPerson} adına zimmetlendi.`);
        if (detailRecord && detailRecord.id === record.id) {
          setDetailRecord({ ...detailRecord, personel: bestPerson, log: updatedLog });
        }
        fetchPageData({ force: true });
      } catch (err: any) {
        message.error('Zimmetleme başarısız: ' + (err?.response?.data?.error || err.message));
      }
    } else {
      setZimmetRecord(record);
      zimmetForm.resetFields();
    }
  };

  const handleSaveAutoDistributeSettings = (values: any) => {
    const { dagitimModu, seciliPersoneller, dateRange } = values
    setAutoDistributePool(seciliPersoneller || [])
    setAutoDistributeMode(dagitimModu)
    setAutoDistributeDateRange(dateRange || null)
    
    localStorage.setItem('onl_istihbarat_auto_distribute_pool', JSON.stringify(seciliPersoneller || []))
    localStorage.setItem('onl_istihbarat_auto_distribute_mode', dagitimModu)
    if (dateRange && dateRange[0] && dateRange[1]) {
      localStorage.setItem('onl_istihbarat_auto_distribute_date_range', JSON.stringify([dateRange[0].toISOString(), dateRange[1].toISOString()]))
    } else {
      localStorage.removeItem('onl_istihbarat_auto_distribute_date_range')
    }

    message.success('Otomatik dağıtım havuzu ayarları kaydedildi.')
    setIsAutoDistributeOpen(false)
  }

  // PDF Modal state
  const [pdfModal, setPdfModal] = useState(false)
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

  const extractMetadataFromNames = (fileName: string, folderName?: string) => {
    let ad_soyad = ''
    let kullanici = ''
    let platform = ''
    let url = ''

    const cleanFolder = String(folderName || '').replace(/^\(\d+\)\s*/, '').trim()
    const cleanFile = String(fileName || '').replace(/\.(pdf|docx|udf)$/i, '').trim()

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

  const handleDropPdfFoldersOrFiles = async (e: React.DragEvent<HTMLElement>) => {
    e.preventDefault()
    e.stopPropagation()
    setIsPdfDragOver(false)
    if (processingFiles) return

    const dropResult = await getDetailedDropResult(e)
    const { rootStatuses } = dropResult

    if (rootStatuses.length === 0) {
      message.warning('Sürüklenen öğeler okunamadı.')
      return
    }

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
          missingFolderNames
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

  const processBatchFiles = async (files: File[]) => {
    if (!files || files.length === 0) return

    const hasRelativePaths = files.some(f => !!(f as any).webkitRelativePath && String((f as any).webkitRelativePath).split('/').length >= 3)

    if (hasRelativePaths) {
      const folderMap = new Map<string, { pdfs: File[]; docxs: File[]; others: string[] }>()
      for (const f of files) {
        const rel = String((f as any).webkitRelativePath || '')
        const parts = rel.split('/').filter(Boolean)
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
              rawText: `⚠️ Bu klasörün içinde PDF veya Word (.docx) raporu bulunamadı.\nKlasör Adı: ${task.folderName}\nKlasördeki Dosyalar: ${task.seenFiles.length > 0 ? task.seenFiles.join(', ') : 'Boş klasör veya erişilemeyen dosya yolu'}`,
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

    notification.success({
      message: 'PDF Aktarımı Tamamlandı',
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
    let firstErrorDetail = ''

    const ALL_CHECK_FIELDS = [
      { key: 'rapor_no', label: 'Rapor No' },
      { key: 'rapor_tarihi', label: 'Rapor Tarihi' },
      { key: 'platform', label: 'Platform' },
      { key: 'kullanici', label: 'Kullanıcı / Hesap' },
      { key: 'url', label: 'URL / Site' },
      { key: 'suc_konusu', label: 'Suç Konusu' },
      { key: 'ad_soyad', label: 'Ad Soyad' },
      { key: 'tc_kimlik', label: 'TC Kimlik No' },
      { key: 'adres', label: 'İl / İlçe (Adres)' },
      { key: 'gonderilen_birim', label: 'Gönderilen Birim' },
    ]

    for (let i = 0; i < parsedResults.length; i++) {
      const r = parsedResults[i].form
      for (const field of ALL_CHECK_FIELDS) {
        if (isFieldRequiredForRecord(r, field.key) && (!r[field.key] || String(r[field.key]).trim() === '')) {
          hasError = true
          if (!firstErrorDetail) {
            firstErrorDetail = `Satır ${i + 1} (${parsedResults[i].file}): "${field.label}" alanı eksik.`
          }
        }
      }
    }

    if (hasError) {
      setShowValidationErrors(true)
      message.error(firstErrorDetail || 'Lütfen kırmızı ile işaretlenmiş tüm zorunlu alanları doldurun!')
      return
    }

    // 2. Mükerrer kayıt uyarısı ve Tarih Aralığı Kontrolü
    const duplicateWarnings: string[] = []
    const previousAssignments: { [formIndex: number]: { personel: string, kural: string } } = {}
    
    parsedResults.forEach((r, idx) => {
      const raporNoStr = (r.form.rapor_no || '').toLowerCase().trim()
      const kullaniciStr = (r.form.kullanici || '').toLowerCase().trim()
      const urlStr = (r.form.url || '').toLowerCase().trim()
      const supheliStr = (r.form.ad_soyad || '').toLowerCase().trim()
      const tcStr = (r.form.tc_kimlik || '').toLowerCase().trim()
      
      let matchedPersonel: string | null = null;
      let matchedRule = '';
      let latestMatchDate = dayjs(0);
      
      data.forEach(existing => {
        let isInRange = false;
        if (autoDistributeDateRange && autoDistributeDateRange[0] && autoDistributeDateRange[1]) {
           const existingDate = dayjs(existing.rapor_tarihi, 'DD.MM.YYYY');
           if (existingDate.isValid() && existingDate.isSameOrAfter(autoDistributeDateRange[0].startOf('day')) && existingDate.isSameOrBefore(autoDistributeDateRange[1].endOf('day'))) {
              isInRange = true;
           }
        }

        const eRaporNo = (existing.rapor_no || '').toLowerCase().trim();
        const eKullanici = (existing.kullanici || '').toLowerCase().trim();
        const eUrl = (existing.url || '').toLowerCase().trim();
        
        let matchFound = false;

        if (raporNoStr && !raporNoStr.startsWith('rpr-') && eRaporNo === raporNoStr) {
          duplicateWarnings.push(`Rapor No: ${r.form.rapor_no}`)
        }
        if (kullaniciStr && kullaniciStr !== '—' && eKullanici === kullaniciStr) {
          duplicateWarnings.push(`Kullanıcı Adı: ${r.form.kullanici}`)
          matchFound = true;
          matchedRule = `Kullanıcı Adı (${r.form.kullanici})`;
        }
        if (urlStr && urlStr !== '—' && eUrl === urlStr) {
          duplicateWarnings.push(`URL: ${r.form.url}`)
          matchFound = true;
          if (!matchedRule) matchedRule = `URL (${r.form.url})`;
        }
        if (supheliStr && supheliStr !== '—' && existing.supheli?.toLowerCase() === supheliStr) {
          duplicateWarnings.push(`Şüpheli: ${r.form.ad_soyad}`)
        }
        if (tcStr && tcStr !== '—' && existing.tc_kimlik?.toLowerCase() === tcStr) {
          duplicateWarnings.push(`TC Kimlik: ${r.form.tc_kimlik}`)
        }

        if (matchFound && isInRange && existing.personel && existing.personel !== '—') {
            const existingDate = dayjs(existing.rapor_tarihi, 'DD.MM.YYYY');
            if (existingDate.isValid() && existingDate.isAfter(latestMatchDate)) {
                latestMatchDate = existingDate;
                matchedPersonel = existing.personel;
            }
        }
      })

      if (matchedPersonel) {
         previousAssignments[idx] = { personel: matchedPersonel, kural: matchedRule };
      }
    })

    const executeFinalSave = async (applyPreviousAssignments = false) => {
      const secili = autoDistributePool || []
      const loadMap: Record<string, number> = {}
      if (autoDistributeMode === 'otomatik' && secili.length > 0) {
        secili.forEach((p: string) => loadMap[p] = 0)
        data.forEach(e => {
          if (e.personel && loadMap[e.personel] !== undefined) {
            loadMap[e.personel]++
          }
        })
      }

      setProcessingFiles(true)
      const batchAssignments: Record<string, string> = {}
      const newRecords: any[] = []

      for (let idx = 0; idx < parsedResults.length; idx++) {
        const r = parsedResults[idx]
        let assignedPersonel = '—';
        const kullaniciStr = (r.form.kullanici || '').toLowerCase().trim()
        const urlStr = (r.form.url || '').toLowerCase().trim()
        
        if (kullaniciStr && kullaniciStr !== '—' && batchAssignments[`k:${kullaniciStr}`]) {
            assignedPersonel = batchAssignments[`k:${kullaniciStr}`];
        } else if (urlStr && urlStr !== '—' && batchAssignments[`u:${urlStr}`]) {
            assignedPersonel = batchAssignments[`u:${urlStr}`];
        } else if (applyPreviousAssignments && previousAssignments[idx]) {
            assignedPersonel = previousAssignments[idx].personel;
        } else if (autoDistributeMode === 'otomatik' && secili.length > 0) {
            let minLoad = Infinity
            let bestPerson = secili[0]
            secili.forEach((p: string) => {
              if (loadMap[p] < minLoad) {
                minLoad = loadMap[p]
                bestPerson = p
              }
            })
            assignedPersonel = bestPerson;
        } else if (autoDistributeMode === 'manuel') {
            assignedPersonel = user?.full_name || '—';
        }

        if (assignedPersonel !== '—') {
            if (kullaniciStr && kullaniciStr !== '—') batchAssignments[`k:${kullaniciStr}`] = assignedPersonel;
            if (urlStr && urlStr !== '—') batchAssignments[`u:${urlStr}`] = assignedPersonel;
            if (loadMap[assignedPersonel] !== undefined) {
                loadMap[assignedPersonel]++;
            }
        }

        const isTespitli = r.form.tespit_durumu === 'Tespitli'
        const finalRaporNo = r.form.rapor_no || ('RPR-' + new Date().getFullYear() + '-' + Math.floor(Math.random() * 9000 + 1000))

        let pdfUrl: string | undefined
        let thumbBase64: string | undefined = r.parsed.thumbBase64
        let pageCount: number | undefined = r.parsed.pageCount

        if (r.rawFile) {
          setBatchProgress({
            active: true,
            total: parsedResults.length,
            current: idx + 1,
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

        const nowStr = dayjs().format('DD.MM.YYYY HH:mm')
        const whoStr = user?.full_name || 'Bilinmeyen'
        const initialLog: any[] = [
          {
            zaman: nowStr,
            islem: r.file ? `Evrak PDF olarak sisteme yüklendi (${r.file})` : 'Evrak / Rapor PDF olarak sisteme yüklendi',
            personel: whoStr,
          }
        ]
        if (assignedPersonel && assignedPersonel !== '—') {
          initialLog.push({
            zaman: nowStr,
            islem: `Personele zimmetlendi: ${assignedPersonel}`,
            personel: whoStr,
          })
        }

        newRecords.push({
          id: Math.random(),
          rapor_no: finalRaporNo,
          rapor_tarihi: r.form.rapor_tarihi || new Date().toLocaleDateString('tr-TR'),
          yukleme_tarihi: new Date().toLocaleDateString('tr-TR'),
          platform: r.form.platform || '—',
          kullanici: r.form.kullanici || '—',
          url: r.form.url || '—',
          suc_konusu: r.form.suc_konusu || '—',
          tespit_durumu: isTespitli ? 'Tespitli' : 'Tespitsiz',
          sahis_sayisi: isTespitli ? (r.form.sahis_sayisi || 1) : 0,
          supheli: isTespitli ? (r.form.ad_soyad || '—') : (r.form.ad_soyad || '—'),
          tc_kimlik: r.form.tc_kimlik || '',
          adres: r.form.adres || '',
          dogum_tarihi: r.form.dogum_tarihi || '',
          gonderilen_birim: r.form.gonderilen_birim || '',
          adli_akibet: 'Devam Ediyor',
          personel: assignedPersonel,
          ekleyen: whoStr,
          _kaynak: r.file,
          _pdf_url: pdfUrl,
          _thumb: thumbBase64,
          _page_count: pageCount,
          log: initialLog,
        })
      }

      setBatchProgress({ active: false, total: 0, current: 0, fileName: '', stepMsg: '' })
      setProcessingFiles(false)

      await axios.post('/api/collection/onl_istihbarat_data/bulk', {
        items: newRecords,
        prepend: true,
        kullanici: user?.full_name || 'Bilinmeyen',
      });
      fetchPageData({ force: true });

      axios.post('/api/logs/append', {
        id: String(Math.random()),
        tarih: dayjs().format('DD.MM.YYYY HH:mm:ss'),
        kullanici: user?.full_name || 'Bilinmeyen',
        modul: 'Gelen İstihbarat Notları',
        islem: 'Toplu PDF İçe Aktarma',
        detay: `${newRecords.length} adet istihbarat notu/rapor PDF'ten toplu olarak aktarıldı.`
      }).catch(() => {})

      message.success(`${newRecords.length} kayıt sisteme eklendi.`)
      setPdfModal(false)
      setParsedResults([])
      setShowValidationErrors(false)
    }

    const prevAssignmentKeys = Object.keys(previousAssignments);

    if (duplicateWarnings.length > 0) {
      const uniqueWarnings = Array.from(new Set(duplicateWarnings))
      Modal.confirm({
        title: 'Mükerrer Kayıt Uyarısı',
        content: (
          <div>
            <p>Yüklemek istediğiniz kayıtlarda daha önce sisteme girilmiş şu bilgiler bulundu:</p>
            <ul style={{ paddingLeft: 20, margin: '10px 0', color: '#faad14' }}>
              {uniqueWarnings.slice(0, 5).map(w => <li key={w}>{w}</li>)}
              {uniqueWarnings.length > 5 && <li>... ve {uniqueWarnings.length - 5} daha</li>}
            </ul>
            {prevAssignmentKeys.length > 0 && (
               <div style={{ marginTop: 12, padding: 8, background: 'var(--bg-elevated)', border: '1px solid var(--border-color)', borderRadius: 4 }}>
                 <p style={{ margin: '0 0 8px 0', color: '#58a6ff', fontSize: 13 }}>💡 <strong>Tarih Aralığı Eşleşmesi Tespit Edildi</strong></p>
                 <p style={{ margin: 0, fontSize: 12 }}>Belirtilen tarih aralığında bu kayıtlarla eşleşen evraklar daha önce şu personellere zimmetlenmiş:</p>
                 <ul style={{ paddingLeft: 20, margin: '8px 0 0 0', fontSize: 12, color: 'var(--text-primary)' }}>
                    {prevAssignmentKeys.slice(0, 3).map(idx => (
                        <li key={idx}>{previousAssignments[Number(idx)].kural} ➔ <strong>{previousAssignments[Number(idx)].personel}</strong></li>
                    ))}
                    {prevAssignmentKeys.length > 3 && <li>... ve {prevAssignmentKeys.length - 3} daha</li>}
                 </ul>
               </div>
            )}
            <p style={{ marginTop: 12 }}>Yine de kaydetmek istiyor musunuz?</p>
          </div>
        ),
        okText: prevAssignmentKeys.length > 0 ? 'Kaydet ve Aynı Personele Zimmetle' : 'Yine de Kaydet',
        cancelText: 'İptal',
        width: 500,
        onOk: () => executeFinalSave(true),
        footer: (_, { OkBtn, CancelBtn }) => (
          <>
            <CancelBtn />
            {prevAssignmentKeys.length > 0 && (
               <Button onClick={() => { Modal.destroyAll(); executeFinalSave(false); }}>Kaydet (Havuzdan Dağıt)</Button>
            )}
            <OkBtn />
          </>
        ),
      })
    } else if (prevAssignmentKeys.length > 0) {
        Modal.confirm({
            title: 'Tarih Aralığı Eşleşmesi',
            content: (
               <div>
                 <p style={{ margin: '0 0 8px 0', color: '#58a6ff', fontSize: 13 }}>💡 <strong>Önceki Zimmetler Tespit Edildi</strong></p>
                 <p style={{ margin: 0, fontSize: 12 }}>Belirtilen tarih aralığında bu kayıtlarla eşleşen evraklar daha önce şu personellere zimmetlenmiş:</p>
                 <ul style={{ paddingLeft: 20, margin: '8px 0 0 0', fontSize: 12, color: 'var(--text-primary)' }}>
                    {prevAssignmentKeys.slice(0, 3).map(idx => (
                        <li key={idx}>{previousAssignments[Number(idx)].kural} ➔ <strong>{previousAssignments[Number(idx)].personel}</strong></li>
                    ))}
                    {prevAssignmentKeys.length > 3 && <li>... ve {prevAssignmentKeys.length - 3} daha</li>}
                 </ul>
                 <p style={{ marginTop: 12 }}>Bu kayıtlar aynı personellere zimmetlensin mi?</p>
               </div>
            ),
            okText: 'Evet, Aynı Personele Zimmetle',
            cancelText: 'İptal',
            onOk: () => executeFinalSave(true),
            footer: (_, { OkBtn, CancelBtn }) => (
                <>
                  <CancelBtn />
                  <Button onClick={() => { Modal.destroyAll(); executeFinalSave(false); }}>Hayır, Havuzdan Dağıt</Button>
                  <OkBtn />
                </>
            ),
        });
    } else {
      executeFinalSave(false)
    }
  }

  const filtered = data.filter(d => {
    if (search && !d.rapor_no.includes(search) && !d.kullanici.toLowerCase().includes(search.toLowerCase()) && !d.suc_konusu.toLowerCase().includes(search.toLowerCase())) return false
    if (sucFilter && d.suc_konusu !== sucFilter) return false
    if (olayDurumuFilter === 'onemli' && !d.onemli_olay) return false
    if (olayDurumuFilter === 'normal' && d.onemli_olay) return false
    if (personelFilter && d.personel !== personelFilter) return false
    
    // Date Period Filter
    const targetDateStr = dateFilterType === 'evrak' ? d.rapor_tarihi : (d.yukleme_tarihi || d.rapor_tarihi)
    if (period !== 'tumu' && targetDateStr) {
      const now = dayjs()
      const itemDate = dayjs(targetDateStr, 'DD.MM.YYYY')
      if (itemDate.isValid()) {
        if (period === 'gunluk' && !itemDate.isSame(now, 'day')) return false
        if (period === 'haftalik' && !(itemDate.isSameOrAfter(now.startOf('week')) && itemDate.isSameOrBefore(now.endOf('week')))) return false
        if (period === 'aylik' && !itemDate.isSame(now, 'month')) return false
        if (period === 'yillik' && !itemDate.isSame(now, 'year')) return false
        if (period === 'ozel') {
          if (customRange && customRange[0] && customRange[1]) {
            if (!(itemDate.isSameOrAfter(customRange[0].startOf('day')) && itemDate.isSameOrBefore(customRange[1].endOf('day')))) return false
          }
        }
      }
    }
    
    return true
  })

  const exportExcel = () => {
    setExportModalVisible(true)
  }

  const executeExport = async () => {
    const hide = message.loading('Veriler dışa aktarılıyor...', 0);
    try {
      const qp = buildQueryParams();
      const res = await axios.get('/api/query/onl_istihbarat_data', {
        params: { ...qp, page: 1, size: Math.max(1, totalCount || 10000) },
      });
      const rows = Array.isArray(res.data?.items) ? res.data.items : [];
      const wb = XLSX.utils.book_new();
      const selectedCols = exportColumns.filter(c => c.selected);
      
      const formatted = rows.map(d => {
        const row: any = {};
        selectedCols.forEach(col => {
          if (col.key === 'yukleme_tarihi') {
            row[col.label] = d.yukleme_tarihi || d.rapor_tarihi;
          } else {
            row[col.label] = d[col.key] || '-';
          }
        });
        return row;
      });
      
      const ws = XLSX.utils.json_to_sheet(formatted);
      XLSX.utils.book_append_sheet(wb, ws, "Istihbarat Notlari");
      XLSX.writeFile(wb, `istihbarat_notlari_${dayjs().format('DD_MM_YYYY')}.xlsx`);
      setExportModalVisible(false);
      message.success(`${rows.length} kayıt başarıyla dışa aktarıldı.`);
    } catch (err: any) {
      message.error('Dışa aktarma başarısız: ' + (err.message || ''));
    } finally {
      hide();
    }
  };

  const parseDateTs = (val?: string): number => {
    if (!val) return 0
    const s = String(val).trim()
    const m = s.match(/^(\d{1,2})[./-](\d{1,2})[./-](\d{4})/)
    if (m) return new Date(Number(m[3]), Number(m[2]) - 1, Number(m[1])).getTime()
    const d = dayjs(s)
    return d.isValid() ? d.valueOf() : 0
  }

    const handleSelectAllMatching = async () => {
    try {
      const qp = buildQueryParams();
      const res = await axios.get('/api/query/onl_istihbarat_data/ids', { params: qp });
      if (Array.isArray(res.data)) {
        setSelectedRowKeys(res.data);
        message.info(`Filtreye uyan ${res.data.length} kayıt seçildi.`);
      }
    } catch {
      message.error('Kayıt kimlikleri alınamadı.');
    }
  };

  const columns = [
    {
      title: 'Rapor No',
      dataIndex: 'rapor_no',
      width: 125,
      render: (v: string) => (
        <span
          style={{
            color: '#4096ff',
            fontFamily: 'monospace',
            fontSize: 11,
            fontWeight: 600,
            overflow: 'hidden',
            textOverflow: 'ellipsis',
            whiteSpace: 'nowrap',
            display: 'inline-block',
            maxWidth: 115,
            verticalAlign: 'middle',
          }}
          title={v}
        >
          {v}
        </span>
      ),
    },
    {
      title: 'Evrak Tarihi',
      dataIndex: 'rapor_tarihi',
      width: 95,
      sorter: (a: any, b: any) => parseDateTs(a.rapor_tarihi) - parseDateTs(b.rapor_tarihi),
      sortDirections: ['descend', 'ascend'] as any,
      render: (v: string) => <span style={{ color: 'var(--text-secondary)', fontSize: 12, whiteSpace: 'nowrap' }}>{v}</span>,
    },
    {
      title: 'Evrak Yükleme Tarihi',
      dataIndex: 'yukleme_tarihi',
      width: 105,
      sorter: (a: any, b: any) => parseDateTs(a.yukleme_tarihi || a.rapor_tarihi) - parseDateTs(b.yukleme_tarihi || b.rapor_tarihi),
      sortDirections: ['descend', 'ascend'] as any,
      render: (v: string, r: any) => <span style={{ color: 'var(--text-secondary)', fontSize: 12, whiteSpace: 'nowrap' }}>{v || r.rapor_tarihi}</span>,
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
      width: 110,
      render: (v: string) => (
        <span
          style={{
            color: 'var(--text-primary)',
            fontSize: 12,
            fontFamily: 'monospace',
            overflow: 'hidden',
            textOverflow: 'ellipsis',
            whiteSpace: 'nowrap',
            maxWidth: 100,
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
      width: 100,
      render: (v: string) => (
        <span
          style={{
            color: 'var(--text-primary)',
            fontSize: 12,
            fontFamily: 'monospace',
            overflow: 'hidden',
            textOverflow: 'ellipsis',
            whiteSpace: 'nowrap',
            maxWidth: 90,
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
      title: 'Suç Konusu',
      dataIndex: 'suc_konusu',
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
          title={v}
        >
          {v || '—'}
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
            color: v === '—' ? 'var(--text-muted)' : 'var(--text-primary)',
            fontSize: 12,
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
      title: 'TC Kimlik No',
      dataIndex: 'tc_kimlik',
      width: 100,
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
      title: 'Giden Evrak EBYS',
      dataIndex: 'ebys_no',
      width: 115,
      render: (v: string) => (
        <span
          style={{
            color: 'var(--text-secondary)',
            fontSize: 11,
            fontFamily: 'monospace',
            overflow: 'hidden',
            textOverflow: 'ellipsis',
            whiteSpace: 'nowrap',
            maxWidth: 105,
            display: 'inline-block',
            verticalAlign: 'middle',
          }}
          title={v && v !== '—' && v !== '-' ? v : ''}
        >
          {v || '—'}
        </span>
      ),
    },
    {
      title: 'Adli Akıbet',
      dataIndex: 'adli_akibet',
      width: 95,
      render: (v: string, r: any) => (
        <Tooltip title={r.gonderilen_birim && r.gonderilen_birim !== '—' && r.gonderilen_birim !== '-' ? `Gönderildiği Birim: ${r.gonderilen_birim}` : undefined}>
          <Tag color={akibetColor[v]} style={{ fontSize: 11, whiteSpace: 'nowrap' }}>{v}</Tag>
        </Tooltip>
      ),
    },
    {
      title: 'Gönderildiği Birim',
      dataIndex: 'gonderilen_birim',
      width: 125,
      render: (v: string) => (
        <span
          style={{
            fontSize: 11.5,
            color: v && v !== '—' && v !== '-' ? 'var(--text-primary)' : 'var(--text-muted)',
            display: 'inline-block',
            maxWidth: 115,
            overflow: 'hidden',
            textOverflow: 'ellipsis',
            whiteSpace: 'nowrap',
            verticalAlign: 'middle',
          }}
          title={v && v !== '—' && v !== '-' ? v : ''}
        >
          {v && v !== '—' && v !== '-' ? v : '—'}
        </span>
      ),
    },
    {
      title: 'Personel',
      dataIndex: 'personel',
      width: 100,
      render: (v: string) => (
        <span
          style={{
            color: 'var(--text-secondary)',
            fontSize: 12,
            overflow: 'hidden',
            textOverflow: 'ellipsis',
            whiteSpace: 'nowrap',
            maxWidth: 90,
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
                    title: `${r.rapor_no || 'Evrak'} — ${r._kaynak || 'İstihbarat Raporu'}`,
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
                    title: `${r.rapor_no || 'Evrak'} — ${r._kaynak || 'İstihbarat Raporu'}`,
                    pdfUrl: r._pdf_url,
                    legacyPreview: r._preview,
                    previewUrl: r._preview_url,
                  })}
                />
              )}
            </Tooltip>
          )}
          <Tooltip title="Detay / İşlem Geçmişi">
            <Button type="text" size="small" icon={<EyeOutlined />} onClick={() => setDetailRecord(r)} />
          </Tooltip>
          
          {isAdminOrChief && (
            <Tooltip title={r.personel && r.personel !== '—' ? 'Yeniden Zimmetle / Devret' : 'Personele Zimmetle'}>
              <Button type="text" size="small"
                icon={<UserAddOutlined style={{ color: '#1668dc' }} />}
                onClick={() => proceedWithZimmet(r)} />
            </Tooltip>
          )}

          {(() => {
            const linkedResen = getLinkedResenRaporNo(r)
            const isTransferred = Boolean(linkedResen || r.resen_aktarildi)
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
                  onClick={() => handleStartResenFromIstihbarat(r)}
                />
              </Tooltip>
            )
          })()}

          <Tooltip title="Düzenle">
            <Button type="text" size="small" icon={<EditOutlined />} onClick={() => {
              setEditingRecord('onl_istihbarat_editing', r)
              navigate(`/onl/istihbarat/${r.id}/edit`)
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
  ]

  const hasActiveFilters = Boolean(search || sucFilter || olayDurumuFilter || personelFilter)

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
                  Gelen İstihbarat Notları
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
                İstihbarat Notları ve Siber Devriye Raporları Yönetimi
              </p>
            </div>
          </div>

          {/* Sağ: Gruplandırılmış İşlem Butonları */}
          <div style={{ display: 'flex', alignItems: 'center', gap: 10, flexWrap: 'wrap' }}>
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
              {isAdminOrChief && (
                <Button
                  size="small"
                  icon={<PartitionOutlined style={{ color: '#2563eb' }} />}
                  onClick={() => {
                    setIsAutoDistributeOpen(true)
                    autoDistributeForm.setFieldsValue({
                      dagitimModu: autoDistributeMode,
                      seciliPersoneller: autoDistributePool.length > 0 ? autoDistributePool : onlPersonel.map(p => p.full_name),
                      dateRange: autoDistributeDateRange
                    })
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
                  Otomatik Dağıtım Ayarları
                </Button>
              )}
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
            </div>

            <Button
              icon={<FilePdfOutlined />}
              onClick={() => { setPdfModal(true); setParsedResults([]) }}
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
              onClick={() => navigate('/onl/istihbarat/new')}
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
              Yeni Kayıt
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
                      onClick={() => setSelectedRowKeys(filteredIds)}
                    >
                      Tümünü Seç ({totalCount})
                    </Button>
                    <Popconfirm
                      title="Listelenen Tüm Kayıtları Sil"
                      description={`Listelenen ${totalCount} adet kaydın tamamını silmek istediğinize emin misiniz?`}
                      onConfirm={() => handleBulkDelete(filteredIds)}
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
          loading={loading}
          columns={columns}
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
            total: totalCount,
            pageSize: pageSize === 'all' ? Math.max(1, totalCount) : pageSize,
            showSizeChanger: true,
            pageSizeOptions: ['10', '15', '20', '25', '50', '100', '250', '500'],
            locale: { items_per_page: '/ sayfa' },
            onChange: (page, size) => {
              setCurrentPage(page);
              const currentNumericSize = pageSize === 'all' ? totalCount : pageSize;
              if (size && size !== currentNumericSize) {
                handlePageSizeChange(size);
              }
            },
            showTotal: (t, range) => `Toplam ${t} kayıt (${range[0]}-${range[1]} arası gösteriliyor)`,
          }}
        />
      </div>

      {/* ===== PDF Toplu Aktarım Modal (OCR + Uzun Yol + Tablo Görünümü Destekli) ===== */}
      <Modal
        title={
          <div style={{ display: 'flex', alignItems: 'center', gap: 10 }}>
            <FileTextOutlined style={{ color: '#8c6e4b', fontSize: 18 }} />
            <span style={{ color: 'var(--text-primary)', fontWeight: 600 }}>
              Gelen İstihbarat Notu / Araştırma Raporu — Toplu PDF Aktarımı (OCR Destekli)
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
                  {parsedResults.length} Kaydı Sisteme Ekle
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
                  PDF Raporları Çözümleniyor ({batchProgress.current} / {batchProgress.total || 1})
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
                            Klasörleri veya İstihbarat / Araştırma Raporu PDF Dosyalarını Buraya Sürükleyip Bırakın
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
                            placeholder="Örn: \\192.168.1.50\paylasim\istihbarat_notlari veya D:\Arsiv\2026_PDF"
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
                  align: 'center' as const,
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
                  title: 'Adres (İl / İlçe)',
                  key: 'adres',
                  width: 155,
                  render: (_: any, r: any) => (
                    <Input
                      size="small"
                      status={isFieldInvalid(r.form, 'adres') ? 'error' : undefined}
                      value={r.form.adres}
                      placeholder={r.form.tespit_durumu === 'Tespitli' ? 'Adres / İl *' : '(Tespitsiz)'}
                      onChange={(e) => updateForm(r._idx, 'adres', e.target.value)}
                      style={{ fontSize: 11 }}
                    />
                  )
                },
                {
                  title: 'Gönderilen Birim',
                  key: 'gonderilen_birim',
                  width: 165,
                  render: (_: any, r: any) => (
                    <Select
                      size="small"
                      status={isFieldInvalid(r.form, 'gonderilen_birim') ? 'error' : undefined}
                      value={r.form.gonderilen_birim || undefined}
                      placeholder={r.form.tespit_durumu === 'Tespitli' ? 'Birim *' : '(Tespitsiz)'}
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
                  key: 'del',
                  width: 44,
                  fixed: 'right' as const,
                  render: (_: any, r: any) => (
                    <Tooltip title="Listeden çıkar">
                      <Button
                        type="text"
                        size="small"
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
          {parsedResults.length > 0 && !batchProgress.active && pdfViewMode === 'card' && parsedResults.map((r, idx) => (
            <div key={idx} style={{ background: 'var(--bg-elevated)', border: `1px solid ${r.parsed.source === 'none' ? '#f85149' : 'var(--border-color)'}`, borderRadius: 8, padding: 16, marginBottom: 12 }}>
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
                  <FileTextOutlined style={{ color: r.parsed.source === 'none' ? '#f85149' : '#52c41a' }} />
                  <span style={{ color: 'var(--text-primary)', fontWeight: 600, fontSize: 13 }}>{r.file}</span>
                  {r.parsed.source === 'none' ? (
                    <Tag icon={<WarningOutlined />} color="error">Okunamadı — Manuel Giriş</Tag>
                  ) : r.parsed.usedOcr ? (
                    <Tag icon={<CheckCircleOutlined />} color="processing">OCR ile Çözümlendi</Tag>
                  ) : (
                    <Tag icon={<CheckCircleOutlined />} color="success">Metin Katmanı Okundu</Tag>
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
                <Space>
                  <Switch
                    size="small"
                    checked={r.form.tespit_durumu === 'Tespitli'}
                    checkedChildren="Tespitli"
                    unCheckedChildren="Tespitsiz"
                    onChange={(checked) => updateForm(idx, 'tespit_durumu', checked ? 'Tespitli' : 'Tespitsiz')}
                    style={{ background: r.form.tespit_durumu === 'Tespitli' ? '#2ea043' : 'var(--text-tertiary)' }}
                  />
                  <Button
                    type="text"
                    size="small"
                    danger
                    icon={<DeleteOutlined />}
                    onClick={() => removeParsedResult(idx)}
                  />
                </Space>
              </div>

              <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr 1fr', gap: '8px 14px' }}>
                {[
                  { key: 'rapor_no', label: 'Rapor No *' },
                  { key: 'rapor_tarihi', label: 'Rapor Tarihi *' },
                  { key: 'platform', label: 'Platform *' },
                  { key: 'kullanici', label: 'Kullanıcı / Hesap *' },
                  { key: 'url', label: 'URL / Site *' },
                  { key: 'suc_konusu', label: 'Suç Konusu *' },
                  { key: 'ad_soyad', label: r.form.tespit_durumu === 'Tespitli' ? 'Ad Soyad *' : 'Ad Soyad (Tespitsiz)' },
                  { key: 'tc_kimlik', label: r.form.tespit_durumu === 'Tespitli' ? 'TC Kimlik No *' : 'TC Kimlik No (Tespitsiz)' },
                  { key: 'dogum_tarihi', label: 'Doğum Tarihi' },
                  { key: 'adres', label: r.form.tespit_durumu === 'Tespitli' ? 'İl / İlçe (Adres) *' : 'İl / İlçe (Adres)' },
                  { key: 'gonderilen_birim', label: r.form.tespit_durumu === 'Tespitli' ? 'Gönderilen Birim *' : 'Gönderilen Birim' },
                ].map(({ key, label }) => {
                  const isError = isFieldInvalid(r.form, key)
                  return (
                    <div key={key}>
                      <div style={{ color: isError ? '#f85149' : 'var(--text-secondary)', fontSize: 11, marginBottom: 2 }}>{label}</div>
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
                      ) : key === 'platform' ? (
                        <Select
                          size="small"
                          status={isError ? 'error' : undefined}
                          value={r.form[key] || undefined}
                          placeholder="Platform seçin..."
                          onChange={(val) => updateForm(idx, key, val || '')}
                          style={{ width: '100%' }}
                          showSearch
                          allowClear
                        >
                          {PLATFORMS.map(p => (
                            <Option key={p} value={p}>{p}</Option>
                          ))}
                        </Select>
                      ) : key === 'gonderilen_birim' ? (
                        <Select
                          size="small"
                          status={isError ? 'error' : undefined}
                          value={r.form[key] || undefined}
                          placeholder="Birim Seçiniz"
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
                      ) : (
                        <Input
                          size="small"
                          status={isError ? 'error' : undefined}
                          value={r.form[key]}
                          placeholder="(boş)"
                          onChange={(e) => updateForm(idx, key, e.target.value)}
                          style={{
                            background: 'var(--bg-base)',
                            borderColor: isError ? '#f85149' : 'var(--border-color)',
                            color: 'var(--text-primary)',
                            fontSize: 12
                          }}
                        />
                      )}
                    </div>
                  )
                })}
              </div>

              {r.parsed.rawText && (
                <details style={{ marginTop: 10 }}>
                  <summary style={{ color: 'var(--text-secondary)', fontSize: 11, cursor: 'pointer' }}>
                    Ham PDF metnini göster ({r.parsed.usedOcr ? 'OCR + Metin' : 'Metin Katmanı'})
                  </summary>
                  <pre style={{ color: 'var(--text-secondary)', fontSize: 10, maxHeight: 120, overflow: 'auto', background: 'var(--bg-base)', padding: 8, borderRadius: 4, marginTop: 6, whiteSpace: 'pre-wrap', wordBreak: 'break-word' }}>
                    {r.parsed.rawText.slice(0, 1500)}{r.parsed.rawText.length > 1500 ? '...' : ''}
                  </pre>
                </details>
              )}
            </div>
          ))}
        </div>
      </Modal>

      {/* Otomatik Dağıtım Ayarları Modal */}
      <Modal title={<span><PartitionOutlined style={{ color: '#8c6e4b', marginRight: 8 }} />Otomatik Dağıtım Ayarları</span>}
        open={isAutoDistributeOpen}
        onCancel={() => setIsAutoDistributeOpen(false)}
        onOk={() => autoDistributeForm.submit()} okText="Ayarları Kaydet" cancelText="İptal"
        width={500}>
        <div style={{ marginBottom: 16, color: 'var(--text-secondary)', fontSize: 13, background: 'var(--bg-surface)', padding: 12, borderRadius: 6 }}>
          Bu ayarlar, PDF ile Toplu Aktar yapıldığında (veya yeni kayıt oluşturulduğunda) kayıtların personele nasıl dağıtılacağını belirler. 
        </div>
        <Form form={autoDistributeForm} layout="vertical" onFinish={handleSaveAutoDistributeSettings}>
          <Form.Item name="dagitimModu" label="Dağıtım Modu">
            <Radio.Group>
              <Radio value="manuel">Manuel (Kayıtlar sadece size eklenir)</Radio>
              <Radio value="otomatik">Otomatik (Havuzdaki personele eşit dağıtılır)</Radio>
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

          <Divider style={{ borderColor: 'var(--border-color)', margin: '16px 0' }} />
                  
          <Form.Item name="dateRange" label="Tarih Aralığı (Önceki Zimmet Eşleşmesi)">
            <RangePicker format="DD.MM.YYYY" style={{ width: '100%' }} />
          </Form.Item>
          <div style={{ color: 'var(--text-secondary)', fontSize: 12, marginTop: -16, marginBottom: 16 }}>
            Belirtilen tarih aralığında, Kullanıcı Adı veya URL ile eşleşen önceki kayıtlar bulunursa, yeni kayıtlar otomatik olarak o personellere zimmetlenecek şekilde size sorulur (Aynı kişiye birden fazla rapor hazırlanmasını önler).
          </div>
        </Form>
      </Modal>

      {/* Detay Modal */}
      <Modal
        title={<span><FileTextOutlined style={{ marginRight: 8 }} /> Kayıt Detayı - {detailRecord?.rapor_no}</span>}
        open={!!detailRecord} onCancel={() => setDetailRecord(null)}
        footer={[<Button key="kapat" onClick={() => setDetailRecord(null)}>Kapat</Button>]}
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
                        Bu istihbarat notu Resen Çalışmalar modülüne aktarılmıştır.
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
                { label: 'Rapor No', value: detailRecord.rapor_no },
                { label: 'Rapor Tarihi', value: detailRecord.rapor_tarihi },
                { label: 'Platform', value: detailRecord.platform },
                { label: 'Kullanıcı/Hesap', value: detailRecord.kullanici },
                { label: 'Ad Soyad', value: detailRecord.supheli },
                { label: 'TC Kimlik', value: detailRecord.tc_kimlik },
                { label: 'URL', value: detailRecord.url },
                { label: 'İl/İlçe (Adres)', value: detailRecord.adres },
                { label: 'Suç Konusu', value: detailRecord.suc_konusu },
                { label: 'Gönderildiği Birim', value: detailRecord.gonderilen_birim },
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

      {/* Zimmet Modal */}
      <Modal
        title={<span>{zimmetRecord?.personel && zimmetRecord.personel !== '—' ? `🔄 Yeniden Zimmetle / Devret` : `👤 Personele Zimmetle`}</span>}
        open={!!zimmetRecord}
        onCancel={() => { setZimmetRecord(null); zimmetForm.resetFields() }}
        onOk={() => zimmetForm.submit()}
        okText={zimmetRecord?.personel && zimmetRecord.personel !== '—' ? 'Yeniden Zimmetle' : 'Zimmetle'}
        cancelText="İptal"
        okButtonProps={{ style: { background: '#1668dc', borderColor: '#1668dc' } }}>
        <Form form={zimmetForm} layout="vertical" onFinish={handleZimmet}>
          <Form.Item name="personel" label="Zimmetlenecek Personel" rules={[{ required: true, message: 'Personel seçin' }]}>
            <Select placeholder="Personel seçin" showSearch allowClear style={{ width: '100%' }}>
              {onlPersonel.map(u => (
                <Option key={u.id || u.full_name} value={u.full_name}>{u.full_name}</Option>
              ))}
            </Select>
          </Form.Item>
        </Form>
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

    </div>
  )
}
