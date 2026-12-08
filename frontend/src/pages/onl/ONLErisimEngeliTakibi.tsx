import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react'
import {
  Table,
  Button,
  Input,
  Select,
  Tag,
  Space,
  Row,
  Col,
  Modal,
  Form,
  DatePicker,
  message,
  Popconfirm,
  Tabs,
  Progress,
  Alert,
  Tooltip,
  Checkbox,
  Collapse,
  Switch,
} from 'antd'
import {
  SearchOutlined,
  PlusOutlined,
  DeleteOutlined,
  EditOutlined,
  CheckOutlined,
  FolderOpenOutlined,
  FileExcelOutlined,
  UploadOutlined,
  SwapOutlined,
  CloudUploadOutlined,
  FilePdfOutlined,
  CheckCircleOutlined,
  WarningOutlined,
  DownloadOutlined,
  EyeOutlined,
  CloseOutlined,
  LeftOutlined,
  RightOutlined,
  SettingOutlined,
  ReloadOutlined,
} from '@ant-design/icons'
import dayjs from 'dayjs'
import axios from 'axios'
import { useAuthStore } from '../../store'
import TablePageSizeControl from '../../components/common/TablePageSizeControl'
import { useCrimeTypes } from '../../hooks/useCrimeTypes'
import { getDetailedDropResult } from '../../utils/fileDropHelper'
import {
  ERISIM_ENGELI_KONU_BASLIKLARI,
  DEFAULT_IL_ADI,
  DEFAULT_SCAN_CRITERIA,
  EngellemeKararDurumu,
  ErisimEngeliScanCriteria,
  ErisimEngeliTakibiRecord,
  ParsedEngellemeDecisionPdf,
  ScanFilterMode,
  base64ToPdfFile,
  exportErisimEngeliExcel,
  formatTarihGGAAYYYY,
  isDefinitelyNonDecisionPdfName,
  isEngellemeKararPdfFileName,
  normalizeDisNoKey,
  parseEngellemeDecisionPdfFile,
  parseErisimEngeliExcelFile,
} from '../../utils/erisimEngellemePdfParser'
import ErisimEngellemeSyncModal from './ErisimEngellemeSyncModal'

const { Option } = Select
const { RangePicker } = DatePicker

const COLL_KEY = 'onl_erisim_engeli_takibi'

interface ScannedDecisionDraft extends ParsedEngellemeDecisionPdf {
  draftId: string
  selected: boolean
  folderKey?: string
  sourceFile?: File
}

export default function ONLErisimEngeliTakibi() {
  const user = useAuthStore((s) => s.user)
  const { crimeTypes } = useCrimeTypes()
  const isAdminOrChief =
    user?.roles?.some((r: any) => ['admin', 'chief', 'buro_amiri'].includes(r.name)) ||
    ['admin', 'chief', 'buro_amiri'].includes((user as any)?.role || '')

  // ─── Ana Tablo Durumu ──────────────────────────────────────────────────────
  const [data, setData] = useState<any[]>([])
  const [totalCount, setTotalCount] = useState<number>(0)
  const [loading, setLoading] = useState<boolean>(false)

  const [search, setSearch] = useState('')
  const [debouncedSearch, setDebouncedSearch] = useState('')
  const [konuFilter, setKonuFilter] = useState<string | undefined>()
  const [durumFilter, setDurumFilter] = useState<string | undefined>()
  const [dateRange, setDateRange] = useState<[dayjs.Dayjs | null, dayjs.Dayjs | null] | null>(null)

  const [summaryCounts, setSummaryCounts] = useState({
    uniqueDisCount: 0,
    totalUrls: 0,
    onaylananCount: 0,
    retCount: 0,
  })

  // Erişim Engelleme tablosunda kayıtlı Mahkeme Karar No anahtarları (canlı eşleşme rozeti için)
  const [matchedDisKeys, setMatchedDisKeys] = useState<Set<string>>(new Set())

  const [selectedRowKeys, setSelectedRowKeys] = useState<React.Key[]>([])
  const [pageSize, setPageSize] = useState<number | 'all'>(() => {
    try {
      const saved = localStorage.getItem('onl_engeli_takibi_page_size')
      if (saved === 'all') return 'all'
      const num = Number(saved)
      return num > 0 ? num : 25
    } catch {
      return 25
    }
  })
  const [currentPage, setCurrentPage] = useState<number>(1)

  // Manuel Ekle / Düzenle Modalı
  const [editModalOpen, setEditModalOpen] = useState(false)
  const [editingId, setEditingId] = useState<string | null>(null)
  const [form] = Form.useForm()

  // Excel İndirme Dönem Başlığı Modalı / Seçeneği
  const [exportingExcel, setExportingExcel] = useState(false)
  const excelImportInputRef = useRef<HTMLInputElement | null>(null)

  // Eşleştirme Modalı
  const [syncModalOpen, setSyncModalOpen] = useState(false)
  const [syncSourceRecords, setSyncSourceRecords] = useState<ErisimEngeliTakibiRecord[]>([])

  // ─── Klasör / PDF Tarama Modalı Durumu ─────────────────────────────────────
  const [scanModalOpen, setScanModalOpen] = useState(false)
  const [scanTab, setScanTab] = useState<'picker' | 'network'>('picker')
  const [defaultIlAdi, setDefaultIlAdi] = useState<string>(DEFAULT_IL_ADI)
  const [overrideKonu, setOverrideKonu] = useState<string>('__AUTO__')
  const [scanFilterMode, setScanFilterMode] = useState<ScanFilterMode>('smart')
  const [skipDuplicates, setSkipDuplicates] = useState<boolean>(true)
  const [networkFolderPath, setNetworkFolderPath] = useState<string>('')
  const [isDragOver, setIsDragOver] = useState<boolean>(false)

  const [scanProgress, setScanProgress] = useState<{
    active: boolean
    current: number
    total: number
    message: string
    skippedNonMatching: number
  }>({
    active: false,
    current: 0,
    total: 0,
    message: '',
    skippedNonMatching: 0,
  })

  const [scannedDrafts, setScannedDrafts] = useState<ScannedDecisionDraft[]>([])
  const [noDecisionFolders, setNoDecisionFolders] = useState<
    Array<{ folder: string; fullPath?: string; reason: string; pdfCount: number }>
  >([])
  const [skippedFilesQueue, setSkippedFilesQueue] = useState<Array<{ file: File; reason: string }>>([])
  const [existingSignatureSet, setExistingSignatureSet] = useState<Set<string>>(new Set())
  const [savingScanned, setSavingScanned] = useState<boolean>(false)
  const [previewDraftId, setPreviewDraftId] = useState<string | null>(null)
  const [previewBlobUrl, setPreviewBlobUrl] = useState<string | null>(null)

  // Tarama Kriterleri Yönetimi (veritabanında kalıcı)
  const [scanCriteria, setScanCriteria] = useState<ErisimEngeliScanCriteria>(() => {
    try {
      const saved = localStorage.getItem('onl_erisim_engeli_kriterleri')
      if (saved) return { ...DEFAULT_SCAN_CRITERIA, ...JSON.parse(saved) }
    } catch {}
    return DEFAULT_SCAN_CRITERIA
  })
  const [criteriaModalOpen, setCriteriaModalOpen] = useState(false)
  const [criteriaDraft, setCriteriaDraft] = useState<ErisimEngeliScanCriteria>(DEFAULT_SCAN_CRITERIA)
  const [newContentPhrase, setNewContentPhrase] = useState('')
  const [newExactFileName, setNewExactFileName] = useState('')
  const [newFileNameToken, setNewFileNameToken] = useState('')
  const [savingCriteria, setSavingCriteria] = useState(false)

  const folderInputRef = useRef<HTMLInputElement | null>(null)
  const pdfFilesInputRef = useRef<HTMLInputElement | null>(null)
  const lastEtagRef = useRef<string | null>(null)
  const inFlightRef = useRef<boolean>(false)

  // Konu filtre seçenekleri
  const konuOptions = useMemo(() => {
    return Array.from(new Set([...ERISIM_ENGELI_KONU_BASLIKLARI, ...crimeTypes.map((c) => c.value)]))
  }, [crimeTypes])

  // Arama gecikmesi
  useEffect(() => {
    const t = setTimeout(() => {
      setDebouncedSearch(search)
      setCurrentPage(1)
    }, 250)
    return () => clearTimeout(t)
  }, [search])

  const handlePageSizeChange = (val: number | 'all') => {
    setPageSize(val)
    setCurrentPage(1)
    try {
      localStorage.setItem('onl_engeli_takibi_page_size', String(val))
    } catch {}
  }

  const buildQueryParams = useCallback(
    (page: number, size: number | 'all') => {
      const params = new URLSearchParams()
      const effSize = size === 'all' ? 1000 : size
      params.set('page', String(page))
      params.set('size', String(effSize))

      if (debouncedSearch.trim()) params.set('q', debouncedSearch.trim())

      const f: any[] = []
      if (konuFilter) f.push({ field: 'konusu', op: 'eq', value: konuFilter })
      if (durumFilter === 'onaylanan') f.push({ field: 'durum', op: 'eq', value: 'onaylanan' })
      if (durumFilter === 'ret') f.push({ field: 'durum', op: 'eq', value: 'ret' })
      if (f.length) params.set('f', JSON.stringify(f))

      if (dateRange?.[0] && dateRange?.[1]) {
        params.set('dateCol', 'd1')
        params.set('from', dateRange[0].format('YYYY-MM-DD'))
        params.set('to', dateRange[1].format('YYYY-MM-DD'))
      }

      return params
    },
    [debouncedSearch, konuFilter, durumFilter, dateRange]
  )

  const refreshEngellemeMatchSet = useCallback(async () => {
    try {
      const res = await axios.get('/api/query/onl_erisim_engelleme/values?fields=mahkeme_karar_no')
      const list: string[] = res.data?.mahkeme_karar_no || []
      const s = new Set<string>()
      for (const item of list) {
        const k = normalizeDisNoKey(item)
        if (k) s.add(k)
      }
      setMatchedDisKeys(s)
    } catch {}
  }, [])

  const fetchPage = useCallback(
    async (isPolling = false) => {
      if (inFlightRef.current && isPolling) return
      inFlightRef.current = true
      if (!isPolling) setLoading(true)

      try {
        const params = buildQueryParams(currentPage, pageSize)
        const headers: Record<string, string> = {}
        if (isPolling && lastEtagRef.current) headers['If-None-Match'] = lastEtagRef.current

        const res = await axios.get(`/api/query/${COLL_KEY}?${params.toString()}`, {
          headers,
          validateStatus: (s) => (s >= 200 && s < 300) || s === 304,
        })

        if (res.status === 200 && res.data) {
          lastEtagRef.current = res.headers['etag'] || null
          setData(Array.isArray(res.data.items) ? res.data.items : [])
          setTotalCount(Number(res.data.total) || 0)
        }

        // Özet kartlar için grup dağılımlarını al
        const filterOnlyParams = buildQueryParams(1, 1)
        filterOnlyParams.delete('page')
        filterOnlyParams.delete('size')
        const [durumGroupRes, disGroupRes] = await Promise.all([
          axios
            .get(`/api/query/${COLL_KEY}/group?field=durum&${filterOnlyParams.toString()}`)
            .catch(() => null),
          axios
            .get(`/api/query/${COLL_KEY}/group?field=dis_no&${filterOnlyParams.toString()}`)
            .catch(() => null),
        ])

        if (durumGroupRes?.data) {
          const onay = Number(durumGroupRes.data.onaylanan || 0)
          const ret = Number(durumGroupRes.data.ret || 0)
          const disObj = disGroupRes?.data || {}
          const disSet = new Set<string>()
          for (const k of Object.keys(disObj)) {
            const normK = normalizeDisNoKey(k)
            if (normK) disSet.add(normK)
          }
          setSummaryCounts({
            uniqueDisCount: disSet.size,
            totalUrls: onay + ret,
            onaylananCount: onay,
            retCount: ret,
          })
        }

        if (!isPolling) {
          refreshEngellemeMatchSet()
        }
      } catch (err) {
        console.error('Erişim Engeli Takibi verisi alınamadı:', err)
      } finally {
        inFlightRef.current = false
        if (!isPolling) setLoading(false)
      }
    },
    [buildQueryParams, currentPage, pageSize, refreshEngellemeMatchSet]
  )

  useEffect(() => {
    fetchPage(false)
  }, [fetchPage])

  // Kalıcı Tarama Kriterlerini sunucudan yükle
  useEffect(() => {
    axios
      .get('/api/data/onl_erisim_engeli_kriterleri')
      .then((res) => {
        if (res.data && typeof res.data === 'object' && !Array.isArray(res.data)) {
          const merged: ErisimEngeliScanCriteria = {
            ...DEFAULT_SCAN_CRITERIA,
            ...res.data,
          }
          setScanCriteria(merged)
          if (merged.defaultIlAdi) setDefaultIlAdi(merged.defaultIlAdi)
          try {
            localStorage.setItem('onl_erisim_engeli_kriterleri', JSON.stringify(merged))
          } catch {}
        }
      })
      .catch(() => {})
  }, [])

  const handleSaveScanCriteria = async (nextCriteria: ErisimEngeliScanCriteria) => {
    if (!isAdminOrChief) {
      message.error('Özel tarama kriterlerini yalnızca Admin veya Büro Amiri değiştirebilir.')
      return
    }
    setSavingCriteria(true)
    try {
      await axios.post('/api/data/onl_erisim_engeli_kriterleri', nextCriteria)
      setScanCriteria(nextCriteria)
      if (nextCriteria.defaultIlAdi) setDefaultIlAdi(nextCriteria.defaultIlAdi)
      try {
        localStorage.setItem('onl_erisim_engeli_kriterleri', JSON.stringify(nextCriteria))
      } catch {}
      setCriteriaModalOpen(false)
      message.success('Tarama kriterleri kaydedildi.')
    } catch (err: any) {
      message.error('Kriterler kaydedilemedi: ' + (err?.response?.data?.error || err.message))
    } finally {
      setSavingCriteria(false)
    }
  }

  useEffect(() => {
    const iv = setInterval(() => fetchPage(true), 6000)
    return () => clearInterval(iv)
  }, [fetchPage])

  // Filtreye uyan tüm kayıtları çek (Excel dışa aktarım ve Eşleştirme için)
  const fetchAllMatchingRecords = async (): Promise<any[]> => {
    const allItems: any[] = []
    let page = 1
    const chunkSize = 1000
    while (true) {
      const params = buildQueryParams(page, chunkSize)
      const res = await axios.get(`/api/query/${COLL_KEY}?${params.toString()}`)
      const items: any[] = Array.isArray(res.data?.items) ? res.data.items : []
      const total = Number(res.data?.total || 0)
      allItems.push(...items)
      if (allItems.length >= total || items.length < chunkSize) break
      page++
    }
    return allItems
  }

  // Mükerrer imzası: normalizeDisNo + küçük harf URL
  const makeDuplicateSignature = (disNo: string, url: string) => {
    const dk = normalizeDisNoKey(disNo) || String(disNo || '').trim().toLowerCase()
    const uk = String(url || '').trim().toLowerCase().replace(/\/+$/, '')
    return `${dk}||${uk}`
  }

  const loadExistingSignatures = async (): Promise<Set<string>> => {
    try {
      const all = await axios.get(`/api/collection/${COLL_KEY}`).catch(() => ({ data: [] }))
      const list: any[] = Array.isArray(all.data) ? all.data : []
      const sigs = new Set<string>()
      for (const r of list) {
        if (r.talep_edilen) {
          sigs.add(makeDuplicateSignature(r.dis_no, r.talep_edilen))
        }
      }
      setExistingSignatureSet(sigs)
      return sigs
    } catch {
      return new Set()
    }
  }

  // Dosya yolundan klasör yolunu çıkarır
  const getFolderFromFile = (f: File): string => {
    const serverFolder = (f as any).serverFolderRel
    if (serverFolder) return String(serverFolder)
    const rel = String((f as any).relativePath || (f as any).webkitRelativePath || '')
    if (!rel || (!rel.includes('/') && !rel.includes('\\'))) return ''
    return rel.replace(/[\\/][^\\/]+$/, '')
  }

  // ─── Klasör / PDF Tarama İşlemleri ─────────────────────────────────────────
  const runPdfScanBatch = async (
    rawFiles: File[],
    options?: {
      extraSkippedCount?: number
      bypassFilter?: boolean
      serverFolderStats?: Array<{
        folderRel: string
        fullPath?: string
        totalPdfCount: number
        candidatePdfCount: number
        skippedNameCount: number
        hasSubDirs?: boolean
      }>
      rootFolderNames?: string[]
    }
  ) => {
    const extraSkippedCount = options?.extraSkippedCount || 0
    const bypassFilter = !!options?.bypassFilter
    const effectiveMode: ScanFilterMode = bypassFilter ? 'all' : scanFilterMode

    const allPdfFiles = rawFiles.filter(
      (f) =>
        (/\.(pdf|udf)$/i.test(f.name) || f.type === 'application/pdf') &&
        !f.name.startsWith('~$')
    )

    // Klasör bazlı takip için haritalar
    const folderTracker = new Map<
      string,
      {
        fullPath?: string
        totalFiles: number
        pdfCount: number
        skippedCount: number
        decisionCount: number
        urlCount: number
      }
    >()
    const ensureFolder = (folderPath: string) => {
      const key = folderPath || '(Seçilen Ana Klasör)'
      if (!folderTracker.has(key)) {
        folderTracker.set(key, {
          totalFiles: 0,
          pdfCount: 0,
          skippedCount: 0,
          decisionCount: 0,
          urlCount: 0,
        })
      }
      return folderTracker.get(key)!
    }

    if (options?.rootFolderNames) {
      for (const rn of options.rootFolderNames) {
        if (rn) ensureFolder(rn)
      }
    }
    if (options?.serverFolderStats) {
      for (const st of options.serverFolderStats) {
        const entry = ensureFolder(st.folderRel)
        if (st.fullPath) entry.fullPath = st.fullPath
        entry.pdfCount = Math.max(entry.pdfCount, st.totalPdfCount || 0)
        entry.skippedCount = Math.max(entry.skippedCount, st.skippedNameCount || 0)
      }
    }
    for (const f of rawFiles) {
      const folder = getFolderFromFile(f)
      if (folder) ensureFolder(folder).totalFiles++
    }

    let targetPdfs = allPdfFiles
    const newlySkipped: Array<{ file: File; reason: string }> = []

    if (effectiveMode === 'prefix') {
      targetPdfs = []
      for (const f of allPdfFiles) {
        if (isEngellemeKararPdfFileName(f.name)) {
          targetPdfs.push(f)
        } else {
          newlySkipped.push({ file: f, reason: 'Dosya adında Internet_Iceriginin_Engellenmesi geçmiyor' })
          const folder = getFolderFromFile(f)
          if (folder) ensureFolder(folder).skippedCount++
        }
      }
    } else if (effectiveMode === 'smart') {
      targetPdfs = []
      for (const f of allPdfFiles) {
        if (isDefinitelyNonDecisionPdfName(f.name, scanCriteria)) {
          newlySkipped.push({ file: f, reason: 'Karar dışı evrak adı (üst yazı / tutanak / rapor)' })
          const folder = getFolderFromFile(f)
          if (folder) ensureFolder(folder).skippedCount++
        } else {
          targetPdfs.push(f)
        }
      }
    }

    const skippedByPrefix = extraSkippedCount + newlySkipped.length

    if (targetPdfs.length === 0) {
      const missingFoldersList: Array<{
        folder: string
        fullPath?: string
        reason: string
        pdfCount: number
      }> = []
      folderTracker.forEach((st, folder) => {
        missingFoldersList.push({
          folder,
          fullPath: st.fullPath,
          pdfCount: st.pdfCount,
          reason:
            st.pdfCount === 0
              ? 'Klasörde PDF / UDF dosyası bulunamadı'
              : effectiveMode === 'prefix'
              ? `${st.pdfCount} PDF var ama adında "Internet_Iceriginin_Engellenmesi" geçmiyor`
              : `${st.pdfCount} PDF karar dışı evrak olarak elendi`,
        })
      })
      if (missingFoldersList.length > 0) {
        setNoDecisionFolders(missingFoldersList)
      }
      if (newlySkipped.length > 0) {
        setSkippedFilesQueue(newlySkipped)
      }

      if (allPdfFiles.length > 0) {
        message.warning(
          `Klasörde ${allPdfFiles.length} PDF bulundu ancak seçili filtre moduna göre karar adayı tespit edilemedi. Aşağıdan atlanan dosyaları zorla tarayabilirsiniz.`
        )
      } else {
        message.warning('Seçilen konumda taranacak PDF / UDF dosyası bulunamadı.')
      }
      setScanProgress({
        active: false,
        current: 0,
        total: 0,
        message: '',
        skippedNonMatching: skippedByPrefix,
      })
      return
    }

    setScanProgress({
      active: true,
      current: 0,
      total: targetPdfs.length,
      message: 'Mevcut kayıtlar kontrol ediliyor...',
      skippedNonMatching: skippedByPrefix,
    })

    await loadExistingSignatures()

    const parsedList: ScannedDecisionDraft[] = []
    for (let i = 0; i < targetPdfs.length; i++) {
      const file = targetPdfs[i]
      const folder = getFolderFromFile(file)
      if (folder) ensureFolder(folder).pdfCount++

      setScanProgress({
        active: true,
        current: i + 1,
        total: targetPdfs.length,
        message: `${file.name} okunuyor (${i + 1}/${targetPdfs.length})...`,
        skippedNonMatching: skippedByPrefix,
      })

      try {
        const needsSigCheck = effectiveMode === 'smart' && !isEngellemeKararPdfFileName(file.name)
        const parsed = await parseEngellemeDecisionPdfFile(file, {
          defaultIlAdi: defaultIlAdi || scanCriteria.defaultIlAdi || DEFAULT_IL_ADI,
          requireDecisionSignature: needsSigCheck,
          criteria: scanCriteria,
          onProgress: (msg) =>
            setScanProgress((prev) => ({
              ...prev,
              message: msg,
            })),
        })

        if (!parsed.isDecisionPdf && (needsSigCheck || (effectiveMode !== 'all' && parsed.skipReason))) {
          newlySkipped.push({
            file,
            reason: parsed.skipReason || 'Sulh Ceza karar imzası bulunamadı',
          })
          if (folder) ensureFolder(folder).skippedCount++
          continue
        }

        if (overrideKonu !== '__AUTO__') {
          parsed.konusu = overrideKonu
          parsed.urls = parsed.urls.map((u) => ({ ...u, konusu: overrideKonu }))
        }

        if (folder) {
          ensureFolder(folder).decisionCount++
          ensureFolder(folder).urlCount += parsed.urls.length
        }

        const folderNorm = (folder || '').replace(/\\/g, '/').toLowerCase().trim()
        parsedList.push({
          ...parsed,
          draftId: `draft_${Date.now()}_${i}_${Math.random().toString(36).slice(2, 6)}`,
          selected: parsed.urls.length > 0,
          folderKey: folderNorm,
          sourceFile: file,
        })
      } catch (err: any) {
        parsedList.push({
          fileName: file.name,
          relativePath: (file as any).relativePath || file.name,
          disNo: '',
          kararTarihi: '',
          ilAdi: defaultIlAdi || DEFAULT_IL_ADI,
          konusu: overrideKonu !== '__AUTO__' ? overrideKonu : 'Diğer',
          urls: [],
          expectedUrlCount: null,
          isScannedOcr: false,
          isDecisionPdf: false,
          rawText: '',
          warnings: ['PDF okunamadı: ' + (err?.message || 'Bilinmeyen hata')],
          draftId: `draft_err_${Date.now()}_${i}`,
          selected: false,
        })
      }
    }

    // Karar bulunamayan klasörleri hesapla
    const missingFoldersList: Array<{
      folder: string
      fullPath?: string
      reason: string
      pdfCount: number
    }> = []
    folderTracker.forEach((st, folder) => {
      // Eğer üst klasör alt klasörlere sahip olup kendi içinde PDF barındırmıyorsa sadece alt klasörleri raporla
      const isParentWithSubfolders = Array.from(folderTracker.keys()).some(
        (k) => k !== folder && (k.startsWith(`${folder}/`) || k.startsWith(`${folder}\\`))
      )
      if (isParentWithSubfolders && st.pdfCount === 0) return

      if (st.urlCount === 0) {
        let reason = 'Klasörde karar PDF veya URL bulunamadı'
        if (st.pdfCount === 0 && st.totalFiles === 0) {
          reason = 'Klasör boş (hiç PDF/UDF yok)'
        } else if (st.pdfCount === 0) {
          reason = 'Klasörde PDF/UDF dosyası bulunamadı'
        } else if (st.decisionCount === 0) {
          reason = `${st.pdfCount} PDF incelendi, hiçbiri Sulh Ceza kararı değil`
        } else {
          reason = `${st.decisionCount} karar bulundu ancak okunabilir URL listesi çıkarılamadı`
        }
        missingFoldersList.push({
          folder,
          fullPath: st.fullPath,
          reason,
          pdfCount: st.pdfCount,
        })
      }
    })

    // Aynı klasör içinde aynı mahkeme kararı (D.İş No) olan PDF'lerden sadece birini göster
    const dedupFolderDecisions = (list: ScannedDecisionDraft[]) => {
      const result: ScannedDecisionDraft[] = []
      const keyToIndex = new Map<string, number>()
      let removedCount = 0

      for (const item of list) {
        const disKey = normalizeDisNoKey(item.disNo)
        const folderNorm = (item.folderKey ?? '').replace(/\\/g, '/').toLowerCase().trim()
        const dedupKey = disKey
          ? `${folderNorm}||${disKey}`
          : `${folderNorm}||file:${item.fileName.toLowerCase()}`

        if (keyToIndex.has(dedupKey)) {
          removedCount++
          const existingIdx = keyToIndex.get(dedupKey)!
          const existing = result[existingIdx]
          const existingIsPdf = /\.pdf$/i.test(existing.fileName)
          const currentIsPdf = /\.pdf$/i.test(item.fileName)
          // Önce daha fazla URL okunanı, eşitse .pdf dosyasını tercih et
          if (
            item.urls.length > existing.urls.length ||
            (item.urls.length === existing.urls.length && currentIsPdf && !existingIsPdf)
          ) {
            result[existingIdx] = item
          }
        } else {
          keyToIndex.set(dedupKey, result.length)
          result.push(item)
        }
      }
      return { result, removedCount }
    }

    const { result: uniqueParsedList, removedCount: removedInBatch } =
      scanCriteria.deduplicateSameFolderDecisions
        ? dedupFolderDecisions(parsedList)
        : { result: parsedList, removedCount: 0 }

    setNoDecisionFolders(missingFoldersList)
    setSkippedFilesQueue((prev) => (bypassFilter ? [] : [...prev, ...newlySkipped]))
    setScannedDrafts((prev) =>
      scanCriteria.deduplicateSameFolderDecisions
        ? dedupFolderDecisions([...prev, ...uniqueParsedList]).result
        : [...prev, ...uniqueParsedList]
    )
    setScanProgress({
      active: false,
      current: targetPdfs.length,
      total: targetPdfs.length,
      message: '',
      skippedNonMatching: extraSkippedCount + newlySkipped.length,
    })

    const totalReadUrls = uniqueParsedList.reduce((acc, d) => acc + d.urls.length, 0)
    if (uniqueParsedList.length > 0) {
      const dupInfo =
        removedInBatch > 0 ? ` (${removedInBatch} aynı klasör içi mükerrer karar gizlendi)` : ''
      message.success(
        `${uniqueParsedList.length} adet karar PDF'i tarandı, toplam ${totalReadUrls} adet URL okundu${dupInfo}.`
      )
    } else {
      message.warning('Taranan dosyalarda geçerli Sulh Ceza karar URL listesi bulunamadı.')
    }
  }

  // Sürükle-bırak klasör/PDF işleyici (260+ karakter kurtarma destekli)
  const handleDropFoldersOrFiles = async (e: React.DragEvent<HTMLElement>) => {
    e.preventDefault()
    e.stopPropagation()
    setIsDragOver(false)

    setScanProgress({
      active: true,
      current: 0,
      total: 0,
      message: 'Bırakılan klasör ve dosyalar taranıyor...',
      skippedNonMatching: 0,
    })

    try {
      const dropRes = await getDetailedDropResult(e)
      const udfFiles = dropRes.rootStatuses.flatMap((st) =>
        st.docxFiles.filter((f) => f.name.toLowerCase().endsWith('.udf'))
      )
      const collectedFiles = [...dropRes.allFiles, ...udfFiles]

      // 260+ karakter sınırına takılan klasörleri sunucu üzerinden kurtar
      const missingFolders = dropRes.rootStatuses
        .filter((st) => st.isDirectory && st.pdfFiles.length === 0 && st.docxFiles.length === 0)
        .map((st) => st.rootName)

      if (missingFolders.length > 0) {
        try {
          const recRes = await axios.post('/api/onl/recover-dropped-folders', {
            allFolderNames: dropRes.rootStatuses.map((s) => s.rootName),
            missingFolderNames: missingFolders,
            networkHints: dropRes.networkHints,
          })
          if (Array.isArray(recRes.data?.recovered)) {
            for (const folderItem of recRes.data.recovered) {
              if (Array.isArray(folderItem.files)) {
                for (const f of folderItem.files) {
                  if (f.base64 && /\.(pdf|udf)$/i.test(f.name || '')) {
                    collectedFiles.push(base64ToPdfFile(f.base64, f.name, f.fullPath))
                  }
                }
              }
            }
          }
        } catch {}
      }

      const rootFolderNames = dropRes.rootStatuses
        .filter((st) => st.isDirectory)
        .map((st) => st.rootName)

      await runPdfScanBatch(collectedFiles, { rootFolderNames })
    } catch (err: any) {
      setScanProgress({ active: false, current: 0, total: 0, message: '', skippedNonMatching: 0 })
      message.error('Dosyalar okunurken hata oluştu: ' + (err?.message || ''))
    }
  }

  // Ağ / Sunucu klasör yolundan tarama
  const handleScanNetworkFolder = async () => {
    const trimmed = networkFolderPath.trim()
    if (!trimmed) {
      message.warning('Lütfen taranacak klasör veya ağ yolunu giriniz.')
      return
    }

    setScanProgress({
      active: true,
      current: 0,
      total: 0,
      message: 'Klasördeki karar PDF dosyaları listeleniyor...',
      skippedNonMatching: 0,
    })

    try {
      const res = await axios.post('/api/onl/scan-pdf-folder', {
        folderPath: trimmed,
        filterMode: scanFilterMode,
        onlyEngellemePrefix: scanFilterMode === 'prefix',
      })

      const serverFiles: any[] = Array.isArray(res.data?.files) ? res.data.files : []
      const serverSkipped = Number(res.data?.skippedByPrefixCount || 0)
      const serverFolderStats = Array.isArray(res.data?.folderStats) ? res.data.folderStats : []

      const browserFiles: File[] = []
      for (const sf of serverFiles) {
        if (sf.base64 && sf.name) {
          const f = base64ToPdfFile(sf.base64, sf.name, sf.fullPath)
          if (sf.folderRel) {
            ;(f as any).serverFolderRel = sf.folderRel
          }
          browserFiles.push(f)
        }
      }

      await runPdfScanBatch(browserFiles, {
        extraSkippedCount: serverSkipped,
        serverFolderStats,
      })
    } catch (err: any) {
      setScanProgress({ active: false, current: 0, total: 0, message: '', skippedNonMatching: 0 })
      message.error(err?.response?.data?.error || err?.message || 'Klasör taranamadı.')
    }
  }

  // Önizleme seçili taslak ve Blob URL yönetimi
  const previewDraftIndex = useMemo(
    () => (previewDraftId ? scannedDrafts.findIndex((d) => d.draftId === previewDraftId) : -1),
    [scannedDrafts, previewDraftId]
  )
  const previewDraft = previewDraftIndex >= 0 ? scannedDrafts[previewDraftIndex] : null

  useEffect(() => {
    if (!previewDraft?.sourceFile || !/\.pdf$/i.test(previewDraft.fileName)) {
      setPreviewBlobUrl(null)
      return
    }
    const url = URL.createObjectURL(previewDraft.sourceFile)
    setPreviewBlobUrl(url)
    return () => {
      URL.revokeObjectURL(url)
    }
  }, [previewDraft])

  // Karar bulunamayan klasörü Windows Gezgini'nde aç
  const handleOpenNoDecisionFolder = async (item: {
    folder: string
    fullPath?: string
    reason: string
  }) => {
    try {
      const res = await axios.post('/api/onl/open-folder', {
        fullPath: item.fullPath,
        relativePath: item.folder,
        baseFolderPath: networkFolderPath,
      })
      if (res.data?.openedPath) {
        message.success(`Klasör açıldı: ${res.data.openedPath}`)
      }
    } catch (err: any) {
      message.warning(
        err?.response?.data?.error ||
          `Klasör açılamadı: ${item.fullPath || item.folder}`
      )
    }
  }

  // Taranan bir kararı listeden tamamen dışla (çıkar)
  const excludeDraft = (draftId: string) => {
    setScannedDrafts((prev) => {
      const idx = prev.findIndex((d) => d.draftId === draftId)
      const next = prev.filter((d) => d.draftId !== draftId)
      if (previewDraftId === draftId) {
        if (next.length === 0) {
          setPreviewDraftId(null)
        } else {
          const nextIdx = Math.min(idx, next.length - 1)
          setPreviewDraftId(next[nextIdx].draftId)
        }
      }
      return next
    })
  }

  // Taslaktaki karar alanlarını güncelle
  const updateDraft = (draftId: string, patch: Partial<ScannedDecisionDraft>) => {
    setScannedDrafts((prev) =>
      prev.map((d) => (d.draftId === draftId ? { ...d, ...patch } : d))
    )
  }

  const updateDraftUrlStatus = (
    draftId: string,
    urlIndex: number,
    newDurum: EngellemeKararDurumu
  ) => {
    setScannedDrafts((prev) =>
      prev.map((d) => {
        if (d.draftId !== draftId) return d
        const nextUrls = d.urls.map((u, idx) => (idx === urlIndex ? { ...u, durum: newDurum } : u))
        return { ...d, urls: nextUrls }
      })
    )
  }

  const setAllDraftUrlsStatus = (draftId: string, newDurum: EngellemeKararDurumu) => {
    setScannedDrafts((prev) =>
      prev.map((d) => {
        if (d.draftId !== draftId) return d
        return { ...d, urls: d.urls.map((u) => ({ ...u, durum: newDurum })) }
      })
    )
  }

  const updateDraftUrlKonu = (draftId: string, urlIndex: number, newKonu: string) => {
    setScannedDrafts((prev) =>
      prev.map((d) => {
        if (d.draftId !== draftId) return d
        const nextUrls = d.urls.map((u, idx) => (idx === urlIndex ? { ...u, konusu: newKonu } : u))
        return { ...d, urls: nextUrls }
      })
    )
  }

  const removeDraftUrl = (draftId: string, urlIndex: number) => {
    setScannedDrafts((prev) =>
      prev.map((d) => {
        if (d.draftId !== draftId) return d
        return { ...d, urls: d.urls.filter((_, idx) => idx !== urlIndex) }
      })
    )
  }

  // Taslakları düz kayıt listesine dönüştür (karar içi sıralı satırları korur, veritabanında mevcut olanları atlar)
  const buildRecordsFromSelectedDrafts = (checkDuplicates: boolean) => {
    const out: ErisimEngeliTakibiRecord[] = []
    let skippedDupCount = 0
    const seenDraftSigs = new Set<string>()
    const ekleyenAd = user?.full_name || 'Bilinmeyen'
    const nowStr = dayjs().format('DD.MM.YYYY HH:mm:ss')

    for (const d of scannedDrafts) {
      if (!d.selected || d.urls.length === 0) continue
      const formattedDate = formatTarihGGAAYYYY(d.kararTarihi) || dayjs().format('DD.MM.YYYY')
      const cleanDis = d.disNo.trim()
      const cleanIl = d.ilAdi.trim() || DEFAULT_IL_ADI
      const cleanKonu = d.konusu.trim() || 'Diğer'

      // Aynı kararın kendi içindeki sıralı satırlarını (ör. 45/45) koru; sadece farklı taslak/dosya çakışmalarını engelle
      const batchForThisDraft = new Set<string>()
      for (const u of d.urls) {
        const sig = makeDuplicateSignature(cleanDis, u.url)
        if (checkDuplicates && (existingSignatureSet.has(sig) || seenDraftSigs.has(sig))) {
          skippedDupCount++
          continue
        }
        batchForThisDraft.add(sig)

        out.push({
          id: `eet_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 8)}`,
          il_adi: cleanIl,
          konusu: (u.konusu || cleanKonu).trim() || 'Diğer',
          talep_edilen: u.url,
          onaylanan: u.durum === 'onaylanan' ? 'X' : '',
          ret_olan: u.durum === 'ret' ? 'X' : '',
          durum: u.durum,
          tarih: formattedDate,
          dis_no: cleanDis,
          sira_no: u.siraNo,
          kaynak_pdf: d.fileName,
          ekleyen: ekleyenAd,
          kayit_zamani: nowStr,
        })
      }
      batchForThisDraft.forEach((s) => seenDraftSigs.add(s))
    }

    return { records: out, skippedDupCount }
  }

  // Tarananları Erişim Engeli Takibi tablosuna kaydet
  const handleSaveScannedToTable = async (openSyncAfter = false) => {
    const { records, skippedDupCount } = buildRecordsFromSelectedDrafts(skipDuplicates)
    if (records.length === 0) {
      if (skippedDupCount > 0) {
        message.info(`Seçili tüm URL'ler (${skippedDupCount} adet) zaten tabloda kayıtlı.`)
      } else {
        message.warning('Kaydedilecek seçili karar / URL bulunamadı.')
      }
      return
    }

    setSavingScanned(true)
    try {
      await axios.post(`/api/collection/${COLL_KEY}/bulk`, {
        items: records,
        prepend: true,
        kullanici: user?.full_name || 'Bilinmeyen',
      })

      const dupInfo = skippedDupCount > 0 ? ` (${skippedDupCount} mükerrer URL atlandı)` : ''
      message.success(
        `${records.length} adet URL kaydı Erişim Engeli Takibi tablosuna kaydedildi${dupInfo}.`
      )

      setScanModalOpen(false)
      setScannedDrafts([])
      await fetchPage(false)

      if (openSyncAfter) {
        setSyncSourceRecords(records)
        setSyncModalOpen(true)
      }
    } catch (err: any) {
      message.error('Kaydetme başarısız: ' + (err?.response?.data?.error || err.message))
    } finally {
      setSavingScanned(false)
    }
  }

  // Tarama ekranından doğrudan Örnek Excel olarak indir
  const handleDirectExportFromScan = async () => {
    const { records } = buildRecordsFromSelectedDrafts(false)
    if (records.length === 0) {
      message.warning('Excel oluşturmak için en az bir URL içeren karar seçilmelidir.')
      return
    }
    await exportErisimEngeliExcel(records)
    message.success(`${records.length} URL satırı örnek Excel formatında indirildi.`)
  }

  // ─── Ana Tablodan Excel İndir & İçe Aktar ──────────────────────────────────
  const handleExportTableExcel = async () => {
    setExportingExcel(true)
    try {
      let targetRecords: any[] = []
      if (selectedRowKeys.length > 0) {
        const all = await fetchAllMatchingRecords()
        const keySet = new Set(selectedRowKeys.map(String))
        targetRecords = all.filter((r) => keySet.has(String(r.id ?? r.key)))
      } else {
        targetRecords = await fetchAllMatchingRecords()
      }

      if (targetRecords.length === 0) {
        message.warning('Dışa aktarılacak kayıt bulunamadı.')
        return
      }

      let customPeriod: string | undefined
      if (dateRange?.[0] && dateRange?.[1]) {
        customPeriod = `${dateRange[0].format('DD.MM.YYYY')}-${dateRange[1].format('DD.MM.YYYY')}`
      }

      await exportErisimEngeliExcel(targetRecords, { customPeriodLabel: customPeriod })
      message.success(`${targetRecords.length} adet kayıt örnek Excel şablonuna göre indirildi.`)
    } catch (err: any) {
      message.error('Excel oluşturulamadı: ' + (err?.message || ''))
    } finally {
      setExportingExcel(false)
    }
  }

  const handleImportExcelFile = async (file: File) => {
    try {
      setLoading(true)
      const parsed = await parseErisimEngeliExcelFile(file)
      if (parsed.length === 0) {
        message.warning('Excel dosyasında geçerli URL satırı bulunamadı.')
        return
      }

      const existingSigs = await loadExistingSignatures()
      const ekleyenAd = user?.full_name || 'Bilinmeyen'
      const nowStr = dayjs().format('DD.MM.YYYY HH:mm:ss')
      const toInsert: ErisimEngeliTakibiRecord[] = []
      let dupCount = 0

      for (const item of parsed) {
        const sig = makeDuplicateSignature(item.dis_no, item.talep_edilen)
        if (existingSigs.has(sig)) {
          dupCount++
          continue
        }
        existingSigs.add(sig)
        toInsert.push({
          ...item,
          id: `eet_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 8)}`,
          il_adi: item.il_adi || DEFAULT_IL_ADI,
          tarih: formatTarihGGAAYYYY(item.tarih),
          ekleyen: ekleyenAd,
          kayit_zamani: nowStr,
        })
      }

      if (toInsert.length === 0) {
        message.info(`Excel'deki tüm kayıtlar (${dupCount} satır) zaten sistemde mevcut.`)
        return
      }

      await axios.post(`/api/collection/${COLL_KEY}/bulk`, {
        items: toInsert,
        prepend: true,
        kullanici: ekleyenAd,
      })

      message.success(
        `${toInsert.length} adet satır Excel'den aktarıldı${
          dupCount > 0 ? ` (${dupCount} mükerrer atlandı)` : ''
        }.`
      )
      fetchPage(false)
    } catch (err: any) {
      message.error('Excel içe aktarma hatası: ' + (err?.message || ''))
    } finally {
      setLoading(false)
    }
  }

  // ─── Erişim Engelleme ile Eşleştir Açılışı ─────────────────────────────────
  const handleOpenSyncModal = async () => {
    try {
      setLoading(true)
      const all = await fetchAllMatchingRecords()
      let target = all
      if (selectedRowKeys.length > 0) {
        const keySet = new Set(selectedRowKeys.map(String))
        target = all.filter((r) => keySet.has(String(r.id ?? r.key)))
      }
      if (target.length === 0) {
        message.warning('Eşleştirilecek kayıt bulunamadı.')
        return
      }
      setSyncSourceRecords(target)
      setSyncModalOpen(true)
    } catch {
      message.error('Kayıtlar hazırlanamadı.')
    } finally {
      setLoading(false)
    }
  }

  // ─── Manuel Kaydet / Güncelle / Sil / Hızlı Onay-Ret Değiştir ──────────────
  const handleSaveManual = async (values: any) => {
    try {
      const durum: EngellemeKararDurumu = values.durum === 'ret' ? 'ret' : 'onaylanan'
      const rec: ErisimEngeliTakibiRecord = {
        il_adi: (values.il_adi || DEFAULT_IL_ADI).trim(),
        konusu: values.konusu || 'Diğer',
        talep_edilen: String(values.talep_edilen || '').trim(),
        onaylanan: durum === 'onaylanan' ? 'X' : '',
        ret_olan: durum === 'ret' ? 'X' : '',
        durum,
        tarih: values.tarih ? values.tarih.format('DD.MM.YYYY') : dayjs().format('DD.MM.YYYY'),
        dis_no: normalizeDisNoKey(values.dis_no) || String(values.dis_no || '').trim(),
        ekleyen: user?.full_name || 'Bilinmeyen',
        kayit_zamani: dayjs().format('DD.MM.YYYY HH:mm:ss'),
      }

      if (editingId) {
        await axios.put(`/api/collection/${COLL_KEY}/${editingId}`, {
          data: rec,
          kullanici: user?.full_name || 'Bilinmeyen',
        })
        message.success('Kayıt güncellendi.')
      } else {
        await axios.post(`/api/collection/${COLL_KEY}`, {
          data: rec,
          prepend: true,
          kullanici: user?.full_name || 'Bilinmeyen',
        })
        message.success('Yeni kayıt eklendi.')
      }

      setEditModalOpen(false)
      setEditingId(null)
      form.resetFields()
      fetchPage(false)
    } catch (err: any) {
      message.error('İşlem başarısız: ' + (err?.response?.data?.error || err.message))
    }
  }

  const handleToggleRowDurum = async (record: any, nextDurum: EngellemeKararDurumu) => {
    const id = record.id ?? record.key
    try {
      const patch = {
        durum: nextDurum,
        onaylanan: nextDurum === 'onaylanan' ? 'X' : '',
        ret_olan: nextDurum === 'ret' ? 'X' : '',
      }
      setData((prev) => prev.map((d) => ((d.id ?? d.key) === id ? { ...d, ...patch } : d)))
      await axios.put(`/api/collection/${COLL_KEY}/${id}`, {
        data: patch,
        kullanici: user?.full_name || 'Bilinmeyen',
      })
      fetchPage(true)
    } catch {
      message.error('Durum güncellenemedi.')
      fetchPage(false)
    }
  }

  const handleDelete = async (id: string) => {
    try {
      await axios.delete(`/api/collection/${COLL_KEY}/${id}`, {
        data: { kullanici: user?.full_name || 'Bilinmeyen' },
      })
      setSelectedRowKeys((prev) => prev.filter((k) => k !== id))
      message.success('Kayıt silindi.')
      fetchPage(false)
    } catch (err: any) {
      message.error('Silme başarısız: ' + (err?.response?.data?.error || err.message))
    }
  }

  const handleBulkDelete = async (targetKeys: React.Key[]) => {
    if (!targetKeys.length) return
    try {
      await axios.post(`/api/collection/${COLL_KEY}/bulk-delete`, {
        ids: targetKeys,
        kullanici: user?.full_name || 'Bilinmeyen',
      })
      setSelectedRowKeys([])
      message.success(`${targetKeys.length} adet kayıt silindi.`)
      fetchPage(false)
    } catch (err: any) {
      message.error('Toplu silme başarısız: ' + (err?.response?.data?.error || err.message))
    }
  }

  const handleSelectAllMatching = async () => {
    try {
      const params = buildQueryParams(1, 1000)
      const res = await axios.get(`/api/query/${COLL_KEY}/ids?${params.toString()}`)
      if (Array.isArray(res.data)) {
        setSelectedRowKeys(res.data)
        message.info(`Filtreye uyan ${res.data.length} kayıt seçildi.`)
      }
    } catch {
      message.error('Kayıt kimlikleri alınamadı.')
    }
  }

  // ─── Tablo Sütunları (Örnek Excel Düzeniyle Birebir Uyumlu) ────────────────
  const columns = [
    {
      title: 'İl Adı',
      dataIndex: 'il_adi',
      width: 90,
      render: (v: string) => (
        <span style={{ fontWeight: 600, fontSize: 12, color: 'var(--text-primary)' }}>
          {v || DEFAULT_IL_ADI}
        </span>
      ),
    },
    {
      title: 'Konusu',
      dataIndex: 'konusu',
      width: 235,
      render: (v: string) => (
        <Tooltip title={v || 'Diğer'}>
          <Tag
            color="gold"
            style={{
              margin: 0,
              maxWidth: '100%',
              whiteSpace: 'normal',
              wordBreak: 'break-word',
              lineHeight: '1.35',
              padding: '2px 7px',
              display: 'inline-block',
            }}
          >
            {v || 'Diğer'}
          </Tag>
        </Tooltip>
      ),
    },
    {
      title: 'Talep Edilen (URL)',
      dataIndex: 'talep_edilen',
      ellipsis: true,
      render: (v: string) => (
        <Tooltip title={v}>
          <a
            href={v}
            target="_blank"
            rel="noreferrer"
            style={{ color: '#4096ff', fontSize: 12.5, fontFamily: 'monospace' }}
          >
            {v}
          </a>
        </Tooltip>
      ),
    },
    {
      title: 'Onaylanan',
      key: 'onaylanan',
      width: 95,
      align: 'center' as const,
      render: (_: any, r: any) => {
        const isOnay = r.durum !== 'ret'
        return (
          <Tag
            color={isOnay ? 'success' : 'default'}
            style={{ cursor: 'pointer', minWidth: 34, textAlign: 'center', fontWeight: 700 }}
            onClick={() => !isOnay && handleToggleRowDurum(r, 'onaylanan')}
          >
            {isOnay ? 'X' : '—'}
          </Tag>
        )
      },
    },
    {
      title: 'Ret Olan',
      key: 'ret_olan',
      width: 85,
      align: 'center' as const,
      render: (_: any, r: any) => {
        const isRet = r.durum === 'ret'
        return (
          <Tag
            color={isRet ? 'error' : 'default'}
            style={{ cursor: 'pointer', minWidth: 34, textAlign: 'center', fontWeight: 700 }}
            onClick={() => !isRet && handleToggleRowDurum(r, 'ret')}
          >
            {isRet ? 'X' : '—'}
          </Tag>
        )
      },
    },
    {
      title: 'Tarih',
      dataIndex: 'tarih',
      width: 105,
      align: 'center' as const,
      render: (v: string) => (
        <span style={{ fontSize: 12, color: 'var(--text-primary)', fontFamily: 'monospace' }}>
          {formatTarihGGAAYYYY(v) || '—'}
        </span>
      ),
    },
    {
      title: 'D.İş Numarası',
      dataIndex: 'dis_no',
      width: 125,
      align: 'center' as const,
      render: (v: string) => (
        <span style={{ fontFamily: 'monospace', fontWeight: 700, fontSize: 12.5 }}>
          {v || '—'}
        </span>
      ),
    },
    {
      title: 'Eşleşme',
      key: 'eslesme',
      width: 115,
      align: 'center' as const,
      render: (_: any, r: any) => {
        const dk = normalizeDisNoKey(r.dis_no)
        const isMatched = dk && matchedDisKeys.has(dk)
        return isMatched ? (
          <Tooltip title="Erişim Engelleme tablosunda bu D.İş numarası kayıtlı">
            <Tag color="success" style={{ margin: 0 }}>
              Eşleşti
            </Tag>
          </Tooltip>
        ) : (
          <Tooltip title="Erişim Engelleme ile Eşleştir butonundan aktarabilirsiniz">
            <Tag style={{ margin: 0, opacity: 0.75 }}>Eşleşmedi</Tag>
          </Tooltip>
        )
      },
    },
    {
      title: '',
      key: 'actions',
      width: 76,
      render: (_: any, r: any) => (
        <Space size={4}>
          <Button
            type="text"
            size="small"
            icon={<EditOutlined />}
            onClick={() => {
              setEditingId(r.id ?? r.key)
              const formattedDate = formatTarihGGAAYYYY(r.tarih)
              form.setFieldsValue({
                il_adi: r.il_adi || DEFAULT_IL_ADI,
                konusu: r.konusu || 'Diğer',
                talep_edilen: r.talep_edilen,
                durum: r.durum === 'ret' ? 'ret' : 'onaylanan',
                tarih: formattedDate ? dayjs(formattedDate, 'DD.MM.YYYY') : dayjs(),
                dis_no: r.dis_no || '',
              })
              setEditModalOpen(true)
            }}
          />
          {isAdminOrChief && (
            <Popconfirm
              title="Kaydı Sil"
              description="Bu URL kaydını silmek istediğinize emin misiniz?"
              okText="Evet, Sil"
              cancelText="İptal"
              okButtonProps={{ danger: true }}
              onConfirm={() => handleDelete(r.id ?? r.key)}
            >
              <Button type="text" size="small" danger icon={<DeleteOutlined />} />
            </Popconfirm>
          )}
        </Space>
      ),
    },
  ]

  // Tarama önizleme istatistikleri
  const scanStats = useMemo(() => {
    const selectedDrafts = scannedDrafts.filter((d) => d.selected)
    const totalUrls = selectedDrafts.reduce((acc, d) => acc + d.urls.length, 0)
    let dupUrls = 0
    for (const d of selectedDrafts) {
      for (const u of d.urls) {
        if (existingSignatureSet.has(makeDuplicateSignature(d.disNo, u.url))) {
          dupUrls++
        }
      }
    }
    return {
      pdfCount: scannedDrafts.length,
      selectedPdfCount: selectedDrafts.length,
      totalUrls,
      dupUrls,
    }
  }, [scannedDrafts, existingSignatureSet])

  return (
    <div className="fade-in">
      {/* Üst Başlık ve Ana Aksiyonlar */}
      <div className="page-header" style={{ flexWrap: 'wrap', gap: 12 }}>
        <div>
          <h1 className="page-header__title" style={{ color: '#fa8c16' }}>
            🛡️ Erişim Engeli Takibi
          </h1>
          <p className="page-header__subtitle">
            Sulh Ceza Hakimliği D.İş Kararları & URL Bazlı Erişim Engeli Arşivi — {totalCount} URL
            kaydı
          </p>
        </div>

        <Space wrap>
          <Button
            type="primary"
            icon={<FolderOpenOutlined />}
            style={{ background: '#fa8c16', borderColor: '#fa8c16', fontWeight: 600 }}
            onClick={() => {
              loadExistingSignatures()
              setScanModalOpen(true)
            }}
          >
            Klasör / PDF Tara
          </Button>

          <input
            ref={excelImportInputRef}
            type="file"
            accept=".xlsx,.xls,.csv"
            style={{ display: 'none' }}
            onChange={(e) => {
              const f = e.target.files?.[0]
              if (f) handleImportExcelFile(f)
              e.target.value = ''
            }}
          />
          <Button
            icon={<UploadOutlined />}
            onClick={() => excelImportInputRef.current?.click()}
          >
            Excel'den İçe Aktar
          </Button>

          <Button
            icon={<FileExcelOutlined />}
            loading={exportingExcel}
            style={{ borderColor: '#238636', color: '#3fb950' }}
            onClick={handleExportTableExcel}
          >
            Örnek Excel İndir {selectedRowKeys.length > 0 ? `(${selectedRowKeys.length})` : ''}
          </Button>

          <Button
            icon={<PlusOutlined />}
            onClick={() => {
              setEditingId(null)
              form.resetFields()
              form.setFieldsValue({
                il_adi: DEFAULT_IL_ADI,
                konusu: 'Yasadışı Bahis',
                durum: 'onaylanan',
                tarih: dayjs(),
              })
              setEditModalOpen(true)
            }}
          >
            Manuel Ekle
          </Button>
        </Space>
      </div>

      {/* Özet Kartlar */}
      <Row gutter={[12, 12]} style={{ marginBottom: 20 }}>
        {[
          {
            title: 'Tekil Karar (D.İş)',
            value: summaryCounts.uniqueDisCount,
            color: '#fa8c16',
          },
          {
            title: 'Toplam Talep Edilen URL',
            value: summaryCounts.totalUrls,
            color: '#1668dc',
          },
          {
            title: 'Onaylanan (X)',
            value: summaryCounts.onaylananCount,
            color: '#52c41a',
          },
          {
            title: 'Ret Olan (X)',
            value: summaryCounts.retCount,
            color: '#f5222d',
          },
        ].map((s) => (
          <Col xs={12} md={6} key={s.title}>
            <div
              className="stat-card"
              style={
                {
                  '--card-accent': s.color,
                  '--card-accent-bg': `${s.color}18`,
                } as React.CSSProperties
              }
            >
              <div className="stat-card__value" style={{ color: s.color, fontSize: 24 }}>
                {s.value}
              </div>
              <div className="stat-card__label">{s.title}</div>
            </div>
          </Col>
        ))}
      </Row>

      {/* Ana Veri Tablosu */}
      <div className="data-table-wrapper">
        <div
          className="table-toolbar"
          style={{
            display: 'flex',
            justifyContent: 'space-between',
            alignItems: 'center',
            flexWrap: 'wrap',
            gap: 12,
          }}
        >
          <Space wrap>
            <Input
              prefix={<SearchOutlined style={{ color: 'var(--text-muted)' }} />}
              placeholder="URL, D.İş No (2026/745) veya konu ara..."
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              style={{ width: 270 }}
              allowClear
            />
            <Select
              placeholder="Konusu"
              value={konuFilter}
              onChange={(v) => {
                setKonuFilter(v)
                setCurrentPage(1)
              }}
              allowClear
              showSearch
              style={{ width: 220 }}
            >
              {konuOptions.map((k) => (
                <Option key={k} value={k}>
                  {k}
                </Option>
              ))}
            </Select>
            <Select
              placeholder="Onay / Ret"
              value={durumFilter}
              onChange={(v) => {
                setDurumFilter(v)
                setCurrentPage(1)
              }}
              allowClear
              style={{ width: 140 }}
            >
              <Option value="onaylanan">Onaylanan (X)</Option>
              <Option value="ret">Ret Olan (X)</Option>
            </Select>
            <RangePicker
              format="DD.MM.YYYY"
              placeholder={['Başlangıç', 'Bitiş']}
              value={dateRange as any}
              onChange={(vals) => {
                setDateRange(vals as any)
                setCurrentPage(1)
              }}
              style={{ width: 230 }}
            />
          </Space>

          <div
            style={{
              display: 'flex',
              alignItems: 'center',
              gap: 8,
              flexWrap: 'wrap',
              marginLeft: 'auto',
            }}
          >
            {isAdminOrChief && totalCount > 0 && (
              <>
                {selectedRowKeys.length > 0 ? (
                  <>
                    <Tag color="orange" style={{ margin: 0, fontWeight: 600 }}>
                      {selectedRowKeys.length} satır seçildi
                    </Tag>
                    <Button size="small" onClick={() => setSelectedRowKeys([])}>
                      Seçimi Kaldır
                    </Button>
                    <Popconfirm
                      title="Seçilen Kayıtları Sil"
                      description={`Seçili ${selectedRowKeys.length} adet URL kaydını silmek istediğinize emin misiniz?`}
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
                    <Button size="small" icon={<CheckOutlined />} onClick={handleSelectAllMatching}>
                      Tümünü Seç ({totalCount})
                    </Button>
                    <Popconfirm
                      title="Listelenen Tüm Kayıtları Sil"
                      description={`Filtreye uyan ${totalCount} adet kaydın tamamını silmek istediğinize emin misiniz?`}
                      onConfirm={async () => {
                        const params = buildQueryParams(1, 1000)
                        const res = await axios.get(`/api/query/${COLL_KEY}/ids?${params.toString()}`)
                        if (Array.isArray(res.data) && res.data.length > 0) {
                          handleBulkDelete(res.data)
                        }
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
              accentColor="#fa8c16"
            />
          </div>
        </div>

        <Table
          dataSource={data}
          columns={columns}
          loading={loading}
          rowKey={(r) => r.id ?? r.key}
          rowSelection={{
            selectedRowKeys,
            onChange: (keys) => setSelectedRowKeys(keys),
            preserveSelectedRowKeys: true,
          }}
          size="small"
          scroll={{ x: 960 }}
          pagination={{
            current: currentPage,
            total: totalCount,
            pageSize: pageSize === 'all' ? Math.max(1, totalCount) : pageSize,
            showSizeChanger: true,
            pageSizeOptions: ['15', '25', '50', '100', '250', '500'],
            locale: { items_per_page: '/ sayfa' },
            onChange: (page, size) => {
              setCurrentPage(page)
              const currentNumericSize = pageSize === 'all' ? totalCount : pageSize
              if (size && size !== currentNumericSize) {
                handlePageSizeChange(size)
              }
            },
            showTotal: (t, range) =>
              `Toplam ${t} URL kaydı (${range[0]}-${range[1]} arası gösteriliyor)`,
          }}
        />
      </div>

      {/* ─── KLASÖR / PDF KARAR TARAMA MODÜLÜ PENCERESİ ─────────────────────── */}
      <Modal
        title={
          <Space>
            <FilePdfOutlined style={{ color: '#fa8c16' }} />
            <span>Karar PDF Klasör Tarama Modülü (Internet_iceriğinin_engellenmesi_...)</span>
          </Space>
        }
        open={scanModalOpen}
        onCancel={() => {
          if (!scanProgress.active) setScanModalOpen(false)
        }}
        width={1160}
        footer={
          <div
            style={{
              display: 'flex',
              justifyContent: 'space-between',
              alignItems: 'center',
              flexWrap: 'wrap',
              gap: 8,
            }}
          >
            <Space wrap>
              {scannedDrafts.length > 0 && (
                <>
                  <Button
                    size="small"
                    danger
                    onClick={() => {
                      setScannedDrafts([])
                      setNoDecisionFolders([])
                      setSkippedFilesQueue([])
                    }}
                    disabled={scanProgress.active || savingScanned}
                  >
                    Listeyi Temizle
                  </Button>
                  <Checkbox
                    checked={skipDuplicates}
                    onChange={(e) => setSkipDuplicates(e.target.checked)}
                  >
                    Tabloda kayıtlı mükerrer URL'leri atla ({scanStats.dupUrls} mükerrer)
                  </Checkbox>
                </>
              )}
            </Space>

            <Space wrap>
              <Button onClick={() => setScanModalOpen(false)} disabled={scanProgress.active}>
                Kapat
              </Button>
              {scannedDrafts.length > 0 && (
                <>
                  <Button
                    icon={<DownloadOutlined />}
                    onClick={handleDirectExportFromScan}
                    disabled={scanStats.totalUrls === 0 || savingScanned}
                  >
                    Örnek Excel Olarak İndir ({scanStats.totalUrls} URL)
                  </Button>
                  <Button
                    icon={<SwapOutlined />}
                    loading={savingScanned}
                    disabled={scanStats.totalUrls === 0}
                    onClick={() => handleSaveScannedToTable(true)}
                  >
                    Tabloya Kaydet & Eşleştirmeyi Aç
                  </Button>
                  <Button
                    type="primary"
                    icon={<CheckOutlined />}
                    loading={savingScanned}
                    disabled={scanStats.totalUrls === 0}
                    style={{ background: '#fa8c16', borderColor: '#fa8c16', fontWeight: 600 }}
                    onClick={() => handleSaveScannedToTable(false)}
                  >
                    Erişim Engeli Takibi Tablosuna Kaydet ({scanStats.totalUrls} URL)
                  </Button>
                </>
              )}
            </Space>
          </div>
        }
      >
        {/* Tarama Üst Ayarları */}
        <div
          style={{
            background: 'var(--bg-base)',
            border: '1px solid var(--border-color)',
            borderRadius: 8,
            padding: '12px 14px',
            marginBottom: 14,
          }}
        >
          <Row gutter={[12, 10]} align="middle">
            <Col xs={24} sm={4}>
              <div style={{ fontSize: 11, color: 'var(--text-secondary)', marginBottom: 4 }}>
                Varsayılan İl Adı
              </div>
              <Input
                size="small"
                value={defaultIlAdi}
                onChange={(e) => setDefaultIlAdi(e.target.value)}
                placeholder="TOKAT"
              />
            </Col>
            <Col xs={24} sm={7}>
              <div style={{ fontSize: 11, color: 'var(--text-secondary)', marginBottom: 4 }}>
                Konu Başlığı Ataması
              </div>
              <Select
                size="small"
                value={overrideKonu}
                onChange={(val) => {
                  setOverrideKonu(val)
                  if (val !== '__AUTO__' && scannedDrafts.length > 0) {
                    setScannedDrafts((prev) =>
                      prev.map((d) => ({
                        ...d,
                        konusu: val,
                        urls: d.urls.map((u) => ({ ...u, konusu: val })),
                      }))
                    )
                  }
                }}
                style={{ width: '100%' }}
              >
                <Option value="__AUTO__">🤖 Karar Metninden Otomatik Tespit Et</Option>
                {ERISIM_ENGELI_KONU_BASLIKLARI.map((k) => (
                  <Option key={k} value={k}>
                    📌 Tümüne Ata: {k}
                  </Option>
                ))}
              </Select>
            </Col>
            <Col xs={24} sm={isAdminOrChief ? 9 : 13}>
              <div style={{ fontSize: 11, color: 'var(--text-secondary)', marginBottom: 4 }}>
                Dosya Adı &amp; İçerik Tarama Modu
              </div>
              <Select
                size="small"
                value={scanFilterMode}
                onChange={(v: ScanFilterMode) => setScanFilterMode(v)}
                style={{ width: '100%' }}
              >
                <Option value="smart">
                  🧠 Akıllı Karar Tespiti (Değişik Dosya İsimleri Dahil)
                </Option>
                <Option value="prefix">
                  🏷️ Sadece Internet_Iceriginin_Engellenmesi İsimliler
                </Option>
                <Option value="all">📂 Klasördeki Tüm PDF&apos;leri Zorla Tara</Option>
              </Select>
            </Col>
            {isAdminOrChief && (
              <Col xs={24} sm={4}>
                <div style={{ fontSize: 11, color: 'var(--text-secondary)', marginBottom: 4 }}>
                  Özel Kurallar
                </div>
                <Button
                  size="small"
                  icon={<SettingOutlined />}
                  style={{ width: '100%' }}
                  onClick={() => {
                    setCriteriaDraft({
                      ...scanCriteria,
                      excludeContentPhrases: [...scanCriteria.excludeContentPhrases],
                      excludeExactFileNames: [...(scanCriteria.excludeExactFileNames || [])],
                      excludeFileNameTokens: [...scanCriteria.excludeFileNameTokens],
                    })
                    setNewContentPhrase('')
                    setNewExactFileName('')
                    setNewFileNameToken('')
                    setCriteriaModalOpen(true)
                  }}
                >
                  Kriterler ({scanCriteria.excludeContentPhrases.length})
                </Button>
              </Col>
            )}
          </Row>
        </div>

        {/* Klasör / Ağ Seçim Sekmeleri */}
        <Tabs
          activeKey={scanTab}
          onChange={(k) => setScanTab(k as any)}
          type="card"
          size="small"
          items={[
            {
              key: 'picker',
              label: (
                <span>
                  <FolderOpenOutlined style={{ marginRight: 6 }} />
                  Klasör Seç / Sürükle & Bırak
                </span>
              ),
              children: (
                <div>
                  {/* Gizli Klasör Seçici */}
                  <input
                    ref={folderInputRef}
                    type="file"
                    multiple
                    // @ts-expect-error webkitdirectory tarayıcı klasör seçimi özniteliğidir
                    webkitdirectory=""
                    directory=""
                    style={{ display: 'none' }}
                    onChange={(e) => {
                      const files = e.target.files ? Array.from(e.target.files) : []
                      if (files.length > 0) runPdfScanBatch(files)
                      e.target.value = ''
                    }}
                  />
                  {/* Gizli Çoklu PDF/UDF Seçici */}
                  <input
                    ref={pdfFilesInputRef}
                    type="file"
                    multiple
                    accept=".pdf,.udf"
                    style={{ display: 'none' }}
                    onChange={(e) => {
                      const files = e.target.files ? Array.from(e.target.files) : []
                      if (files.length > 0) runPdfScanBatch(files, { bypassFilter: true })
                      e.target.value = ''
                    }}
                  />

                  <div
                    style={{
                      display: 'flex',
                      gap: 10,
                      flexWrap: 'wrap',
                      alignItems: 'center',
                      marginBottom: 10,
                    }}
                  >
                    <Button
                      type="primary"
                      icon={<FolderOpenOutlined />}
                      style={{ background: '#fa8c16', borderColor: '#fa8c16' }}
                      disabled={scanProgress.active}
                      onClick={() => folderInputRef.current?.click()}
                    >
                      📁 Klasör Seç (Alt Klasörler Dahil Tarar)
                    </Button>
                    <Button
                      icon={<FilePdfOutlined />}
                      disabled={scanProgress.active}
                      onClick={() => pdfFilesInputRef.current?.click()}
                    >
                      Tekil / Çoklu PDF Seç
                    </Button>
                    <span style={{ fontSize: 12, color: 'var(--text-secondary)' }}>
                      Seçilen klasördeki karar PDF'lerinden 1..N sıralı URL'ler, D.İş No ve karar
                      verildi tarihi otomatik okunur.
                    </span>
                  </div>

                  <div
                    onClick={() => !scanProgress.active && folderInputRef.current?.click()}
                    onDragOver={(e) => {
                      e.preventDefault()
                      e.stopPropagation()
                      if (!isDragOver) setIsDragOver(true)
                    }}
                    onDragLeave={(e) => {
                      e.preventDefault()
                      e.stopPropagation()
                      setIsDragOver(false)
                    }}
                    onDrop={handleDropFoldersOrFiles}
                    style={{
                      background: isDragOver ? 'rgba(250, 140, 22, 0.12)' : 'var(--bg-base)',
                      border: isDragOver
                        ? '1.5px dashed #fa8c16'
                        : '1.5px dashed var(--border-color)',
                      borderRadius: 8,
                      padding: '18px 16px',
                      marginBottom: 12,
                      textAlign: 'center',
                      cursor: 'pointer',
                      transition: 'all 0.2s ease',
                    }}
                  >
                    <div style={{ fontSize: 24, marginBottom: 4 }}>📂</div>
                    <div style={{ fontWeight: 600, fontSize: 13.5, color: 'var(--text-primary)' }}>
                      Karar Klasörlerini veya PDF Dosyalarını Buraya Sürükleyip Bırakın
                    </div>
                    <div style={{ fontSize: 12, color: 'var(--text-secondary)', marginTop: 2 }}>
                      Dosya adında <code>Internet_Iceriginin_Engellenmesi</code> geçen PDF / UDF
                      kararları otomatik ayıklanır • Uzun dosya yolları (260+ karakter) desteklenir
                    </div>
                  </div>
                </div>
              ),
            },
            {
              key: 'network',
              label: (
                <span>
                  <CloudUploadOutlined style={{ marginRight: 6 }} />
                  Doğrudan Klasör / Ağ Yolu Gir (UNC & Yerel)
                </span>
              ),
              children: (
                <div
                  style={{
                    background: 'var(--bg-base)',
                    padding: 14,
                    borderRadius: 8,
                    border: '1px solid var(--border-color)',
                    marginBottom: 12,
                  }}
                >
                  <div style={{ fontSize: 12.5, marginBottom: 8, color: 'var(--text-primary)' }}>
                    Bilgisayardaki veya paylaşılan ağ sürücüsündeki tam klasör yolunu girerek iç içe
                    tüm karar PDF'lerini taratabilirsiniz:
                  </div>
                  <Space.Compact style={{ width: '100%' }}>
                    <Input
                      placeholder="Örn: D:\Önleme Büro\2026 Erişim Engelleme Kararları veya \\sunucu\paylasim\kararlar"
                      value={networkFolderPath}
                      onChange={(e) => setNetworkFolderPath(e.target.value)}
                      onPressEnter={handleScanNetworkFolder}
                    />
                    <Button
                      type="primary"
                      icon={<SearchOutlined />}
                      loading={scanProgress.active}
                      style={{ background: '#fa8c16', borderColor: '#fa8c16' }}
                      onClick={handleScanNetworkFolder}
                    >
                      Klasörü Tara
                    </Button>
                  </Space.Compact>
                </div>
              ),
            },
          ]}
        />

        {/* İlerleme Çubuğu */}
        {scanProgress.active && (
          <div
            style={{
              background: 'var(--bg-surface)',
              border: '1px solid var(--border-color)',
              borderRadius: 8,
              padding: '10px 14px',
              marginBottom: 12,
            }}
          >
            <div style={{ fontSize: 12.5, marginBottom: 6, fontWeight: 600 }}>
              {scanProgress.message}
            </div>
            <Progress
              percent={
                scanProgress.total > 0
                  ? Math.round((scanProgress.current / scanProgress.total) * 100)
                  : 30
              }
              status="active"
              strokeColor="#fa8c16"
            />
          </div>
        )}

        {(scanProgress.skippedNonMatching > 0 || skippedFilesQueue.length > 0) && !scanProgress.active && (
          <Alert
            type="info"
            showIcon
            style={{ marginBottom: 10 }}
            message={
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: 8 }}>
                <span>
                  Karar dışı veya filtreye uymayan{' '}
                  <strong>{Math.max(scanProgress.skippedNonMatching, skippedFilesQueue.length)}</strong>{' '}
                  adet dosya otomatik atlandı.
                </span>
                {skippedFilesQueue.length > 0 && (
                  <Button
                    size="small"
                    onClick={() => {
                      const filesToForce = skippedFilesQueue.map((s) => s.file)
                      setSkippedFilesQueue([])
                      runPdfScanBatch(filesToForce, { bypassFilter: true })
                    }}
                  >
                    Atlananları da Zorla Tara ({skippedFilesQueue.length})
                  </Button>
                )}
              </div>
            }
          />
        )}

        {/* Karar Bulunamayan Klasörler Raporu */}
        {noDecisionFolders.length > 0 && !scanProgress.active && (
          <Alert
            type="warning"
            showIcon
            style={{ marginBottom: 12 }}
            message={
              <span style={{ fontWeight: 600 }}>
                Karar Bulunamayan Klasörler ({noDecisionFolders.length} adet)
              </span>
            }
            description={
              <Collapse
                ghost
                size="small"
                items={[
                  {
                    key: 'no_decision_folders',
                    label: (
                      <span style={{ fontSize: 12 }}>
                        Klasör listesini ve nedenlerini görmek için tıklayın
                      </span>
                    ),
                    children: (
                      <div style={{ maxHeight: 190, overflowY: 'auto', fontSize: 12 }}>
                        {noDecisionFolders.map((item, idx) => (
                          <div
                            key={`${item.folder}_${idx}`}
                            onClick={() => handleOpenNoDecisionFolder(item)}
                            title="İlgili klasörü açmak için tıklayın"
                            style={{
                              display: 'flex',
                              justifyContent: 'space-between',
                              alignItems: 'center',
                              gap: 10,
                              padding: '5px 8px',
                              borderBottom: '1px solid var(--border-color)',
                              cursor: 'pointer',
                              borderRadius: 4,
                            }}
                            onMouseEnter={(e) => {
                              e.currentTarget.style.background = 'rgba(250, 140, 22, 0.12)'
                            }}
                            onMouseLeave={(e) => {
                              e.currentTarget.style.background = 'transparent'
                            }}
                          >
                            <span
                              style={{
                                fontFamily: 'monospace',
                                fontWeight: 600,
                                color: '#faad14',
                                textDecoration: 'underline',
                              }}
                            >
                              📁 {item.folder}
                            </span>
                            <Space size={8}>
                              <span style={{ color: 'var(--text-secondary)' }}>{item.reason}</span>
                              <Tag color="orange" style={{ margin: 0 }}>
                                Klasörü Aç
                              </Tag>
                            </Space>
                          </div>
                        ))}
                      </div>
                    ),
                  },
                ]}
              />
            }
          />
        )}

        {/* Taranan Kararların Önizleme ve Düzenleme Tablosu */}
        {scannedDrafts.length > 0 && (
          <div>
            <div
              style={{
                display: 'flex',
                justifyContent: 'space-between',
                alignItems: 'center',
                marginBottom: 8,
              }}
            >
              <Space wrap>
                <Tag color="orange">Taranan Karar PDF: {scanStats.pdfCount}</Tag>
                <Tag color="blue">Seçili Toplam URL: {scanStats.totalUrls}</Tag>
                {scanStats.dupUrls > 0 && (
                  <Tag color="warning">Tabloda Mevcut (Mükerrer): {scanStats.dupUrls}</Tag>
                )}
                {scannedDrafts.some((d) => !d.selected) && (
                  <Button
                    size="small"
                    danger
                    icon={<CloseOutlined />}
                    onClick={() =>
                      setScannedDrafts((prev) => prev.filter((d) => d.selected))
                    }
                  >
                    Seçili Olmayanları Dışla ({scannedDrafts.filter((d) => !d.selected).length})
                  </Button>
                )}
              </Space>
              <span style={{ fontSize: 12, color: 'var(--text-secondary)' }}>
                Satır başındaki <strong>+</strong> simgesine tıklayarak okunan URL listesini tek tek
                inceleyebilir veya Onay/Ret değiştirebilirsiniz.
              </span>
            </div>

            <Table
              size="small"
              dataSource={scannedDrafts}
              rowKey="draftId"
              pagination={{ pageSize: 8, showSizeChanger: true }}
              rowSelection={{
                selectedRowKeys: scannedDrafts.filter((d) => d.selected).map((d) => d.draftId),
                onChange: (keys) => {
                  const kSet = new Set(keys.map(String))
                  setScannedDrafts((prev) =>
                    prev.map((d) => ({ ...d, selected: kSet.has(d.draftId) }))
                  )
                },
              }}
              expandable={{
                expandedRowRender: (draft) => (
                  <div style={{ padding: '6px 12px', background: 'var(--bg-base)', borderRadius: 6 }}>
                    <div
                      style={{
                        display: 'flex',
                        justifyContent: 'space-between',
                        alignItems: 'center',
                        marginBottom: 8,
                      }}
                    >
                      <span style={{ fontSize: 12, fontWeight: 600 }}>
                        Okunan Sıralı URL Listesi ({draft.urls.length} adet)
                      </span>
                      <Space size={6}>
                        <Button
                          size="small"
                          onClick={() => setAllDraftUrlsStatus(draft.draftId, 'onaylanan')}
                        >
                          Tümünü Onaylanan (X) Yap
                        </Button>
                        <Button
                          size="small"
                          danger
                          onClick={() => setAllDraftUrlsStatus(draft.draftId, 'ret')}
                        >
                          Tümünü Ret (X) Yap
                        </Button>
                      </Space>
                    </div>

                    <div style={{ maxHeight: 240, overflowY: 'auto' }}>
                      {draft.urls.map((u, idx) => {
                        const isDup = existingSignatureSet.has(
                          makeDuplicateSignature(draft.disNo, u.url)
                        )
                        return (
                          <div
                            key={`${u.siraNo}_${idx}`}
                            style={{
                              display: 'flex',
                              alignItems: 'center',
                              gap: 8,
                              padding: '4px 6px',
                              borderBottom: '1px solid var(--border-color)',
                              fontSize: 12,
                            }}
                          >
                            <span
                              style={{
                                width: 32,
                                color: 'var(--text-secondary)',
                                fontFamily: 'monospace',
                              }}
                            >
                              {u.siraNo}.
                            </span>
                            <span
                              style={{
                                flex: 1,
                                fontFamily: 'monospace',
                                color: '#4096ff',
                                wordBreak: 'break-all',
                              }}
                            >
                              {u.url}
                            </span>
                            {isDup && <Tag color="warning">Mükerrer</Tag>}
                            <Select
                              size="small"
                              showSearch
                              value={u.konusu || draft.konusu}
                              onChange={(val) => updateDraftUrlKonu(draft.draftId, idx, val)}
                              style={{ width: 175 }}
                            >
                              {ERISIM_ENGELI_KONU_BASLIKLARI.map((k) => (
                                <Option key={k} value={k}>
                                  {k}
                                </Option>
                              ))}
                            </Select>
                            <Select
                              size="small"
                              value={u.durum}
                              onChange={(val) => updateDraftUrlStatus(draft.draftId, idx, val)}
                              style={{ width: 130 }}
                            >
                              <Option value="onaylanan">Onaylanan (X)</Option>
                              <Option value="ret">Ret Olan (X)</Option>
                            </Select>
                            <Button
                              type="text"
                              size="small"
                              danger
                              icon={<DeleteOutlined />}
                              onClick={() => removeDraftUrl(draft.draftId, idx)}
                            />
                          </div>
                        )
                      })}
                    </div>
                  </div>
                ),
              }}
              columns={[
                {
                  title: 'PDF Dosya Adı',
                  dataIndex: 'fileName',
                  ellipsis: true,
                  render: (v: string, d: ScannedDecisionDraft) => (
                    <div>
                      <Tooltip title={d.relativePath || v}>
                        <span style={{ fontSize: 12, fontWeight: 500 }}>{v}</span>
                      </Tooltip>
                      {d.warnings.length > 0 && (
                        <div style={{ color: '#faad14', fontSize: 11 }}>
                          ⚠️ {d.warnings.join(' • ')}
                        </div>
                      )}
                    </div>
                  ),
                },
                {
                  title: 'İl Adı',
                  dataIndex: 'ilAdi',
                  width: 95,
                  render: (v: string, d: ScannedDecisionDraft) => (
                    <Input
                      size="small"
                      value={v}
                      onChange={(e) => updateDraft(d.draftId, { ilAdi: e.target.value })}
                    />
                  ),
                },
                {
                  title: 'Konusu',
                  dataIndex: 'konusu',
                  width: 215,
                  render: (v: string, d: ScannedDecisionDraft) => (
                    <Select
                      size="small"
                      showSearch
                      value={v}
                      onChange={(val) =>
                        updateDraft(d.draftId, {
                          konusu: val,
                          urls: d.urls.map((u) => ({ ...u, konusu: val })),
                        })
                      }
                      style={{ width: '100%' }}
                    >
                      {ERISIM_ENGELI_KONU_BASLIKLARI.map((k) => (
                        <Option key={k} value={k}>
                          {k}
                        </Option>
                      ))}
                    </Select>
                  ),
                },
                {
                  title: 'D.İş Numarası',
                  dataIndex: 'disNo',
                  width: 125,
                  render: (v: string, d: ScannedDecisionDraft) => (
                    <Input
                      size="small"
                      value={v}
                      placeholder="2026/745"
                      style={{ fontFamily: 'monospace' }}
                      onChange={(e) => updateDraft(d.draftId, { disNo: e.target.value })}
                    />
                  ),
                },
                {
                  title: 'Karar Tarihi',
                  dataIndex: 'kararTarihi',
                  width: 120,
                  render: (v: string, d: ScannedDecisionDraft) => (
                    <Input
                      size="small"
                      value={v}
                      placeholder="GG.AA.YYYY"
                      style={{ fontFamily: 'monospace' }}
                      onChange={(e) => updateDraft(d.draftId, { kararTarihi: e.target.value })}
                    />
                  ),
                },
                {
                  title: 'Okunan URL',
                  key: 'urlCount',
                  width: 145,
                  align: 'center' as const,
                  render: (_: any, d: ScannedDecisionDraft) => {
                    const onay = d.urls.filter((u) => u.durum === 'onaylanan').length
                    const ret = d.urls.length - onay
                    const countMatched =
                      d.expectedUrlCount === null || d.expectedUrlCount === d.urls.length
                    return (
                      <Space size={4}>
                        <Tag
                          icon={countMatched ? <CheckCircleOutlined /> : <WarningOutlined />}
                          color={d.urls.length === 0 ? 'error' : countMatched ? 'success' : 'warning'}
                          style={{ margin: 0 }}
                        >
                          {d.expectedUrlCount !== null
                            ? `${d.urls.length}/${d.expectedUrlCount} URL`
                            : `${d.urls.length} URL`}
                        </Tag>
                        {ret > 0 && (
                          <Tag color="error" style={{ margin: 0 }}>
                            {ret} Ret
                          </Tag>
                        )}
                      </Space>
                    )
                  },
                },
                {
                  title: 'Önizle / Dışla',
                  key: 'preview_exclude',
                  width: 96,
                  align: 'center' as const,
                  render: (_: any, d: ScannedDecisionDraft) => (
                    <Space size={4}>
                      <Tooltip title="Evrakı Önizle">
                        <Button
                          size="small"
                          type="text"
                          icon={<EyeOutlined style={{ color: '#4096ff' }} />}
                          onClick={() => setPreviewDraftId(d.draftId)}
                        />
                      </Tooltip>
                      <Tooltip title="Bu Evrakı Dışla (Listeden Çıkar)">
                        <Button
                          size="small"
                          type="text"
                          danger
                          icon={<CloseOutlined />}
                          onClick={() => excludeDraft(d.draftId)}
                        />
                      </Tooltip>
                    </Space>
                  ),
                },
              ]}
            />
          </div>
        )}
      </Modal>

      {/* ─── TARANAN EVRAK ÖNİZLEME MODALI ──────────────────────────────────── */}
      <Modal
        title={
          previewDraft ? (
            <div style={{ display: 'flex', alignItems: 'center', gap: 10, flexWrap: 'wrap', paddingRight: 28 }}>
              <FilePdfOutlined style={{ color: '#fa8c16' }} />
              <span style={{ fontSize: 14, fontWeight: 600 }}>{previewDraft.fileName}</span>
              {previewDraft.disNo && <Tag color="orange">{previewDraft.disNo}</Tag>}
              {previewDraft.kararTarihi && <Tag color="blue">{previewDraft.kararTarihi}</Tag>}
              <Tag color="gold">{previewDraft.konusu}</Tag>
              <Tag color={previewDraft.urls.length > 0 ? 'success' : 'error'}>
                {previewDraft.urls.length} URL
              </Tag>
            </div>
          ) : (
            'Evrak Önizleme'
          )
        }
        open={!!previewDraft}
        onCancel={() => setPreviewDraftId(null)}
        width={980}
        style={{ top: 20 }}
        footer={
          previewDraft && (
            <div
              style={{
                display: 'flex',
                justifyContent: 'space-between',
                alignItems: 'center',
                flexWrap: 'wrap',
                gap: 8,
              }}
            >
              <Space>
                <Button
                  size="small"
                  icon={<LeftOutlined />}
                  disabled={previewDraftIndex <= 0}
                  onClick={() => {
                    if (previewDraftIndex > 0) {
                      setPreviewDraftId(scannedDrafts[previewDraftIndex - 1].draftId)
                    }
                  }}
                >
                  Önceki
                </Button>
                <span style={{ fontSize: 12, color: 'var(--text-secondary)' }}>
                  {previewDraftIndex + 1} / {scannedDrafts.length}
                </span>
                <Button
                  size="small"
                  icon={<RightOutlined />}
                  disabled={previewDraftIndex < 0 || previewDraftIndex >= scannedDrafts.length - 1}
                  onClick={() => {
                    if (previewDraftIndex < scannedDrafts.length - 1) {
                      setPreviewDraftId(scannedDrafts[previewDraftIndex + 1].draftId)
                    }
                  }}
                >
                  Sonraki
                </Button>
              </Space>

              <Space>
                <Checkbox
                  checked={previewDraft.selected}
                  onChange={(e) =>
                    updateDraft(previewDraft.draftId, { selected: e.target.checked })
                  }
                >
                  Aktarıma Dahil Et
                </Checkbox>
                <Button
                  danger
                  icon={<CloseOutlined />}
                  onClick={() => excludeDraft(previewDraft.draftId)}
                >
                  Bu Evrakı Dışla (Listeden Çıkar)
                </Button>
                <Button type="primary" onClick={() => setPreviewDraftId(null)}>
                  Kapat
                </Button>
              </Space>
            </div>
          )
        }
      >
        {previewDraft && (
          <div>
            {previewBlobUrl ? (
              <iframe
                src={previewBlobUrl}
                title={previewDraft.fileName}
                style={{
                  width: '100%',
                  height: '72vh',
                  border: '1px solid var(--border-color)',
                  borderRadius: 6,
                  background: '#1f1f1f',
                }}
              />
            ) : (
              <pre
                style={{
                  maxHeight: '70vh',
                  overflowY: 'auto',
                  background: 'var(--bg-base)',
                  border: '1px solid var(--border-color)',
                  borderRadius: 6,
                  padding: 14,
                  fontSize: 12,
                  whiteSpace: 'pre-wrap',
                  wordBreak: 'break-word',
                  margin: 0,
                }}
              >
                {previewDraft.rawText || 'Önizlenecek metin veya PDF içeriği bulunamadı.'}
              </pre>
            )}
          </div>
        )}
      </Modal>

      {/* ─── MANUEL EKLE / DÜZENLE MODALI ────────────────────────────────────── */}
      <Modal
        title={editingId ? 'URL Kaydını Düzenle' : 'Yeni Erişim Engeli URL Kaydı'}
        open={editModalOpen}
        onCancel={() => {
          setEditModalOpen(false)
          setEditingId(null)
          form.resetFields()
        }}
        onOk={() => form.submit()}
        okText={editingId ? 'Güncelle' : 'Kaydet'}
        cancelText="İptal"
        width={540}
      >
        <Form form={form} layout="vertical" onFinish={handleSaveManual} style={{ marginTop: 14 }}>
          <Row gutter={12}>
            <Col span={8}>
              <Form.Item
                name="il_adi"
                label="İl Adı"
                initialValue={DEFAULT_IL_ADI}
                rules={[{ required: true, message: 'İl adı giriniz' }]}
              >
                <Input placeholder="TOKAT" />
              </Form.Item>
            </Col>
            <Col span={16}>
              <Form.Item
                name="konusu"
                label="Konusu"
                rules={[{ required: true, message: 'Konu seçiniz' }]}
              >
                <Select showSearch>
                  {ERISIM_ENGELI_KONU_BASLIKLARI.map((k) => (
                    <Option key={k} value={k}>
                      {k}
                    </Option>
                  ))}
                </Select>
              </Form.Item>
            </Col>
            <Col span={24}>
              <Form.Item
                name="talep_edilen"
                label="Talep Edilen (URL)"
                rules={[{ required: true, message: 'URL giriniz' }]}
              >
                <Input placeholder="https://x.com/..." />
              </Form.Item>
            </Col>
            <Col span={8}>
              <Form.Item name="durum" label="Karar Sonucu" initialValue="onaylanan">
                <Select>
                  <Option value="onaylanan">Onaylanan (X)</Option>
                  <Option value="ret">Ret Olan (X)</Option>
                </Select>
              </Form.Item>
            </Col>
            <Col span={8}>
              <Form.Item name="tarih" label="Karar Tarihi" initialValue={dayjs()}>
                <DatePicker format="DD.MM.YYYY" style={{ width: '100%' }} />
              </Form.Item>
            </Col>
            <Col span={8}>
              <Form.Item
                name="dis_no"
                label="D.İş Numarası"
                rules={[{ required: true, message: 'D.İş No giriniz' }]}
              >
                <Input placeholder="2026/745" />
              </Form.Item>
            </Col>
          </Row>
        </Form>
      </Modal>

      {/* ─── TARAMA KRİTERİ BELİRLEME MODALI ──────────────────────────────── */}
      <Modal
        title={
          <Space>
            <SettingOutlined style={{ color: '#fa8c16' }} />
            <span>Karar Tarama Kriterleri Belirleme</span>
          </Space>
        }
        open={criteriaModalOpen}
        onCancel={() => setCriteriaModalOpen(false)}
        width={760}
        footer={
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
            <Button
              icon={<ReloadOutlined />}
              onClick={() => {
                setCriteriaDraft({
                  ...DEFAULT_SCAN_CRITERIA,
                  excludeContentPhrases: [...DEFAULT_SCAN_CRITERIA.excludeContentPhrases],
                  excludeExactFileNames: [...DEFAULT_SCAN_CRITERIA.excludeExactFileNames],
                  excludeFileNameTokens: [...DEFAULT_SCAN_CRITERIA.excludeFileNameTokens],
                })
                message.info('Varsayılan kriterler yüklendi. Kaydet butonuna basarak uygulayabilirsiniz.')
              }}
            >
              Varsayılana Sıfırla
            </Button>
            <Space>
              <Button onClick={() => setCriteriaModalOpen(false)}>İptal</Button>
              <Button
                type="primary"
                loading={savingCriteria}
                style={{ background: '#fa8c16', borderColor: '#fa8c16', fontWeight: 600 }}
                onClick={() => handleSaveScanCriteria(criteriaDraft)}
              >
                Kriterleri Kaydet
              </Button>
            </Space>
          </div>
        }
      >
        <div style={{ display: 'flex', flexDirection: 'column', gap: 16, marginTop: 8 }}>
          {/* 1. Dışlanacak İçerik Başlıkları / İfadeler */}
          <div
            style={{
              background: 'var(--bg-base)',
              border: '1px solid var(--border-color)',
              borderRadius: 8,
              padding: 12,
            }}
          >
            <div style={{ fontWeight: 600, fontSize: 13, marginBottom: 4 }}>
              🚫 Dışlanacak İçerik Başlıkları / İfadeler (Üst Yazı &amp; Müzekkereler)
            </div>
            <div style={{ fontSize: 12, color: 'var(--text-secondary)', marginBottom: 10 }}>
              Belgenin içeriğinde bu başlıklardan biri geçiyorsa (ve gerçek karar gövdesi yoksa) evrak
              otomatik olarak dışlanır.
            </div>
            <Space.Compact style={{ width: '100%', marginBottom: 10 }}>
              <Input
                size="small"
                placeholder="Örn: BİLGİ TEKNOLOJİLERİ ve İLETİŞİM KURUMU BAŞKANLIĞINA"
                value={newContentPhrase}
                onChange={(e) => setNewContentPhrase(e.target.value)}
                onPressEnter={() => {
                  const val = newContentPhrase.trim()
                  if (!val) return
                  if (!criteriaDraft.excludeContentPhrases.includes(val)) {
                    setCriteriaDraft((prev) => ({
                      ...prev,
                      excludeContentPhrases: [...prev.excludeContentPhrases, val],
                    }))
                  }
                  setNewContentPhrase('')
                }}
              />
              <Button
                size="small"
                type="primary"
                icon={<PlusOutlined />}
                onClick={() => {
                  const val = newContentPhrase.trim()
                  if (!val) return
                  if (!criteriaDraft.excludeContentPhrases.includes(val)) {
                    setCriteriaDraft((prev) => ({
                      ...prev,
                      excludeContentPhrases: [...prev.excludeContentPhrases, val],
                    }))
                  }
                  setNewContentPhrase('')
                }}
              >
                Ekle
              </Button>
            </Space.Compact>
            <div style={{ display: 'flex', flexWrap: 'wrap', gap: 6 }}>
              {criteriaDraft.excludeContentPhrases.map((phrase, idx) => (
                <Tag
                  key={`${phrase}_${idx}`}
                  closable
                  color="red"
                  style={{ margin: 0, padding: '2px 8px', fontSize: 12 }}
                  onClose={() =>
                    setCriteriaDraft((prev) => ({
                      ...prev,
                      excludeContentPhrases: prev.excludeContentPhrases.filter((_, i) => i !== idx),
                    }))
                  }
                >
                  {phrase}
                </Tag>
              ))}
            </div>
          </div>

          {/* 2. Atlanacak Tam Dosya İsimleri */}
          <div
            style={{
              background: 'var(--bg-base)',
              border: '1px solid var(--border-color)',
              borderRadius: 8,
              padding: 12,
            }}
          >
            <div style={{ fontWeight: 600, fontSize: 13, marginBottom: 4 }}>
              📁 Atlanacak Dosya İsimleri (Birebir Eşleşme — Açılmadan Atlanır)
            </div>
            <div style={{ fontSize: 12, color: 'var(--text-secondary)', marginBottom: 10 }}>
              Belirttiğiniz tam dosya adı (ör. <code>ust_yazi.pdf</code>,{' '}
              <code>(2)_Internet_Iceriginin_Engellenmesi.pdf</code>) tarama sırasında doğrudan
              atlanır.
            </div>
            <Space.Compact style={{ width: '100%', marginBottom: 10 }}>
              <Input
                size="small"
                placeholder="Örn: talep_yazisi.pdf veya EK-1_Rapor.pdf"
                value={newExactFileName}
                onChange={(e) => setNewExactFileName(e.target.value)}
                onPressEnter={() => {
                  const val = newExactFileName.trim()
                  if (!val) return
                  const currentList = criteriaDraft.excludeExactFileNames || []
                  if (!currentList.includes(val)) {
                    setCriteriaDraft((prev) => ({
                      ...prev,
                      excludeExactFileNames: [...(prev.excludeExactFileNames || []), val],
                    }))
                  }
                  setNewExactFileName('')
                }}
              />
              <Button
                size="small"
                type="primary"
                icon={<PlusOutlined />}
                onClick={() => {
                  const val = newExactFileName.trim()
                  if (!val) return
                  const currentList = criteriaDraft.excludeExactFileNames || []
                  if (!currentList.includes(val)) {
                    setCriteriaDraft((prev) => ({
                      ...prev,
                      excludeExactFileNames: [...(prev.excludeExactFileNames || []), val],
                    }))
                  }
                  setNewExactFileName('')
                }}
              >
                Ekle
              </Button>
            </Space.Compact>
            <div style={{ display: 'flex', flexWrap: 'wrap', gap: 6 }}>
              {(criteriaDraft.excludeExactFileNames || []).length === 0 ? (
                <span style={{ fontSize: 12, color: 'var(--text-muted)' }}>
                  Henüz özel dosya adı eklenmedi.
                </span>
              ) : (
                (criteriaDraft.excludeExactFileNames || []).map((fname, idx) => (
                  <Tag
                    key={`${fname}_${idx}`}
                    closable
                    color="magenta"
                    style={{ margin: 0, padding: '2px 8px', fontSize: 12 }}
                    onClose={() =>
                      setCriteriaDraft((prev) => ({
                        ...prev,
                        excludeExactFileNames: (prev.excludeExactFileNames || []).filter(
                          (_, i) => i !== idx
                        ),
                      }))
                    }
                  >
                    {fname}
                  </Tag>
                ))
              )}
            </div>
          </div>

          {/* 3. Dışlanacak Dosya Adı İfadeleri */}
          <div
            style={{
              background: 'var(--bg-base)',
              border: '1px solid var(--border-color)',
              borderRadius: 8,
              padding: 12,
            }}
          >
            <div style={{ fontWeight: 600, fontSize: 13, marginBottom: 4 }}>
              📄 Dışlanacak Dosya Adı Kelimeleri (Açılmadan Atlanır)
            </div>
            <div style={{ fontSize: 12, color: 'var(--text-secondary)', marginBottom: 10 }}>
              Dosya adında bu kelimelerden biri geçiyorsa (adında &quot;karar&quot; geçmiyorsa) dosya
              açılmadan doğrudan elenir.
            </div>
            <Space.Compact style={{ width: '100%', marginBottom: 10 }}>
              <Input
                size="small"
                placeholder="Örn: muzekkere, ust_yazi, tutanak"
                value={newFileNameToken}
                onChange={(e) => setNewFileNameToken(e.target.value)}
                onPressEnter={() => {
                  const val = newFileNameToken.trim()
                  if (!val) return
                  if (!criteriaDraft.excludeFileNameTokens.includes(val)) {
                    setCriteriaDraft((prev) => ({
                      ...prev,
                      excludeFileNameTokens: [...prev.excludeFileNameTokens, val],
                    }))
                  }
                  setNewFileNameToken('')
                }}
              />
              <Button
                size="small"
                type="primary"
                icon={<PlusOutlined />}
                onClick={() => {
                  const val = newFileNameToken.trim()
                  if (!val) return
                  if (!criteriaDraft.excludeFileNameTokens.includes(val)) {
                    setCriteriaDraft((prev) => ({
                      ...prev,
                      excludeFileNameTokens: [...prev.excludeFileNameTokens, val],
                    }))
                  }
                  setNewFileNameToken('')
                }}
              >
                Ekle
              </Button>
            </Space.Compact>
            <div style={{ display: 'flex', flexWrap: 'wrap', gap: 6 }}>
              {criteriaDraft.excludeFileNameTokens.map((tok, idx) => (
                <Tag
                  key={`${tok}_${idx}`}
                  closable
                  color="orange"
                  style={{ margin: 0, padding: '2px 8px', fontSize: 12 }}
                  onClose={() =>
                    setCriteriaDraft((prev) => ({
                      ...prev,
                      excludeFileNameTokens: prev.excludeFileNameTokens.filter((_, i) => i !== idx),
                    }))
                  }
                >
                  {tok}
                </Tag>
              ))}
            </div>
          </div>

          {/* 3. Genel Tarama Davranışı */}
          <div
            style={{
              background: 'var(--bg-base)',
              border: '1px solid var(--border-color)',
              borderRadius: 8,
              padding: 12,
              display: 'flex',
              flexDirection: 'column',
              gap: 10,
            }}
          >
            <div style={{ fontWeight: 600, fontSize: 13 }}>⚙️ Genel Tarama Davranışı</div>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
              <span style={{ fontSize: 12.5 }}>
                Gerçek mahkeme karar belirteçlerini (<code>DEĞİŞİK İŞ</code>, <code>UYAP</code>,{' '}
                <code>KARAR VERİLDİ</code>) zorunlu tut
              </span>
              <Switch
                size="small"
                checked={criteriaDraft.requireCourtMarkers}
                onChange={(v) =>
                  setCriteriaDraft((prev) => ({ ...prev, requireCourtMarkers: v }))
                }
              />
            </div>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
              <span style={{ fontSize: 12.5 }}>
                Aynı klasör içinde aynı <code>D.İş Numaralı</code> karar PDF&apos;lerinden yalnızca
                birini göster
              </span>
              <Switch
                size="small"
                checked={criteriaDraft.deduplicateSameFolderDecisions}
                onChange={(v) =>
                  setCriteriaDraft((prev) => ({ ...prev, deduplicateSameFolderDecisions: v }))
                }
              />
            </div>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
              <span style={{ fontSize: 12.5 }}>Varsayılan İl Adı</span>
              <Input
                size="small"
                style={{ width: 160 }}
                value={criteriaDraft.defaultIlAdi}
                onChange={(e) =>
                  setCriteriaDraft((prev) => ({ ...prev, defaultIlAdi: e.target.value }))
                }
              />
            </div>
          </div>
        </div>
      </Modal>

      {/* ─── ERİŞİM ENGELLEME İLE EŞLEŞTİRME MODALI ──────────────────────────── */}
      <ErisimEngellemeSyncModal
        open={syncModalOpen}
        onClose={() => setSyncModalOpen(false)}
        takipRecords={syncSourceRecords}
        crimeTypes={crimeTypes}
        currentUserFullName={user?.full_name || 'Bilinmeyen'}
        onSynced={() => {
          refreshEngellemeMatchSet()
          fetchPage(false)
        }}
      />
    </div>
  )
}
