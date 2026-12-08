import React, { useEffect, useMemo, useState } from 'react'
import { Modal, Table, Tag, Select, Button, Space, Alert, message, Segmented, Tooltip } from 'antd'
import {
  SwapOutlined,
  CheckCircleOutlined,
  PlusCircleOutlined,
  SyncOutlined,
  RollbackOutlined,
} from '@ant-design/icons'
import axios from 'axios'
import dayjs from 'dayjs'
import {
  ERISIM_ENGELI_KONU_BASLIKLARI,
  ErisimEngeliTakibiRecord,
  formatTarihGGAAYYYY,
  mapTakipKonuToSystemCrimeType,
  normalizeDisNoKey,
  normalizeTrAscii,
} from '../../utils/erisimEngellemePdfParser'

const { Option } = Select

const KURUM_LISTESI = ['Mahkeme Kararı', 'BTK', 'USOM']

interface ErisimEngellemeSyncModalProps {
  open: boolean
  onClose: () => void
  takipRecords: ErisimEngeliTakibiRecord[]
  crimeTypes: Array<{ value: string; label: string }>
  currentUserFullName: string
  onSynced: () => void
}

type SyncRowStatus = 'eslesti' | 'guncellenecek' | 'aday_var' | 'yeni'

interface DecisionSyncRow {
  rowKey: string
  disNo: string
  disKey: string
  tarih: string
  takipKonusu: string
  sucKonusu: string
  defaultSucKonusu: string
  kurum: string
  talepUrlSayisi: number
  kabulSayisi: number
  redSayisi: number
  hesaplananDurum: 'kabul' | 'red' | 'kismi'
  status: SyncRowStatus
  actionMode: 'new' | string // 'new' veya güncellenecek onl_erisim_engelleme kaydının ID'si
  matchedExisting?: any
  candidateOptions: any[]
  takipRecordIds: string[]
}

const durumEtiket: Record<string, { label: string; color: string }> = {
  kabul: { label: 'Kabul', color: '#52c41a' },
  red: { label: 'Red', color: '#f5222d' },
  kismi: { label: 'Kısmi Kabul', color: '#fa8c16' },
  beklemede: { label: 'Beklemede', color: '#faad14' },
}

export default function ErisimEngellemeSyncModal({
  open,
  onClose,
  takipRecords,
  crimeTypes,
  currentUserFullName,
  onSynced,
}: ErisimEngellemeSyncModalProps) {
  const [loadingExisting, setLoadingExisting] = useState(false)
  const [saving, setSaving] = useState(false)
  const [existingEngelleme, setExistingEngelleme] = useState<any[]>([])
  const [rows, setRows] = useState<DecisionSyncRow[]>([])
  const [selectedKeys, setSelectedKeys] = useState<React.Key[]>([])
  const [statusFilter, setStatusFilter] = useState<'all' | 'pending' | 'matched'>('all')
  const [topicDirection, setTopicDirection] = useState<'to_takip' | 'to_engelleme'>('to_takip')

  const systemCrimeValues = useMemo(() => {
    const base = [
      'Terör - PKK',
      'Terör - FETÖ',
      'Yasa Dışı Bahis',
      'Müstehcenlik',
      'Dolandırıcılık',
      'Hakaret / Tehdit',
      'Diğer',
    ]
    return Array.from(new Set([...crimeTypes.map((c) => c.value), ...base]))
  }, [crimeTypes])

  const allSelectableCrimeValues = useMemo(() => {
    return Array.from(new Set([...ERISIM_ENGELI_KONU_BASLIKLARI, ...systemCrimeValues]))
  }, [systemCrimeValues])

  useEffect(() => {
    if (!open) return
    let cancelled = false

    const loadAndCompare = async () => {
      setLoadingExisting(true)
      setTopicDirection('to_takip')
      try {
        const res = await axios.get('/api/query/onl_erisim_engelleme?page=1&size=1000')
        const existingItems: any[] = Array.isArray(res.data?.items) ? res.data.items : []
        if (cancelled) return
        setExistingEngelleme(existingItems)

        // Takip kayıtlarını D.İş No + Konusu bazında grupla
        const groups = new Map<
          string,
          {
            disNo: string
            disKey: string
            tarih: string
            takipKonusu: string
            total: number
            kabul: number
            red: number
            takipRecordIds: string[]
          }
        >()

        for (const r of takipRecords) {
          const disNo = String(r.dis_no || '').trim() || 'Belirtilmemiş'
          const disKey = normalizeDisNoKey(disNo) || normalizeTrAscii(disNo)
          const konusu = String(r.konusu || 'Diğer').trim()
          const gKey = `${disKey}||${normalizeTrAscii(konusu)}`
          const recId = String((r as any).id ?? (r as any).key ?? '')

          const isRet =
            r.durum === 'ret' ||
            (String(r.ret_olan || '').toUpperCase() === 'X' &&
              String(r.onaylanan || '').toUpperCase() !== 'X')

          const curr = groups.get(gKey)
          if (!curr) {
            groups.set(gKey, {
              disNo,
              disKey,
              tarih: formatTarihGGAAYYYY(r.tarih) || dayjs().format('DD.MM.YYYY'),
              takipKonusu: konusu,
              total: 1,
              kabul: isRet ? 0 : 1,
              red: isRet ? 1 : 0,
              takipRecordIds: recId ? [recId] : [],
            })
          } else {
            curr.total += 1
            if (isRet) curr.red += 1
            else curr.kabul += 1
            if (recId) curr.takipRecordIds.push(recId)
            if ((!curr.tarih || curr.tarih === '—') && r.tarih) {
              curr.tarih = formatTarihGGAAYYYY(r.tarih)
            }
          }
        }

        const builtRows: DecisionSyncRow[] = []
        const autoSelected: string[] = []

        for (const [gKey, g] of groups.entries()) {
          const mappedCrime = mapTakipKonuToSystemCrimeType(g.takipKonusu, systemCrimeValues)
          const hesaplananDurum: 'kabul' | 'red' | 'kismi' =
            g.kabul > 0 && g.red === 0 ? 'kabul' : g.red > 0 && g.kabul === 0 ? 'red' : 'kismi'

          // 1. Aynı Mahkeme Karar No ile eşleşen mevcut kayıtları ara
          const sameDisList = g.disKey
            ? existingItems.filter((ex) => normalizeDisNoKey(ex.mahkeme_karar_no) === g.disKey)
            : []

          // Birden fazla varsa suç konusu da uyuşanı önceliklendir
          let exactMatch =
            sameDisList.find(
              (ex) =>
                normalizeTrAscii(ex.suc_konusu) === normalizeTrAscii(g.takipKonusu) ||
                normalizeTrAscii(ex.suc_konusu) === normalizeTrAscii(mappedCrime)
            ) || sameDisList[0]

          // 2. Henüz karar numarası girilmemiş / beklemede olan aday kayıtları bul
          const candidates = existingItems.filter((ex) => {
            const exDis = normalizeDisNoKey(ex.mahkeme_karar_no)
            if (exDis && exDis === g.disKey) return true
            if (exDis && exDis !== g.disKey) return false // Başka karara bağlı

            const sameCount = Number(ex.talep_url_sayisi || 0) === g.total
            const sameDate = formatTarihGGAAYYYY(ex.talep_tarihi) === g.tarih
            const sameTopic =
              normalizeTrAscii(ex.suc_konusu) === normalizeTrAscii(g.takipKonusu) ||
              normalizeTrAscii(ex.suc_konusu) === normalizeTrAscii(mappedCrime)
            return ex.durum === 'beklemede' || sameCount || (sameDate && sameTopic)
          })

          let status: SyncRowStatus = 'yeni'
          let actionMode: string = 'new'

          if (exactMatch) {
            const exId = String(exactMatch.id ?? exactMatch.key)
            const numbersSame =
              Number(exactMatch.talep_url_sayisi || 0) === g.total &&
              Number(exactMatch.kabul_sayisi || 0) === g.kabul &&
              Number(exactMatch.red_sayisi || 0) === g.red &&
              exactMatch.durum === hesaplananDurum
            const topicSameInTakip =
              normalizeTrAscii(exactMatch.suc_konusu || mappedCrime) ===
              normalizeTrAscii(g.takipKonusu)

            if (numbersSame && topicSameInTakip) {
              status = 'eslesti'
              actionMode = exId
            } else {
              status = 'guncellenecek'
              actionMode = exId
              autoSelected.push(gKey)
            }
          } else if (candidates.length > 0) {
            // URL sayısı ve tarihi birebir tutan bekleyen kayıt varsa varsayılan öner
            const strongCandidate = candidates.find(
              (c) =>
                c.durum === 'beklemede' &&
                Number(c.talep_url_sayisi || 0) === g.total
            )
            status = 'aday_var'
            if (strongCandidate) {
              actionMode = String(strongCandidate.id ?? strongCandidate.key)
            } else {
              actionMode = 'new'
            }
            autoSelected.push(gKey)
          } else {
            status = 'yeni'
            actionMode = 'new'
            autoSelected.push(gKey)
          }

          const initialSuc = exactMatch?.suc_konusu || mappedCrime

          builtRows.push({
            rowKey: gKey,
            disNo: g.disNo,
            disKey: g.disKey,
            tarih: g.tarih,
            takipKonusu: g.takipKonusu,
            sucKonusu: initialSuc,
            defaultSucKonusu: initialSuc,
            kurum: exactMatch?.kurum || 'Mahkeme Kararı',
            talepUrlSayisi: g.total,
            kabulSayisi: g.kabul,
            redSayisi: g.red,
            hesaplananDurum,
            status,
            actionMode,
            matchedExisting: exactMatch,
            candidateOptions: candidates,
            takipRecordIds: g.takipRecordIds,
          })
        }

        setRows(builtRows)
        setSelectedKeys(autoSelected)
      } catch (err: any) {
        message.error(
          'Erişim Engelleme kayıtları okunamadı: ' + (err?.response?.data?.error || err.message)
        )
      } finally {
        if (!cancelled) setLoadingExisting(false)
      }
    }

    loadAndCompare()
    return () => {
      cancelled = true
    }
  }, [open, takipRecords, systemCrimeValues])

  const computeStatusForRow = (
    row: DecisionSyncRow,
    dir: 'to_takip' | 'to_engelleme' = topicDirection
  ): SyncRowStatus => {
    if (row.actionMode !== 'new') {
      const target =
        row.matchedExisting && String(row.matchedExisting.id ?? row.matchedExisting.key) === row.actionMode
          ? row.matchedExisting
          : existingEngelleme.find((ex) => String(ex.id ?? ex.key) === row.actionMode)

      if (target) {
        const sameDis = normalizeDisNoKey(target.mahkeme_karar_no) === row.disKey
        const sameNums =
          Number(target.talep_url_sayisi || 0) === row.talepUrlSayisi &&
          Number(target.kabul_sayisi || 0) === row.kabulSayisi &&
          Number(target.red_sayisi || 0) === row.redSayisi &&
          target.durum === row.hesaplananDurum
        const sameTargetCrime =
          dir === 'to_takip'
            ? normalizeTrAscii(row.takipKonusu) === normalizeTrAscii(row.sucKonusu)
            : normalizeTrAscii(target.suc_konusu) === normalizeTrAscii(row.sucKonusu)
        if (sameDis && sameNums && sameTargetCrime) return 'eslesti'
        return 'guncellenecek'
      }
    }
    if (row.matchedExisting) return 'guncellenecek'
    if (row.candidateOptions.length > 0) return 'aday_var'
    return 'yeni'
  }

  const updateRowField = (rowKey: string, patch: Partial<DecisionSyncRow>) => {
    setRows((prev) =>
      prev.map((r) => {
        if (r.rowKey !== rowKey) return r
        const updated = { ...r, ...patch }
        updated.status = computeStatusForRow(updated, topicDirection)
        return updated
      })
    )
  }

  const handleTopicDirectionChange = (dir: 'to_takip' | 'to_engelleme') => {
    setTopicDirection(dir)
    const keysToSelect = new Set(selectedKeys.map(String))
    setRows((prev) =>
      prev.map((r) => {
        const targetRec =
          r.actionMode !== 'new'
            ? existingEngelleme.find((ex) => String(ex.id ?? ex.key) === String(r.actionMode)) ||
              r.matchedExisting
            : r.matchedExisting
        const nextSuc =
          dir === 'to_takip' ? targetRec?.suc_konusu || r.defaultSucKonusu : r.takipKonusu
        const updated = { ...r, sucKonusu: nextSuc }
        updated.status = computeStatusForRow(updated, dir)
        if (updated.status !== 'eslesti') {
          keysToSelect.add(r.rowKey)
        }
        return updated
      })
    )
    setSelectedKeys(Array.from(keysToSelect))
  }

  const filteredRows = useMemo(() => {
    if (statusFilter === 'matched') return rows.filter((r) => r.status === 'eslesti')
    if (statusFilter === 'pending') return rows.filter((r) => r.status !== 'eslesti')
    return rows
  }, [rows, statusFilter])

  const counts = useMemo(() => {
    const matched = rows.filter((r) => r.status === 'eslesti').length
    const updatable = rows.filter((r) => r.status === 'guncellenecek' || r.status === 'aday_var').length
    const brandNew = rows.filter((r) => r.status === 'yeni').length
    return { total: rows.length, matched, updatable, brandNew }
  }, [rows])

  const handleApplySync = async () => {
    const selectedSet = new Set(selectedKeys.map(String))
    const toProcess = rows.filter((r) => selectedSet.has(r.rowKey))
    if (toProcess.length === 0) {
      message.warning('Lütfen eşleştirilecek veya aktarılacak en az bir karar seçin.')
      return
    }

    setSaving(true)
    try {
      const newRecordsToInsert: any[] = []
      let updatedCount = 0
      let takipUpdatedUrlCount = 0

      for (const row of toProcess) {
        if (row.actionMode === 'new') {
          newRecordsToInsert.push({
            id: `ee_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 7)}`,
            talep_tarihi: row.tarih || dayjs().format('DD.MM.YYYY'),
            suc_konusu: row.sucKonusu,
            kurum: row.kurum || 'Mahkeme Kararı',
            talep_url_sayisi: row.talepUrlSayisi,
            kabul_sayisi: row.kabulSayisi,
            red_sayisi: row.redSayisi,
            mahkeme_karar_no: row.disNo,
            durum: row.hesaplananDurum,
            onemli_olay: false,
            olay_adi: '',
            personel: currentUserFullName,
            ekleyen: currentUserFullName,
            kayit_zamani: dayjs().format('DD.MM.YYYY HH:mm:ss'),
          })
        } else {
          // Mevcut Erişim Engelleme kaydını güncelle / eşleştir
          const targetRec = existingEngelleme.find(
            (ex) => String(ex.id ?? ex.key) === String(row.actionMode)
          )
          const needsEngellemeUpdate =
            !targetRec ||
            normalizeDisNoKey(targetRec.mahkeme_karar_no) !== row.disKey ||
            Number(targetRec.talep_url_sayisi || 0) !== row.talepUrlSayisi ||
            Number(targetRec.kabul_sayisi || 0) !== row.kabulSayisi ||
            Number(targetRec.red_sayisi || 0) !== row.redSayisi ||
            targetRec.durum !== row.hesaplananDurum ||
            (topicDirection === 'to_engelleme' &&
              normalizeTrAscii(targetRec.suc_konusu) !== normalizeTrAscii(row.sucKonusu))

          if (needsEngellemeUpdate) {
            const merged = {
              ...(targetRec || {}),
              suc_konusu:
                topicDirection === 'to_engelleme'
                  ? row.sucKonusu
                  : targetRec?.suc_konusu || row.sucKonusu,
              kurum: row.kurum || targetRec?.kurum || 'Mahkeme Kararı',
              talep_url_sayisi: row.talepUrlSayisi,
              kabul_sayisi: row.kabulSayisi,
              red_sayisi: row.redSayisi,
              mahkeme_karar_no: row.disNo,
              durum: row.hesaplananDurum,
            }
            await axios.put(`/api/collection/onl_erisim_engelleme/${row.actionMode}`, {
              data: merged,
              kullanici: currentUserFullName,
            })
            updatedCount++
          }
        }

        // Erişim Engelleme'deki suç konusunu Erişim Engeli Takibi kayıtlarına aktar
        if (
          topicDirection === 'to_takip' &&
          row.takipRecordIds.length > 0 &&
          normalizeTrAscii(row.sucKonusu) !== normalizeTrAscii(row.takipKonusu)
        ) {
          const chunkSize = 10
          for (let i = 0; i < row.takipRecordIds.length; i += chunkSize) {
            const batch = row.takipRecordIds.slice(i, i + chunkSize)
            await Promise.all(
              batch.map((tid) =>
                axios.put(`/api/collection/onl_erisim_engeli_takibi/${tid}`, {
                  data: { konusu: row.sucKonusu },
                  kullanici: currentUserFullName,
                })
              )
            )
            takipUpdatedUrlCount += batch.length
          }
        }
      }

      if (newRecordsToInsert.length > 0) {
        await axios.post('/api/collection/onl_erisim_engelleme/bulk', {
          items: newRecordsToInsert,
          prepend: true,
          kullanici: currentUserFullName,
        })
      }

      const parts: string[] = []
      if (newRecordsToInsert.length > 0) parts.push(`${newRecordsToInsert.length} yeni karar eklendi`)
      if (updatedCount > 0) parts.push(`${updatedCount} Erişim Engelleme kaydı güncellendi`)
      if (takipUpdatedUrlCount > 0) {
        parts.push(`${takipUpdatedUrlCount} Erişim Engeli Takibi URL kaydının suç konusu güncellendi`)
      }
      message.success(
        parts.length > 0
          ? `Eşleştirme tamamlandı (${parts.join(', ')}).`
          : 'Seçili kayıtlar zaten güncel.'
      )

      onSynced()
      onClose()
    } catch (err: any) {
      message.error('Eşleştirme sırasında hata oluştu: ' + (err?.response?.data?.error || err.message))
    } finally {
      setSaving(false)
    }
  }

  const columns = [
    {
      title: 'D.İş No',
      dataIndex: 'disNo',
      width: 115,
      render: (v: string) => (
        <span style={{ fontFamily: 'monospace', fontWeight: 700, color: '#fa8c16' }}>{v}</span>
      ),
    },
    {
      title: 'Karar Tarihi',
      dataIndex: 'tarih',
      width: 105,
      render: (v: string) => <span style={{ fontSize: 12 }}>{v}</span>,
    },
    {
      title: 'Takip Konusu → Erişim Engelleme Suç Konusu',
      key: 'konu',
      width: 290,
      render: (_: any, r: DecisionSyncRow) => {
        const isDifferentFromTakip =
          normalizeTrAscii(r.sucKonusu) !== normalizeTrAscii(r.takipKonusu)
        const existingCrime = r.matchedExisting?.suc_konusu
        const optionsPool = Array.from(
          new Set([
            ...allSelectableCrimeValues,
            r.takipKonusu,
            ...(existingCrime ? [existingCrime] : []),
          ].filter(Boolean))
        )
        return (
          <div style={{ display: 'flex', flexDirection: 'column', gap: 4 }}>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: 6 }}>
              <span style={{ fontSize: 11, color: 'var(--text-secondary)' }}>
                Takip: <strong>{r.takipKonusu}</strong>
              </span>
              {isDifferentFromTakip && (
                <Tooltip title="Erişim Engelleme suç konusunu Erişim Engeli Takibi suç konusu ile değiştir">
                  <Button
                    type="link"
                    size="small"
                    icon={<RollbackOutlined />}
                    style={{ padding: 0, height: 'auto', fontSize: 11, color: '#fa8c16' }}
                    onClick={() => {
                      updateRowField(r.rowKey, { sucKonusu: r.takipKonusu })
                      if (!selectedKeys.includes(r.rowKey)) {
                        setSelectedKeys((prev) => [...prev, r.rowKey])
                      }
                    }}
                  >
                    Takip Konusunu Al
                  </Button>
                </Tooltip>
              )}
            </div>
            <Select
              size="small"
              showSearch
              optionFilterProp="children"
              value={r.sucKonusu}
              onChange={(val) => {
                updateRowField(r.rowKey, { sucKonusu: val })
                if (!selectedKeys.includes(r.rowKey)) {
                  setSelectedKeys((prev) => [...prev, r.rowKey])
                }
              }}
              style={{ width: '100%' }}
            >
              {optionsPool.map((cv) => (
                <Option key={cv} value={cv}>
                  {cv}
                </Option>
              ))}
            </Select>
            {existingCrime && topicDirection === 'to_engelleme' && normalizeTrAscii(existingCrime) !== normalizeTrAscii(r.sucKonusu) && (
              <span style={{ fontSize: 10.5, color: '#faad14' }}>
                Erişim Engelleme: {existingCrime} → <strong>{r.sucKonusu}</strong>
              </span>
            )}
            {topicDirection === 'to_takip' && normalizeTrAscii(r.takipKonusu) !== normalizeTrAscii(r.sucKonusu) && (
              <span style={{ fontSize: 10.5, color: '#52c41a' }}>
                Takip Konusu Güncellenecek: {r.takipKonusu} → <strong>{r.sucKonusu}</strong>
              </span>
            )}
          </div>
        )
      },
    },
    {
      title: 'Kurum',
      dataIndex: 'kurum',
      width: 140,
      render: (v: string, r: DecisionSyncRow) => (
        <Select
          size="small"
          value={v}
          onChange={(val) => updateRowField(r.rowKey, { kurum: val })}
          style={{ width: '100%' }}
        >
          {KURUM_LISTESI.map((k) => (
            <Option key={k} value={k}>
              {k}
            </Option>
          ))}
        </Select>
      ),
    },
    {
      title: 'URL (Talep / Kabul / Ret)',
      key: 'sayilar',
      width: 165,
      align: 'center' as const,
      render: (_: any, r: DecisionSyncRow) => {
        const dInfo = durumEtiket[r.hesaplananDurum] || durumEtiket.kabul
        return (
          <Space size={4} wrap style={{ justifyContent: 'center' }}>
            <Tag color="blue" style={{ margin: 0 }}>
              {r.talepUrlSayisi}
            </Tag>
            <Tag color="green" style={{ margin: 0 }}>
              +{r.kabulSayisi}
            </Tag>
            <Tag color="red" style={{ margin: 0 }}>
              -{r.redSayisi}
            </Tag>
            <Tag color={dInfo.color} style={{ margin: 0 }}>
              {dInfo.label}
            </Tag>
          </Space>
        )
      },
    },
    {
      title: 'Karşılaştırma Durumu',
      dataIndex: 'status',
      width: 155,
      render: (st: SyncRowStatus) => {
        if (st === 'eslesti') {
          return (
            <Tag icon={<CheckCircleOutlined />} color="success">
              Birebir Eşleşti
            </Tag>
          )
        }
        if (st === 'guncellenecek') {
          return (
            <Tag icon={<SyncOutlined />} color="warning">
              Sayı/Durum Farklı
            </Tag>
          )
        }
        if (st === 'aday_var') {
          return (
            <Tag icon={<SwapOutlined />} color="orange">
              Bekleyen Talep Var
            </Tag>
          )
        }
        return (
          <Tag icon={<PlusCircleOutlined />} color="processing">
            Erişim Engelleme'de Yok
          </Tag>
        )
      },
    },
    {
      title: 'Yapılacak Eşleştirme İşlemi',
      key: 'actionMode',
      render: (_: any, r: DecisionSyncRow) => {
        const optionPool = [...r.candidateOptions]
        if (
          r.matchedExisting &&
          !optionPool.some(
            (x) => String(x.id ?? x.key) === String(r.matchedExisting.id ?? r.matchedExisting.key)
          )
        ) {
          optionPool.unshift(r.matchedExisting)
        }

        return (
          <Select
            size="small"
            value={r.actionMode}
            onChange={(val) => {
              updateRowField(r.rowKey, { actionMode: val })
              if (!selectedKeys.includes(r.rowKey)) {
                setSelectedKeys((prev) => [...prev, r.rowKey])
              }
            }}
            style={{ width: '100%', minWidth: 230 }}
            popupMatchSelectWidth={false}
          >
            <Option value="new">➕ Yeni Talep Kaydı Olarak Ekle</Option>
            {optionPool.map((ex) => {
              const exId = String(ex.id ?? ex.key)
              const kararLbl =
                ex.mahkeme_karar_no && ex.mahkeme_karar_no !== '—'
                  ? `Karar: ${ex.mahkeme_karar_no}`
                  : 'Karar No Girilmemiş'
              return (
                <Option key={exId} value={exId}>
                  🔄 Güncelle: [{ex.talep_tarihi || '—'}] {ex.suc_konusu} — {ex.talep_url_sayisi || 0}{' '}
                  URL ({kararLbl})
                </Option>
              )
            })}
          </Select>
        )
      },
    },
  ]

  return (
    <Modal
      title={
        <Space>
          <SwapOutlined style={{ color: '#fa8c16' }} />
          <span>Erişim Engelleme Tablosu ile Karşılaştır & Eşleştir</span>
        </Space>
      }
      open={open}
      onCancel={onClose}
      width={1120}
      footer={
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
          <span style={{ fontSize: 12, color: 'var(--text-secondary)' }}>
            Seçili <strong>{selectedKeys.length}</strong> karar işlenecek (Birebir eşleşen kayıtlar
            varsayılan olarak atlanır).
          </span>
          <Space>
            <Button onClick={onClose}>Kapat</Button>
            <Button
              type="primary"
              icon={<SwapOutlined />}
              loading={saving}
              disabled={selectedKeys.length === 0}
              style={{ background: '#fa8c16', borderColor: '#fa8c16' }}
              onClick={handleApplySync}
            >
              Seçilenleri Eşleştir / Aktar ({selectedKeys.length})
            </Button>
          </Space>
        </div>
      }
    >
      <Alert
        type="info"
        showIcon
        style={{ marginBottom: 12 }}
        message="Mahkeme Kararı Eşleştirme & Suç Konusu Aktarımı"
        description="Yüklenen mahkeme kararları (D.İş No), Erişim Engelleme tablosundaki Mahkeme Karar No kayıtlarıyla eşleştirilir. Varsayılan olarak Erişim Engelleme'deki suç konusu Erişim Engeli Takibi kayıtlarına aktarılır; isterseniz yönü değiştirebilirsiniz."
      />

      <div
        style={{
          display: 'flex',
          justifyContent: 'space-between',
          alignItems: 'center',
          flexWrap: 'wrap',
          gap: 8,
          marginBottom: 12,
        }}
      >
        <Space wrap>
          <Tag color="default">Toplam Karar Grubu: {counts.total}</Tag>
          <Tag color="success">Birebir Eşleşen: {counts.matched}</Tag>
          <Tag color="warning">Güncellenebilir / Adaylı: {counts.updatable}</Tag>
          <Tag color="processing">Yeni Eklenecek: {counts.brandNew}</Tag>
        </Space>

        <Space wrap size={8}>
          <Segmented
            size="small"
            value={topicDirection}
            onChange={(v) => handleTopicDirectionChange(v as 'to_takip' | 'to_engelleme')}
            options={[
              { label: 'Erişim Engelleme → Takibe Aktar', value: 'to_takip' },
              { label: 'Takip → Erişim Engellemeye Aktar', value: 'to_engelleme' },
            ]}
          />
          <Segmented
            size="small"
            value={statusFilter}
            onChange={(v) => setStatusFilter(v as any)}
            options={[
              { label: `Tümü (${counts.total})`, value: 'all' },
              { label: `İşlem Bekleyenler (${counts.total - counts.matched})`, value: 'pending' },
              { label: `Eşleşenler (${counts.matched})`, value: 'matched' },
            ]}
          />
        </Space>
      </div>

      <Table
        size="small"
        loading={loadingExisting}
        dataSource={filteredRows}
        columns={columns}
        rowKey="rowKey"
        rowSelection={{
          selectedRowKeys: selectedKeys,
          onChange: (keys) => setSelectedKeys(keys),
        }}
        pagination={{ pageSize: 10, showSizeChanger: true }}
        scroll={{ x: 980 }}
      />
    </Modal>
  )
}
