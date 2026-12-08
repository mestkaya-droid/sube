/**
 * ABExcelImportDiffModal.tsx
 *
 * Adli Bilişim Büro Amirliği — 2 Adımlı Excel Sayfa Eşleştirme &
 * Eski ↔ Yeni Karşılaştırmalı (Eksik / Fazla / Fark) Seçmeli Aktarım Modalı
 */

import React, { useEffect, useMemo, useState } from 'react'
import {
  Alert,
  Badge,
  Button,
  Col,
  Input,
  Modal,
  Row,
  Segmented,
  Select,
  Space,
  Spin,
  Table,
  Tabs,
  Tag,
  message,
} from 'antd'
import {
  ArrowLeftOutlined,
  ArrowRightOutlined,
  CheckCircleOutlined,
  DiffOutlined,
  SearchOutlined,
} from '@ant-design/icons'
import axios from 'axios'
import { useThemeColors } from '../../utils/themeColors'
import {
  ABAylikTablolar,
  ABDosyaKaydi,
  ABExcelImportResult,
  ABExcelSheetMapping,
  ABExcelSheetRole,
  ABExcelWorkbookInspection,
  ABHaftalikDonem,
  ABSahisRaporu,
  ABYillikTablo,
  AB_COLL_SAHIS,
  calcHareketMobilMateryal,
  calcHareketVeriMateryal,
  parseABExcelWithMapping,
  toNum,
} from './abTypesAndHelpers'
import {
  ABDiffItem,
  ABDiffModuleKey,
  ABDiffStatus,
  ABFullDiffReport,
  applySelectedABDiffs,
  computeABExcelDiff,
} from './abExcelDiffHelper'

interface ABExcelImportDiffModalProps {
  open: boolean
  inspection: ABExcelWorkbookInspection | null
  existingDosyalar: ABDosyaKaydi[]
  existingHaftaliklar: ABHaftalikDonem[]
  existingAylik: ABAylikTablolar
  existingYillik: ABYillikTablo
  onClose: () => void
  onApply: (payload: ReturnType<typeof applySelectedABDiffs> & { summary: string[] }) => Promise<void>
}

const MODULE_TABS: Array<{ key: ABDiffModuleKey; label: string }> = [
  { key: 'delil', label: '📂 Delil Listesi' },
  { key: 'biten', label: '✅ Bitenler' },
  { key: 'tc', label: '🆔 TC Şahıs' },
  { key: 'haftalik', label: '📅 Haftalık' },
  { key: 'aylik', label: '📊 Aylık' },
  { key: 'yillik', label: '📈 Yıllık' },
]

const STATUS_META: Record<ABDiffStatus, { label: string; color: string }> = {
  new: { label: 'Yeni (Eklenecek)', color: 'success' },
  changed: { label: 'Farklı (Güncellenecek)', color: 'warning' },
  only_existing: { label: 'Sadece Sistemde (Excelde Yok)', color: 'error' },
  same: { label: 'Birebir Aynı', color: 'default' },
}

export default function ABExcelImportDiffModal({
  open,
  inspection,
  existingDosyalar,
  existingHaftaliklar,
  existingAylik,
  existingYillik,
  onClose,
  onApply,
}: ABExcelImportDiffModalProps) {
  const tc = useThemeColors()

  const [step, setStep] = useState<'map' | 'diff'>('map')
  const [sheetMapping, setSheetMapping] = useState<ABExcelSheetMapping>({
    delil: null,
    biten: null,
    tc: null,
    haftalik: null,
    genel: null,
  })
  const [parsedResult, setParsedResult] = useState<ABExcelImportResult | null>(null)
  const [existingSahislar, setExistingSahislar] = useState<ABSahisRaporu[]>([])
  const [comparing, setComparing] = useState(false)
  const [applying, setApplying] = useState(false)

  const [diffReport, setDiffReport] = useState<ABFullDiffReport | null>(null)
  const [selectedUids, setSelectedUids] = useState<Set<string>>(new Set())
  const [activeMod, setActiveMod] = useState<ABDiffModuleKey>('delil')
  const [statusFilter, setStatusFilter] = useState<'all' | ABDiffStatus>('all')
  const [searchText, setSearchText] = useState('')

  // Modal her yeni dosya ile açıldığında sıfırla
  useEffect(() => {
    if (open && inspection) {
      setStep('map')
      setSheetMapping(inspection.autoMapping)
      setDiffReport(null)
      setSelectedUids(new Set())
      setStatusFilter('all')
      setSearchText('')
      try {
        setParsedResult(parseABExcelWithMapping(inspection.workbook, inspection.autoMapping))
      } catch {
        setParsedResult(null)
      }
    }
  }, [open, inspection])

  const handleMappingChange = (role: ABExcelSheetRole, sheetName: string | null) => {
    if (!inspection) return
    const next: ABExcelSheetMapping = { ...sheetMapping, [role]: sheetName || null }
    setSheetMapping(next)
    try {
      setParsedResult(parseABExcelWithMapping(inspection.workbook, next))
    } catch (err: any) {
      message.error('Sayfa ayrıştırma hatası: ' + (err?.message || ''))
    }
  }

  // Adım 1 -> Adım 2: Mevcut verilerle karşılaştır
  const handleStartCompare = async () => {
    if (!inspection || !parsedResult) return
    const anyMapped = Object.values(sheetMapping).some(Boolean)
    if (!anyMapped) {
      message.warning('Lütfen en az bir Excel sayfası eşleştirin.')
      return
    }
    setComparing(true)
    try {
      let sahisList: ABSahisRaporu[] = []
      if (sheetMapping.tc) {
        try {
          const res = await axios.get(`/api/data/${AB_COLL_SAHIS}`)
          if (Array.isArray(res.data)) sahisList = res.data
        } catch {
          sahisList = []
        }
      }
      setExistingSahislar(sahisList)

      const report = computeABExcelDiff(
        {
          dosyalar: existingDosyalar,
          sahislar: sahisList,
          haftaliklar: existingHaftaliklar,
          aylikTablolar: existingAylik,
          yillikTablo: existingYillik,
        },
        parsedResult,
        {
          delil: Boolean(sheetMapping.delil),
          biten: Boolean(sheetMapping.biten),
          tc: Boolean(sheetMapping.tc),
          haftalik: Boolean(sheetMapping.haftalik),
          genel: Boolean(sheetMapping.genel),
        }
      )

      setDiffReport(report)
      setSelectedUids(new Set(report.defaultSelectedUids))

      // Verisi olan ilk sekmeyi otomatik aç
      const firstPopulated = MODULE_TABS.find((t) => report[t.key].length > 0)?.key || 'delil'
      setActiveMod(firstPopulated)
      setStatusFilter('all')
      setSearchText('')
      setStep('diff')
    } finally {
      setComparing(false)
    }
  }

  // Aktif sekmenin filtrelenmiş satırları
  const activeRows = useMemo(() => {
    if (!diffReport) return []
    const base = diffReport[activeMod] || []
    const q = searchText.trim().toLocaleLowerCase('tr-TR')
    return base.filter((it) => {
      if (statusFilter !== 'all' && it.status !== statusFilter) return false
      if (q) {
        const hay = `${it.title} ${it.subtitle} ${it.diffs.map((d) => `${d.label} ${d.oldVal} ${d.newVal}`).join(' ')}`.toLocaleLowerCase('tr-TR')
        if (!hay.includes(q)) return false
      }
      return true
    })
  }, [diffReport, activeMod, statusFilter, searchText])

  // Seçili işlem özet sayıları
  const selectedStats = useMemo(() => {
    if (!diffReport) return { add: 0, upd: 0, del: 0, total: 0 }
    const all: ABDiffItem[] = [
      ...diffReport.delil,
      ...diffReport.biten,
      ...diffReport.tc,
      ...diffReport.haftalik,
      ...diffReport.aylik,
      ...diffReport.yillik,
    ]
    let add = 0
    let upd = 0
    let del = 0
    for (const it of all) {
      if (!selectedUids.has(it.uid)) continue
      if (it.status === 'new') add++
      else if (it.status === 'changed') upd++
      else if (it.status === 'only_existing') del++
    }
    return { add, upd, del, total: add + upd + del }
  }, [diffReport, selectedUids])

  const selectByStatusInTab = (targetStatus: ABDiffStatus, mode: 'add' | 'clear') => {
    if (!diffReport) return
    const next = new Set(selectedUids)
    for (const it of diffReport[activeMod]) {
      if (it.status !== targetStatus) continue
      if (mode === 'add') next.add(it.uid)
      else next.delete(it.uid)
    }
    setSelectedUids(next)
  }

  const clearTabSelection = () => {
    if (!diffReport) return
    const next = new Set(selectedUids)
    for (const it of diffReport[activeMod]) next.delete(it.uid)
    setSelectedUids(next)
  }

  const handleConfirmApply = async () => {
    if (!diffReport || !parsedResult) return
    if (selectedStats.total === 0) {
      message.warning('Uygulanacak en az bir kayıt seçmelisiniz.')
      return
    }
    setApplying(true)
    try {
      const result = applySelectedABDiffs(
        {
          dosyalar: existingDosyalar,
          sahislar: existingSahislar,
          haftaliklar: existingHaftaliklar,
          aylikTablolar: existingAylik,
          yillikTablo: existingYillik,
        },
        diffReport,
        selectedUids
      )
      await onApply({ ...result, summary: parsedResult.summary })
    } finally {
      setApplying(false)
    }
  }

  const activeTabSelectedKeys = useMemo(() => {
    return activeRows.filter((r) => selectedUids.has(r.uid)).map((r) => r.uid)
  }, [activeRows, selectedUids])

  return (
    <Modal
      title={
        <Space size={8}>
          <DiffOutlined style={{ color: '#13c2c2' }} />
          <span>
            {step === 'map'
              ? `1/2 — Excel Sayfa Eşleştirme${inspection ? ` (${inspection.fileName})` : ''}`
              : `2/2 — Eski ↔ Yeni Karşılaştırma ve Seçmeli Aktarım${inspection ? ` (${inspection.fileName})` : ''}`}
          </span>
        </Space>
      }
      open={open}
      onCancel={onClose}
      width={step === 'map' ? 700 : 1100}
      style={{ top: 20 }}
      destroyOnClose
      footer={
        step === 'map' ? (
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
            <Button onClick={onClose}>İptal</Button>
            <Button
              type="primary"
              loading={comparing}
              icon={<ArrowRightOutlined />}
              style={{ background: '#13c2c2', borderColor: '#13c2c2' }}
              onClick={handleStartCompare}
            >
              Eski Kayıtlarla Karşılaştır
            </Button>
          </div>
        ) : (
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: 10 }}>
            <Button icon={<ArrowLeftOutlined />} onClick={() => setStep('map')} disabled={applying}>
              Sayfa Eşleştirmeye Dön
            </Button>
            <Space wrap>
              <Tag color="success" style={{ margin: 0 }}>+{selectedStats.add} Eklenecek</Tag>
              <Tag color="warning" style={{ margin: 0 }}>~{selectedStats.upd} Güncellenecek</Tag>
              {selectedStats.del > 0 && (
                <Tag color="error" style={{ margin: 0 }}>-{selectedStats.del} Kaldırılacak</Tag>
              )}
              <Button onClick={onClose} disabled={applying}>İptal</Button>
              <Button
                type="primary"
                icon={<CheckCircleOutlined />}
                loading={applying}
                disabled={selectedStats.total === 0}
                style={{ background: '#13c2c2', borderColor: '#13c2c2' }}
                onClick={handleConfirmApply}
              >
                Seçilenleri Uygula ({selectedStats.total})
              </Button>
            </Space>
          </div>
        )
      }
    >
      {/* ── ADIM 1: SAYFA EŞLEŞTİRME ── */}
      {step === 'map' && inspection && (
        <div style={{ display: 'flex', flexDirection: 'column', gap: 14 }}>
          {inspection.missingRoles.length > 0 ? (
            <Alert
              type="warning"
              showIcon
              message="Bazı sayfalar otomatik ad eşleşmesiyle bulunamadı"
              description="Excel dosyanızdaki ilgili sayfaları aşağıdan seçin. Bir sonraki adımda mevcut kayıtlarla tek tek karşılaştırma yapılacaktır."
            />
          ) : (
            <Alert
              type="success"
              showIcon
              message="Tüm kurumsal sayfalar otomatik eşleştirildi"
              description="Eşleştirmeleri kontrol edip 'Eski Kayıtlarla Karşılaştır' butonuna basarak eksik, fazla ve değişen kayıtları inceleyebilirsiniz."
            />
          )}

          <div
            style={{
              border: `1px solid ${tc.border}`,
              borderRadius: 8,
              padding: 12,
              background: tc.bgElevated,
              display: 'flex',
              flexDirection: 'column',
              gap: 10,
            }}
          >
            <div style={{ fontWeight: 700, fontSize: 13 }}>
              Excel Sayfa Eşleştirme ({inspection.sheetNames.length} sayfa)
            </div>
            {(
              [
                { role: 'delil' as ABExcelSheetRole, label: '📂 Delil Listesi' },
                { role: 'biten' as ABExcelSheetRole, label: '✅ Bitenlerin Listesi' },
                { role: 'tc' as ABExcelSheetRole, label: '🆔 TC Şahıs Arşivi' },
                { role: 'haftalik' as ABExcelSheetRole, label: '📅 Haftalık İstatistik' },
                { role: 'genel' as ABExcelSheetRole, label: '📊 Genel İstatistik (Aylık & Yıllık)' },
              ] as const
            ).map((item) => {
              const selectedVal = sheetMapping[item.role]
              const isAuto = Boolean(selectedVal && selectedVal === inspection.autoMapping[item.role])
              return (
                <Row key={item.role} gutter={10} align="middle">
                  <Col xs={24} sm={10}>
                    <Space size={6}>
                      <span style={{ fontWeight: 600, fontSize: 12.5 }}>{item.label}</span>
                      {selectedVal ? (
                        <Tag color={isAuto ? 'success' : 'cyan'} style={{ margin: 0, fontSize: 10 }}>
                          {isAuto ? 'Otomatik' : 'Manuel'}
                        </Tag>
                      ) : (
                        <Tag style={{ margin: 0, fontSize: 10 }}>Atlandı</Tag>
                      )}
                    </Space>
                  </Col>
                  <Col xs={24} sm={14}>
                    <Select
                      allowClear
                      size="small"
                      style={{ width: '100%' }}
                      placeholder="— Aktarma / Atla —"
                      value={selectedVal || undefined}
                      onChange={(v) => handleMappingChange(item.role, v || null)}
                      options={inspection.sheetNames.map((sn) => ({
                        value: sn,
                        label: `${sn} (${inspection.sheetRowCounts[sn] || 0} dolu satır)`,
                      }))}
                    />
                  </Col>
                </Row>
              )
            })}
            {sheetMapping.haftalik && (
              <div
                style={{
                  marginTop: 2,
                  padding: '6px 10px',
                  borderRadius: 6,
                  background: 'rgba(19, 194, 194, 0.08)',
                  border: '1px dashed rgba(19, 194, 194, 0.35)',
                  fontSize: 11.5,
                  color: tc.textSecondary,
                }}
              >
                <div>
                  <b style={{ color: '#13c2c2' }}>📱 MOBİL MATERYAL Eşleşmesi:</b> Cep Telefonu + SİM Kart +{' '}
                  <b>H. Kartı</b> (Cep telefonundan sonra gelen) + Tablet
                </div>
                <div>
                  <b style={{ color: '#1668dc' }}>💻 VERİ MATERYAL Eşleşmesi:</b> <b>PC ve HDD</b> +{' '}
                  <b>Flash Disk + Hafıza Kartı + Fotoğraf Makinası / Mp3 / Navigasyon / Disket / DVR / Diğer</b> (PC ve HDD&apos;den sonra gelen kısım)
                </div>
              </div>
            )}
          </div>

          {parsedResult && parsedResult.summary.length > 0 ? (
            <Alert
              type="info"
              showIcon
              message="Seçili sayfalardan okunan özet:"
              description={
                <ul style={{ margin: '6px 0 0', paddingLeft: 18 }}>
                  {parsedResult.summary.map((s) => (
                    <li key={s}><b>{s}</b></li>
                  ))}
                </ul>
              }
            />
          ) : (
            <Alert
              type="error"
              showIcon
              message="Seçili eşleştirmeden okunabilir veri bulunamadı"
            />
          )}
        </div>
      )}

      {/* ── ADIM 2: KARŞILAŞTIRMA & SEÇMELİ AKTARIM ── */}
      {step === 'diff' && (
        <Spin spinning={comparing || applying} tip={comparing ? 'Kayıtlar karşılaştırılıyor...' : 'Seçilen işlemler uygulanıyor...'}>
          {diffReport && (
            <div style={{ display: 'flex', flexDirection: 'column', gap: 12 }}>
              {/* Üst Özet Kartları */}
              <Row gutter={[10, 10]}>
                {[
                  { label: 'Yeni (Sistemde Yok)', val: diffReport.counts.all.newCount, color: '#52c41a', bg: 'rgba(82,196,26,0.08)' },
                  { label: 'Farklı (Güncellenecek)', val: diffReport.counts.all.changedCount, color: '#fa8c16', bg: 'rgba(250,140,22,0.08)' },
                  { label: 'Sadece Sistemde (Excelde Yok)', val: diffReport.counts.all.onlyExistingCount, color: '#ff4d4f', bg: 'rgba(255,77,79,0.08)' },
                  { label: 'Birebir Aynı (Değişiklik Yok)', val: diffReport.counts.all.sameCount, color: tc.textSecondary, bg: tc.bgElevated },
                ].map((c) => (
                  <Col xs={12} sm={6} key={c.label}>
                    <div
                      style={{
                        padding: '8px 12px',
                        borderRadius: 8,
                        border: `1px solid ${tc.border}`,
                        background: c.bg,
                      }}
                    >
                      <div style={{ fontSize: 11, color: tc.textSecondary }}>{c.label}</div>
                      <div style={{ fontSize: 20, fontWeight: 700, color: c.color }}>{c.val}</div>
                    </div>
                  </Col>
                ))}
              </Row>

              {/* Modül Sekmeleri */}
              <Tabs
                activeKey={activeMod}
                onChange={(k) => {
                  setActiveMod(k as ABDiffModuleKey)
                  setStatusFilter('all')
                  setSearchText('')
                }}
                size="small"
                items={MODULE_TABS.map((t) => {
                  const cnt = diffReport.counts[t.key]
                  const diffBadge = cnt.newCount + cnt.changedCount
                  return {
                    key: t.key,
                    label: (
                      <Space size={6}>
                        <span>{t.label}</span>
                        <Badge
                          count={diffBadge}
                          overflowCount={9999}
                          style={{ backgroundColor: diffBadge > 0 ? '#13c2c2' : '#8c8c8c' }}
                          showZero
                        />
                      </Space>
                    ),
                  }
                })}
              />

              {/* Filtre ve Hızlı Seçim Çubuğu */}
              <div style={{ display: 'flex', flexWrap: 'wrap', justifyContent: 'space-between', alignItems: 'center', gap: 8 }}>
                <Space wrap size={8}>
                  <Segmented
                    size="small"
                    value={statusFilter}
                    onChange={(v) => setStatusFilter(v as any)}
                    options={[
                      { label: `Tümü (${diffReport.counts[activeMod].total})`, value: 'all' },
                      { label: `🟢 Yeni (${diffReport.counts[activeMod].newCount})`, value: 'new' },
                      { label: `🟡 Farklı (${diffReport.counts[activeMod].changedCount})`, value: 'changed' },
                      { label: `🔴 Sistemde (${diffReport.counts[activeMod].onlyExistingCount})`, value: 'only_existing' },
                      { label: `⚪ Aynı (${diffReport.counts[activeMod].sameCount})`, value: 'same' },
                    ]}
                  />
                  <Input
                    size="small"
                    allowClear
                    placeholder="Kayıt veya fark ara..."
                    prefix={<SearchOutlined />}
                    value={searchText}
                    onChange={(e) => setSearchText(e.target.value)}
                    style={{ width: 200 }}
                  />
                </Space>

                <Space wrap size={6}>
                  <Button size="small" onClick={() => selectByStatusInTab('new', 'add')}>
                    Yenileri Seç
                  </Button>
                  <Button size="small" onClick={() => selectByStatusInTab('changed', 'add')}>
                    Farklıları Seç
                  </Button>
                  <Button size="small" onClick={clearTabSelection}>
                    Sekme Seçimini Temizle
                  </Button>
                </Space>
              </div>

              {/* Karşılaştırma Tablosu */}
              <Table<ABDiffItem>
                size="small"
                bordered
                rowKey="uid"
                dataSource={activeRows}
                pagination={{ pageSize: 10, showSizeChanger: true, pageSizeOptions: ['10', '25', '50'] }}
                scroll={{ y: 340 }}
                rowSelection={{
                  selectedRowKeys: activeTabSelectedKeys,
                  getCheckboxProps: (rec) => ({
                    disabled: rec.status === 'same',
                  }),
                  onChange: (keys) => {
                    const keySet = new Set(keys.map(String))
                    const next = new Set(selectedUids)
                    // Yalnızca şu an görünen satırların durumunu güncelle
                    for (const r of activeRows) {
                      if (r.status === 'same') continue
                      if (keySet.has(r.uid)) next.add(r.uid)
                      else next.delete(r.uid)
                    }
                    setSelectedUids(next)
                  },
                }}
                columns={[
                  {
                    title: 'Durum',
                    dataIndex: 'status',
                    width: 175,
                    render: (st: ABDiffStatus, rec) => {
                      const isSel = selectedUids.has(rec.uid)
                      return (
                        <Space direction="vertical" size={2}>
                          <Tag color={STATUS_META[st].color} style={{ margin: 0 }}>
                            {STATUS_META[st].label}
                          </Tag>
                          {st === 'only_existing' && (
                            <span style={{ fontSize: 10, color: isSel ? '#ff4d4f' : tc.textSecondary }}>
                              {isSel ? '⚠ Sistemden kaldırılacak' : 'Sistemde korunacak'}
                            </span>
                          )}
                        </Space>
                      )
                    },
                  },
                  {
                    title: 'Kayıt Bilgisi',
                    key: 'info',
                    width: 310,
                    render: (_: any, rec) => (
                      <div>
                        <div style={{ fontWeight: 600, fontSize: 12.5 }}>{rec.title}</div>
                        <div style={{ fontSize: 11, color: tc.textSecondary }}>{rec.subtitle}</div>
                      </div>
                    ),
                  },
                  {
                    title: 'Aktarım Detayı / Farklar (Eski → Yeni)',
                    key: 'diffs',
                    render: (_: any, rec) => {
                      const wItem: ABHaftalikDonem | undefined =
                        rec.module === 'haftalik' ? (rec.incomingItem || rec.existingItem) : undefined
                      const haftalikBreakdown = wItem ? (() => {
                        const h = wItem.hareket
                        const m = calcHareketMobilMateryal(h)
                        const v = calcHareketVeriMateryal(h)
                        const ac = wItem.acilis_bakiyesi
                        return (
                          <div style={{ display: 'flex', flexWrap: 'wrap', gap: 4, marginBottom: rec.diffs.length > 0 ? 4 : 0 }}>
                            {ac && (
                              <Tag color="purple" style={{ margin: 0, fontSize: 11 }}>
                                <b>📌 Önceki Haftalardan Devir (Açılış):</b> Şahıs {toNum(ac.genel_toplam?.biten_sahis)}/{toNum(ac.genel_toplam?.bekleyen_sahis)} • 📱 MOBİL {toNum(ac.mobil?.biten?.toplam)}/{toNum(ac.mobil?.bekleyen?.toplam)} • 💻 VERİ {toNum(ac.veri?.biten?.toplam)}/{toNum(ac.veri?.bekleyen?.toplam)}
                              </Tag>
                            )}
                            <Tag color="cyan" style={{ margin: 0, fontSize: 11 }}>
                              <b>📱 MOBİL MATERYAL (+{m.yeni} / {m.biten}):</b> Cep {toNum(h?.yeni_cep_telefonu)}/{toNum(h?.biten_cep_telefonu)} • SİM {toNum(h?.yeni_sim_kart)}/{toNum(h?.biten_sim_kart)} • H.Kartı {toNum(h?.yeni_mobil_hafiza)}/{toNum(h?.biten_mobil_hafiza)} • Tablet {toNum(h?.yeni_tablet)}/{toNum(h?.biten_tablet)}
                            </Tag>
                            <Tag color="geekblue" style={{ margin: 0, fontSize: 11 }}>
                              <b>💻 VERİ MATERYAL (+{v.yeni} / {v.biten}):</b> PC/HDD {toNum(h?.yeni_pc_hdd)}/{toNum(h?.biten_pc_hdd)} • Flash {toNum(h?.yeni_flash_disk)}/{toNum(h?.biten_flash_disk)} • Hafıza K. {toNum(h?.yeni_veri_hafiza)}/{toNum(h?.biten_veri_hafiza)} • Diğer {toNum(h?.yeni_diger_veri)}/{toNum(h?.biten_diger_veri)}
                            </Tag>
                          </div>
                        )
                      })() : null

                      if (rec.status === 'new') {
                        return (
                          <div>
                            {haftalikBreakdown}
                            <span style={{ color: '#52c41a', fontSize: 12 }}>Sistemde yok — yeni kayıt olarak eklenecek</span>
                          </div>
                        )
                      }
                      if (rec.status === 'only_existing') {
                        return (
                          <div>
                            {haftalikBreakdown}
                            <span style={{ color: '#ff4d4f', fontSize: 12 }}>Yüklenen Excel&apos;de bulunmuyor</span>
                          </div>
                        )
                      }
                      if (rec.status === 'same') {
                        return (
                          <div>
                            {haftalikBreakdown}
                            <span style={{ color: tc.textMuted, fontSize: 12 }}>Tüm alanlar birebir aynı</span>
                          </div>
                        )
                      }
                      return (
                        <div>
                          {haftalikBreakdown}
                          <div style={{ display: 'flex', flexWrap: 'wrap', gap: 4 }}>
                            {rec.diffs.map((d, idx) => (
                              <Tag key={`${d.label}_${idx}`} color="gold" style={{ margin: 0, fontSize: 11 }}>
                                <b>{d.label}:</b> {String(d.oldVal)} → <b>{String(d.newVal)}</b>
                              </Tag>
                            ))}
                          </div>
                        </div>
                      )
                    },
                  },
                ]}
              />
            </div>
          )}
        </Spin>
      )}
    </Modal>
  )
}
