import React, { useEffect, useMemo, useState } from 'react'
import {
  Alert,
  Button,
  Checkbox,
  InputNumber,
  Modal,
  Space,
  Switch,
  Tag,
} from 'antd'
import {
  CheckCircleOutlined,
  SyncOutlined,
  WarningOutlined,
} from '@ant-design/icons'
import { useThemeColors } from '../../utils/themeColors'
import {
  ABAylikAyVerisi,
  AB_AY_ISIMLERI,
  AB_SUC_UNSURU_SATIRLARI,
  calcAyToplamMateryal,
  createEmptyAyVerisi,
  formatNumberTr,
  toNum,
} from './abTypesAndHelpers'

type SyncFieldKey =
  | 'bilgisayar_hdd'
  | 'cd_dvd_disket'
  | 'fotograf_kamera'
  | 'hafiza_flash'
  | 'dvr'
  | 'tablet'
  | 'sim_kart'
  | 'cep_telefonu'
  | 'gelen_evrak'
  | 'giden_evrak'

const SYNC_FIELDS: { key: SyncFieldKey; label: string; isEvrak?: boolean }[] = [
  ...AB_SUC_UNSURU_SATIRLARI.map((s) => ({ key: s.key as SyncFieldKey, label: s.label })),
  { key: 'gelen_evrak', label: 'GELEN FİZİKİ EVRAK (Kümülatif)', isEvrak: true },
  { key: 'giden_evrak', label: 'GİDEN FİZİKİ EVRAK (Kümülatif)', isEvrak: true },
]

interface Props {
  open: boolean
  yil: string
  weekCountInYear: number
  existingYearData: Record<string, ABAylikAyVerisi>
  computedYearData: Record<string, ABAylikAyVerisi>
  onClose: () => void
  onConfirm: (
    approvedMonths: Record<string, ABAylikAyVerisi>,
    approvedMonthNums: number[]
  ) => Promise<void>
}

interface MonthDiffInfo {
  monthNum: number
  monthKey: string
  monthName: string
  existing: ABAylikAyVerisi
  computed: ABAylikAyVerisi
  diffKeys: SyncFieldKey[]
  status: 'same' | 'new' | 'diff'
  hasAnyData: boolean
}

export default function ABHaftalikSyncModal({
  open,
  yil,
  weekCountInYear,
  existingYearData,
  computedYearData,
  onClose,
  onConfirm,
}: Props) {
  const tc = useThemeColors()
  const [onlyDiffMonths, setOnlyDiffMonths] = useState(false)
  const [onlyDiffFields, setOnlyDiffFields] = useState(false)
  const [selectedMonths, setSelectedMonths] = useState<Record<string, boolean>>({})
  const [drafts, setDrafts] = useState<Record<string, ABAylikAyVerisi>>({})
  const [saving, setSaving] = useState(false)

  const monthDiffs: MonthDiffInfo[] = useMemo(() => {
    const list: MonthDiffInfo[] = []
    for (let m = 1; m <= 12; m++) {
      const mKey = String(m)
      const ex = existingYearData?.[mKey] || createEmptyAyVerisi(false)
      const co = computedYearData?.[mKey] || createEmptyAyVerisi(false)
      const exHas =
        Boolean(ex.girildi) ||
        calcAyToplamMateryal(ex) > 0 ||
        toNum(ex.gelen_evrak) > 0 ||
        toNum(ex.giden_evrak) > 0
      const coHas =
        Boolean(co.girildi) ||
        calcAyToplamMateryal(co) > 0 ||
        toNum(co.gelen_evrak) > 0 ||
        toNum(co.giden_evrak) > 0

      const diffKeys: SyncFieldKey[] = []
      if (coHas || exHas) {
        for (const f of SYNC_FIELDS) {
          if (toNum(ex[f.key]) !== toNum(co[f.key])) {
            diffKeys.push(f.key)
          }
        }
      }

      let status: 'same' | 'new' | 'diff' = 'same'
      if (!exHas && coHas) status = 'new'
      else if (diffKeys.length > 0 && coHas) status = 'diff'

      list.push({
        monthNum: m,
        monthKey: mKey,
        monthName: AB_AY_ISIMLERI[m - 1] || `${m}. Ay`,
        existing: ex,
        computed: co,
        diffKeys,
        status,
        hasAnyData: exHas || coHas,
      })
    }
    return list
  }, [existingYearData, computedYearData])

  // Modal açıldığında taslakları haftalıktan hesaplanan değerlerle ve uyuşmayan ayları seçili başlat
  useEffect(() => {
    if (!open) return
    const nextSel: Record<string, boolean> = {}
    const nextDrafts: Record<string, ABAylikAyVerisi> = {}
    for (const info of monthDiffs) {
      nextSel[info.monthKey] = info.status === 'diff' || info.status === 'new'
      nextDrafts[info.monthKey] = {
        ...createEmptyAyVerisi(true),
        ...info.computed,
        girildi: true,
      }
    }
    setSelectedMonths(nextSel)
    setDrafts(nextDrafts)
    setOnlyDiffMonths(false)
    setOnlyDiffFields(false)
  }, [open, monthDiffs])

  const diffMonthCount = useMemo(
    () => monthDiffs.filter((m) => m.status === 'diff' || m.status === 'new').length,
    [monthDiffs]
  )
  const sameMonthCount = useMemo(
    () => monthDiffs.filter((m) => m.status === 'same' && m.hasAnyData).length,
    [monthDiffs]
  )
  const selectedMonthNums = useMemo(
    () =>
      monthDiffs
        .filter((m) => selectedMonths[m.monthKey])
        .map((m) => m.monthNum),
    [monthDiffs, selectedMonths]
  )

  const visibleMonths = useMemo(() => {
    if (onlyDiffMonths) {
      return monthDiffs.filter((m) => m.status === 'diff' || m.status === 'new')
    }
    return monthDiffs.filter((m) => m.hasAnyData)
  }, [monthDiffs, onlyDiffMonths])

  const updateDraftField = (monthKey: string, field: SyncFieldKey, val: number) => {
    setDrafts((prev) => ({
      ...prev,
      [monthKey]: {
        ...(prev[monthKey] || createEmptyAyVerisi(true)),
        [field]: toNum(val),
        girildi: true,
      },
    }))
    // Kullanıcı bir alanı düzenlediyse o ayı otomatik seçili yap
    setSelectedMonths((prev) => ({ ...prev, [monthKey]: true }))
  }

  const copyFromSource = (monthKey: string, src: ABAylikAyVerisi) => {
    setDrafts((prev) => ({
      ...prev,
      [monthKey]: {
        ...createEmptyAyVerisi(true),
        ...src,
        girildi: true,
      },
    }))
  }

  const handleConfirm = async () => {
    if (selectedMonthNums.length === 0) return
    setSaving(true)
    try {
      const payload: Record<string, ABAylikAyVerisi> = {}
      for (const m of selectedMonthNums) {
        const mKey = String(m)
        payload[mKey] = {
          ...(drafts[mKey] || createEmptyAyVerisi(true)),
          girildi: true,
        }
      }
      await onConfirm(payload, selectedMonthNums)
    } finally {
      setSaving(false)
    }
  }

  return (
    <Modal
      open={open}
      onCancel={onClose}
      onOk={handleConfirm}
      confirmLoading={saving}
      okButtonProps={{ disabled: selectedMonthNums.length === 0 }}
      okText={`Onayla ve Aktar (${selectedMonthNums.length} Ay)`}
      cancelText="İptal"
      width={980}
      destroyOnClose
      styles={{ body: { maxHeight: '72vh', overflowY: 'auto', paddingRight: 6 } }}
      title={
        <Space wrap>
          <SyncOutlined style={{ color: '#13c2c2' }} />
          <span>Haftalıktan Aylık &amp; Yıllık Karşılaştırma ve Eşitleme</span>
          <Tag color="cyan">{yil} Yılı</Tag>
          <Tag>{weekCountInYear} Haftalık Dönem</Tag>
        </Space>
      }
    >
      <Alert
        type="info"
        showIcon
        style={{ marginBottom: 12 }}
        message={`Yalnızca ${yil} yılı kontrol edilir; diğer yıllara (2013–2025 vb.) dokunulmaz.`}
        description="Aşağıda mevcut Aylık İstatistik tablonuz ile Haftalık İstatistikten hesaplanan kümülatif değerler karşılaştırılmıştır. İstediğiniz ayları seçebilir, sağdaki kutulardan rakamları elle düzenleyip onayladıktan sonra aktarabilirsiniz."
      />

      {/* Özet & Filtre Barı */}
      <div
        style={{
          display: 'flex',
          flexWrap: 'wrap',
          justifyContent: 'space-between',
          alignItems: 'center',
          gap: 10,
          padding: '8px 12px',
          marginBottom: 12,
          borderRadius: 8,
          background: tc.bgElevated,
          border: `1px solid ${tc.border}`,
        }}
      >
        <Space wrap>
          <Tag color={diffMonthCount > 0 ? 'orange' : 'green'} icon={diffMonthCount > 0 ? <WarningOutlined /> : <CheckCircleOutlined />}>
            Uyuşmayan / Yeni: <b>{diffMonthCount}</b> Ay
          </Tag>
          <Tag color="green">
            Birebir Aynı: <b>{sameMonthCount}</b> Ay
          </Tag>
          <Tag color="cyan">
            Aktarılacak: <b>{selectedMonthNums.length}</b> Ay
          </Tag>
        </Space>

        <Space wrap>
          <Space size={6}>
            <Switch size="small" checked={onlyDiffMonths} onChange={setOnlyDiffMonths} />
            <span style={{ fontSize: 12 }}>Sadece Uyuşmayan Aylar</span>
          </Space>
          <Space size={6}>
            <Switch size="small" checked={onlyDiffFields} onChange={setOnlyDiffFields} />
            <span style={{ fontSize: 12 }}>Sadece Farklı Kalemler</span>
          </Space>
          <Button
            size="small"
            onClick={() => {
              const next: Record<string, boolean> = {}
              monthDiffs.forEach((m) => {
                next[m.monthKey] = m.status === 'diff' || m.status === 'new'
              })
              setSelectedMonths(next)
            }}
          >
            Uyuşmayanları Seç
          </Button>
          <Button size="small" onClick={() => setSelectedMonths({})}>
            Temizle
          </Button>
        </Space>
      </div>

      {diffMonthCount === 0 && (
        <Alert
          type="success"
          showIcon
          icon={<CheckCircleOutlined />}
          style={{ marginBottom: 12 }}
          message={`${yil} yılı Aylık İstatistik tablosu, Haftalık İstatistik kayıtlarıyla birebir uyumludur.`}
          description="Aşağıda eşleşen tüm ayları ve değerlerini inceleyebilir, isterseniz herhangi bir ayı seçip düzenleyerek aktarabilirsiniz."
        />
      )}

      {visibleMonths.length === 0 ? (
        <Alert
          type="warning"
          showIcon
          message={
            onlyDiffMonths && diffMonthCount === 0
              ? 'Uyuşmayan ay bulunamadı. Eşleşen ayları görmek için "Sadece Uyuşmayan Aylar" filtresini kapatabilirsiniz.'
              : `${yil} yılına ait haftalık veya aylık veri bulunamadı.`
          }
        />
      ) : (
        <div style={{ display: 'flex', flexDirection: 'column', gap: 12 }}>
          {visibleMonths.map((info) => {
            const isChecked = Boolean(selectedMonths[info.monthKey])
            const draft = drafts[info.monthKey] || info.computed
            const exTot = calcAyToplamMateryal(info.existing)
            const coTot = calcAyToplamMateryal(info.computed)
            const drTot = calcAyToplamMateryal(draft)
            const rowsToShow = onlyDiffFields
              ? SYNC_FIELDS.filter(
                  (f) =>
                    info.diffKeys.includes(f.key) ||
                    toNum(draft[f.key]) !== toNum(info.existing[f.key])
                )
              : SYNC_FIELDS

            return (
              <div
                key={info.monthKey}
                style={{
                  border: `1px solid ${isChecked ? '#13c2c2' : tc.border}`,
                  borderRadius: 8,
                  overflow: 'hidden',
                  opacity: isChecked ? 1 : 0.72,
                }}
              >
                {/* Ay Başlığı */}
                <div
                  style={{
                    display: 'flex',
                    flexWrap: 'wrap',
                    justifyContent: 'space-between',
                    alignItems: 'center',
                    gap: 8,
                    padding: '8px 12px',
                    background: isChecked ? 'rgba(19, 194, 194, 0.12)' : tc.bgElevated,
                    borderBottom: `1px solid ${tc.border}`,
                  }}
                >
                  <Space wrap>
                    <Checkbox
                      checked={isChecked}
                      onChange={(e) =>
                        setSelectedMonths((prev) => ({
                          ...prev,
                          [info.monthKey]: e.target.checked,
                        }))
                      }
                    >
                      <span style={{ fontWeight: 700, fontSize: 13.5 }}>
                        {info.monthNum}. Ay ({info.monthName} {yil})
                      </span>
                    </Checkbox>
                    {info.status === 'new' && <Tag color="blue">Yeni Ay</Tag>}
                    {info.status === 'diff' && (
                      <Tag color="orange">{info.diffKeys.length} Kalemde Fark</Tag>
                    )}
                    {info.status === 'same' && <Tag color="green">Birebir Aynı</Tag>}
                  </Space>

                  <Space wrap size={8}>
                    <span style={{ fontSize: 12, color: tc.textSecondary }}>
                      Suç Unsuru Toplam: <b>{formatNumberTr(exTot)}</b> →{' '}
                      <b style={{ color: '#13c2c2' }}>{formatNumberTr(drTot)}</b>
                      {drTot !== exTot && (
                        <span
                          style={{
                            marginLeft: 4,
                            color: drTot > exTot ? '#52c41a' : '#ff4d4f',
                            fontWeight: 700,
                          }}
                        >
                          ({drTot > exTot ? '+' : ''}
                          {drTot - exTot})
                        </span>
                      )}
                    </span>
                    <Button
                      size="small"
                      onClick={() => copyFromSource(info.monthKey, info.computed)}
                    >
                      Haftalık Al ({formatNumberTr(coTot)})
                    </Button>
                    <Button
                      size="small"
                      onClick={() => copyFromSource(info.monthKey, info.existing)}
                    >
                      Mevcutu Koru ({formatNumberTr(exTot)})
                    </Button>
                  </Space>
                </div>

                {/* Kalem Karşılaştırma Tablosu */}
                <div style={{ overflowX: 'auto' }}>
                  <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: 12.5 }}>
                    <thead>
                      <tr style={{ background: tc.bgElevated }}>
                        <th style={{ padding: '6px 10px', textAlign: 'left', borderBottom: `1px solid ${tc.border}` }}>
                          Kalem
                        </th>
                        <th style={{ padding: '6px 10px', textAlign: 'center', width: 125, borderBottom: `1px solid ${tc.border}` }}>
                          Mevcut Aylık
                        </th>
                        <th style={{ padding: '6px 10px', textAlign: 'center', width: 145, borderBottom: `1px solid ${tc.border}` }}>
                          Haftalık Hesaplanan
                        </th>
                        <th style={{ padding: '6px 10px', textAlign: 'center', width: 85, borderBottom: `1px solid ${tc.border}` }}>
                          Fark
                        </th>
                        <th style={{ padding: '6px 10px', textAlign: 'center', width: 155, borderBottom: `1px solid ${tc.border}` }}>
                          Aktarılacak (Düzenle)
                        </th>
                      </tr>
                    </thead>
                    <tbody>
                      {rowsToShow.map((f) => {
                        const exVal = toNum(info.existing[f.key])
                        const coVal = toNum(info.computed[f.key])
                        const drVal = toNum(draft[f.key])
                        const diff = coVal - exVal
                        const isDiff = diff !== 0
                        return (
                          <tr
                            key={f.key}
                            style={{
                              background: isDiff ? 'rgba(250, 140, 22, 0.08)' : undefined,
                              borderBottom: `1px solid ${tc.borderSubtle}`,
                            }}
                          >
                            <td
                              style={{
                                padding: '5px 10px',
                                fontWeight: f.isEvrak ? 700 : 500,
                                color: f.isEvrak ? '#1668dc' : tc.text,
                              }}
                            >
                              {f.label}
                            </td>
                            <td style={{ padding: '5px 10px', textAlign: 'center' }}>
                              {formatNumberTr(exVal)}
                            </td>
                            <td style={{ padding: '5px 10px', textAlign: 'center', fontWeight: isDiff ? 700 : 400 }}>
                              {formatNumberTr(coVal)}
                            </td>
                            <td
                              style={{
                                padding: '5px 10px',
                                textAlign: 'center',
                                fontWeight: 700,
                                color: diff === 0 ? tc.textSecondary : diff > 0 ? '#52c41a' : '#ff4d4f',
                              }}
                            >
                              {diff === 0 ? '—' : `${diff > 0 ? '+' : ''}${diff}`}
                            </td>
                            <td style={{ padding: '4px 10px', textAlign: 'center' }}>
                              <InputNumber
                                size="small"
                                min={0}
                                value={drVal}
                                onChange={(v) => updateDraftField(info.monthKey, f.key, toNum(v))}
                                style={{
                                  width: 115,
                                  borderColor: drVal !== exVal ? '#13c2c2' : undefined,
                                }}
                              />
                            </td>
                          </tr>
                        )
                      })}
                    </tbody>
                  </table>
                </div>
              </div>
            )
          })}
        </div>
      )}
    </Modal>
  )
}
