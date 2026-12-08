import React, { useEffect, useState } from 'react'
import {
  Form, Input, Select, DatePicker, Button,
  InputNumber, message, Row, Col, Tooltip, Modal, Upload, Image, Switch, Alert, Tag, notification
} from 'antd'
import { useNavigate, useParams } from 'react-router-dom'
import dayjs from 'dayjs'
import customParseFormat from 'dayjs/plugin/customParseFormat'
import {
  ArrowLeftOutlined, SaveOutlined, CheckOutlined,
  FileTextOutlined, UserOutlined, TrophyOutlined,
  CalendarOutlined, TeamOutlined, LinkOutlined,
  IdcardOutlined, HomeOutlined, GlobalOutlined,
  NumberOutlined, BankOutlined, SendOutlined,
  SearchOutlined, InfoCircleOutlined, FilePdfOutlined,
  CheckCircleFilled, WarningFilled, CloseCircleFilled, BulbFilled,
  MinusCircleFilled, EditFilled, DownOutlined, UpOutlined, CloseOutlined, SelectOutlined, WarningOutlined, EyeOutlined,
  ThunderboltOutlined
} from '@ant-design/icons'
import { ONL_JUDICIAL_OUTCOMES, PLATFORMS, ONL_SENT_UNITS } from '../../constants'
import { useAuthStore } from '../../store'
import axios from 'axios'
import {
  parseResenReportFile, uploadCompressedPdf, type FieldKey, type FieldResult, type FieldStatus, type ParsedResenReport,
} from '../../utils/resenReportParser'
import { resolveGonderilenBirim } from '../../utils/birimResolver'
import PdfAssistDrawer from '../../components/ocr/PdfAssistDrawer'
import { getCachedData, setCachedData, getEditingRecord, clearEditingRecord } from '../../utils/dataCache'

dayjs.extend(customParseFormat)

const { Option } = Select
const { TextArea } = Input

const BLUE  = '#3b82f6'
const AMBER = '#f59e0b'
const GREEN = '#22c55e'

const inputStyle: React.CSSProperties = {
  background: 'var(--bg-base)',
  borderColor: 'var(--border-color)',
  color: 'var(--text-primary)',
  borderRadius: 8,
}

/* ── Bölüm başlık çubuğu ── */
function SectionBar({ icon, title, subtitle, color, step }: {
  icon: React.ReactNode; title: string; subtitle: string; color: string; step: number
}) {
  return (
    <div style={{ display: 'flex', alignItems: 'center', gap: 14, marginBottom: 22 }}>
      <div style={{
        width: 40, height: 40, borderRadius: 10,
        background: `linear-gradient(135deg, ${color}33, ${color}11)`,
        border: `1.5px solid ${color}55`,
        display: 'flex', alignItems: 'center', justifyContent: 'center',
        color, fontSize: 17, flexShrink: 0,
        boxShadow: `0 0 12px ${color}22`,
      }}>
        {icon}
      </div>
      <div style={{ flex: 1 }}>
        <div style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
          <span style={{ color: 'var(--text-primary)', fontWeight: 700, fontSize: 15 }}>{title}</span>
          <span style={{
            background: `${color}18`, color, borderRadius: 20,
            padding: '1px 10px', fontSize: 11, fontWeight: 600,
            border: `1px solid ${color}30`,
          }}>{step}/3</span>
        </div>
        <div style={{ color: 'var(--text-tertiary)', fontSize: 12, marginTop: 2 }}>{subtitle}</div>
      </div>
      <div style={{ flex: 1, height: 1, background: `linear-gradient(to right, ${color}40, transparent)` }} />
    </div>
  )
}

/* ── PDF okuma durumu görsel meta ── */
type FlagStatus = FieldStatus | 'edited'
const STATUS_META: Record<FlagStatus, { color: string; label: string; icon: React.ReactNode }> = {
  ok:       { color: '#22c55e', label: 'Okundu',       icon: <CheckCircleFilled /> },
  warn:     { color: '#f59e0b', label: 'Kontrol edin', icon: <WarningFilled /> },
  inferred: { color: '#58a6ff', label: 'Tahmini',      icon: <BulbFilled /> },
  missing:  { color: '#f85149', label: 'Okunamadı',    icon: <CloseCircleFilled /> },
  empty:    { color: 'var(--text-secondary)', label: 'Beklenen boş', icon: <MinusCircleFilled /> },
  edited:   { color: '#3fb950', label: 'Düzenlendi',   icon: <EditFilled /> },
}

/** PDF parser alanı → form alanı eşlemesi (ekrandaki sırayla) */
const PDF_FIELDS: Array<{ key: FieldKey; name: string; label: string }> = [
  { key: 'rapor_tarihi', name: 'rapor_tarihi',        label: 'Rapor Tarihi' },
  { key: 'rapor_no',     name: 'rapor_no',            label: 'Rapor No' },
  { key: 'platform',     name: 'incelenen_platform',  label: 'İncelenen Platform' },
  { key: 'kullanici',    name: 'incelenen_kullanici', label: 'Kullanıcı Adı / Hesap' },
  { key: 'url',          name: 'incelenen_url',       label: 'URL' },
  { key: 'ad_soyad',     name: 'supheli_adi',         label: 'Şüpheli Adı Soyadı' },
  { key: 'tc_kimlik',    name: 'supheli_tc',          label: 'T.C. Kimlik No' },
  { key: 'dogum_tarihi', name: 'supheli_dogum',       label: 'Doğum Tarihi' },
  { key: 'adres',        name: 'supheli_adres',       label: 'Adres / İkametgah' },
]

const isEmptyVal = (v: any) => v === undefined || v === null || (typeof v === 'string' && v.trim() === '')

/* ── Alan kutusu — Form.Item DIŞINDAKİ görsel wrapper ── */
function Field({ label, icon, color, required, hint, flag, children }: {
  label: string; icon: React.ReactNode; color: string
  required?: boolean; hint?: string; flag?: FieldResult; children: React.ReactNode
}) {
  const fm = flag ? STATUS_META[flag.status] : null
  return (
    <div
      className={fm ? 'pdf-flag-pulse' : undefined}
      style={{
        background: fm ? `linear-gradient(135deg, ${fm.color}10, var(--bg-base) 65%)` : 'var(--bg-base)',
        border: `1px solid ${fm ? fm.color + '66' : 'var(--border-subtle)'}`,
        borderLeft: `3px solid ${fm ? fm.color : color + '66'}`,
        borderRadius: 10,
        padding: '12px 14px',
        height: '100%',
        transition: 'background .25s ease, border-color .25s ease',
        ['--pdf-flag-color' as any]: fm ? `${fm.color}66` : undefined,
      }}>
      <div style={{
        display: 'flex', alignItems: 'center', gap: 6,
        marginBottom: 8, color: 'var(--text-primary)', fontSize: 12, fontWeight: 600,
      }}>
        <span style={{ color, opacity: .85 }}>{icon}</span>
        {label}
        {required && <span style={{ color: '#f85149', fontSize: 10 }}>*</span>}
        {hint && (
          <Tooltip title={hint}>
            <InfoCircleOutlined style={{ color: 'var(--text-muted)', fontSize: 11, marginLeft: 2 }} />
          </Tooltip>
        )}
        {fm && (
          <Tooltip title="Metinden Seç / Belgeyi İncele">
            <span 
              onClick={() => window.dispatchEvent(new CustomEvent('open-pdf-assist'))}
              style={{
                marginLeft: 'auto', display: 'inline-flex', alignItems: 'center', gap: 4,
                fontSize: 10.5, fontWeight: 600, color: fm.color,
                background: `${fm.color}18`, border: `1px solid ${fm.color}40`,
                borderRadius: 20, padding: '1px 8px', whiteSpace: 'nowrap',
                cursor: 'pointer', transition: 'all 0.2s',
                boxShadow: `0 0 10px ${fm.color}15`
              }}
              onMouseEnter={(e) => { e.currentTarget.style.background = `${fm.color}30` }}
              onMouseLeave={(e) => { e.currentTarget.style.background = `${fm.color}18` }}
            >
              {fm.icon} PDF: {fm.label}
            </span>
          </Tooltip>
        )}
      </div>
      {children}
      {fm && flag?.reason && (
        <div style={{ color: fm.color, opacity: .85, fontSize: 11, marginTop: 6 }}>{flag.reason}</div>
      )}
    </div>
  )
}

/* ── Kısayol: ortak Field+FormItem birleşimi ──
   Bileşen dışında tanımlı: her render'da yeni tip oluşup inputların
   yeniden mount edilmesini (odak kaybı) önler. */
function FI({
  name, label, icon, color, required: req, hint, rules, initialValue, flag, children,
}: {
  name: string; label: string; icon: React.ReactNode; color: string
  required?: boolean; hint?: string; rules?: any[]; initialValue?: any
  flag?: FieldResult; children: React.ReactNode
}) {
  return (
    <Field label={label} icon={icon} color={color} required={req} hint={hint} flag={flag}>
      <Form.Item name={name} rules={rules} initialValue={initialValue} style={{ marginBottom: 0 }}>
        {children}
      </Form.Item>
    </Field>
  )
}

/* ── Bölüm paneli ── */
function Panel({ color, children }: { color: string; children: React.ReactNode }) {
  return (
    <div style={{
      background: `linear-gradient(135deg, ${color}07, var(--bg-surface) 60%)`,
      border: `1px solid ${color}25`,
      borderRadius: 14,
      padding: '24px 26px',
      marginBottom: 18,
      position: 'relative',
      overflow: 'hidden',
    }}>
      <div style={{
        position: 'absolute', top: -40, right: -40,
        width: 120, height: 120, borderRadius: '50%',
        background: `radial-gradient(circle, ${color}15, transparent 70%)`,
        pointerEvents: 'none',
      }} />
      {children}
    </div>
  )
}

/* ── PDF okuma sonuç paneli ── */
function PdfResultPanel({ result, fileName, flags, collapsed, onToggle, onClose, onJump }: {
  result: ParsedResenReport; fileName: string; flags: Record<string, FieldResult>
  collapsed: boolean; onToggle: () => void; onClose: () => void; onJump: (name: string) => void
}) {
  const items = PDF_FIELDS.map(f => {
    const orig = result.fields[f.key]
    const status: FlagStatus =
      orig.status !== 'ok' && orig.status !== 'empty' && !flags[f.name] ? 'edited' : orig.status
    return { ...f, orig, status }
  })
  const count = (s: FlagStatus) => items.filter(i => i.status === s).length
  const done = count('ok') + count('edited') + count('empty')
  const pending = items.length - done
  const sourceLabel = { text: 'Metin katmanı', ocr: 'OCR', mixed: 'Karma (Metin + OCR)', none: 'Okunamadı' }[result.source]
  const accent = pending === 0 ? GREEN : count('missing') > 0 ? '#f85149' : AMBER
  const pct = Math.round((done / items.length) * 100)

  return (
    <div style={{
      background: `linear-gradient(135deg, ${accent}12, var(--bg-surface) 55%)`,
      border: `1px solid ${accent}40`, borderRadius: 14,
      padding: '16px 20px', marginBottom: 18, position: 'relative', overflow: 'hidden',
    }}>
      <div style={{ display: 'flex', alignItems: 'center', gap: 12, flexWrap: 'wrap' }}>
        <div style={{
          width: 36, height: 36, borderRadius: 10, flexShrink: 0,
          background: `${accent}1f`, border: `1.5px solid ${accent}55`, color: accent,
          display: 'flex', alignItems: 'center', justifyContent: 'center', fontSize: 16,
        }}><FilePdfOutlined /></div>
        <div style={{ flex: 1, minWidth: 180 }}>
          <div style={{ color: 'var(--text-primary)', fontWeight: 700, fontSize: 14 }}>
            PDF Okuma Sonucu
            <span style={{ color: accent, fontWeight: 600, fontSize: 12, marginLeft: 8 }}>
              {pending === 0 ? 'Tüm alanlar tamam' : `${pending} alan işlem bekliyor`}
            </span>
          </div>
          <div style={{ color: 'var(--text-tertiary)', fontSize: 11.5, marginTop: 2, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>
            {fileName} · Kaynak: {sourceLabel}
          </div>
        </div>
        <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap' }}>
          {(['ok', 'edited', 'warn', 'inferred', 'missing', 'empty'] as FlagStatus[]).map(s => {
            const n = count(s)
            if (!n) return null
            const m = STATUS_META[s]
            return (
              <span key={s} style={{
                display: 'inline-flex', alignItems: 'center', gap: 4, fontSize: 11, fontWeight: 600,
                color: m.color, background: `${m.color}15`, border: `1px solid ${m.color}35`,
                borderRadius: 20, padding: '2px 9px',
              }}>{m.icon} {n} {m.label}</span>
            )
          })}
        </div>
        <div style={{ display: 'flex', gap: 4 }}>
          <Tooltip title="Metinden Seç / Orijinal Belgeyi Gör">
            <Button size="small" type="primary" ghost icon={<SelectOutlined />} onClick={() => onJump('assist')} style={{ fontSize: 11, marginRight: 8 }}>
              Belgeyi Aç
            </Button>
          </Tooltip>
          <Tooltip title={collapsed ? 'Detayları göster' : 'Daralt'}>
            <Button size="small" type="text" icon={collapsed ? <DownOutlined /> : <UpOutlined />}
              onClick={onToggle} style={{ color: 'var(--text-secondary)' }} />
          </Tooltip>
          <Tooltip title="Paneli kapat">
            <Button size="small" type="text" icon={<CloseOutlined />} onClick={onClose} style={{ color: 'var(--text-secondary)' }} />
          </Tooltip>
        </div>
      </div>

      {/* İlerleme çubuğu */}
      <div style={{ height: 4, background: 'var(--border-subtle)', borderRadius: 4, marginTop: 12, overflow: 'hidden' }}>
        <div style={{
          width: `${pct}%`, height: '100%', borderRadius: 4,
          background: `linear-gradient(90deg, ${GREEN}, ${accent})`, transition: 'width .4s ease',
        }} />
      </div>

      {!collapsed && (
        <>
          {result.errorMsg && (
            <div style={{
              background: '#f8514915', border: '1px solid #f8514950', borderRadius: 8,
              padding: '10px 14px', marginTop: 14, color: '#ff7b72', fontSize: 13,
              display: 'flex', alignItems: 'center', gap: 8
            }}>
              <WarningOutlined />
              <span style={{ fontWeight: 600 }}>Sistem Hatası:</span> {result.errorMsg}
            </div>
          )}
          <Row gutter={[10, 10]} style={{ marginTop: 14 }}>
            {items.map(it => {
              const m = STATUS_META[it.status]
              const display = it.status === 'edited' ? 'Kullanıcı tarafından düzeltildi'
                : it.orig.value || it.orig.reason || '—'
              return (
                <Col key={it.key} xs={24} sm={12} md={8}>
                  <Tooltip title={it.orig.reason && it.status !== 'edited' ? it.orig.reason : undefined}>
                    <div className="pdf-result-chip" onClick={() => onJump(it.name)} style={{
                      background: 'var(--bg-base)', border: `1px solid ${m.color}35`,
                      borderLeft: `3px solid ${m.color}`, borderRadius: 9, padding: '8px 11px',
                    }}>
                      <div style={{ display: 'flex', alignItems: 'center', gap: 6, fontSize: 11.5, fontWeight: 600 }}>
                        <span style={{ color: m.color }}>{m.icon}</span>
                        <span style={{ color: 'var(--text-primary)' }}>{it.label}</span>
                        <span style={{ marginLeft: 'auto', color: m.color, fontSize: 10.5 }}>{m.label}</span>
                      </div>
                      <div style={{
                        color: it.orig.value && it.status !== 'edited' ? 'var(--text-secondary)' : `${m.color}cc`,
                        fontSize: 11, marginTop: 3,
                        overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap',
                        fontFamily: it.key === 'tc_kimlik' && it.orig.value ? 'monospace' : undefined,
                      }}>{display}</div>
                    </div>
                  </Tooltip>
                </Col>
              )
            })}
          </Row>
          {pending > 0 && (
            <div style={{ color: 'var(--text-tertiary)', fontSize: 11.5, marginTop: 12, display: 'flex', alignItems: 'center', gap: 6 }}>
              <InfoCircleOutlined />
              Bir karta tıklayarak ilgili alana gidin. İşaretli alanı düzenlediğinizde onaylanmış sayılır.
            </div>
          )}
        </>
      )}
    </div>
  )
}

/* ══════════════════════════════════════════════ */
import { useCrimeTypes } from '../../hooks/useCrimeTypes'

export default function ONLResenForm() {
  const { crimeTypes } = useCrimeTypes()
  const navigate  = useNavigate()
  const { id }    = useParams()
  const user      = useAuthStore(s => s.user)
  const [form]    = Form.useForm()
  const isEdit    = !!id
  const ipcDurumu    = Form.useWatch('ipc_durumu',    form)
  const tespitDurumu = Form.useWatch('tespit_durumu', form)
  const [editingRecord, setEditingRecord] = React.useState<any>(null)
  const [linkedIstihbarat, setLinkedIstihbarat] = useState<any>(null)
  const [openIstihbaratList, setOpenIstihbaratList] = useState<any[]>([])
  const [linkedEvrak, setLinkedEvrak] = useState<any>(null)
  const [openEvrakList, setOpenEvrakList] = useState<any[]>([])

  // Açık İstihbarat Notlarını ve Evrakları yükle
  useEffect(() => {
    axios.get('/api/collection/onl_istihbarat_data').then(res => {
      const items = Array.isArray(res.data) ? res.data : []
      const openNotes = items.filter((i: any) => i.adli_akibet !== 'Gönderildi')
      setOpenIstihbaratList(openNotes)
    }).catch(() => {})

    axios.get('/api/collection/onl_evrak_data').then(res => {
      const items = Array.isArray(res.data) ? res.data : []
      const openDocs = items.filter((e: any) => e.durum !== 'tamamlandi' && e.durum !== 'gonderildi')
      setOpenEvrakList(openDocs)
    }).catch(() => {})
  }, [])

  // İstihbarat Notu veya Evrak Takip üzerinden aktarılarak gelinmişse formu otomatik doldur
  useEffect(() => {
    if (isEdit) return

    const pt = (v?: string) => {
      if (!v || v === '—') return undefined
      const d = dayjs(v.trim(), ['DD/MM/YYYY', 'DD.MM.YYYY', 'DD-MM-YYYY'], true)
      return d.isValid() ? d : undefined
    }

    try {
      const fromIst = getEditingRecord('onl_resen_from_istihbarat')
      if (fromIst) {
        setLinkedIstihbarat(fromIst)
        clearEditingRecord('onl_resen_from_istihbarat')

        form.setFieldsValue({
          suc_konusu:          fromIst.suc_konusu !== '—' ? fromIst.suc_konusu : undefined,
          personel:            user?.full_name || (fromIst.personel !== '—' ? fromIst.personel : undefined),
          incelenen_platform:  fromIst.platform !== '—' ? fromIst.platform : undefined,
          incelenen_kullanici: fromIst.kullanici !== '—' ? fromIst.kullanici : undefined,
          incelenen_url:       fromIst.url !== '—' ? fromIst.url : undefined,
          supheli_adi:         fromIst.supheli !== '—' ? fromIst.supheli : undefined,
          supheli_tc:          fromIst.tc_kimlik,
          supheli_adres:       fromIst.adres,
          supheli_dogum:       pt(fromIst.dogum_tarihi),
          tespit_durumu:       fromIst.tespit_durumu || 'Tespitli',
          sahis_sayisi:        fromIst.sahis_sayisi || 1,
          adli_akibet:         'Devam Ediyor',
        })

        if (fromIst._pdf_url) {
          setPdfFileName(fromIst._kaynak || 'İstihbarat Raporu.pdf')
        }
        message.success(`İstihbarat Notu (${fromIst.rapor_no}) bilgileri forma aktarıldı.`)
        return
      }

      const fromEvrak = getEditingRecord('onl_resen_from_evrak')
      if (fromEvrak) {
        setLinkedEvrak(fromEvrak)
        clearEditingRecord('onl_resen_from_evrak')

        form.setFieldsValue({
          ebys_no:             fromEvrak.ebys_no && fromEvrak.ebys_no !== '-' ? fromEvrak.ebys_no : undefined,
          suc_konusu:          fromEvrak.suc_konusu && fromEvrak.suc_konusu !== '—' ? fromEvrak.suc_konusu : undefined,
          gonderilen_birim:    fromEvrak.gonderen && fromEvrak.gonderen !== '—' ? fromEvrak.gonderen : undefined,
          personel:            user?.full_name || (fromEvrak.atanan_personel && fromEvrak.atanan_personel !== '—' ? fromEvrak.atanan_personel : undefined),
          aciklama:            fromEvrak.konu && fromEvrak.konu !== '-' ? fromEvrak.konu : (fromEvrak.evrak_no ? `Evrak No: ${fromEvrak.evrak_no}` : undefined),
          rapor_tarihi:        pt(fromEvrak.tarih),
          tespit_durumu:       'Tespitli',
          sahis_sayisi:        1,
          adli_akibet:         'Devam Ediyor',
        })

        message.success(`Evrak (${fromEvrak.ebys_no || fromEvrak.evrak_no}) bilgileri forma aktarıldı.`)
      }
    } catch { /* ignore */ }
  }, [isEdit, form, user])

  const handleSelectIstihbaratNote = (istId: any) => {
    if (!istId) {
      setLinkedIstihbarat(null)
      return
    }
    const selected = openIstihbaratList.find(i => String(i.id) === String(istId))
    if (selected) {
      setLinkedIstihbarat(selected)
      setLinkedEvrak(null)
      const pt = (v?: string) => {
        if (!v || v === '—') return undefined
        const d = dayjs(v.trim(), ['DD/MM/YYYY', 'DD.MM.YYYY', 'DD-MM-YYYY'], true)
        return d.isValid() ? d : undefined
      }
      form.setFieldsValue({
        suc_konusu:          selected.suc_konusu !== '—' ? selected.suc_konusu : form.getFieldValue('suc_konusu'),
        incelenen_platform:  selected.platform !== '—' ? selected.platform : form.getFieldValue('incelenen_platform'),
        incelenen_kullanici: selected.kullanici !== '—' ? selected.kullanici : form.getFieldValue('incelenen_kullanici'),
        incelenen_url:       selected.url !== '—' ? selected.url : form.getFieldValue('incelenen_url'),
        supheli_adi:         selected.supheli !== '—' ? selected.supheli : form.getFieldValue('supheli_adi'),
        supheli_tc:          selected.tc_kimlik || form.getFieldValue('supheli_tc'),
        supheli_adres:       selected.adres || form.getFieldValue('supheli_adres'),
        supheli_dogum:       pt(selected.dogum_tarihi) || form.getFieldValue('supheli_dogum'),
        tespit_durumu:       selected.tespit_durumu || form.getFieldValue('tespit_durumu'),
        sahis_sayisi:        selected.sahis_sayisi || form.getFieldValue('sahis_sayisi'),
      })
      message.info(`İstihbarat Notu (${selected.rapor_no}) bu çalışma ile ilişkilendirildi.`)
    }
  }

  const handleSelectEvrakNote = (evrakId: any) => {
    if (!evrakId) {
      setLinkedEvrak(null)
      return
    }
    const selected = openEvrakList.find(e => String(e.id ?? e.key) === String(evrakId))
    if (selected) {
      setLinkedEvrak(selected)
      setLinkedIstihbarat(null)
      const pt = (v?: string) => {
        if (!v || v === '—') return undefined
        const d = dayjs(v.trim(), ['DD/MM/YYYY', 'DD.MM.YYYY', 'DD-MM-YYYY'], true)
        return d.isValid() ? d : undefined
      }
      form.setFieldsValue({
        ebys_no:             selected.ebys_no && selected.ebys_no !== '-' ? selected.ebys_no : form.getFieldValue('ebys_no'),
        suc_konusu:          selected.suc_konusu && selected.suc_konusu !== '—' ? selected.suc_konusu : form.getFieldValue('suc_konusu'),
        gonderilen_birim:    selected.gonderen && selected.gonderen !== '—' ? selected.gonderen : form.getFieldValue('gonderilen_birim'),
        personel:            user?.full_name || selected.atanan_personel || form.getFieldValue('personel'),
        aciklama:            selected.konu && selected.konu !== '-' ? selected.konu : (selected.evrak_no ? `Evrak No: ${selected.evrak_no}` : form.getFieldValue('aciklama')),
        rapor_tarihi:        pt(selected.tarih) || form.getFieldValue('rapor_tarihi'),
      })
      message.info(`Evrak (${selected.ebys_no || selected.evrak_no}) bu çalışma ile ilişkilendirildi.`)
    }
  }

  /* Edit: bellek / localStorage / API → form */
  useEffect(() => {
    if (!isEdit) return

    const populate = (r: any) => {
      setEditingRecord(r)
      if (!r._pdf_url && !r._preview && r._preview_url) {
        axios.get(r._preview_url).then(res => {
          if (res.data?.preview) {
            setEditingRecord((prev: any) => prev ? { ...prev, _preview: res.data.preview } : prev)
          }
        }).catch(() => {})
      }
      const pt = (v?: string) => {
        if (!v || v === '—') return undefined
        const d = dayjs(v.trim(), ['DD/MM/YYYY', 'DD.MM.YYYY', 'DD-MM-YYYY'], true)
        return d.isValid() ? d : undefined
      }
      form.setFieldsValue({
        rapor_no:            r.rapor_no,
        rapor_tarihi:        pt(r.rapor_tarihi),
        suc_konusu:          r.suc_konusu  !== '—' ? r.suc_konusu  : undefined,
        personel:            user?.full_name || (r.personel !== '—' ? r.personel : undefined),
        incelenen_platform:  r.platform    !== '—' ? r.platform    : undefined,
        incelenen_kullanici: r.kullanici   !== '—' ? r.kullanici   : undefined,
        incelenen_url:       r.url         !== '—' ? r.url         : undefined,
        supheli_adi:         r.supheli     !== '—' ? r.supheli     : undefined,
        supheli_tc:          r.tc_kimlik,
        supheli_adres:       r.adres,
        supheli_dogum:       pt(r.dogum_tarihi),
        gonderilen_birim:    r.gonderilen_birim,
        tespit_durumu:       r.tespit_durumu,
        sahis_sayisi:        r.sahis_sayisi,
        adli_akibet:         r.adli_akibet !== '—' ? r.adli_akibet : undefined,
        ipc_durumu:          r.ipc_durumu  || 'İPC Yok',
        ipc_tutari:          r.ipc_tutari,
        ele_gecen_malzeme:   r.ele_gecen_malzeme,
        ebys_no:             r.ebys_no,
        aciklama:            r.aciklama,
      })
    }

    try {
      const r = getEditingRecord('onl_resen_editing')
      if (r && (String(r.id) === String(id) || !id)) {
        populate(r)
      } else if (id) {
        axios.get(`/api/collection/onl_resen_data/${id}`).then(res => {
          if (res.data) populate(res.data)
        }).catch(() => {})
      }
    } catch { /* ignore */ }
  }, [isEdit, id, form, user])

  /* PDF (Araştırma Raporu) → form alanları (çok sayfalı, gerekirse OCR) */
  const [pdfLoading, setPdfLoading] = React.useState(false)
  const [pdfFile, setPdfFile] = React.useState<File | null>(null)
  const [pdfResult, setPdfResult] = React.useState<ParsedResenReport | null>(null)
  const [pdfFileName, setPdfFileName] = React.useState('')
  const [panelCollapsed, setPanelCollapsed] = React.useState(false)
  const [assistDrawerOpen, setAssistDrawerOpen] = React.useState(false)
  const [pdfModalOpen, setPdfModalOpen] = React.useState(false)
  /** Form alan adı → henüz kullanıcı tarafından ele alınmamış PDF durumu */
  const [fieldFlags, setFieldFlags] = React.useState<Record<string, FieldResult>>({})

  const jumpToField = (name: string) => {
    if (name === 'assist') {
      setAssistDrawerOpen(true)
      return
    }
    form.scrollToField(name, { behavior: 'smooth', block: 'center', focus: true } as any)
  }

  React.useEffect(() => {
    const handleOpenAssist = () => setAssistDrawerOpen(true)
    window.addEventListener('open-pdf-assist', handleOpenAssist)
    return () => window.removeEventListener('open-pdf-assist', handleOpenAssist)
  }, [])

  const handleAssignFromPdf = (fieldName: string, text: string) => {
    form.setFieldValue(fieldName, text)
    handleValuesChange({ [fieldName]: text })
    jumpToField(fieldName)
  }

  /* Kullanıcı işaretli bir alanı düzenleyince işareti kaldır */
  const handleValuesChange = (changed: Record<string, any>) => {
    const keys = Object.keys(changed).filter(k => fieldFlags[k])
    if (!keys.length) return
    setFieldFlags(prev => {
      const next = { ...prev }
      keys.forEach(k => delete next[k])
      return next
    })
  }

  const handlePdfImport = async (file: File) => {
    setPdfLoading(true)
    const key = 'resen-pdf'
    message.loading({ content: 'PDF okunuyor...', key, duration: 0 })
    try {
      const r = await parseResenReportFile(file, msg => message.loading({ content: msg, key, duration: 0 }))
      const pd = (v?: string) => {
        if (!v) return undefined
        const d = dayjs(v.trim(), ['DD.MM.YYYY', 'DD/MM/YYYY', 'DD-MM-YYYY'], true)
        return d.isValid() ? d : undefined
      }
      const DATE_FIELDS: FieldKey[] = ['rapor_tarihi', 'dogum_tarihi']
      const values: Record<string, any> = {}
      const flags: Record<string, FieldResult> = {}
      const set = (k: string, v: any) => { if (v !== undefined && v !== null && v !== '') values[k] = v }

      for (const f of PDF_FIELDS) {
        let res = r.fields[f.key]
        if (res.value && res.status !== 'missing' && res.status !== 'empty') {
          const v = DATE_FIELDS.includes(f.key) ? pd(res.value) : res.value
          if (v === undefined) {
            // Tarih okundu ama geçerli bir takvim tarihi değil → okunamadı say
            res = { status: 'missing', reason: `Okunan değer geçerli bir tarih değil: "${res.value}"` }
            r.fields[f.key] = res
          } else {
            set(f.name, v)
          }
        }
        // Eksik alan zaten kullanıcı tarafından doldurulmuşsa işaretleme
        if (res.status === 'missing' && !isEmptyVal(form.getFieldValue(f.name))) continue
        if (res.status !== 'ok') flags[f.name] = res
      }

      const hasIdentity = !!(r.ad_soyad || r.tc_kimlik)
      set('tespit_durumu', hasIdentity ? 'Tespitli' : r.tespit_durumu)
      if (hasIdentity) {
        set('sahis_sayisi', 1)
      } else if (r.tespit_durumu) {
        set('sahis_sayisi', r.sahis_sayisi)
      }

      const birim = resolveGonderilenBirim(r.adres)
      if (birim) values.gonderilen_birim = birim
      if (r.suc_konusu) set('suc_konusu', r.suc_konusu)

      form.setFieldsValue(values)
      setPdfFile(file)
      setPdfResult(r)
      setPdfFileName(file.name)
      setFieldFlags(flags)
      setPanelCollapsed(false)

      const filled = PDF_FIELDS.filter(f => values[f.name] !== undefined).length
      const flagList = Object.values(flags)
      const missingN = flagList.filter(f => f.status === 'missing').length
      const checkN = flagList.filter(f => f.status === 'warn' || f.status === 'inferred').length
      const ocrNote = r.usedOcr ? ' (OCR)' : ''

      if (filled === 0) {
        message.warning({ content: 'PDF\'den alan okunamadı. Lütfen işaretli alanları manuel girin.', key, duration: 5 })
      } else if (missingN === 0 && checkN === 0) {
        message.success({ content: `${filled} alan PDF'den dolduruldu${ocrNote}.`, key })
      } else {
        const parts = [
          missingN ? `${missingN} alan okunamadı` : '',
          checkN ? `${checkN} alan kontrol bekliyor` : '',
        ].filter(Boolean).join(', ')
        message.warning({ content: `${filled} alan dolduruldu${ocrNote}; ${parts}. İşaretli alanları kontrol edin.`, key, duration: 5 })
      }

      // İlk sorunlu alana kaydır (önce okunamayanlar, sonra kontrol bekleyenler)
      const firstMissing = PDF_FIELDS.find(f => flags[f.name]?.status === 'missing')
      const firstCheck = PDF_FIELDS.find(f => flags[f.name] && flags[f.name].status !== 'empty')
      const target = firstMissing || firstCheck
      if (target) setTimeout(() => jumpToField(target.name), 350)
    } catch (err) {
      message.error({ content: `PDF okunamadı: ${(err as Error).message}`, key })
    } finally {
      setPdfLoading(false)
    }
    return false
  }

  /* Kaydet */
  const executeSave = async (values: any) => {
    try {
      const editing = isEdit ? (getEditingRecord('onl_resen_editing') || {}) : null
      const dDate = values.rapor_tarihi?.format('DD.MM.YYYY') ?? dayjs().format('DD.MM.YYYY')
      const finalRaporNo = values.rapor_no || (isEdit ? editing?.rapor_no : ('RPR-' + new Date().getFullYear() + '-' + Math.floor(Math.random()*9000+1000)))

      if (isEdit) {
        const recordId = editing?.id || id
        const who = user?.full_name || 'Bilinmeyen'
        const now = dayjs().format('DD.MM.YYYY HH:mm')
        const existingLog: any[] = Array.isArray(editing?.log) && editing.log.length > 0
          ? [...editing.log]
          : [
              {
                zaman: editing?.yukleme_tarihi || editing?.rapor_tarihi || now,
                islem: editing?._kaynak ? `Evrak sisteme yüklendi (${editing._kaynak})` : 'Resen Çalışma sisteme kaydedildi',
                personel: editing?.ekleyen || editing?.personel || who,
              }
            ]

        const changes: string[] = []
        if (values.personel && values.personel !== editing?.personel) {
          changes.push(`Zimmetli personel değiştirildi: ${editing?.personel || '—'} ➔ ${values.personel}`)
        }
        if (values.adli_akibet && values.adli_akibet !== editing?.adli_akibet) {
          changes.push(`Adli akıbet güncellendi: ${editing?.adli_akibet || '—'} ➔ ${values.adli_akibet}`)
        }
        if (values.ebys_no && values.ebys_no !== editing?.ebys_no) {
          changes.push(`EBYS No güncellendi: ${values.ebys_no}`)
        }
        if (changes.length === 0) {
          changes.push('Kayıt bilgileri güncellendi')
        }

        changes.forEach(c => {
          existingLog.push({
            zaman: now,
            islem: c,
            personel: who,
          })
        })

        const updatedItem = {
          rapor_tarihi:      values.rapor_tarihi ? values.rapor_tarihi.format('DD.MM.YYYY') : editing?.rapor_tarihi,
          yukleme_tarihi:    editing?.yukleme_tarihi || editing?.rapor_tarihi || dayjs().format('DD.MM.YYYY'),
          rapor_no:          finalRaporNo,
          suc_konusu:        values.suc_konusu || editing?.suc_konusu,
          personel:          values.personel || editing?.personel,
          platform:          values.incelenen_platform || editing?.platform,
          kullanici:         values.incelenen_kullanici || editing?.kullanici,
          url:               values.incelenen_url || editing?.url,
          supheli:           values.supheli_adi || editing?.supheli,
          tc_kimlik:         values.supheli_tc ?? editing?.tc_kimlik,
          adres:             values.supheli_adres ?? editing?.adres,
          dogum_tarihi:      values.supheli_dogum ? values.supheli_dogum.format('DD.MM.YYYY') : editing?.dogum_tarihi,
          gonderilen_birim:  values.gonderilen_birim || editing?.gonderilen_birim,
          adli_akibet:       values.adli_akibet || editing?.adli_akibet,
          ipc_durumu:        values.ipc_durumu || editing?.ipc_durumu,
          ipc_tutari:        values.ipc_tutari || editing?.ipc_tutari,
          ele_gecen_malzeme: values.ele_gecen_malzeme || editing?.ele_gecen_malzeme,
          ebys_no:           values.ebys_no || editing?.ebys_no,
          aciklama:          values.aciklama,
          tespit_durumu:     values.tespit_durumu ?? editing?.tespit_durumu,
          sahis_sayisi:      values.tespit_durumu === 'Tespitli'
            ? values.sahis_sayisi
            : values.tespit_durumu === 'Tespitsiz' ? 0 : editing?.sahis_sayisi,
          istihbarat_id:       linkedIstihbarat?.id ?? editing?.istihbarat_id,
          istihbarat_rapor_no: linkedIstihbarat?.rapor_no ?? editing?.istihbarat_rapor_no,
          evrak_id:            linkedEvrak?.id ?? editing?.evrak_id,
          evrak_no:            linkedEvrak?.evrak_no ?? editing?.evrak_no,
          evrak_ebys_no:       (linkedEvrak?.ebys_no || values.ebys_no) ?? editing?.evrak_ebys_no,
          log:               existingLog,
        }

        // Kontrol listesi güncellemesi (varsa)
        if (editing?.kontrol_id) {
          try {
            await axios.put(`/api/collection/onl_kontrol_listesi/${editing.kontrol_id}`, {
              data: {
                tespit_durumu: values.tespit_durumu ?? editing.tespit_durumu,
                sahis_sayisi:  values.tespit_durumu === 'Tespitli' ? (values.sahis_sayisi || 0) : 0,
                notlar:        `Resen Çalışma Kaydı: ${updatedItem.kullanici || 'Bilinmiyor'} - ${updatedItem.suc_konusu || ''}`,
                personel:      updatedItem.personel,
              },
              kullanici: user?.full_name || 'Bilinmiyor',
            }).catch(() => {})
            window.dispatchEvent(new Event('onl_kontrol_updated'))
          } catch (e) {}
        }

        await axios.put(`/api/collection/onl_resen_data/${recordId}`, {
          data: updatedItem,
          kullanici: user?.full_name || 'Bilinmiyor',
        })
        clearEditingRecord('onl_resen_editing')
      } else {
        const newKontrolId = Math.random().toString(36).substr(2, 9)

        let pdfUrl: string | undefined
        let thumbBase64: string | undefined = pdfResult?.thumbBase64
        let pageCount: number | undefined = pdfResult?.pageCount

        if (pdfFile) {
          try {
            const uploaded = await uploadCompressedPdf(pdfFile, finalRaporNo)
            pdfUrl = uploaded.pdfUrl
            if (uploaded.thumbBase64) thumbBase64 = uploaded.thumbBase64
            if (uploaded.pageCount) pageCount = uploaded.pageCount
          } catch (err) {
            console.warn('PDF sunucuya yüklenemedi:', err)
          }
        }

        const who = user?.full_name || 'Bilinmeyen'
        const now = dayjs().format('DD.MM.YYYY HH:mm')
        const initialLog: any[] = [
          {
            zaman: now,
            islem: pdfResult ? `Evrak sisteme yüklendi (${pdfFileName || 'PDF'})` : 'Resen Çalışma sisteme kaydedildi',
            personel: who,
          }
        ]
        const assignedPerson = values.personel || user?.full_name || '—'
        if (assignedPerson && assignedPerson !== '—') {
          initialLog.push({
            zaman: now,
            islem: `Personele zimmetlendi: ${assignedPerson}`,
            personel: who,
          })
          initialLog.push({
            zaman: now,
            islem: `Adli Akıbet durumu: ${values.adli_akibet || 'Devam Ediyor'}`,
            personel: who,
          })
        }

        const newRecord = {
          id: Math.random(),
          rapor_tarihi:      values.rapor_tarihi?.format('DD.MM.YYYY') ?? dayjs().format('DD.MM.YYYY'),
          yukleme_tarihi:    dayjs().format('DD.MM.YYYY'),
          rapor_no:          finalRaporNo,
          suc_konusu:        values.suc_konusu  || '—',
          personel:          assignedPerson,
          platform:          values.incelenen_platform  || '—',
          kullanici:         values.incelenen_kullanici || '—',
          url:               values.incelenen_url       || '—',
          supheli:           values.supheli_adi || '—',
          tc_kimlik:         values.supheli_tc || '',
          adres:             values.supheli_adres || '',
          dogum_tarihi:      values.supheli_dogum ? values.supheli_dogum.format('DD.MM.YYYY') : '',
          gonderilen_birim:  values.gonderilen_birim || '—',
          adli_akibet:       values.adli_akibet || 'Devam Ediyor',
          ipc_durumu:        values.ipc_durumu  || 'İPC Yok',
          ipc_tutari:        values.ipc_tutari  || '',
          ele_gecen_malzeme: values.ele_gecen_malzeme || '',
          ebys_no:           values.ebys_no || '—',
          aciklama:          values.aciklama || '',
          tespit_durumu:     values.tespit_durumu,
          sahis_sayisi:      values.tespit_durumu === 'Tespitli' ? values.sahis_sayisi : 0,
          _kaynak:           pdfResult ? (pdfFileName || 'PDF') : 'Manuel Kayıt',
          _pdf_url:          pdfUrl,
          _thumb:            thumbBase64,
          _page_count:       pageCount,
          _preview:          pdfUrl ? undefined : pdfResult?.previewBase64,
          istihbarat_id:       linkedIstihbarat?.id,
          istihbarat_rapor_no: linkedIstihbarat?.rapor_no,
          evrak_id:            linkedEvrak?.id,
          evrak_no:            linkedEvrak?.evrak_no,
          evrak_ebys_no:       linkedEvrak?.ebys_no || values.ebys_no,
          ekleyen:           who,
          log:               initialLog,
          ...(() => {
            if (!pdfResult) return {}
            const eksik = PDF_FIELDS
              .filter(f => pdfResult.fields[f.key].status !== 'empty' && isEmptyVal(values[f.name]))
              .map(f => f.label)
            return eksik.length ? { _eksik_alanlar: eksik } : {}
          })(),
          kontrol_id: newKontrolId,
        }

        // Kontrol listesine de tek satır ekle
        try {
          const nk = {
            id: newKontrolId,
            tarih: dDate,
            hesap_sayisi: 1,
            tespit_durumu: values.tespit_durumu || 'Tespitli',
            sahis_sayisi:  values.tespit_durumu === 'Tespitli' ? (values.sahis_sayisi || 0) : 0,
            personel:      values.personel || user?.full_name || 'Bilinmiyor',
            notlar:        `Resen Çalışma Kaydı: ${values.incelenen_kullanici || 'Bilinmiyor'} - ${values.suc_konusu || ''}`,
          }
          await axios.post('/api/collection/onl_kontrol_listesi', {
            data: nk,
            prepend: true,
            kullanici: user?.full_name || 'Bilinmiyor',
          }).catch(err => console.error('Kontrol kaydı yazılamadı:', err))
          window.dispatchEvent(new Event('onl_kontrol_updated'))
        } catch (e) {
          console.error(e)
        }

        await axios.post('/api/collection/onl_resen_data', {
          data: newRecord,
          prepend: true,
          kullanici: user?.full_name || 'Bilinmiyor',
        })
      }

      // İlişkili İstihbarat Notunu otomatik güncelle / kapat
      try {
        const targetIstId = linkedIstihbarat?.id || editing?.istihbarat_id
        const targetIstRaporNo = linkedIstihbarat?.rapor_no || editing?.istihbarat_rapor_no

        const completeRes = await axios.post('/api/onl/complete-istihbarat-from-resen', {
          istihbaratId: targetIstId,
          istihbaratRaporNo: targetIstRaporNo,
          tc_kimlik: values.supheli_tc || (isEdit ? editing?.tc_kimlik : ''),
          kullanici: values.incelenen_kullanici || (isEdit ? editing?.kullanici : ''),
          kaynakDosya: pdfFileName || (isEdit ? editing?._kaynak : ''),
          resenRaporNo: finalRaporNo,
          gonderilenBirim: values.gonderilen_birim,
          ebysNo: values.ebys_no,
          personel: values.personel || user?.full_name,
          kullaniciAdi: user?.full_name,
        })

        if (completeRes.data?.success) {
          notification.success({
            message: 'İstihbarat Notu Gönderildi',
            description: `Bağlı İstihbarat Notu (${completeRes.data.updatedRaporNo}) otomatik olarak "Gönderildi" durumuna alındı.`,
            placement: 'topRight',
            duration: 6,
          })
          window.dispatchEvent(new Event('onl_istihbarat_updated'))
        }
      } catch (linkErr) {
        console.warn('İstihbarat notu tamamlama senkronizasyon hatası:', linkErr)
      }

      // İlişkili Evrak Takip kaydını otomatik güncelle / gönderildi yap
      try {
        const targetEvrakId = linkedEvrak?.id || editing?.evrak_id
        const targetEvrakNo = linkedEvrak?.evrak_no || editing?.evrak_no
        const targetEbysNo = linkedEvrak?.ebys_no || values.ebys_no || editing?.evrak_ebys_no || editing?.ebys_no

        if (targetEvrakId || targetEvrakNo || (targetEbysNo && targetEbysNo !== '—' && targetEbysNo !== '-')) {
          const completeEvrakRes = await axios.post('/api/onl/complete-evrak-from-resen', {
            evrakId: targetEvrakId,
            evrakNo: targetEvrakNo,
            ebysNo: targetEbysNo,
            resenRaporNo: finalRaporNo,
            gonderilenBirim: values.gonderilen_birim,
            personel: values.personel || user?.full_name,
            kullaniciAdi: user?.full_name,
          })

          if (completeEvrakRes.data?.success) {
            notification.success({
              message: 'Evrak Takip Güncellendi',
              description: `Bağlı Evrak (${completeEvrakRes.data.updatedEvrakNo || targetEbysNo}) otomatik olarak "Gönderildi" durumuna alındı.`,
              placement: 'topRight',
              duration: 6,
            })
            window.dispatchEvent(new Event('onl_evrak_updated'))
          }
        }
      } catch (evrakErr) {
        console.warn('Evrak otomatik tamamlama hatası:', evrakErr)
      }

      message.success(isEdit ? '✅ Kayıt güncellendi.' : '✅ Kayıt eklendi.')
      navigate('/onl/resen')
    } catch (err: any) {
      console.error(err)
      message.error('İşlem başarısız: ' + (err?.response?.data?.error || err.message || ''))
    }
  }

  /* Kaydetmeden önce: PDF'den okunamayıp hâlâ boş / kontrol edilmemiş alanlar için onay */
  const onFinish = (values: any) => {
    const pending = PDF_FIELDS.filter(f => fieldFlags[f.name] && fieldFlags[f.name].status !== 'empty')
    const empty = pending.filter(f => isEmptyVal(values[f.name]))
    const unchecked = pending.filter(f => !isEmptyVal(values[f.name]))
    if (!empty.length && !unchecked.length) return checkDuplicateAndSave(values)

    Modal.confirm({
      title: 'PDF\'den okunamayan alanlar var',
      width: 520,
      content: (
        <div style={{ fontSize: 13 }}>
          {empty.length > 0 && (
            <div style={{ marginBottom: 10 }}>
              <div style={{ color: '#f85149', fontWeight: 600, marginBottom: 4 }}>
                <CloseCircleFilled /> Boş kalan alanlar:
              </div>
              <div>{empty.map(f => f.label).join(', ')}</div>
            </div>
          )}
          {unchecked.length > 0 && (
            <div style={{ marginBottom: 10 }}>
              <div style={{ color: '#f59e0b', fontWeight: 600, marginBottom: 4 }}>
                <WarningFilled /> Kontrol edilmemiş (şüpheli/tahmini) alanlar:
              </div>
              <div>{unchecked.map(f => f.label).join(', ')}</div>
            </div>
          )}
          <div style={{ color: 'var(--text-secondary)' }}>
            Yine de kaydetmek istiyor musunuz? Boş alanlar kayıtta "eksik bilgi" olarak işaretlenir.
          </div>
        </div>
      ),
      okText: 'Evet, Kaydet',
      cancelText: 'Geri Dön ve Düzelt',
      onOk: () => checkDuplicateAndSave(values),
      onCancel: () => {
        const first = empty[0] || unchecked[0]
        if (first) setTimeout(() => jumpToField(first.name), 200)
      },
    })
  }

  const checkDuplicateAndSave = async (values: any) => {
    if (!isEdit) {
      try {
        const kullaniciStr = (values.incelenen_kullanici || '').trim()
        const tcStr = (values.supheli_tc || '').trim()

        const fieldsToCheck: Record<string, string[]> = {}
        if (kullaniciStr && kullaniciStr !== '—') fieldsToCheck.kullanici = [kullaniciStr]
        if (tcStr && tcStr !== '—') fieldsToCheck.tc_kimlik = [tcStr]

        if (Object.keys(fieldsToCheck).length > 0) {
          const res = await axios.post('/api/collection/onl_resen_data/exists', { fields: fieldsToCheck }).catch(() => null)
          if (res && res.data) {
            const matches: string[] = []
            if (res.data.kullanici && res.data.kullanici.length > 0) {
              matches.push(`Kullanıcı Adı: ${res.data.kullanici.join(', ')}`)
            }
            if (res.data.tc_kimlik && res.data.tc_kimlik.length > 0) {
              matches.push(`T.C. Kimlik No: ${res.data.tc_kimlik.join(', ')}`)
            }
            if (matches.length > 0) {
              Modal.confirm({
                title: 'Olası Mükerrer Kayıt Uyarısı',
                content: (
                  <div style={{ fontSize: 13 }}>
                    <p>Sistemde aynı bilgiye sahip kayıt mevcut:</p>
                    <div style={{ background: '#f59e0b15', border: '1px solid #f59e0b40', borderRadius: 8, padding: '8px 12px', margin: '8px 0', color: '#f59e0b' }}>
                      {matches.map((m, i) => <div key={i} style={{ fontWeight: 600 }}>• {m}</div>)}
                    </div>
                    <p style={{ color: 'var(--text-secondary)', marginTop: 8 }}>Yine de kaydetmek istiyor musunuz?</p>
                  </div>
                ),
                okText: 'Evet, Kaydet',
                cancelText: 'İptal',
                onOk: () => executeSave(values)
              })
              return
            }
          }
        }
      } catch (err) {
        // Hata durumunda yoksay ve kaydetmeye devam et
      }
    }
    executeSave(values)
  }

  const accent = isEdit ? AMBER : BLUE

  return (
    <div className="fade-in" style={{ maxWidth: 980, margin: '0 auto', paddingBottom: 48 }}>

      {/* ═══ HEADER ═══ */}
      <div style={{
        background: `linear-gradient(120deg, ${accent}18 0%, var(--bg-surface) 55%, ${GREEN}10 100%)`,
        border: `1px solid ${accent}30`,
        borderRadius: 16, padding: '22px 28px', marginBottom: 22,
        display: 'flex', alignItems: 'center', justifyContent: 'space-between',
        position: 'relative', overflow: 'hidden',
      }}>
        <div style={{
          position: 'absolute', top: -60, right: -60, width: 200, height: 200,
          borderRadius: '50%',
          background: `radial-gradient(circle, ${accent}18, transparent 70%)`,
          pointerEvents: 'none',
        }} />
        <div style={{ display: 'flex', alignItems: 'center', gap: 14, zIndex: 1 }}>
          <Button icon={<ArrowLeftOutlined />} onClick={() => navigate('/onl/resen')}
            style={{ borderColor: 'var(--border-color)', color: 'var(--text-secondary)', background: 'var(--bg-base)', borderRadius: 8 }} />
          <div>
            <div style={{ fontSize: 20, fontWeight: 800, color: accent, textShadow: `0 0 20px ${accent}55` }}>
              {isEdit ? '✏️ Kayıt Düzenle' : '➕ Yeni Resen Çalışma Kaydı'}
            </div>
            <div style={{ color: 'var(--text-tertiary)', fontSize: 12, marginTop: 3 }}>
              Önleme Büro Amirliği — Siber Devriye Raporu
            </div>
          </div>
        </div>
        <div style={{ display: 'flex', gap: 10, zIndex: 1, alignItems: 'center' }}>
          {(() => {
            const pdfUrl = isEdit ? editingRecord?._pdf_url : undefined;
            const thumbData = isEdit ? editingRecord?._thumb : pdfResult?.thumbBase64;
            const previewData = (isEdit && editingRecord?._preview) ? editingRecord._preview : pdfResult?.previewBase64;

            if (pdfUrl) {
              return (
                <Tooltip title={`PDF Önizleme (${editingRecord?._page_count ? `${editingRecord._page_count} Sayfa` : 'Tüm Sayfalar'})`}>
                  <div
                    onClick={() => setPdfModalOpen(true)}
                    style={{
                      display: 'flex',
                      alignItems: 'center',
                      gap: 8,
                      cursor: 'pointer',
                      background: 'var(--bg-base)',
                      border: `1px solid ${accent}55`,
                      borderRadius: 8,
                      padding: '4px 10px 4px 4px',
                      marginRight: 6,
                    }}
                  >
                    {thumbData ? (
                      <img
                        src={thumbData}
                        alt="PDF"
                        style={{ width: 32, height: 36, borderRadius: 5, objectFit: 'cover' }}
                      />
                    ) : (
                      <FilePdfOutlined style={{ color: '#f85149', fontSize: 20, marginLeft: 4 }} />
                    )}
                    <span style={{ color: 'var(--text-primary)', fontSize: 12, fontWeight: 600 }}>
                      Evrak Önizle{editingRecord?._page_count ? ` (${editingRecord._page_count} syf)` : ''}
                    </span>
                  </div>
                </Tooltip>
              );
            }

            if (!previewData) return null;
            const isArray = Array.isArray(previewData);
            const firstImg = isArray ? previewData[0] : previewData;
            
            return (
              <Tooltip title="PDF Önizleme">
                <div style={{ marginRight: 6 }}>
                  <Image.PreviewGroup>
                    <Image
                      src={firstImg}
                      width={40}
                      height={40}
                      style={{ borderRadius: 8, cursor: 'pointer', border: `1px solid ${accent}55`, objectFit: 'cover' }}
                      preview={{
                        mask: <EyeOutlined style={{ fontSize: 14 }} />,
                      }}
                    />
                    {isArray && previewData.slice(1).map((src: string, i: number) => (
                      <Image key={i} src={src} style={{ display: 'none' }} />
                    ))}
                  </Image.PreviewGroup>
                </div>
              </Tooltip>
            );
          })()}
          {!isEdit && (
            <Upload accept=".pdf" showUploadList={false} beforeUpload={handlePdfImport} disabled={pdfLoading}>
              <Button icon={<FilePdfOutlined />} loading={pdfLoading}
                style={{ borderColor: '#f8514966', color: '#f85149', background: 'var(--bg-base)', borderRadius: 8 }}>
                PDF'den Doldur (OCR)
              </Button>
            </Upload>
          )}
          <Button onClick={() => navigate('/onl/resen')}
            style={{ borderColor: 'var(--border-color)', color: 'var(--text-secondary)', background: 'var(--bg-base)', borderRadius: 8 }}>
            İptal
          </Button>
          <Button type="primary" icon={isEdit ? <CheckOutlined /> : <SaveOutlined />}
            onClick={() => form.submit()} size="large"
            style={{
              background: `linear-gradient(135deg, ${accent}, ${accent}cc)`,
              borderColor: accent, fontWeight: 700, borderRadius: 10, paddingInline: 28,
              boxShadow: `0 4px 16px ${accent}44`,
            }}>
            {isEdit ? 'Güncelle' : 'Kaydet'}
          </Button>
        </div>
      </div>

      {/* ═══ PDF OKUMA SONUCU ═══ */}
      {pdfResult && !isEdit && (
        <>
          <PdfResultPanel
            result={pdfResult}
            fileName={pdfFileName}
            flags={fieldFlags}
            collapsed={panelCollapsed}
            onToggle={() => setPanelCollapsed(c => !c)}
            onClose={() => { setPdfResult(null); setPdfFile(null); setFieldFlags({}) }}
            onJump={jumpToField}
          />
          <PdfAssistDrawer
            open={assistDrawerOpen}
            onClose={() => setAssistDrawerOpen(false)}
            pdfFile={pdfFile}
            rawText={pdfResult.rawText}
            fields={PDF_FIELDS}
            missingFieldNames={Object.keys(fieldFlags)}
            onAssign={handleAssignFromPdf}
          />
        </>
      )}

      {/* ═══ İLİŞKİLİ İSTİHBARAT NOTU BAĞLANTISI ═══ */}
      {linkedIstihbarat && (
        <Alert
          type="warning"
          showIcon
          icon={<ThunderboltOutlined style={{ color: '#d97706', fontSize: 18 }} />}
          style={{
            marginBottom: 18,
            borderRadius: 12,
            border: '1px solid #d9770666',
            background: 'linear-gradient(135deg, #d9770615, var(--bg-surface) 60%)',
            padding: '12px 16px',
          }}
          message={
            <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', flexWrap: 'wrap', gap: 10 }}>
              <div>
                <span style={{ fontWeight: 700, color: '#d97706', fontSize: 13 }}>
                  🔗 Bağlı İstihbarat Notu:
                </span>{' '}
                <Tag color="orange" style={{ fontWeight: 600 }}>{linkedIstihbarat.rapor_no}</Tag>
                {linkedIstihbarat.supheli && linkedIstihbarat.supheli !== '—' && (
                  <span style={{ fontWeight: 600, color: 'var(--text-primary)', marginRight: 8 }}>
                    {linkedIstihbarat.supheli}
                  </span>
                )}
                {linkedIstihbarat.platform && linkedIstihbarat.platform !== '—' && (
                  <Tag style={{ fontSize: 11 }}>{linkedIstihbarat.platform}</Tag>
                )}
                <div style={{ fontSize: 11.5, color: 'var(--text-secondary)', marginTop: 4 }}>
                  ✅ Bu Resen Çalışma kaydedilip ilgili birime sevk edildiğinde, bağlı İstihbarat Notu otomatik olarak <strong>"Gönderildi"</strong> durumuna alınacaktır.
                </div>
              </div>
              <Button size="small" type="text" danger onClick={() => setLinkedIstihbarat(null)}>
                Bağlantıyı Kaldır
              </Button>
            </div>
          }
        />
      )}

      {/* ═══ İLİŞKİLİ EVRAK TAKİP BAĞLANTISI ═══ */}
      {linkedEvrak && (
        <Alert
          type="info"
          showIcon
          icon={<ThunderboltOutlined style={{ color: '#1668dc', fontSize: 18 }} />}
          style={{
            marginBottom: 18,
            borderRadius: 12,
            border: '1px solid #1668dc66',
            background: 'linear-gradient(135deg, #1668dc15, var(--bg-surface) 60%)',
            padding: '12px 16px',
          }}
          message={
            <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', flexWrap: 'wrap', gap: 10 }}>
              <div>
                <span style={{ fontWeight: 700, color: '#1668dc', fontSize: 13 }}>
                  🔗 Bağlı Evrak:
                </span>{' '}
                <Tag color="blue" style={{ fontWeight: 600 }}>{linkedEvrak.ebys_no ? `EBYS: ${linkedEvrak.ebys_no}` : linkedEvrak.evrak_no}</Tag>
                {linkedEvrak.gonderen && (
                  <span style={{ fontWeight: 600, color: 'var(--text-primary)', marginRight: 8 }}>
                    {linkedEvrak.gonderen}
                  </span>
                )}
                {linkedEvrak.suc_konusu && (
                  <Tag style={{ fontSize: 11 }}>{linkedEvrak.suc_konusu}</Tag>
                )}
                <div style={{ fontSize: 11.5, color: 'var(--text-secondary)', marginTop: 4 }}>
                  ✅ Bu Resen Çalışma kaydedilip ilgili birime sevk edildiğinde, bağlı Evrak Takip kaydı otomatik olarak <strong>"Gönderildi"</strong> durumuna alınacaktır.
                </div>
              </div>
              <Button size="small" type="text" danger onClick={() => setLinkedEvrak(null)}>
                Bağlantıyı Kaldır
              </Button>
            </div>
          }
        />
      )}

      {!linkedIstihbarat && !linkedEvrak && !isEdit && (openIstihbaratList.length > 0 || openEvrakList.length > 0) && (
        <div style={{ display: 'flex', flexDirection: 'column', gap: 10, marginBottom: 18 }}>
          {openIstihbaratList.length > 0 && (
            <div style={{
              background: 'var(--bg-surface)',
              border: '1px dashed #d9770655',
              borderRadius: 12,
              padding: '12px 18px',
              display: 'flex',
              alignItems: 'center',
              gap: 12,
              flexWrap: 'wrap'
            }}>
              <div style={{ display: 'flex', alignItems: 'center', gap: 6, color: '#d97706', fontWeight: 600, fontSize: 12.5 }}>
                <ThunderboltOutlined />
                <span>İlişkili İstihbarat Notu (Varsa Seçin):</span>
              </div>
              <Select
                placeholder="Açık bir istihbarat notunu bu çalışmaya bağla..."
                allowClear
                showSearch
                style={{ flex: 1, minWidth: 280 }}
                onChange={handleSelectIstihbaratNote}
                filterOption={(input, option: any) =>
                  (String(option?.children || '')).toLowerCase().includes(input.toLowerCase())
                }
              >
                {openIstihbaratList.map(item => (
                  <Option key={item.id} value={item.id}>
                    {item.rapor_no} — {item.supheli && item.supheli !== '—' ? item.supheli : item.kullanici} ({item.platform}) {item.personel ? `[Zimmet: ${item.personel}]` : ''}
                  </Option>
                ))}
              </Select>
            </div>
          )}

          {openEvrakList.length > 0 && (
            <div style={{
              background: 'var(--bg-surface)',
              border: '1px dashed #1668dc55',
              borderRadius: 12,
              padding: '12px 18px',
              display: 'flex',
              alignItems: 'center',
              gap: 12,
              flexWrap: 'wrap'
            }}>
              <div style={{ display: 'flex', alignItems: 'center', gap: 6, color: '#1668dc', fontWeight: 600, fontSize: 12.5 }}>
                <ThunderboltOutlined />
                <span>İlişkili Evrak (Varsa Seçin):</span>
              </div>
              <Select
                placeholder="Açık veya zimmetli bir evrakı bu çalışmaya bağla..."
                allowClear
                showSearch
                style={{ flex: 1, minWidth: 280 }}
                onChange={handleSelectEvrakNote}
                filterOption={(input, option: any) =>
                  (String(option?.children || '')).toLowerCase().includes(input.toLowerCase())
                }
              >
                {openEvrakList.map(e => (
                  <Option key={e.id ?? e.key} value={e.id ?? e.key}>
                    {e.ebys_no ? `EBYS: ${e.ebys_no}` : e.evrak_no} — {e.gonderen || 'Birim'} {e.suc_konusu ? `(${e.suc_konusu})` : ''} {e.atanan_personel ? `[Zimmetli: ${e.atanan_personel}]` : ''}
                  </Option>
                ))}
              </Select>
            </div>
          )}
        </div>
      )}

      <Form form={form} layout="vertical" onFinish={onFinish} onValuesChange={handleValuesChange}>

        {/* ═══ BÖLÜM 1: Temel Rapor ═══ */}
        <Panel color={BLUE}>
          <SectionBar icon={<FileTextOutlined />} title="Temel Rapor Bilgileri"
            subtitle="Raporun kimlik ve suç bilgileri" color={BLUE} step={1} />
          <Row gutter={[14, 14]}>
            <Col xs={24} sm={12}>
              <FI name="rapor_tarihi" label="Rapor Tarihi" icon={<CalendarOutlined />} color={BLUE} required
                flag={fieldFlags.rapor_tarihi}
                rules={[{ required: true, message: 'Tarih zorunlu' }]}>
                <DatePicker style={{ width: '100%', ...inputStyle }} format={['DD.MM.YYYY', 'DD/MM/YYYY', 'DD-MM-YYYY', 'YYYY-MM-DD']} placeholder="Tarih seçin" />
              </FI>
            </Col>
            <Col xs={24} sm={12}>
              <FI name="rapor_no" label="Rapor No" icon={<NumberOutlined />} color={BLUE}
                flag={fieldFlags.rapor_no}
                hint="Boş bırakılırsa otomatik atanır">
                <Input style={inputStyle} placeholder="ONL-2026-..." />
              </FI>
            </Col>
            <Col xs={24} sm={12}>
              <Field label="Suç Konusu (TCK)" icon={<BankOutlined />} color={BLUE} required>
                <Form.Item name="suc_konusu" rules={[{ required: true, message: 'Suç konusu seçin' }]} style={{ marginBottom: 0 }}>
                  <Select placeholder="Suç konusu seçin" showSearch style={{ width: '100%' }}>
                    {crimeTypes.map(o => <Option key={o.value} value={o.value}>{o.label}</Option>)}
                  </Select>
                </Form.Item>
                <Form.Item noStyle shouldUpdate={(prev, curr) => prev.suc_konusu !== curr.suc_konusu || prev.onemli_olay !== curr.onemli_olay}>
                  {({ getFieldValue }) => {
                    const suc = getFieldValue('suc_konusu');
                    const isOlay = getFieldValue('onemli_olay');
                    if (suc) {
                      return (
                        <div style={{ marginTop: 12 }}>
                          <Form.Item name="onemli_olay" valuePropName="checked" style={{ marginBottom: isOlay ? 12 : 0 }}>
                            <Switch checkedChildren="Önemli Olay" unCheckedChildren="Önemli Olay Değil" style={{ background: isOlay ? '#238636' : undefined }} />
                          </Form.Item>
                          {isOlay && (
                            <Form.Item name="olay_adi" rules={[{ required: true, message: 'Olayın adını giriniz' }]} style={{ marginBottom: 0 }}>
                              <Input placeholder="Örn: Okul Olayı" style={inputStyle} />
                            </Form.Item>
                          )}
                        </div>
                      );
                    }
                    return null;
                  }}
                </Form.Item>
              </Field>
            </Col>
            <Col xs={24} sm={12}>
              <FI name="personel" label="Düzenleyen Personel" icon={<TeamOutlined />} color={BLUE} required
                initialValue={user?.full_name}
                rules={[{ required: true, message: 'Personel seçin' }]}>
                <Select style={{ width: '100%' }}>
                  <Option value={user?.full_name}>{user?.full_name}</Option>
                </Select>
              </FI>
            </Col>
            <Col xs={24}>
              <FI name="aciklama" label="Açıklama / Not" icon={<FileTextOutlined />} color={BLUE}>
                <TextArea style={inputStyle} rows={2} placeholder="Ek açıklama veya notlar..." />
              </FI>
            </Col>
          </Row>
        </Panel>

        {/* ═══ BÖLÜM 2: Platform & Şüpheli ═══ */}
        <Panel color={AMBER}>
          <SectionBar icon={<GlobalOutlined />} title="Platform & Şüpheli Bilgileri"
            subtitle="İncelenen hesap ve kişi kimlik bilgileri" color={AMBER} step={2} />
          <Row gutter={[14, 14]}>
            <Col xs={24} sm={12}>
              <FI name="incelenen_platform" label="İncelenen Platform" icon={<GlobalOutlined />} color={AMBER} required
                flag={fieldFlags.incelenen_platform}
                rules={[{ required: true, message: 'Platform seçin' }]}>
                <Select placeholder="Platform seçin" showSearch style={{ width: '100%' }}>
                  {PLATFORMS.map(p => <Option key={p} value={p}>{p}</Option>)}
                </Select>
              </FI>
            </Col>
            <Col xs={24} sm={12}>
              <FI name="incelenen_kullanici" label="Kullanıcı Adı / Hesap" icon={<UserOutlined />} color={AMBER}
                flag={fieldFlags.incelenen_kullanici}>
                <Input style={inputStyle} placeholder="@kullanici" />
              </FI>
            </Col>
            <Col xs={24} sm={12}>
              <FI name="incelenen_url" label="URL" icon={<LinkOutlined />} color={AMBER}
                flag={fieldFlags.incelenen_url}>
                <Input style={inputStyle} placeholder="https://..." />
              </FI>
            </Col>
            <Col xs={24} sm={12}>
              <FI name="gonderilen_birim" label="Gönderilen Birim" icon={<SendOutlined />} color={AMBER}>
                <Select placeholder="Birim Seçiniz" showSearch allowClear style={{ width: '100%' }}>
                  {ONL_SENT_UNITS.map(u => <Option key={u} value={u}>{u}</Option>)}
                </Select>
              </FI>
            </Col>
          </Row>

          {/* Şüpheli alt başlık */}
          <div style={{ display: 'flex', alignItems: 'center', gap: 10, margin: '14px 0' }}>
            <div style={{
              width: 28, height: 28, borderRadius: 6,
              background: `${AMBER}18`, border: `1px solid ${AMBER}33`,
              display: 'flex', alignItems: 'center', justifyContent: 'center',
              color: AMBER, fontSize: 13,
            }}><UserOutlined /></div>
            <span style={{ color: 'var(--text-primary)', fontWeight: 600, fontSize: 13 }}>Şüpheli Kimlik Bilgileri</span>
            <div style={{ flex: 1, height: 1, background: `linear-gradient(to right, ${AMBER}30, transparent)` }} />
          </div>

          <Row gutter={[14, 14]}>
            <Col xs={24} sm={12}>
              <FI name="supheli_adi" label="Şüpheli Adı Soyadı" icon={<UserOutlined />} color={AMBER}
                flag={fieldFlags.supheli_adi}>
                <Input style={inputStyle} placeholder="Ad Soyad" />
              </FI>
            </Col>
            <Col xs={24} sm={12}>
              <FI name="supheli_tc" label="T.C. Kimlik No" icon={<IdcardOutlined />} color={AMBER}
                flag={fieldFlags.supheli_tc}
                rules={[{ len: 11, message: '11 haneli TC no' }]}>
                <Input maxLength={11} style={{ ...inputStyle, fontFamily: 'monospace', letterSpacing: 3 }} placeholder="xxxxxxxxxxx" />
              </FI>
            </Col>
            <Col xs={24} sm={12}>
              <FI name="supheli_dogum" label="Doğum Tarihi" icon={<CalendarOutlined />} color={AMBER}
                flag={fieldFlags.supheli_dogum}>
                <DatePicker style={{ width: '100%', ...inputStyle }} format={['DD.MM.YYYY', 'DD/MM/YYYY', 'DD-MM-YYYY', 'YYYY-MM-DD']} placeholder="GG.AA.YYYY" />
              </FI>
            </Col>
            <Col xs={24} sm={12}>
              <FI name="supheli_adres" label="Adres / İkametgah" icon={<HomeOutlined />} color={AMBER}
                flag={fieldFlags.supheli_adres}>
                <Input 
                  style={inputStyle} 
                  placeholder="İkamet adresi" 
                  onChange={(e) => {
                     const birim = resolveGonderilenBirim(e.target.value)
                     if (birim) form.setFieldsValue({ gonderilen_birim: birim })
                  }}
                />
              </FI>
            </Col>
          </Row>
        </Panel>

        {/* ═══ BÖLÜM 3: Sonuç & Akıbet ═══ */}
        <Panel color={GREEN}>
          <SectionBar icon={<TrophyOutlined />} title="Sonuç & Adli Akıbet"
            subtitle="Dosyanın güncel hukuki durumu" color={GREEN} step={3} />
          <Row gutter={[14, 14]}>
            <Col xs={24} sm={12}>
              <FI name="tespit_durumu" label="Tespit Durumu" icon={<SearchOutlined />} color={GREEN} required
                rules={[{ required: true, message: 'Tespit durumu seçin' }]}>
                <Select placeholder="Seçiniz" style={{ width: '100%' }}>
                  <Option value="Tespitli">🟢 Tespitli — Suç unsuru bulundu</Option>
                  <Option value="Tespitsiz">🔴 Tespitsiz — Suç unsuruna rastlanmadı</Option>
                </Select>
              </FI>
            </Col>

            {/* Şahıs sayısı — sadece Tespitli seçiliyse */}
            {tespitDurumu === 'Tespitli' && (
              <Col xs={24} sm={12}>
                <FI name="sahis_sayisi" label="Tespit Edilen Şahıs Sayısı" icon={<UserOutlined />} color={GREEN} required
                  rules={[{ required: true, message: 'Şahıs sayısını girin' }]}>
                  <InputNumber min={1} style={{ width: '100%', ...inputStyle }} placeholder="Örn: 1" />
                </FI>
              </Col>
            )}

            <Col xs={24} sm={12}>
              <FI name="adli_akibet" label="Adli Akıbet" icon={<BankOutlined />} color={GREEN}
                initialValue="Devam Ediyor">
                <Select placeholder="Akıbet seçiniz" style={{ width: '100%' }}>
                  {ONL_JUDICIAL_OUTCOMES.map(o => <Option key={o.value} value={o.value}>{o.label}</Option>)}
                </Select>
              </FI>
            </Col>

            <Col xs={24} sm={12}>
              <FI name="ipc_durumu" label="İdari Para Cezası (İPC)" icon={<FileTextOutlined />} color={GREEN}
                initialValue="İPC Yok">
                <Select style={{ width: '100%' }}>
                  <Option value="İPC Yok">İPC Yok</Option>
                  <Option value="İPC Yazıldı">İPC Yazıldı</Option>
                </Select>
              </FI>
            </Col>

            {/* İPC Tutarı — sadece İPC Yazıldı seçiliyse */}
            {ipcDurumu === 'İPC Yazıldı' && (
              <Col xs={24} sm={12}>
                <FI name="ipc_tutari" label="İPC Tutarı (₺)" icon={<span style={{ fontWeight: 700 }}>₺</span>} color={GREEN}>
                  <InputNumber
                    style={{ width: '100%', ...inputStyle }}
                    formatter={v => `₺ ${v}`.replace(/\B(?=(\d{3})+(?!\d))/g, ',')}
                    parser={v => v?.replace(/₺\s?|(,*)/g, '') as any}
                    placeholder="Örn: 1500"
                  />
                </FI>
              </Col>
            )}

            <Col xs={24} sm={12}>
              <FI name="ebys_no" label="Giden Evrak EBYS No" icon={<FileTextOutlined />} color={GREEN}>
                <Input style={inputStyle} placeholder="Örn: 123456" />
              </FI>
            </Col>

            <Col xs={24}>
              <FI name="ele_gecen_malzeme" label="Ele Geçen Malzeme Bilgisi" icon={<span>📦</span>} color={GREEN}>
                <TextArea style={inputStyle} rows={2} placeholder="Ele geçirilen materyalleri buraya yazın..." />
              </FI>
            </Col>
          </Row>
        </Panel>

        {/* ═══ ALT KAYDET ÇUBUĞU ═══ */}
        <div style={{
          display: 'flex', justifyContent: 'flex-end', gap: 12,
          background: 'var(--bg-surface)', border: '1px solid var(--border-subtle)',
          borderRadius: 12, padding: '16px 24px',
        }}>
          <Button onClick={() => navigate('/onl/resen')}
            style={{ borderColor: 'var(--border-color)', color: 'var(--text-secondary)', background: 'var(--bg-base)', borderRadius: 8 }}>
            İptal
          </Button>
          <Button type="primary" htmlType="submit"
            icon={isEdit ? <CheckOutlined /> : <SaveOutlined />} size="large"
            style={{
              background: `linear-gradient(135deg, ${accent}, ${accent}bb)`,
              borderColor: accent, fontWeight: 700, borderRadius: 10, paddingInline: 40,
              boxShadow: `0 4px 20px ${accent}44`,
            }}>
            {isEdit ? '✅ Güncelle & Kaydet' : '💾 Kaydı Tamamla'}
          </Button>
        </div>

      </Form>

      {/* ═══ KAYITLI PDF ÖNİZLEME MODALI (TÜM SAYFALAR) ═══ */}
      <Modal
        open={pdfModalOpen}
        onCancel={() => setPdfModalOpen(false)}
        width={960}
        style={{ top: 20 }}
        title={
          <div style={{ display: 'flex', alignItems: 'center', gap: 10 }}>
            <FilePdfOutlined style={{ color: '#f85149', fontSize: 18 }} />
            <span style={{ color: 'var(--text-primary)', fontWeight: 700, fontSize: 14 }}>
              {editingRecord?.rapor_no || 'Evrak'} — {editingRecord?._kaynak || 'Araştırma Raporu PDF'}
            </span>
          </div>
        }
        footer={
          <Button onClick={() => setPdfModalOpen(false)}>Kapat</Button>
        }
      >
        {editingRecord?._pdf_url && (
          <div style={{ height: '78vh', background: 'var(--bg-base)', borderRadius: 8, overflow: 'hidden', border: '1px solid var(--border-color)' }}>
            <iframe
              src={editingRecord._pdf_url}
              title="PDF Önizleme"
              style={{ width: '100%', height: '100%', border: 'none' }}
            />
          </div>
        )}
      </Modal>
    </div>
  )
}
