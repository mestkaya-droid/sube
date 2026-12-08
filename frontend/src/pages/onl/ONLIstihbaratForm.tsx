import React, { useEffect } from 'react'
import {
  Form, Input, Select, DatePicker, Button,
  InputNumber, message, Row, Col, Tooltip, Modal, Switch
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
  SearchOutlined, InfoCircleOutlined,
} from '@ant-design/icons'
import { ONL_JUDICIAL_OUTCOMES, PLATFORMS, ONL_SENT_UNITS } from '../../constants'
import { useAuthStore } from '../../store'
import axios from 'axios'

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

/* ── Alan kutusu — Form.Item DIŞINDAKİ görsel wrapper ── */
function Field({ label, icon, color, required, hint, children }: {
  label: string; icon: React.ReactNode; color: string
  required?: boolean; hint?: string; children: React.ReactNode
}) {
  return (
    <div style={{
      background: 'var(--bg-base)',
      border: '1px solid var(--border-subtle)',
      borderLeft: `3px solid ${color}66`,
      borderRadius: 10,
      padding: '12px 14px',
      height: '100%',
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
      </div>
      {children}
    </div>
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

/* ══════════════════════════════════════════════ */
import { useCrimeTypes } from '../../hooks/useCrimeTypes'

export default function ONLIstihbaratForm() {
  const { crimeTypes } = useCrimeTypes()
  const navigate  = useNavigate()
  const { id }    = useParams()
  const user      = useAuthStore(s => s.user)
  const [form]    = Form.useForm()
  const isEdit    = !!id
  const ipcDurumu    = Form.useWatch('ipc_durumu',    form)
  const tespitDurumu = Form.useWatch('tespit_durumu', form)

  /* Edit: localStorage / API → form */
  useEffect(() => {
    if (!isEdit) return
    const populate = (r: any) => {
      const pt = (v?: string) => {
        if (!v || v === '—') return undefined
        const d = dayjs(v, ['DD/MM/YYYY', 'DD.MM.YYYY', 'DD-MM-YYYY', 'YYYY-MM-DD'], true)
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
      const raw = localStorage.getItem('onl_istihbarat_editing')
      const r = raw ? JSON.parse(raw) : null
      if (r && (String(r.id) === String(id) || !id)) {
        populate(r)
      } else if (id) {
        axios.get(`/api/collection/onl_istihbarat_data/${id}`).then(res => {
          if (res.data) populate(res.data)
        }).catch(() => {})
      }
    } catch { /* ignore */ }
  }, [isEdit, id, form, user])

  /* Kaydet */
  const executeSave = async (values: any) => {
    try {
      const editingRaw = isEdit ? localStorage.getItem('onl_istihbarat_editing') : null
      const editing = editingRaw ? JSON.parse(editingRaw) : {}
      const finalPersonel = values.personel || (isEdit ? editing.personel : user?.full_name) || '—'
      const dDate = values.rapor_tarihi?.format('DD.MM.YYYY') ?? dayjs().format('DD.MM.YYYY')

      if (isEdit) {
        const recordId = editing?.id || id
        const who = user?.full_name || 'Bilinmeyen'
        const now = dayjs().format('DD.MM.YYYY HH:mm')
        const existingLog: any[] = Array.isArray(editing.log) && editing.log.length > 0
          ? [...editing.log]
          : [
              {
                zaman: editing.yukleme_tarihi || editing.rapor_tarihi || now,
                islem: editing._kaynak ? `Evrak sisteme yüklendi (${editing._kaynak})` : 'İstihbarat Notu sisteme kaydedildi',
                personel: editing.personel || who,
              }
            ]

        const changes: string[] = []
        if (values.personel && values.personel !== editing.personel) {
          changes.push(`Zimmetli personel değiştirildi: ${editing.personel || '—'} ➔ ${values.personel}`)
        }
        if (values.adli_akibet && values.adli_akibet !== editing.adli_akibet) {
          changes.push(`Adli akıbet güncellendi: ${editing.adli_akibet || '—'} ➔ ${values.adli_akibet}`)
        }
        if (values.ebys_no && values.ebys_no !== editing.ebys_no) {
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
          ...editing,
          rapor_tarihi:      values.rapor_tarihi ? values.rapor_tarihi.format('DD.MM.YYYY') : editing.rapor_tarihi,
          yukleme_tarihi:    editing.yukleme_tarihi || editing.rapor_tarihi || dayjs().format('DD.MM.YYYY'),
          rapor_no:          values.rapor_no || editing.rapor_no,
          suc_konusu:        values.suc_konusu || editing.suc_konusu,
          personel:          values.personel || editing.personel,
          platform:          values.incelenen_platform || editing.platform,
          kullanici:         values.incelenen_kullanici || editing.kullanici,
          url:               values.incelenen_url || editing.url,
          supheli:           values.supheli_adi || editing.supheli,
          tc_kimlik:         values.supheli_tc || editing.tc_kimlik,
          adres:             values.supheli_adres || editing.adres,
          dogum_tarihi:      values.supheli_dogum ? values.supheli_dogum.format('YYYY-MM-DD') : editing.dogum_tarihi,
          gonderilen_birim:  values.gonderilen_birim || editing.gonderilen_birim,
          adli_akibet:       values.adli_akibet || editing.adli_akibet,
          ipc_durumu:        values.ipc_durumu || editing.ipc_durumu,
          ipc_tutari:        values.ipc_tutari || editing.ipc_tutari,
          ele_gecen_malzeme: values.ele_gecen_malzeme || editing.ele_gecen_malzeme,
          ebys_no:           values.ebys_no || editing.ebys_no,
          aciklama:          values.aciklama,
          tespit_durumu:     values.tespit_durumu ?? editing.tespit_durumu,
          sahis_sayisi:      values.tespit_durumu === 'Tespitli'
            ? values.sahis_sayisi
            : values.tespit_durumu === 'Tespitsiz' ? 0 : editing.sahis_sayisi,
          log:               existingLog,
        }

        if (editing.kontrol_id) {
          try {
            await axios.put(`/api/collection/onl_kontrol_listesi/${editing.kontrol_id}`, {
              data: {
                tespit_durumu: values.tespit_durumu ?? editing.tespit_durumu,
                sahis_sayisi:  values.tespit_durumu === 'Tespitli' ? (values.sahis_sayisi || 0) : 0,
                notlar:        `İstihbarat Notu Kaydı: ${updatedItem.kullanici || 'Bilinmiyor'} - ${updatedItem.suc_konusu || ''}`,
                personel:      updatedItem.personel,
              },
              kullanici: user?.full_name || 'Bilinmiyor',
            }).catch(() => {})
            window.dispatchEvent(new Event('onl_kontrol_updated'))
          } catch (e) {}
        }

        await axios.put(`/api/collection/onl_istihbarat_data/${recordId}`, {
          data: updatedItem,
          kullanici: user?.full_name || 'Bilinmeyen',
        })
        localStorage.removeItem('onl_istihbarat_editing')
      } else {
        const newKontrolId = Math.random().toString(36).substr(2, 9)
        const who = user?.full_name || 'Bilinmeyen'
        const now = dayjs().format('DD.MM.YYYY HH:mm')
        const initialLog: any[] = [
          {
            zaman: now,
            islem: 'İstihbarat Notu sisteme kaydedildi',
            personel: who,
          }
        ]
        if (finalPersonel && finalPersonel !== '—') {
          initialLog.push({
            zaman: now,
            islem: `Personele zimmetlendi: ${finalPersonel}`,
            personel: who,
          })
        }

        const newRecord = {
          id: Math.random(),
          rapor_tarihi:      values.rapor_tarihi?.format('DD.MM.YYYY') ?? dayjs().format('DD.MM.YYYY'),
          yukleme_tarihi:    dayjs().format('DD.MM.YYYY'),
          rapor_no:          values.rapor_no || 'RPR-' + new Date().getFullYear() + '-' + Math.floor(Math.random()*9000+1000),
          suc_konusu:        values.suc_konusu  || '—',
          personel:          finalPersonel,
          platform:          values.incelenen_platform  || '—',
          kullanici:         values.incelenen_kullanici || '—',
          url:               values.incelenen_url       || '—',
          supheli:           values.supheli_adi || '—',
          tc_kimlik:         values.supheli_tc || '',
          adres:             values.supheli_adres || '',
          dogum_tarihi:      values.supheli_dogum ? values.supheli_dogum.format('YYYY-MM-DD') : null,
          gonderilen_birim:  values.gonderilen_birim || '—',
          adli_akibet:       values.adli_akibet || 'Devam Ediyor',
          ipc_durumu:        values.ipc_durumu  || 'İPC Yok',
          ipc_tutari:        values.ipc_tutari  || '',
          ele_gecen_malzeme: values.ele_gecen_malzeme || '',
          ebys_no:           values.ebys_no || '—',
          aciklama:          values.aciklama || '',
          tespit_durumu:     values.tespit_durumu,
          sahis_sayisi:      values.tespit_durumu === 'Tespitli' ? values.sahis_sayisi : 0,
          _kaynak:           'Manuel Kayıt',
          kontrol_id:        newKontrolId,
          log:               initialLog,
        }

        try {
          const nk = {
            id: newKontrolId,
            tarih: dDate,
            hesap_sayisi: 1,
            tespit_durumu: values.tespit_durumu || 'Tespitli',
            sahis_sayisi:  values.tespit_durumu === 'Tespitli' ? (values.sahis_sayisi || 0) : 0,
            personel:      values.personel || user?.full_name || 'Bilinmiyor',
            notlar:        `İstihbarat Notu Kaydı: ${values.incelenen_kullanici || 'Bilinmiyor'} - ${values.suc_konusu || ''}`,
          }
          await axios.post('/api/collection/onl_kontrol_listesi', {
            data: nk,
            prepend: true,
            kullanici: user?.full_name || 'Bilinmiyor',
          }).catch(err => console.error('Kontrol kaydı yazılamadı:', err))
          window.dispatchEvent(new Event('onl_kontrol_updated'))
        } catch (e) { console.error(e) }

        await axios.post('/api/collection/onl_istihbarat_data', {
          data: newRecord,
          prepend: true,
          kullanici: user?.full_name || 'Bilinmeyen',
        })
      }

      message.success(isEdit ? '✅ Kayıt güncellendi.' : '✅ Kayıt eklendi.')
      navigate('/onl/istihbarat')
    } catch (err: any) {
      console.error(err)
      message.error('İşlem başarısız: ' + (err?.response?.data?.error || err.message || ''))
    }
  }

  const onFinish = async (values: any) => {
    if (!isEdit) {
      try {
        const kullaniciStr = (values.incelenen_kullanici || '').trim()
        const urlStr = (values.incelenen_url || '').trim()
        const supheliStr = (values.supheli_adi || '').trim()
        const tcStr = (values.supheli_tc || '').trim()

        const fieldsToCheck = {}
        if (kullaniciStr && kullaniciStr !== '—') fieldsToCheck.kullanici = [kullaniciStr]
        if (urlStr && urlStr !== '—') fieldsToCheck.url = [urlStr]
        if (supheliStr && supheliStr !== '—') fieldsToCheck.supheli = [supheliStr]
        if (tcStr && tcStr !== '—') fieldsToCheck.tc_kimlik = [tcStr]

        if (Object.keys(fieldsToCheck).length > 0) {
          const res = await axios.post('/api/collection/onl_istihbarat_data/exists', { fields: fieldsToCheck }).catch(() => null)
          if (res && res.data) {
            const matches = []
            if (res.data.kullanici && res.data.kullanici.length > 0) matches.push(`Kullanıcı Adı: ${res.data.kullanici.join(', ')}`)
            if (res.data.url && res.data.url.length > 0) matches.push(`URL: ${res.data.url.join(', ')}`)
            if (res.data.supheli && res.data.supheli.length > 0) matches.push(`Şüpheli: ${res.data.supheli.join(', ')}`)
            if (res.data.tc_kimlik && res.data.tc_kimlik.length > 0) matches.push(`TC Kimlik No: ${res.data.tc_kimlik.join(', ')}`)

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

  /* ── Kısayol: ortak Field+FormItem birleşimi ── */
  const FI = ({
    name, label, icon, color, required: req, hint, rules, initialValue, children,
  }: {
    name: string; label: string; icon: React.ReactNode; color: string
    required?: boolean; hint?: string; rules?: any[]; initialValue?: any
    children: React.ReactNode
  }) => (
    <Field label={label} icon={icon} color={color} required={req} hint={hint}>
      <Form.Item name={name} rules={rules} initialValue={initialValue} style={{ marginBottom: 0 }}>
        {children}
      </Form.Item>
    </Field>
  )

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
          <Button icon={<ArrowLeftOutlined />} onClick={() => navigate('/onl/istihbarat')}
            style={{ borderColor: 'var(--border-color)', color: 'var(--text-secondary)', background: 'var(--bg-base)', borderRadius: 8 }} />
          <div>
            <div style={{ fontSize: 20, fontWeight: 800, color: accent, textShadow: `0 0 20px ${accent}55` }}>
              {isEdit ? '✏️ Kayıt Düzenle' : '➕ Yeni İstihbarat Notu Kaydı'}
            </div>
            <div style={{ color: 'var(--text-tertiary)', fontSize: 12, marginTop: 3 }}>
              Önleme Büro Amirliği — Siber Devriye Raporu
            </div>
          </div>
        </div>
        <div style={{ display: 'flex', gap: 10, zIndex: 1 }}>
          <Button onClick={() => navigate('/onl/istihbarat')}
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

      <Form form={form} layout="vertical" onFinish={onFinish}>

        {/* ═══ BÖLÜM 1: Temel Rapor ═══ */}
        <Panel color={BLUE}>
          <SectionBar icon={<FileTextOutlined />} title="Temel Rapor Bilgileri"
            subtitle="Raporun kimlik ve suç bilgileri" color={BLUE} step={1} />
          <Row gutter={[14, 14]}>
            <Col xs={24} sm={12}>
              <FI name="rapor_tarihi" label="Rapor Tarihi" icon={<CalendarOutlined />} color={BLUE} required
                rules={[{ required: true, message: 'Tarih zorunlu' }]}>
                <DatePicker style={{ width: '100%', ...inputStyle }} format={['DD.MM.YYYY', 'DD/MM/YYYY', 'DD-MM-YYYY', 'YYYY-MM-DD']} placeholder="Tarih seçin" />
              </FI>
            </Col>
            <Col xs={24} sm={12}>
              <FI name="rapor_no" label="Rapor No" icon={<NumberOutlined />} color={BLUE}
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
                rules={[{ required: true, message: 'Platform seçin' }]}>
                <Select placeholder="Platform seçin" showSearch style={{ width: '100%' }}>
                  {PLATFORMS.map(p => <Option key={p} value={p}>{p}</Option>)}
                </Select>
              </FI>
            </Col>
            <Col xs={24} sm={12}>
              <FI name="incelenen_kullanici" label="Kullanıcı Adı / Hesap" icon={<UserOutlined />} color={AMBER}>
                <Input style={inputStyle} placeholder="@kullanici" />
              </FI>
            </Col>
            <Col xs={24} sm={12}>
              <FI name="incelenen_url" label="URL" icon={<LinkOutlined />} color={AMBER}>
                <Input style={inputStyle} placeholder="https://..." />
              </FI>
            </Col>
            <Col xs={24} sm={12}>
              <FI name="gonderilen_birim" label="Gönderen Birim" icon={<SendOutlined />} color={AMBER}>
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
              <FI name="supheli_adi" label="Şüpheli Adı Soyadı" icon={<UserOutlined />} color={AMBER}>
                <Input style={inputStyle} placeholder="Ad Soyad" />
              </FI>
            </Col>
            <Col xs={24} sm={12}>
              <FI name="supheli_tc" label="T.C. Kimlik No" icon={<IdcardOutlined />} color={AMBER}
                rules={[{ len: 11, message: '11 haneli TC no' }]}>
                <Input maxLength={11} style={{ ...inputStyle, fontFamily: 'monospace', letterSpacing: 3 }} placeholder="xxxxxxxxxxx" />
              </FI>
            </Col>
            <Col xs={24} sm={12}>
              <FI name="supheli_dogum" label="Doğum Tarihi" icon={<CalendarOutlined />} color={AMBER}>
                <DatePicker style={{ width: '100%', ...inputStyle }} format={['DD.MM.YYYY', 'DD/MM/YYYY', 'DD-MM-YYYY', 'YYYY-MM-DD']} placeholder="GG.AA.YYYY" />
              </FI>
            </Col>
            <Col xs={24} sm={12}>
              <FI name="supheli_adres" label="Adres / İkametgah" icon={<HomeOutlined />} color={AMBER}>
                <Input style={inputStyle} placeholder="İkamet adresi" />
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
                  <Option value="Tespitli">🔴 Tespitli — Suç unsuru bulundu</Option>
                  <Option value="Tespitsiz">🟢 Tespitsiz — Suç unsuruna rastlanmadı</Option>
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
          <Button onClick={() => navigate('/onl/istihbarat')}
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
    </div>
  )
}
