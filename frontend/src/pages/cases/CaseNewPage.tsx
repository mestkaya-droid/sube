import React, { useState } from 'react'
import { Form, Input, Select, Button, message, Card, Row, Col, Tag } from 'antd'
import { useNavigate, useSearchParams } from 'react-router-dom'
import { ArrowLeftOutlined, SaveOutlined, FolderOutlined } from '@ant-design/icons'
import dayjs from 'dayjs'
import axios from 'axios'
import { useAuthStore } from '../../store'
import { useCrimeTypes } from '../../hooks/useCrimeTypes'
import { BUREAUS } from '../../constants'

const { Option } = Select
const { TextArea } = Input

export default function CaseNewPage() {
  const navigate = useNavigate()
  const [searchParams] = useSearchParams()
  const user = useAuthStore(s => s.user) as any
  const { add } = useCrimeTypes()
  const [form] = Form.useForm()
  const [loading, setLoading] = useState(false)

  const defaultBureau = (searchParams.get('bureau') || 'S1').toUpperCase()

  const handleFinish = async (values: any) => {
    setLoading(true)
    try {
      const bureauCode = (values.bureau || 'S1').toUpperCase()
      const madde = (values.madde || '').trim()
      const konu = (values.suc_konusu || '').trim()
      const fullCrimeName = madde ? `${madde} ${konu}` : konu

      // Girilen suç konusu kataloğa ekli değilse otomatik ekle
      if (fullCrimeName) {
        try { await add(fullCrimeName) } catch {}
      }

      const caseNumber = values.case_number?.trim() || `2026-${bureauCode}-${Math.floor(1000 + Math.random() * 9000)}`
      const caseDate = dayjs().format('DD.MM.YYYY')

      const caseRecord = {
        id: String(Date.now()),
        case_number: caseNumber,
        bureau: bureauCode,
        madde: madde,
        suc_konusu: konu || fullCrimeName,
        title: fullCrimeName,
        date: caseDate,
        status: 'investigation',
        priority: 'normal',
        assigned: user?.full_name || 'Bilinmeyen',
        description: values.description || '',
        created_at: dayjs().format('DD.MM.YYYY HH:mm'),
      }

      // 1. Genel SUÇLAR koleksiyonuna kaydet
      await axios.post('/api/collection/cases', {
        data: caseRecord,
        prepend: true,
        kullanici: user?.full_name || 'Admin',
      })

      // 2. Eğer Büro ONL seçildiyse Önleme Büro Resen listesine de senkronize et
      if (bureauCode === 'ONL') {
        const onlRecord = {
          rapor_no: caseNumber,
          rapor_tarihi: caseDate,
          yukleme_tarihi: dayjs().format('DD.MM.YYYY'),
          suc_konusu: fullCrimeName,
          adli_akibet: 'Devam Ediyor',
          personel: user?.full_name || 'Admin',
          aciklama: values.description || '',
          platform: 'Diğer',
          kullanici: '—',
          _kaynak: 'Admin Suç Kaydı',
        }
        await axios.post('/api/collection/onl_resen_data', {
          data: onlRecord,
          prepend: true,
          kullanici: user?.full_name || 'Admin',
        }).catch(() => {})
      }

      message.success(`${bureauCode} bürosuna yeni suç kaydı başarıyla eklendi.`)
      navigate('/cases')
    } catch (err: any) {
      message.error('Kaydedilemedi: ' + (err?.response?.data?.error || err.message))
    } finally {
      setLoading(false)
    }
  }

  return (
    <div className="fade-in">
      <div className="page-header">
        <div style={{ display: 'flex', alignItems: 'center', gap: 12 }}>
          <Button icon={<ArrowLeftOutlined />} onClick={() => navigate('/cases')} />
          <div>
            <h1 className="page-header__title">
              <FolderOutlined style={{ color: '#1668dc' }} /> Yeni Suç Kaydı
            </h1>
            <p className="page-header__subtitle">
              İlgili büroyu seçip suçun maddesini ve konusunu girerek yeni kayıt oluşturun
            </p>
          </div>
        </div>
        <Button type="primary" icon={<SaveOutlined />} loading={loading} onClick={() => form.submit()}>
          Kaydet
        </Button>
      </div>

      <Card style={{ maxWidth: 800, margin: '0 auto' }}>
        <Form
          form={form}
          layout="vertical"
          onFinish={handleFinish}
          initialValues={{
            bureau: defaultBureau,
          }}
        >
          <Row gutter={[16, 12]}>
            {/* Büro Seçimi */}
            <Col xs={24} sm={12}>
              <Form.Item
                label={<span style={{ fontWeight: 600 }}>Büro</span>}
                name="bureau"
                rules={[{ required: true, message: 'Lütfen büro seçiniz' }]}
              >
                <Select placeholder="Büro seçiniz" size="large">
                  {Object.entries(BUREAUS).map(([key, b]) => (
                    <Option key={key} value={b.short}>
                      <Tag style={{ background: `${b.color}20`, color: b.color, borderColor: `${b.color}50`, fontWeight: 700, marginRight: 8 }}>
                        {b.short}
                      </Tag>
                      {b.name}
                    </Option>
                  ))}
                </Select>
              </Form.Item>
            </Col>

            {/* Suç / Dosya No */}
            <Col xs={24} sm={12}>
              <Form.Item
                label="Suç / Dosya Numarası"
                name="case_number"
                tooltip="Boş bırakırsanız seçilen büro koduna göre otomatik üretilir (Örn: 2026-S1-4821)"
              >
                <Input placeholder="Otomatik atanması için boş bırakabilirsiniz" size="large" />
              </Form.Item>
            </Col>

            {/* Suçun Maddesi */}
            <Col xs={24} sm={8}>
              <Form.Item
                label={<span style={{ fontWeight: 600 }}>Suçun Maddesi</span>}
                name="madde"
                rules={[{ required: true, message: 'Suçun maddesini giriniz' }]}
              >
                <Input placeholder="Örn: TCK 158, 7258 SKM" size="large" />
              </Form.Item>
            </Col>

            {/* Suçun Konusu */}
            <Col xs={24} sm={16}>
              <Form.Item
                label={<span style={{ fontWeight: 600 }}>Suçun Konusu</span>}
                name="suc_konusu"
                rules={[{ required: true, message: 'Suçun konusunu giriniz' }]}
              >
                <Input placeholder="Örn: Nitelikli Dolandırıcılık, Yasa Dışı Bahis" size="large" />
              </Form.Item>
            </Col>

            {/* Açıklama / Not */}
            <Col span={24}>
              <Form.Item label="Açıklama / Kısa Not" name="description">
                <TextArea rows={3} placeholder="Suç kaydı ile ilgili kısa açıklama veya not..." />
              </Form.Item>
            </Col>
          </Row>
        </Form>
      </Card>
    </div>
  )
}
