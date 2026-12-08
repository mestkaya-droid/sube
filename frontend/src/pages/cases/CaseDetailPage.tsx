import React from 'react'
import { Tabs, Tag, Badge, Timeline, Button, Descriptions, Space } from 'antd'
import { useParams, useNavigate } from 'react-router-dom'
import { ArrowLeftOutlined, EditOutlined, UserOutlined, FileTextOutlined, SecurityScanOutlined, HistoryOutlined } from '@ant-design/icons'

const mockCase = {
  id: 1,
  case_number: '2026-ONL-0042',
  title: 'Twitter Hesabı Terör Propagandası',
  description: 'Siber devriye esnasında tespit edilen Twitter hesabının PKK propagandası yaptığı belirlendi.',
  bureau: 'ONL',
  status: 'investigation',
  priority: 'high',
  event_date: '24.09.2026',
  report_date: '25.09.2026',
  report_method: 'Resen',
  assigned: 'Mehmet K.',
  investigation_no: '2026/4512',
  custom_fields: {
    faaliyet_turu: 'Resen Çalışma (Siber Devriye)',
    incelenen_platform: 'Twitter / X',
    incelenen_kullanici: '@hesap_adi',
    suc_konusu: 'Terör - PKK',
    kontrol_hesap_sayisi: 3,
  },
}

export default function CaseDetailPage() {
  const { id } = useParams()
  const navigate = useNavigate()

  return (
    <div className="fade-in">
      <div className="page-header">
        <div style={{ display: 'flex', alignItems: 'center', gap: 12 }}>
          <Button icon={<ArrowLeftOutlined />} onClick={() => navigate('/cases')} />
          <div>
            <div style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
              <span style={{ color: '#4096ff', fontFamily: 'monospace', fontSize: 14, fontWeight: 600 }}>
                {mockCase.case_number}
              </span>
              <Badge color="#fa8c16" text={<span style={{ color: '#ffa940', fontSize: 12 }}>Soruşturma</span>} />
              <Tag color="orange">Yüksek</Tag>
              <Tag style={{ background: '#8c6e4b20', color: '#8c6e4b', borderColor: '#8c6e4b40', fontWeight: 700 }}>ONL</Tag>
            </div>
            <h1 style={{ color: 'var(--text-primary)', fontSize: 18, fontWeight: 700, margin: '4px 0 0' }}>
              {mockCase.title}
            </h1>
          </div>
        </div>
        <Button icon={<EditOutlined />} type="primary">Düzenle</Button>
      </div>

      <Tabs
        defaultActiveKey="general"
        items={[
          {
            key: 'general',
            label: 'Genel Bilgi',
            children: (
              <div style={{ padding: '16px 0' }}>
                <Descriptions
                  bordered
                  size="small"
                  column={2}
                  styles={{ label: { background: 'var(--bg-elevated)', color: 'var(--text-secondary)', width: 180 }, content: { background: 'var(--bg-surface)', color: 'var(--text-primary)' } }}
                >
                  <Descriptions.Item label="Suç Numarası">{mockCase.case_number}</Descriptions.Item>
                  <Descriptions.Item label="Soruşturma No">{mockCase.investigation_no}</Descriptions.Item>
                  <Descriptions.Item label="Büro">{mockCase.bureau}</Descriptions.Item>
                  <Descriptions.Item label="Atanan Personel">{mockCase.assigned}</Descriptions.Item>
                  <Descriptions.Item label="Olay Tarihi">{mockCase.event_date}</Descriptions.Item>
                  <Descriptions.Item label="İntikal Tarihi">{mockCase.report_date}</Descriptions.Item>
                  <Descriptions.Item label="İntikal Şekli">{mockCase.report_method}</Descriptions.Item>
                  <Descriptions.Item label="Faaliyet Türü">{mockCase.custom_fields.faaliyet_turu}</Descriptions.Item>
                  <Descriptions.Item label="Açıklama" span={2}>{mockCase.description}</Descriptions.Item>
                </Descriptions>

                {/* ONL Özel Alanlar */}
                <div style={{ marginTop: 16 }}>
                  <h3 style={{ color: '#8c6e4b', fontSize: 14, fontWeight: 600, marginBottom: 12, display: 'flex', alignItems: 'center', gap: 6 }}>
                    🟤 ONL Özel Bilgiler
                  </h3>
                  <Descriptions
                    bordered
                    size="small"
                    column={2}
                    styles={{ label: { background: 'var(--bg-elevated)', color: 'var(--text-secondary)', width: 180 }, content: { background: 'var(--bg-surface)', color: 'var(--text-primary)' } }}
                  >
                    <Descriptions.Item label="İncelenen Platform">{mockCase.custom_fields.incelenen_platform}</Descriptions.Item>
                    <Descriptions.Item label="Kullanıcı Adı/URL">{mockCase.custom_fields.incelenen_kullanici}</Descriptions.Item>
                    <Descriptions.Item label="Suç Konusu">{mockCase.custom_fields.suc_konusu}</Descriptions.Item>
                    <Descriptions.Item label="Kontrol Hesap Sayısı">{mockCase.custom_fields.kontrol_hesap_sayisi}</Descriptions.Item>
                  </Descriptions>
                </div>
              </div>
            ),
          },
          { key: 'persons', label: <span><UserOutlined /> Kişiler (0)</span>, children: <div style={{ padding: 16, color: 'var(--text-secondary)' }}>Henüz kişi eklenmedi.</div> },
          { key: 'documents', label: <span><FileTextOutlined /> Evraklar (2)</span>, children: <div style={{ padding: 16, color: 'var(--text-secondary)' }}>Evrak listesi burada görünür.</div> },
          { key: 'evidences', label: <span><SecurityScanOutlined /> Deliller (0)</span>, children: <div style={{ padding: 16, color: 'var(--text-secondary)' }}>Dijital delil listesi burada görünür.</div> },
          {
            key: 'history',
            label: <span><HistoryOutlined /> Tarihçe</span>,
            children: (
              <div style={{ padding: 16 }}>
                <Timeline
                  items={[
                    { color: '#1668dc', children: <><strong style={{ color: 'var(--text-primary)' }}>Yeni kayıt oluşturuldu</strong><div style={{ color: 'var(--text-secondary)', fontSize: 12 }}>25.09.2026 09:14 — Mehmet K.</div></> },
                    { color: '#fa8c16', children: <><strong style={{ color: 'var(--text-primary)' }}>Soruşturma başlatıldı</strong><div style={{ color: 'var(--text-secondary)', fontSize: 12 }}>25.09.2026 10:30 — Mehmet K.</div></> },
                  ]}
                />
              </div>
            ),
          },
        ]}
      />
    </div>
  )
}
