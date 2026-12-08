import React, { useState, useEffect, useCallback, useMemo } from 'react'
import {
  Table, Button, Input, Select, Tag, Badge, Space, Tooltip,
  Tabs, Card, Row, Col, Popconfirm, message, Empty
} from 'antd'
import {
  SearchOutlined, PlusOutlined, FilterOutlined,
  FolderOutlined, BankOutlined, DeleteOutlined, ReloadOutlined
} from '@ant-design/icons'
import { useNavigate, useSearchParams } from 'react-router-dom'
import axios from 'axios'
import dayjs from 'dayjs'
import { fetchCollectionData } from '../../utils/dataCache'
import { useCrimeTypes } from '../../hooks/useCrimeTypes'
import { CrimeTypesPanel } from '../../components/common/CrimeTypesManager'
import { BUREAUS } from '../../constants'

const { Option } = Select

const statusMap: Record<string, { color: string; label: string }> = {
  new: { color: '#1668dc', label: 'Yeni' },
  assigned: { color: '#722ed1', label: 'Atandı' },
  investigation: { color: '#fa8c16', label: 'Soruşturma' },
  waiting: { color: '#faad14', label: 'Beklemede' },
  judicial: { color: '#f5222d', label: 'Adli İşlem' },
  done: { color: '#52c41a', label: 'Sonuçlandı' },
}

const priorityMap: Record<string, { color: string; label: string }> = {
  urgent: { color: 'red', label: 'Acil' },
  high: { color: 'orange', label: 'Yüksek' },
  normal: { color: 'blue', label: 'Normal' },
  low: { color: 'default', label: 'Düşük' },
}

const bureauColors: Record<string, string> = {
  ONL: '#8c6e4b', S1: '#096dd9', S2: '#389e0d', S3: '#fa8c16', S4: '#531dab', S5: '#cf1322', TOD: '#434343', AI: '#52c41a', AB: '#13c2c2',
}

/** "TCK 215 Suçu ve ..." -> { code: 'TCK 215', title: 'Suçu ve ...' } */
function splitCode(label: string): { code: string; title: string } {
  if (!label) return { code: '', title: '—' }
  const m =
    label.match(/^((?:TCK|TMK)\s*(?:m\.)?\s*\d+(?:\/\d+)*)\s+(.*)$/i) ||
    label.match(/^(\d{3,4}(?:\/\d{3,4})*\s*(?:SKM|Sayılı Kanun)?)\s*[-–]?\s+(.*)$/i)
  return m ? { code: m[1].trim(), title: m[2].trim() } : { code: '', title: label }
}

export default function CasesPage() {
  const navigate = useNavigate()
  const [searchParams] = useSearchParams()
  const { crimeTypes } = useCrimeTypes()

  const [activeTab, setActiveTab] = useState<'cases' | 'catalog'>('cases')
  const [loading, setLoading] = useState<boolean>(false)

  // Cases loaded from DB
  const [cases, setCases] = useState<any[]>([])

  // Filters
  const [search, setSearch] = useState('')
  const [statusFilter, setStatusFilter] = useState<string | undefined>()
  const [bureauFilter, setBureauFilter] = useState<string | undefined>(() => {
    const qb = searchParams.get('bureau')
    return qb ? qb.toUpperCase() : undefined
  })
  const [sucFilter, setSucFilter] = useState<string | undefined>()

  // Data loading from /api/collection/cases and onl_resen_data
  const loadCases = useCallback(async () => {
    setLoading(true)
    try {
      const [casesRes, onlRes] = await Promise.all([
        fetchCollectionData<any[]>('cases').catch(() => ({ data: [], changed: false })),
        axios.get('/api/query/onl_resen_data', { params: { page: 1, size: 500, sort: 'd1', order: 'desc' } })
          .then(r => ({ data: Array.isArray(r.data?.items) ? r.data.items : [] }))
          .catch(() => ({ data: [] })),
      ])

      const list: any[] = []
      const seenIds = new Set<string>()

      // 1. Genel cases koleksiyonu (tüm bürolar için)
      if (Array.isArray(casesRes.data)) {
        casesRes.data.forEach((c: any) => {
          const cid = String(c.id || c.case_number)
          seenIds.add(cid)
          const { code, title } = splitCode(c.title || c.suc_konusu || '')
          list.push({
            ...c,
            key: cid,
            id: cid,
            bureau: (c.bureau || 'S1').toUpperCase(),
            madde: c.madde || code,
            suc_konusu: c.suc_konusu || title || c.title || 'Belirtilmemiş',
            status: c.status || 'investigation',
            priority: c.priority || 'normal',
            date: c.date || c.rapor_tarihi || dayjs().format('DD.MM.YYYY'),
            assigned: c.assigned || c.personel || '—',
          })
        })
      }

      // 2. Önleme Büro Resen verilerinden cases'ta henüz olmayanları da göster
      if (Array.isArray(onlRes.data)) {
        onlRes.data.forEach((r: any, idx: number) => {
          const cid = String(r.id || r.rapor_no || `onl-resen-${idx}`)
          if (!seenIds.has(cid)) {
            const { code, title } = splitCode(r.suc_konusu || '')
            list.push({
              key: cid,
              id: cid,
              case_number: r.rapor_no || `ONL-2026-${String(idx + 1).padStart(4, '0')}`,
              bureau: 'ONL',
              madde: code,
              suc_konusu: title || r.suc_konusu || 'Belirtilmemiş',
              title: r.suc_konusu || 'Belirtilmemiş',
              status: r.adli_akibet === 'Sonuçlandı' ? 'done' : r.adli_akibet === 'Devam Ediyor' ? 'investigation' : 'new',
              priority: 'normal',
              date: r.rapor_tarihi || r.yukleme_tarihi || '—',
              assigned: r.personel || '—',
              description: r.aciklama || r.kullanici || '',
              from_onl: true,
            })
          }
        })
      }

      setCases(list)
    } finally {
      setLoading(false)
    }
  }, [])

  useEffect(() => {
    loadCases()
  }, [loadCases])

  // Delete case
  const handleDeleteCase = async (id: string, fromOnl?: boolean) => {
    try {
      if (fromOnl) {
        await axios.delete(`/api/collection/onl_resen_data/${id}`).catch(() => {})
      }
      await axios.delete(`/api/collection/cases/${id}`).catch(() => {})
      setCases(prev => prev.filter(c => c.id !== id))
      message.success('Suç kaydı silindi.')
    } catch {
      message.error('Silinemedi.')
    }
  }

  // Filtered cases
  const filtered = useMemo(() => {
    const q = search.trim().toLowerCase()
    return cases.filter(c => {
      if (q) {
        const text = `${c.case_number} ${c.bureau} ${c.madde} ${c.suc_konusu} ${c.assigned} ${c.description || ''}`.toLowerCase()
        if (!text.includes(q)) return false
      }
      if (bureauFilter && c.bureau !== bureauFilter) return false
      if (statusFilter && c.status !== statusFilter) return false
      if (sucFilter) {
        const full = `${c.madde} ${c.suc_konusu}`.toLowerCase()
        if (!full.includes(sucFilter.toLowerCase())) return false
      }
      return true
    })
  }, [cases, search, bureauFilter, statusFilter, sucFilter])

  // General summary statistics
  const stats = useMemo(() => {
    return {
      total: cases.length,
      investigation: cases.filter(c => c.status === 'investigation').length,
      waitingOrNew: cases.filter(c => ['new', 'waiting', 'assigned'].includes(c.status)).length,
      completed: cases.filter(c => ['done', 'judicial'].includes(c.status)).length,
    }
  }, [cases])

  const columns = [
    {
      title: 'Suç No',
      dataIndex: 'case_number',
      width: 150,
      render: (v: string) => (
        <span style={{ color: '#4096ff', fontFamily: 'monospace', fontSize: 12, fontWeight: 600 }}>
          {v}
        </span>
      ),
    },
    {
      title: 'Büro',
      dataIndex: 'bureau',
      width: 90,
      render: (v: string) => {
        const color = bureauColors[v] || '#1668dc'
        return (
          <Tag style={{ background: `${color}20`, color: color, borderColor: `${color}50`, fontWeight: 700 }}>
            {v}
          </Tag>
        )
      },
    },
    {
      title: 'Madde',
      dataIndex: 'madde',
      width: 120,
      render: (v: string) => v ? (
        <Tag style={{ margin: 0, fontWeight: 700, color: '#8c6e4b', background: 'rgba(140, 110, 75, 0.15)', borderColor: 'rgba(140, 110, 75, 0.45)' }}>
          {v}
        </Tag>
      ) : <span style={{ color: 'var(--text-secondary)' }}>—</span>,
    },
    {
      title: 'Suç Konusu',
      dataIndex: 'suc_konusu',
      render: (v: string) => (
        <span style={{ color: 'var(--text-primary)', fontSize: 13, fontWeight: 500 }}>
          {v}
        </span>
      ),
    },
    {
      title: 'Durum',
      dataIndex: 'status',
      width: 120,
      render: (v: string) => {
        const s = statusMap[v] || { color: 'var(--text-secondary)', label: v }
        return <Badge color={s.color} text={<span style={{ color: 'var(--text-primary)', fontSize: 12 }}>{s.label}</span>} />
      },
    },
    {
      title: 'Öncelik',
      dataIndex: 'priority',
      width: 90,
      render: (v: string) => {
        const p = priorityMap[v] || { color: 'default', label: v || 'Normal' }
        return <Tag color={p.color}>{p.label}</Tag>
      },
    },
    {
      title: 'Atanan / Personel',
      dataIndex: 'assigned',
      width: 130,
      render: (v: string) => <span style={{ color: 'var(--text-secondary)', fontSize: 12 }}>{v}</span>,
    },
    {
      title: 'Tarih',
      dataIndex: 'date',
      width: 100,
      render: (v: string) => <span style={{ color: 'var(--text-secondary)', fontSize: 12 }}>{v}</span>,
    },
    {
      title: 'Açıklama / Not',
      dataIndex: 'description',
      ellipsis: true,
      render: (v: string) => <span style={{ color: 'var(--text-secondary)', fontSize: 12 }}>{v || '—'}</span>,
    },
    {
      title: '',
      key: 'actions',
      width: 60,
      align: 'center' as const,
      render: (_: any, r: any) => (
        <Popconfirm
          title="Kaydı sil"
          description="Bu suç kaydını silmek istediğinize emin misiniz?"
          okText="Evet, Sil"
          cancelText="İptal"
          okButtonProps={{ danger: true }}
          onConfirm={() => handleDeleteCase(r.id, r.from_onl)}
        >
          <Button type="text" size="small" danger icon={<DeleteOutlined />} />
        </Popconfirm>
      ),
    },
  ]

  return (
    <div className="fade-in">
      <div className="page-header">
        <div>
          <h1 className="page-header__title">
            <FolderOutlined style={{ color: '#1668dc' }} />
            SUÇ / Soruşturma Takibi
          </h1>
          <p className="page-header__subtitle">
            Şube genelindeki tüm büroların suç kayıtları ve suç konuları
          </p>
        </div>
        <Space>
          <Button icon={<ReloadOutlined />} onClick={loadCases} loading={loading}>
            Yenile
          </Button>
          <Button
            type="primary"
            icon={<PlusOutlined />}
            onClick={() => navigate(bureauFilter ? `/cases/new?bureau=${bureauFilter.toLowerCase()}` : '/cases/new')}
          >
            Yeni Suç Ekle
          </Button>
        </Space>
      </div>

      <Tabs
        activeKey={activeTab}
        onChange={k => setActiveTab(k as any)}
        items={[
          {
            key: 'cases',
            label: (
              <span>
                <FolderOutlined /> Suç Listesi (Tüm Bürolar — {cases.length})
              </span>
            ),
            children: (
              <>
                {/* Stats */}
                <Row gutter={[12, 12]} style={{ marginBottom: 16 }}>
                  <Col xs={12} sm={6}>
                    <div className="stat-card" style={{ '--card-accent': '#1668dc', '--card-accent-bg': '#1668dc18' } as any}>
                      <div className="stat-card__value" style={{ color: '#1668dc' }}>{stats.total}</div>
                      <div className="stat-card__label">Toplam Suç Kaydı</div>
                    </div>
                  </Col>
                  <Col xs={12} sm={6}>
                    <div className="stat-card" style={{ '--card-accent': '#fa8c16', '--card-accent-bg': '#fa8c1618' } as any}>
                      <div className="stat-card__value" style={{ color: '#fa8c16' }}>{stats.investigation}</div>
                      <div className="stat-card__label">Soruşturma Aşamasında</div>
                    </div>
                  </Col>
                  <Col xs={12} sm={6}>
                    <div className="stat-card" style={{ '--card-accent': '#faad14', '--card-accent-bg': '#faad1418' } as any}>
                      <div className="stat-card__value" style={{ color: '#faad14' }}>{stats.waitingOrNew}</div>
                      <div className="stat-card__label">Yeni / Beklemede</div>
                    </div>
                  </Col>
                  <Col xs={12} sm={6}>
                    <div className="stat-card" style={{ '--card-accent': '#52c41a', '--card-accent-bg': '#52c41a18' } as any}>
                      <div className="stat-card__value" style={{ color: '#52c41a' }}>{stats.completed}</div>
                      <div className="stat-card__label">Sonuçlandı / Adli İşlem</div>
                    </div>
                  </Col>
                </Row>

                {/* Filters */}
                <div className="data-table-wrapper">
                  <div className="table-toolbar" style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: 10 }}>
                    <Space wrap>
                      <Input
                        prefix={<SearchOutlined style={{ color: 'var(--text-muted)' }} />}
                        placeholder="Suç ara (No, madde, konu, açıklama)..."
                        value={search}
                        onChange={(e) => setSearch(e.target.value)}
                        style={{ width: 250 }}
                        allowClear
                      />
                      <Select
                        placeholder="Büro Seçin"
                        value={bureauFilter}
                        onChange={setBureauFilter}
                        allowClear
                        style={{ width: 150 }}
                      >
                        {Object.entries(BUREAUS).map(([key, b]) => (
                          <Option key={key} value={b.short}>{b.short} — {b.name}</Option>
                        ))}
                      </Select>
                      <Select
                        placeholder="Durum Seçin"
                        value={statusFilter}
                        onChange={setStatusFilter}
                        allowClear
                        style={{ width: 140 }}
                      >
                        {Object.entries(statusMap).map(([k, v]) => (
                          <Option key={k} value={k}>{v.label}</Option>
                        ))}
                      </Select>
                      <Select
                        placeholder="Suç Konusu Filtresi"
                        value={sucFilter}
                        onChange={setSucFilter}
                        allowClear
                        showSearch
                        optionFilterProp="children"
                        style={{ width: 260 }}
                      >
                        {crimeTypes.map(c => (
                          <Option key={c.value} value={c.value}>{c.label}</Option>
                        ))}
                      </Select>
                    </Space>
                    <span style={{ color: 'var(--text-secondary)', fontSize: 12 }}>
                      <FilterOutlined /> {filtered.length} suç listeleniyor
                    </span>
                  </div>

                  <Table
                    dataSource={filtered}
                    columns={columns}
                    loading={loading}
                    size="small"
                    pagination={{
                      defaultPageSize: 15,
                      showSizeChanger: true,
                      pageSizeOptions: ['10', '15', '25', '50'],
                      showTotal: (t) => `Toplam ${t} kayıt`,
                    }}
                    locale={{ emptyText: <Empty description="Henüz kayıtlı suç bulunmuyor. 'Yeni Suç Ekle' butonundan ekleyebilirsiniz." /> }}
                  />
                </div>
              </>
            ),
          },
          {
            key: 'catalog',
            label: (
              <span>
                <BankOutlined /> Suç Konuları Kataloğu (Maddeler — {crimeTypes.length})
              </span>
            ),
            children: (
              <Card
                styles={{ body: { padding: 20 } }}
                title={<span style={{ color: 'var(--text-primary)', fontSize: 14, fontWeight: 600 }}>Şube & Büro Ortak Suç Konuları Listesi</span>}
                extra={<span style={{ color: 'var(--text-secondary)', fontSize: 12 }}>Tüm büroların ortak suç konuları kataloğu</span>}
              >
                <CrimeTypesPanel />
              </Card>
            ),
          },
        ]}
      />
    </div>
  )
}
