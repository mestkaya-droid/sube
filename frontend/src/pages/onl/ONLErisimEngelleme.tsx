import React, { useState, useEffect, useRef, useCallback } from 'react'
import {
  Table, Button, Input, Select, Tag, Space,
  Progress, Row, Col, Modal, Form, DatePicker,
  InputNumber, message, Popconfirm, Switch
} from 'antd'
import { SearchOutlined, PlusOutlined, DeleteOutlined, EditOutlined, CheckOutlined, SwapOutlined } from '@ant-design/icons'
import dayjs from 'dayjs'
import axios from 'axios'
import { useAuthStore } from '../../store'
import TablePageSizeControl from '../../components/common/TablePageSizeControl'
import { useCrimeTypes } from '../../hooks/useCrimeTypes'
import { ERISIM_ENGELI_KONU_BASLIKLARI, ErisimEngeliTakibiRecord } from '../../utils/erisimEngellemePdfParser'
import ErisimEngellemeSyncModal from './ErisimEngellemeSyncModal'

const { Option } = Select

// Eski kayıtlarda geçen değerler filtrede kaybolmasın diye korunur
const SUC_LISTESI = [
  'Terör - PKK',
  'Terör - FETÖ',
  'Yasa Dışı Bahis',
  'Müstehcenlik',
  'Dolandırıcılık',
  'Hakaret / Tehdit',
  'Diğer',
]

const KURUM_LISTESI = ['USOM', 'BTK', 'Mahkeme Kararı']

const durumColor: Record<string, string> = {
  kabul: '#52c41a', red: '#f5222d', beklemede: '#faad14', kismi: '#fa8c16',
}

const COLL_KEY = 'onl_erisim_engelleme'

export default function ONLErisimEngelleme() {
  const user = useAuthStore(s => s.user)
  const { crimeTypes } = useCrimeTypes()
  const sucFilterOptions = Array.from(
    new Set([...crimeTypes.map(c => c.value), ...ERISIM_ENGELI_KONU_BASLIKLARI, ...SUC_LISTESI])
  )
  const isAdminOrChief = user?.roles?.some((r: any) => ['admin', 'chief', 'buro_amiri'].includes(r.name)) || false

  const [data, setData] = useState<any[]>([])
  const [totalCount, setTotalCount] = useState<number>(0)
  const [loading, setLoading] = useState<boolean>(false)
  const [syncModalOpen, setSyncModalOpen] = useState(false)
  const [syncSourceRecords, setSyncSourceRecords] = useState<ErisimEngeliTakibiRecord[]>([])
  const [syncLoading, setSyncLoading] = useState(false)

  const [search, setSearch] = useState('')
  const [debouncedSearch, setDebouncedSearch] = useState('')
  const [sucFilter, setSucFilter] = useState<string | undefined>()
  const [olayDurumuFilter, setOlayDurumuFilter] = useState<string | undefined>()

  const [stats, setStats] = useState({
    totalCount: 0,
    totalTalep: 0,
    totalKabul: 0,
    totalRed: 0,
    successRate: 0,
  })

  const [isModalOpen, setIsModalOpen] = useState(false)
  const [editingId, setEditingId] = useState<string | null>(null)
  const [form] = Form.useForm()

  const [selectedRowKeys, setSelectedRowKeys] = useState<React.Key[]>([])
  const [pageSize, setPageSize] = useState<number | 'all'>(() => {
    try {
      const saved = localStorage.getItem('onl_engelleme_page_size')
      if (saved === 'all') return 'all'
      const num = Number(saved)
      return num > 0 ? num : 15
    } catch {
      return 15
    }
  })
  const [currentPage, setCurrentPage] = useState<number>(1)

  const lastEtagRef = useRef<string | null>(null)
  const inFlightRef = useRef<boolean>(false)

  // Arama gecikmesi (debouncing)
  useEffect(() => {
    const timer = setTimeout(() => {
      setDebouncedSearch(search)
      setCurrentPage(1)
    }, 250)
    return () => clearTimeout(timer)
  }, [search])

  const handlePageSizeChange = (val: number | 'all') => {
    setPageSize(val)
    setCurrentPage(1)
    try {
      localStorage.setItem('onl_engelleme_page_size', String(val))
    } catch {}
  }

  // Filtre parametrelerini oluştur
  const buildQueryParams = useCallback((page: number, size: number | 'all') => {
    const params = new URLSearchParams()
    const effSize = size === 'all' ? 1000 : size
    params.set('page', String(page))
    params.set('size', String(effSize))

    if (debouncedSearch.trim()) params.set('q', debouncedSearch.trim())

    const f: any[] = []
    if (sucFilter) f.push({ field: 'suc_konusu', op: 'eq', value: sucFilter })
    if (olayDurumuFilter === 'onemli') f.push({ field: 'onemli_olay', op: 'truthy' })
    if (olayDurumuFilter === 'normal') f.push({ field: 'onemli_olay', op: 'falsy' })
    if (f.length) params.set('f', JSON.stringify(f))

    return params
  }, [debouncedSearch, sucFilter, olayDurumuFilter])

  // Veri ve özet istatistik çekme (ETag destekli)
  const fetchPage = useCallback(async (isPolling = false) => {
    if (inFlightRef.current && isPolling) return
    inFlightRef.current = true
    if (!isPolling) setLoading(true)

    try {
      const params = buildQueryParams(currentPage, pageSize)
      const headers: Record<string, string> = {}
      if (isPolling && lastEtagRef.current) headers['If-None-Match'] = lastEtagRef.current

      const res = await axios.get(`/api/query/${COLL_KEY}?${params.toString()}`, {
        headers,
        validateStatus: s => (s >= 200 && s < 300) || s === 304,
      })

      if (res.status === 304) {
        // Değişiklik yok
      } else if (res.status === 200 && res.data) {
        lastEtagRef.current = res.headers['etag'] || null
        setData(Array.isArray(res.data.items) ? res.data.items : [])
        setTotalCount(Number(res.data.total) || 0)
      }

      // İstatistikleri çek
      const statsRes = await axios.get(`/api/query/${COLL_KEY}/stats?${params.toString()}`).catch(() => null)
      if (statsRes && statsRes.data) {
        setStats(statsRes.data)
      }
    } catch (e) {
      console.error('Erişim engelleme verisi alınamadı:', e)
    } finally {
      inFlightRef.current = false
      if (!isPolling) setLoading(false)
    }
  }, [buildQueryParams, currentPage, pageSize])

  // İlk yükleme ve filtre değişimlerinde çağır
  useEffect(() => {
    fetchPage(false)
  }, [fetchPage])

  // 5 saniyede bir hafif ETag kontrolü
  useEffect(() => {
    const iv = setInterval(() => fetchPage(true), 5000)
    return () => clearInterval(iv)
  }, [fetchPage])

  /* Kaydet (Ekle & Güncelle) */
  const handleSave = async (values: any) => {
    try {
      const rec = {
        talep_tarihi: values.talep_tarihi ? values.talep_tarihi.format('DD.MM.YYYY') : dayjs().format('DD.MM.YYYY'),
        suc_konusu: values.suc_konusu,
        kurum: values.kurum,
        talep_url_sayisi: values.talep_url_sayisi || 0,
        kabul_sayisi: values.kabul_sayisi || 0,
        red_sayisi: values.red_sayisi || 0,
        mahkeme_karar_no: values.mahkeme_karar_no || '—',
        durum: values.durum || 'beklemede',
        onemli_olay: !!values.onemli_olay,
        olay_adi: values.olay_adi || '',
        personel: user?.full_name || 'Bilinmeyen',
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
        message.success('Yeni talep eklendi.')
      }

      setIsModalOpen(false)
      setEditingId(null)
      form.resetFields()
      fetchPage(false)
    } catch (err: any) {
      message.error('İşlem başarısız: ' + (err?.response?.data?.error || err.message))
    }
  }

  /* Sil */
  const handleDelete = async (id: string) => {
    try {
      await axios.delete(`/api/collection/${COLL_KEY}/${id}`, {
        data: { kullanici: user?.full_name || 'Bilinmeyen' }
      })
      setSelectedRowKeys(prev => prev.filter(k => k !== id))
      message.success('Kayıt silindi.')
      fetchPage(false)
    } catch (err: any) {
      message.error('Silme başarısız: ' + (err?.response?.data?.error || err.message))
    }
  }

  /* Toplu Sil */
  const handleBulkDelete = async (targetKeys: React.Key[]) => {
    if (!targetKeys || targetKeys.length === 0) return
    try {
      await axios.post(`/api/collection/${COLL_KEY}/bulk-delete`, {
        ids: targetKeys,
        kullanici: user?.full_name || 'Bilinmeyen',
      })
      setSelectedRowKeys([])
      message.success(`${targetKeys.length} adet kayıt başarıyla silindi.`)
      fetchPage(false)
    } catch (err: any) {
      message.error('Toplu silme başarısız: ' + (err?.response?.data?.error || err.message))
    }
  }

  /* Filtrelenen tüm kayıtları seç (tüm sayfalar) */
  const handleSelectAllMatching = async () => {
    try {
      const params = buildQueryParams(1, 10000)
      const res = await axios.get(`/api/query/${COLL_KEY}/ids?${params.toString()}`)
      if (Array.isArray(res.data)) {
        setSelectedRowKeys(res.data)
        message.info(`Filtreye uyan ${res.data.length} kayıt seçildi.`)
      }
    } catch {
      message.error('Kayıt kimlikleri alınamadı.')
    }
  }

  /* Durum Değiştir Hızlı Erişim */
  const handleStatusChange = async (id: string, newStatus: string) => {
    try {
      // İyimser güncelleme (optimistic update)
      setData(prev => prev.map(d => (d.id ?? d.key) === id ? { ...d, durum: newStatus } : d))
      await axios.put(`/api/collection/${COLL_KEY}/${id}`, {
        data: { durum: newStatus },
        kullanici: user?.full_name || 'Bilinmeyen',
      })
      message.success('Durum güncellendi.')
      fetchPage(true)
    } catch (err: any) {
      message.error('Durum güncellenemedi: ' + (err?.response?.data?.error || err.message))
      fetchPage(false)
    }
  }

  const columns = [
    {
      title: 'Talep Tarihi', dataIndex: 'talep_tarihi', width: 110,
      render: (v: string) => <span style={{ color: 'var(--text-secondary)', fontSize: 12 }}>{v}</span>,
    },
    {
      title: 'Suç Konusu', dataIndex: 'suc_konusu',
      render: (v: string, r: any) => (
        <div style={{ display: 'flex', flexDirection: 'column', gap: 4 }}>
          <span style={{ color: 'var(--text-primary)', fontSize: 12 }}>{v}</span>
          {r.onemli_olay && r.olay_adi && (
            <Tag color="error" style={{ width: 'fit-content' }}>🚨 {r.olay_adi}</Tag>
          )}
        </div>
      ),
    },
    {
      title: 'Kurum', dataIndex: 'kurum', width: 130,
      render: (v: string) => <Tag>{v}</Tag>,
    },
    {
      title: 'Talep URL', dataIndex: 'talep_url_sayisi', width: 90,
      render: (v: number) => <span style={{ color: '#4096ff', fontWeight: 600 }}>{v}</span>,
    },
    {
      title: 'Kabul', dataIndex: 'kabul_sayisi', width: 80,
      render: (v: number) => <span style={{ color: '#52c41a', fontWeight: 600 }}>{v}</span>,
    },
    {
      title: 'Red', dataIndex: 'red_sayisi', width: 70,
      render: (v: number) => <span style={{ color: '#f5222d', fontWeight: 600 }}>{v}</span>,
    },
    {
      title: 'Mahkeme Karar No', dataIndex: 'mahkeme_karar_no',
      render: (v: string) => (
        <span style={{ color: v === '—' ? 'var(--text-muted)' : 'var(--text-primary)', fontFamily: 'monospace', fontSize: 12 }}>{v}</span>
      ),
    },
    {
      title: 'Durum', dataIndex: 'durum', width: 150,
      render: (v: string, r: any) => (
        <Select 
          value={v} 
          onChange={(newVal) => handleStatusChange(r.id ?? r.key, newVal)}
          size="small"
          variant="borderless"
          popupMatchSelectWidth={false}
          style={{ width: '100%', minWidth: 120 }}
        >
          <Option value="kabul">
             <Tag color={durumColor['kabul']} style={{width: '100%', textAlign: 'center'}}>Kabul</Tag>
          </Option>
          <Option value="red">
             <Tag color={durumColor['red']} style={{width: '100%', textAlign: 'center'}}>Red</Tag>
          </Option>
          <Option value="beklemede">
             <Tag color={durumColor['beklemede']} style={{width: '100%', textAlign: 'center'}}>Beklemede</Tag>
          </Option>
          <Option value="kismi">
             <Tag color={durumColor['kismi']} style={{width: '100%', textAlign: 'center'}}>Kısmi Kabul</Tag>
          </Option>
        </Select>
      ),
    },
    {
      title: '', key: 'actions', width: 80,
      render: (_: any, r: any) => (
        <Space size={4}>
          <Button
            type="text"
            size="small"
            icon={<EditOutlined />}
            onClick={() => {
              setEditingId(r.id ?? r.key)
              form.setFieldsValue({
                ...r,
                talep_tarihi: r.talep_tarihi && r.talep_tarihi !== '—' ? dayjs(r.talep_tarihi, 'DD.MM.YYYY') : dayjs()
              })
              setIsModalOpen(true)
            }}
          />
          {isAdminOrChief && (
            <Popconfirm
              title="Kaydı sil"
              description="Bu kaydı silmek istediğinize emin misiniz?"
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

  const handleOpenSyncModal = async () => {
    setSyncLoading(true)
    try {
      const allItems: ErisimEngeliTakibiRecord[] = []
      let page = 1
      const chunkSize = 1000
      while (true) {
        const res = await axios.get(`/api/query/onl_erisim_engeli_takibi?page=${page}&size=${chunkSize}`)
        const items: ErisimEngeliTakibiRecord[] = Array.isArray(res.data?.items) ? res.data.items : []
        const total = Number(res.data?.total || 0)
        allItems.push(...items)
        if (allItems.length >= total || items.length < chunkSize) break
        page++
      }
      if (allItems.length === 0) {
        message.warning('Erişim Engeli Takibi tablosunda eşleştirilecek kayıt bulunamadı.')
        return
      }
      setSyncSourceRecords(allItems)
      setSyncModalOpen(true)
    } catch {
      message.error('Erişim Engeli Takibi kayıtları yüklenemedi.')
    } finally {
      setSyncLoading(false)
    }
  }

  return (
    <div className="fade-in">
      <div className="page-header">
        <div>
          <h1 className="page-header__title" style={{ color: '#fa8c16' }}>
            🔒 Erişim Engelleme Takibi
          </h1>
          <p className="page-header__subtitle">USOM / BTK Bildirimleri — {totalCount} kayıt</p>
        </div>
        <Space wrap>
          <Button
            icon={<SwapOutlined />}
            loading={syncLoading}
            style={{ borderColor: '#1668dc', color: '#4096ff' }}
            onClick={handleOpenSyncModal}
          >
            Erişim Engeli Takibi ile Eşleştir
          </Button>
          <Button type="primary" icon={<PlusOutlined />}
            style={{ background: '#fa8c16', borderColor: '#fa8c16' }}
            onClick={() => {
              setEditingId(null)
              form.resetFields()
              setIsModalOpen(true)
            }}>
            Yeni Talep
          </Button>
        </Space>
      </div>

      {/* Özet Kartlar */}
      <Row gutter={[12, 12]} style={{ marginBottom: 20 }}>
        {[
          { title: 'Toplam Talep URL', value: stats.totalTalep, color: '#1668dc' },
          { title: 'Kabul Edilen',     value: stats.totalKabul, color: '#52c41a' },
          { title: 'Reddedilen',       value: stats.totalRed,   color: '#f5222d' },
          { title: 'Başarı Oranı',     value: `${stats.successRate}%`, color: '#fa8c16' },
        ].map(s => (
          <Col xs={12} md={6} key={s.title}>
            <div
              className="stat-card"
              style={{ '--card-accent': s.color, '--card-accent-bg': `${s.color}18` } as React.CSSProperties}
            >
              <div className="stat-card__value" style={{ color: s.color, fontSize: 24 }}>{s.value}</div>
              <div className="stat-card__label">{s.title}</div>
            </div>
          </Col>
        ))}
      </Row>

      {/* Progress Bar */}
      <div style={{
        background: 'var(--bg-surface)', border: '1px solid var(--border-color)',
        borderRadius: 10, padding: '16px 20px', marginBottom: 20,
      }}>
        <div style={{ display: 'flex', justifyContent: 'space-between', marginBottom: 8 }}>
          <span style={{ color: 'var(--text-secondary)', fontSize: 13 }}>Genel Engelleme Başarı Oranı</span>
          <span style={{ color: '#fa8c16', fontWeight: 700 }}>{stats.successRate}%</span>
        </div>
        <Progress
          percent={stats.successRate}
          strokeColor={{ '0%': '#fa8c16', '100%': '#52c41a' }}
          trailColor="var(--bg-elevated)"
          showInfo={false}
        />
      </div>

      {/* Tablo */}
      <div className="data-table-wrapper">
        <div className="table-toolbar" style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: 12 }}>
          <Space wrap>
            <Input
              prefix={<SearchOutlined style={{ color: 'var(--text-muted)' }} />}
              placeholder="Suç konusu veya karar no..."
              value={search}
              onChange={e => setSearch(e.target.value)}
              style={{ width: 260 }}
              allowClear
            />
            <Select placeholder="Suç Konusu" value={sucFilter} onChange={v => { setSucFilter(v); setCurrentPage(1) }} allowClear style={{ width: 180 }}>
              {sucFilterOptions.map(v => <Option key={v} value={v}>{v}</Option>)}
            </Select>
            <Select
              placeholder="Olay Durumu"
              value={olayDurumuFilter}
              onChange={v => { setOlayDurumuFilter(v); setCurrentPage(1) }}
              allowClear
              style={{ width: 140 }}
            >
              <Option value="tumu">Tümü</Option>
              <Option value="onemli">Önemli Olaylar</Option>
              <Option value="normal">Diğer Olaylar</Option>
            </Select>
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
                      description={`Seçili ${selectedRowKeys.length} adet erişim engelleme kaydını silmek istediğinize emin misiniz?`}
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
                      onClick={handleSelectAllMatching}
                    >
                      Tümünü Seç ({totalCount})
                    </Button>
                    <Popconfirm
                      title="Listelenen Tüm Kayıtları Sil"
                      description={`Listelenen ${totalCount} adet kaydın tamamını silmek istediğinize emin misiniz?`}
                      onConfirm={async () => {
                        const params = buildQueryParams(1, 10000)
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
          rowKey={r => r.id ?? r.key}
          rowSelection={isAdminOrChief ? {
            selectedRowKeys,
            onChange: (keys) => setSelectedRowKeys(keys),
            preserveSelectedRowKeys: true,
          } : undefined}
          size="small"
          pagination={{
            current: currentPage,
            total: totalCount,
            pageSize: pageSize === 'all' ? Math.max(1, totalCount) : pageSize,
            showSizeChanger: true,
            pageSizeOptions: ['10', '15', '20', '25', '50', '100', '250', '500'],
            locale: { items_per_page: '/ sayfa' },
            onChange: (page, size) => {
              setCurrentPage(page)
              const currentNumericSize = pageSize === 'all' ? totalCount : pageSize
              if (size && size !== currentNumericSize) {
                handlePageSizeChange(size)
              }
            },
            showTotal: (t, range) => `Toplam ${t} kayıt (${range[0]}-${range[1]} arası gösteriliyor)`,
          }}
        />
      </div>

      {/* Yeni / Düzenle Modal */}
      <Modal
        title={editingId ? "Talebi Düzenle" : "Yeni Erişim Engelleme Talebi"}
        open={isModalOpen}
        onCancel={() => { setIsModalOpen(false); setEditingId(null); form.resetFields() }}
        onOk={() => form.submit()}
        okText={editingId ? "Güncelle" : "Kaydet"}
        cancelText="İptal"
        width={500}
      >
        <Form form={form} layout="vertical" onFinish={handleSave} style={{ marginTop: 16 }}>
          <Row gutter={12}>
            <Col span={12}>
              <Form.Item name="talep_tarihi" label="Talep Tarihi" initialValue={dayjs()}>
                <DatePicker format="DD.MM.YYYY" style={{ width: '100%' }} />
              </Form.Item>
            </Col>
            <Col span={12}>
              <Form.Item name="kurum" label="Kurum" rules={[{ required: true, message: 'Kurum seçin' }]}>
                <Select placeholder="Seçiniz">
                  {KURUM_LISTESI.map(k => <Option key={k} value={k}>{k}</Option>)}
                </Select>
              </Form.Item>
            </Col>
            <Col span={24}>
              <Form.Item name="suc_konusu" label="Suç Konusu" rules={[{ required: true, message: 'Suç konusu seçin' }]}>
                <Select placeholder="Seçiniz" showSearch optionFilterProp="children">
                  {crimeTypes.map(c => <Option key={c.value} value={c.value}>{c.label}</Option>)}
                </Select>
              </Form.Item>
            </Col>
            
            <Form.Item noStyle shouldUpdate={(prev, curr) => prev.suc_konusu !== curr.suc_konusu || prev.onemli_olay !== curr.onemli_olay}>
              {({ getFieldValue }) => {
                const suc = getFieldValue('suc_konusu');
                const isOlay = getFieldValue('onemli_olay');
                
                if (suc) {
                  return (
                    <>
                      <Col span={24}>
                        <Form.Item name="onemli_olay" valuePropName="checked" style={{ marginBottom: isOlay ? 12 : 24 }}>
                          <Switch checkedChildren="Önemli Olay" unCheckedChildren="Önemli Olay Değil" style={{ background: isOlay ? '#238636' : undefined }} />
                        </Form.Item>
                      </Col>
                      {isOlay && (
                        <Col span={24}>
                          <Form.Item name="olay_adi" label="Olayın Adı" rules={[{ required: true, message: 'Olayın adını giriniz' }]}>
                            <Input placeholder="Örn: Okul Olayı" />
                          </Form.Item>
                        </Col>
                      )}
                    </>
                  );
                }
                return null;
              }}
            </Form.Item>
            <Col span={8}>
              <Form.Item name="talep_url_sayisi" label="Talep URL Sayısı" rules={[{ required: true, message: 'Giriniz' }]}>
                <InputNumber min={0} style={{ width: '100%' }} />
              </Form.Item>
            </Col>
            <Col span={8}>
              <Form.Item name="kabul_sayisi" label="Kabul Edilen">
                <InputNumber min={0} style={{ width: '100%' }} />
              </Form.Item>
            </Col>
            <Col span={8}>
              <Form.Item name="red_sayisi" label="Reddedilen">
                <InputNumber min={0} style={{ width: '100%' }} />
              </Form.Item>
            </Col>
            <Col span={12}>
              <Form.Item name="mahkeme_karar_no" label="Mahkeme Karar No">
                <Input placeholder="2026/E.1234" />
              </Form.Item>
            </Col>
            <Col span={12}>
              <Form.Item name="durum" label="Durum" initialValue="beklemede">
                <Select>
                  <Option value="kabul">Kabul</Option>
                  <Option value="red">Red</Option>
                  <Option value="beklemede">Beklemede</Option>
                  <Option value="kismi">Kısmi Kabul</Option>
                </Select>
              </Form.Item>
            </Col>
          </Row>
        </Form>
      </Modal>

      <ErisimEngellemeSyncModal
        open={syncModalOpen}
        onClose={() => setSyncModalOpen(false)}
        takipRecords={syncSourceRecords}
        crimeTypes={crimeTypes}
        currentUserFullName={user?.full_name || 'Bilinmeyen'}
        onSynced={() => fetchPage(false)}
      />
    </div>
  )
}
