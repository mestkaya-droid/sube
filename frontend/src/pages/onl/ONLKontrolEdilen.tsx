import React, { useState, useMemo, useEffect } from 'react'
import axios from 'axios'
import { Card, Table, Button, Space, Input, Select, DatePicker, Radio, Modal, Form, message, Tag, Tooltip, Popconfirm } from 'antd'
import { PlusOutlined, SearchOutlined, DownloadOutlined, TeamOutlined, DeleteOutlined } from '@ant-design/icons'
import dayjs from 'dayjs'
import isBetween from 'dayjs/plugin/isBetween'
import isSameOrAfter from 'dayjs/plugin/isSameOrAfter'
import isSameOrBefore from 'dayjs/plugin/isSameOrBefore'
import customParseFormat from 'dayjs/plugin/customParseFormat'
import { useAuthStore } from '../../store'
import * as XLSX from 'xlsx'
import { getCachedData, setCachedData, fetchCollectionData } from '../../utils/dataCache'

dayjs.extend(isBetween)
dayjs.extend(isSameOrAfter)
dayjs.extend(isSameOrBefore)
dayjs.extend(customParseFormat)

const { RangePicker } = DatePicker
const { Option } = Select

export default function ONLKontrolEdilen() {
  const user = useAuthStore((s) => s.user)
  const isAdminOrChief = user?.roles?.some((r: any) => ['admin', 'chief', 'buro_amiri'].includes(r.name)) || false
  const [data, setData] = useState<any[]>(() => getCachedData('onl_kontrol_listesi', []))
  const [period, setPeriod] = useState('aylik')
  const [customRange, setCustomRange] = useState<any>([null, null])
  const [search, setSearch] = useState('')

  // Modal states
  const [isModalOpen, setIsModalOpen] = useState(false)
  const [form] = Form.useForm()

  useEffect(() => {
    const fetchData = () => {
      fetchCollectionData<any[]>('onl_kontrol_listesi').then(res => {
        if (Array.isArray(res.data) && res.changed) {
          setData(res.data)
        }
      }).catch(() => {})
    }
    fetchData()
    const interval = setInterval(fetchData, 5000)
    return () => clearInterval(interval)
  }, [])

  const handleSaveData = (newData: any[]) => {
    setData(newData)
    setCachedData('onl_kontrol_listesi', newData)
    axios.post('/api/data/onl_kontrol_listesi', newData).catch(err => console.error('Kaydedilemedi:', err))
  }

  const handleAdd = (values: any) => {
    const newRecord = {
      id: Math.random().toString(36).substr(2, 9),
      tarih: values.tarih ? values.tarih.format('DD.MM.YYYY') : dayjs().format('DD.MM.YYYY'),
      hesap_sayisi: values.hesap_sayisi || 0,
      tespit_durumu: values.tespit_durumu,
      sahis_sayisi: values.tespit_durumu === 'Tespitli' ? (values.sahis_sayisi || 0) : 0,
      personel: user?.full_name || 'Bilinmiyor',
      notlar: values.notlar || '',
    }
    handleSaveData([newRecord, ...data])
    message.success('Kontrol edilen hesap kaydedildi.')
    setIsModalOpen(false)
    form.resetFields()
  }

  const handleDelete = async (id: string) => {
    const deletedRecord = data.find((d) => d.id === id);
    handleSaveData(data.filter((d) => d.id !== id))
    message.success('Kayıt silindi.')

    if (deletedRecord) {
      try {
        await axios.post('/api/logs/append', {
          id: String(Math.random()),
          tarih: dayjs().format('DD.MM.YYYY HH:mm:ss'),
          kullanici: user?.full_name || 'Bilinmeyen',
          modul: 'Kontrol Edilen Hesap',
          islem: 'Silme',
          detay: `Sosyal Medya: ${deletedRecord.sosyal_medya || '-'}, Sayı: ${deletedRecord.sayi || '-'}, Personel: ${deletedRecord.personel || '-'}`
        }).catch(() => {});
      } catch (e) {}
    }
  }

  const filteredData = useMemo(() => {
    let result = data

    // Text Search
    if (search) {
      const lower = search.toLowerCase()
      result = result.filter(d => 
        (d.notlar && d.notlar.toLowerCase().includes(lower)) ||
        (d.personel && d.personel.toLowerCase().includes(lower))
      )
    }

    // Date Period Filter
    if (period !== 'tumu') {
      const now = dayjs()
      result = result.filter(d => {
        const itemDate = dayjs(d.tarih, 'DD.MM.YYYY')
        if (!itemDate.isValid()) return false

        if (period === 'gunluk') return itemDate.isSame(now, 'day')
        if (period === 'haftalik') return itemDate.isSameOrAfter(now.startOf('week')) && itemDate.isSameOrBefore(now.endOf('week'))
        if (period === 'aylik') return itemDate.isSame(now, 'month')
        if (period === 'yillik') return itemDate.isSame(now, 'year')
        if (period === 'ozel') {
          if (!customRange || !customRange[0] || !customRange[1]) return true
          return itemDate.isSameOrAfter(customRange[0].startOf('day')) && itemDate.isSameOrBefore(customRange[1].endOf('day'))
        }
        return true
      })
    }

    return result
  }, [data, period, customRange, search])

  // Toplam kontrol edilen hesap sayısını hesapla
  const totalHesap = useMemo(() => filteredData.reduce((acc, curr) => acc + (Number(curr.hesap_sayisi) || 0), 0), [filteredData])

  const exportExcel = () => {
    const wb = XLSX.utils.book_new()
    const formatted = filteredData.map(d => ({
      'Tarih': d.tarih,
      'Hesap Sayısı': d.hesap_sayisi,
      'Tespit Durumu': d.tespit_durumu,
      'Şahıs Sayısı': d.sahis_sayisi,
      'Personel': d.personel,
      'Notlar': d.notlar,
    }))
    const ws = XLSX.utils.json_to_sheet(formatted)
    XLSX.utils.book_append_sheet(wb, ws, "Kontrol_Edilen_Hesaplar")
    XLSX.writeFile(wb, `Kontrol_Edilen_Hesaplar_${dayjs().format('DD_MM_YYYY')}.xlsx`)
  }

  const columns = [
    { title: 'Tarih', dataIndex: 'tarih', width: 120, render: (v: string) => <span style={{ color: 'var(--text-secondary)' }}>{v}</span> },
    { title: 'Hesap Sayısı', dataIndex: 'hesap_sayisi', width: 130, render: (v: number) => <Tag color="blue" style={{ fontSize: 13, fontWeight: 600 }}>{v}</Tag> },
    { title: 'Tespit Durumu', dataIndex: 'tespit_durumu', width: 150, render: (v: string) => <Tag color={v === 'Tespitli' ? 'red' : 'green'}>{v}</Tag> },
    { title: 'Şahıs Sayısı', dataIndex: 'sahis_sayisi', width: 130, render: (v: number) => v > 0 ? <span style={{ color: '#ff4d4f', fontWeight: 600 }}>{v} Kişi</span> : '-' },
    { title: 'Personel', dataIndex: 'personel', width: 180, render: (v: string) => <span style={{ color: 'var(--text-secondary)' }}>{v}</span> },
    { title: 'Notlar', dataIndex: 'notlar' },
    {
      title: '',
      key: 'actions',
      width: 80,
      render: (_: any, r: any) =>
        isAdminOrChief ? (
          <Popconfirm
            title="Kaydı sil"
            description="Bu kaydı silmek istediğinize emin misiniz?"
            onConfirm={() => handleDelete(r.id)}
            okText="Evet, Sil"
            cancelText="İptal"
            okButtonProps={{ danger: true }}
          >
            <Tooltip title="Sil">
              <Button type="text" size="small" danger icon={<DeleteOutlined />} />
            </Tooltip>
          </Popconfirm>
        ) : null
    }
  ]

  return (
    <div className="fade-in">
      <div className="page-header" style={{ marginBottom: 20 }}>
        <div>
          <h1 className="page-header__title" style={{ color: '#52c41a' }}>
            <TeamOutlined />
            Kontrol Edilen Hesaplar
          </h1>
          <p className="page-header__subtitle">Siber devriye sırasında incelenen hesapların takibi</p>
        </div>
        <div style={{ display: 'flex', gap: 12, alignItems: 'center', flexWrap: 'wrap' }}>
          <Radio.Group value={period} onChange={e => setPeriod(e.target.value)} buttonStyle="solid">
            <Radio.Button value="gunluk">Günlük</Radio.Button>
            <Radio.Button value="haftalik">Haftalık</Radio.Button>
            <Radio.Button value="aylik">Aylık</Radio.Button>
            <Radio.Button value="yillik">Yıllık</Radio.Button>
            <Radio.Button value="tumu">Tümü</Radio.Button>
            <Radio.Button value="ozel">Tarih Seç</Radio.Button>
          </Radio.Group>
          
          {period === 'ozel' && (
            <RangePicker 
              format="DD.MM.YYYY" 
              value={customRange} 
              onChange={(dates) => setCustomRange(dates)} 
              style={{ background: 'var(--bg-surface)', color: 'var(--text-primary)', borderColor: 'var(--border-color)' }}
            />
          )}

          <Button type="primary" onClick={exportExcel} icon={<DownloadOutlined />} style={{ background: '#238636', borderColor: '#238636' }}>
            Excel'e Aktar
          </Button>
          <Button type="primary" onClick={() => setIsModalOpen(true)} icon={<PlusOutlined />} style={{ background: '#52c41a', borderColor: '#52c41a' }}>
            Yeni Kayıt
          </Button>
        </div>
      </div>

      <Card styles={{ body: { padding: 0 } }}>
        <div className="table-toolbar">
          <Space>
            <Input
              prefix={<SearchOutlined style={{ color: 'var(--text-muted)' }} />}
              placeholder="Personel veya notlarda ara..."
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              style={{ width: 300 }}
              allowClear
            />
          </Space>
          <span style={{ color: 'var(--text-secondary)', fontSize: 13 }}>Toplam <strong style={{ color: '#52c41a' }}>{totalHesap}</strong> hesap kontrol edildi ({filteredData.length} rapor)</span>
        </div>

        <Table
          dataSource={filteredData}
          columns={columns}
          rowKey="id"
          pagination={{ pageSize: 15 }}
          size="middle"
        />
      </Card>

      <Modal
        title="Yeni Hesap Kontrol Kaydı"
        open={isModalOpen}
        onCancel={() => { setIsModalOpen(false); form.resetFields(); }}
        onOk={() => form.submit()}
        okText="Kaydet"
        cancelText="İptal"
      >
        <Form form={form} layout="vertical" onFinish={handleAdd} style={{ marginTop: 20 }}>
          <Form.Item name="tarih" label="Tarih" initialValue={dayjs()}>
            <DatePicker format="DD.MM.YYYY" style={{ width: '100%' }} />
          </Form.Item>
          
          <Form.Item name="hesap_sayisi" label="Kontrol Edilen Hesap Sayısı" rules={[{ required: true, message: 'Hesap sayısını girin' }]}>
            <Input type="number" min={1} placeholder="Örn: 50" />
          </Form.Item>

          <Form.Item name="tespit_durumu" label="Tespit Durumu" rules={[{ required: true, message: 'Tespit durumu seçin' }]}>
            <Select placeholder="Seçiniz">
              <Option value="Tespitsiz">Tespitsiz (Suç unsuruna rastlanmadı)</Option>
              <Option value="Tespitli">Tespitli (Suç unsuru bulundu)</Option>
            </Select>
          </Form.Item>

          <Form.Item
            noStyle
            shouldUpdate={(prev, curr) => prev.tespit_durumu !== curr.tespit_durumu}
          >
            {({ getFieldValue }) =>
              getFieldValue('tespit_durumu') === 'Tespitli' ? (
                <Form.Item name="sahis_sayisi" label="Tespit Edilen Şahıs Sayısı" rules={[{ required: true, message: 'Şahıs sayısını girin' }]}>
                  <Input type="number" min={1} placeholder="Örn: 2" />
                </Form.Item>
              ) : null
            }
          </Form.Item>

          <Form.Item name="notlar" label="Notlar (İsteğe bağlı)">
            <Input.TextArea rows={3} placeholder="Genel devriye notları..." />
          </Form.Item>
        </Form>
      </Modal>
    </div>
  )
}
