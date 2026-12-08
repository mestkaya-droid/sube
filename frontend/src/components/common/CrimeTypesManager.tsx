import React, { useState, useEffect, useCallback, useMemo } from 'react'
import axios from 'axios'
import { Button, Modal, Input, Table, Popconfirm, message, Tag, Tooltip, Space, Segmented } from 'antd'
import {
  SettingOutlined, DeleteOutlined, PlusOutlined, EditOutlined,
  CheckOutlined, CloseOutlined, SearchOutlined, UnorderedListOutlined, SortAscendingOutlined,
} from '@ant-design/icons'
import { useAuthStore } from '../../store'
import { useCrimeTypes } from '../../hooks/useCrimeTypes'

/** Kullanıcı admin / büro amiri mi? (hem `role` hem `roles[]` alanına bakar) */
export function canManageCrimeTypesUser(user: any): boolean {
  if (!user) return false
  const names = ['admin', 'chief', 'buro_amiri']
  return names.includes(user.role) || !!user.roles?.some((r: any) => names.includes(r.name))
}

/** Sadece admin / büro amiri için suç konusu yönetim yetkisi. */
export function useCanManageCrimeTypes(): boolean {
  const user = useAuthStore(s => s.user) as any
  return canManageCrimeTypesUser(user)
}

const ACCENT = '#8c6e4b'

/** "TCK 215 Suçu ve ..." -> { code: 'TCK 215', title: 'Suçu ve ...' } */
function splitCode(label: string): { code: string; title: string } {
  const m =
    label.match(/^((?:TCK|TMK)\s*(?:m\.)?\s*\d+(?:\/\d+)*)\s+(.*)$/i) ||
    label.match(/^(\d{3,4}(?:\/\d{3,4})*\s*(?:SKM|Sayılı Kanun)?)\s*[-–]?\s+(.*)$/i)
  return m ? { code: m[1].trim(), title: m[2].trim() } : { code: '', title: label }
}

function StatBox({ label, value, color }: { label: string; value: number | string; color: string }) {
  return (
    <div style={{
      flex: 1, minWidth: 150, padding: '12px 16px', borderRadius: 10,
      background: 'var(--bg-elevated)', border: '1px solid var(--border-color)',
      borderLeft: `3px solid ${color}`,
    }}>
      <div style={{ fontSize: 22, fontWeight: 700, color, lineHeight: 1.2 }}>{value}</div>
      <div style={{ fontSize: 12, color: 'var(--text-secondary)', marginTop: 2 }}>{label}</div>
    </div>
  )
}

type Filter = 'all' | 'used' | 'unused'

/** Suç konusu yönetimi: istatistik, arama, filtre, sıralama, ekleme, toplu ekleme, düzenleme, çıkarma. */
export function CrimeTypesPanel() {
  const { crimeTypes, add, addMany, remove, update } = useCrimeTypes()
  const [counts, setCounts] = useState<Record<string, number>>({})
  const [search, setSearch] = useState('')
  const [filter, setFilter] = useState<Filter>('all')
  const [newName, setNewName] = useState('')
  const [editing, setEditing] = useState<string | null>(null)
  const [editText, setEditText] = useState('')
  const [bulkOpen, setBulkOpen] = useState(false)
  const [bulkText, setBulkText] = useState('')

  const loadCounts = useCallback(async () => {
    try {
      const res = await axios.get('/api/onl/suc-konusu-kullanim')
      setCounts(res.data?.total || {})
    } catch { /* sayılar alınamazsa boş kalır */ }
  }, [])

  useEffect(() => {
    loadCounts()
    const iv = setInterval(loadCounts, 15000)
    return () => clearInterval(iv)
  }, [loadCounts])

  const handleAdd = async () => {
    if (!newName.trim()) return
    try {
      const ok = await add(newName)
      if (!ok) return message.warning('Bu suç konusu zaten listede.')
      setNewName('')
      message.success('Suç konusu eklendi.')
    } catch {
      message.error('Kaydedilemedi.')
    }
  }

  const handleBulkAdd = async () => {
    const lines = bulkText.split(/\r?\n/).map(s => s.trim()).filter(Boolean)
    if (!lines.length) return
    try {
      const { added, skipped } = await addMany(lines)
      message.success(`${added} suç konusu eklendi${skipped ? `, ${skipped} tanesi zaten listede olduğu için atlandı` : ''}.`)
      setBulkText('')
      setBulkOpen(false)
    } catch {
      message.error('Kaydedilemedi.')
    }
  }

  const handleUpdate = async () => {
    if (editing === null) return
    if (editText.trim() === editing) { setEditing(null); return }
    try {
      const updated = await update(editing, editText)
      if (updated === null) return message.warning('Boş olamaz veya bu suç konusu zaten listede.')
      setEditing(null)
      message.success(`Suç konusu güncellendi (${updated} eski kayıt da güncellendi).`)
      loadCounts()
    } catch {
      message.error('Kaydedilemedi.')
    }
  }

  const handleRemove = async (value: string) => {
    try {
      await remove(value)
      message.success('Listeden çıkarıldı (eski kayıtlar korunur).')
    } catch {
      message.error('Silinemedi.')
    }
  }

  const usedCount = crimeTypes.filter(c => (counts[c.value] || 0) > 0).length
  const totalRecords = crimeTypes.reduce((s, c) => s + (counts[c.value] || 0), 0)

  const q = search.trim().toLocaleLowerCase('tr')
  const rows = useMemo(() =>
    crimeTypes
      .map((c, i) => ({ ...c, no: i + 1, count: counts[c.value] || 0 }))
      .filter(c => !q || c.label.toLocaleLowerCase('tr').includes(q))
      .filter(c => filter === 'all' || (filter === 'used' ? c.count > 0 : c.count === 0)),
    [crimeTypes, counts, q, filter])

  const columns = [
    {
      title: '#', dataIndex: 'no', width: 56, align: 'center' as const,
      sorter: (a: any, b: any) => a.no - b.no,
      render: (v: number) => <span style={{ color: 'var(--text-secondary)', fontSize: 12 }}>{v}</span>,
    },
    {
      title: 'Madde', key: 'code', width: 140,
      sorter: (a: any, b: any) => splitCode(a.label).code.localeCompare(splitCode(b.label).code, 'tr', { numeric: true }),
      render: (_: any, r: any) => {
        const { code } = splitCode(r.label)
        return code
          ? <Tag style={{ margin: 0, fontWeight: 600, color: ACCENT, background: `${ACCENT}1a`, borderColor: `${ACCENT}55` }}>{code}</Tag>
          : <span style={{ color: 'var(--text-secondary)' }}>—</span>
      },
    },
    {
      title: 'Suç Konusu', key: 'title',
      sorter: (a: any, b: any) => splitCode(a.label).title.localeCompare(splitCode(b.label).title, 'tr'),
      render: (_: any, r: any) =>
        editing === r.value ? (
          <Input.TextArea
            autoFocus autoSize value={editText}
            onChange={e => setEditText(e.target.value)}
            onPressEnter={e => { e.preventDefault(); handleUpdate() }}
            onKeyDown={e => { if (e.key === 'Escape') setEditing(null) }}
            style={{ fontSize: 13 }}
          />
        ) : (
          <span style={{ color: 'var(--text-primary)', fontSize: 13, lineHeight: 1.5 }}>{splitCode(r.label).title}</span>
        ),
    },
    {
      title: 'Kayıt', dataIndex: 'count', width: 100, align: 'center' as const,
      sorter: (a: any, b: any) => a.count - b.count,
      render: (v: number) => v > 0
        ? <Tooltip title="Bu suç konusunu kullanan kayıt sayısı"><Tag color="blue" style={{ margin: 0, minWidth: 36, textAlign: 'center' }}>{v}</Tag></Tooltip>
        : <span style={{ color: 'var(--text-secondary)' }}>—</span>,
    },
    {
      title: 'İşlem', key: 'actions', width: 110, align: 'center' as const,
      render: (_: any, r: any) =>
        editing === r.value ? (
          <Space size={4}>
            <Button size="small" type="primary" icon={<CheckOutlined />} onClick={handleUpdate} style={{ background: '#52c41a', borderColor: '#52c41a' }} />
            <Button size="small" icon={<CloseOutlined />} onClick={() => setEditing(null)} />
          </Space>
        ) : (
          <Space size={4}>
            <Tooltip title="Düzenle">
              <Button size="small" icon={<EditOutlined />} onClick={() => { setEditing(r.value); setEditText(r.value) }} />
            </Tooltip>
            <Popconfirm
              title="Listeden çıkarılsın mı?"
              description={r.count > 0
                ? `Bu suç konusunu ${r.count} kayıt kullanıyor. Kayıtlar etkilenmez, yalnızca seçim listesinden kalkar.`
                : 'Bu suç konusu hiçbir kayıtta kullanılmıyor.'}
              okText="Evet, çıkar" cancelText="Vazgeç" okButtonProps={{ danger: true }}
              onConfirm={() => handleRemove(r.value)}
            >
              <Tooltip title="Listeden çıkar"><Button size="small" danger icon={<DeleteOutlined />} /></Tooltip>
            </Popconfirm>
          </Space>
        ),
    },
  ]

  return (
    <div>
      {/* Özet */}
      <div style={{ display: 'flex', gap: 12, flexWrap: 'wrap', marginBottom: 16 }}>
        <StatBox label="Toplam suç konusu" value={crimeTypes.length} color={ACCENT} />
        <StatBox label="Kayıtlarda kullanılan" value={usedCount} color="#1668dc" />
        <StatBox label="Kullanılmayan" value={crimeTypes.length - usedCount} color="#8c8c8c" />
        <StatBox label="Toplam kayıt (suç konulu)" value={totalRecords} color="#52c41a" />
      </div>

      {/* Yeni ekleme */}
      <div style={{
        display: 'flex', gap: 8, padding: 12, marginBottom: 16, borderRadius: 10, flexWrap: 'wrap',
        background: 'var(--bg-elevated)', border: '1px dashed var(--border-color)',
      }}>
        <Input
          size="large"
          style={{ flex: 1, minWidth: 260 }}
          placeholder="Yeni suç konusu yazın (örn: TCK 106 Tehdit) ve Enter'a basın"
          value={newName}
          onChange={e => setNewName(e.target.value)}
          onPressEnter={handleAdd}
          allowClear
        />
        <Button
          size="large" type="primary" icon={<PlusOutlined />} onClick={handleAdd} disabled={!newName.trim()}
          style={{ background: ACCENT, borderColor: ACCENT }}
        >
          Ekle
        </Button>
        <Button size="large" icon={<UnorderedListOutlined />} onClick={() => setBulkOpen(true)}>
          Toplu Ekle
        </Button>
      </div>

      {/* Arama + filtre */}
      <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: 12, marginBottom: 12, flexWrap: 'wrap' }}>
        <Input
          prefix={<SearchOutlined style={{ color: 'var(--text-secondary)' }} />}
          placeholder="Suç konusu veya madde ara..."
          allowClear
          value={search}
          onChange={e => setSearch(e.target.value)}
          style={{ maxWidth: 380 }}
        />
        <Space size={12} wrap>
          <Segmented
            value={filter}
            onChange={v => setFilter(v as Filter)}
            options={[
              { label: `Tümü (${crimeTypes.length})`, value: 'all' },
              { label: `Kullanılan (${usedCount})`, value: 'used' },
              { label: `Kullanılmayan (${crimeTypes.length - usedCount})`, value: 'unused' },
            ]}
          />
          <span style={{ color: 'var(--text-secondary)', fontSize: 12 }}>
            <SortAscendingOutlined /> Sıralamak için sütun başlığına tıklayın
          </span>
        </Space>
      </div>

      <Table
        size="middle"
        rowKey="value"
        columns={columns}
        dataSource={rows}
        pagination={{
          defaultPageSize: 25, showSizeChanger: true, pageSizeOptions: ['10', '25', '50', '100'],
          locale: { items_per_page: '/ sayfa' },
          showTotal: (t, range) => `Toplam ${t} suç konusu (${range[0]}-${range[1]} arası gösteriliyor)`,
        }}
        locale={{ emptyText: 'Kayıt bulunamadı' }}
      />

      <Modal
        title="Toplu Suç Konusu Ekle"
        open={bulkOpen}
        onCancel={() => setBulkOpen(false)}
        onOk={handleBulkAdd}
        okText="Ekle"
        cancelText="Vazgeç"
        okButtonProps={{ disabled: !bulkText.trim() }}
        width={640}
        destroyOnClose
      >
        <p style={{ color: 'var(--text-secondary)', fontSize: 12, marginBottom: 8 }}>
          Her satıra bir suç konusu yazın veya yapıştırın. Listede zaten olanlar atlanır.
        </p>
        <Input.TextArea
          rows={10}
          value={bulkText}
          onChange={e => setBulkText(e.target.value)}
          placeholder={'TCK 106 Tehdit\nTCK 125 Hakaret\nTCK 135 Kişisel Verilerin Kaydedilmesi'}
        />
        <div style={{ marginTop: 8, fontSize: 12, color: 'var(--text-secondary)' }}>
          {bulkText.split(/\r?\n/).filter(s => s.trim()).length} satır
        </div>
      </Modal>
    </div>
  )
}

/** Sadece admin / büro amiri için suç konusu yönetim butonu + modalı (şu an menü sayfası kullanılıyor). */
export default function CrimeTypesManager({ size = 'middle' }: { size?: 'small' | 'middle' }) {
  const canManage = useCanManageCrimeTypes()
  const [open, setOpen] = useState(false)

  if (!canManage) return null

  return (
    <>
      <Button size={size} icon={<SettingOutlined />} onClick={() => setOpen(true)}>
        Suç Konuları
      </Button>
      <Modal title="Suç Konularını Yönet" open={open} onCancel={() => setOpen(false)} footer={null} width={1000} destroyOnClose>
        <CrimeTypesPanel />
      </Modal>
    </>
  )
}
