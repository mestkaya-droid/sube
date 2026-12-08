import React, { useState, useEffect } from 'react'
import axios from 'axios'
import {
  Tabs, Table, Button, Input, Select, Tag, Space, Avatar, Badge,
  Modal, Form, Switch, Tooltip, Popconfirm, Row, Col, Card, Statistic,
  Divider, message, Spin, Upload,
} from 'antd'
import {
  SettingOutlined, UserOutlined, TeamOutlined, BankOutlined,
  PlusOutlined, EditOutlined, DeleteOutlined, SearchOutlined,
  KeyOutlined, CheckCircleOutlined, StopOutlined, ReloadOutlined,
  SafetyCertificateOutlined, DatabaseOutlined, ClockCircleOutlined,
  HddOutlined, CloudDownloadOutlined, CloudUploadOutlined,
  CodeOutlined, ExclamationCircleOutlined,
} from '@ant-design/icons'
import { BUREAUS } from '../../constants'
import { ONL_JUDICIAL_UNITS } from '../../constants'
import { useUsersStore } from '../../store'
import { CrimeTypesPanel } from '../../components/common/CrimeTypesManager'

const { Option } = Select
const { TextArea } = Input

/* ─── Mock Data ─────────────────────────────────────────── */


const roles = [
  { key: 'admin', label: 'Sistem Yöneticisi', color: 'red', desc: 'Tüm sisteme tam erişim', permissions: ['Tüm modüller', 'Kullanıcı yönetimi', 'Sistem ayarları', 'Raporlar'] },
  { key: 'chief', label: 'Büro Amiri', color: 'orange', desc: 'Büro içi tüm işlemler ve raporlama', permissions: ['Büro kayıtları', 'Personel görünümü', 'Raporlama', 'Evrak onaylama'] },
  { key: 'officer', label: 'Personel', color: 'blue', desc: 'Standart kayıt ve görüntüleme', permissions: ['Kayıt oluşturma', 'Kayıt düzenleme', 'Evrak yükleme'] },
  { key: 'viewer', label: 'Görüntüleyici', color: 'default', desc: 'Sadece okuma yetkisi', permissions: ['Kayıt görüntüleme'] },
]

const bureauStats = Object.entries(BUREAUS).map(([k, v]) => ({
  key: k,
  short: v.short,
  name: v.name,
  color: v.color,
  user_count: Math.floor(Math.random() * 8) + 2,
  active_cases: Math.floor(Math.random() * 40) + 5,
  this_month: Math.floor(Math.random() * 20) + 3,
}))

const roleColors: Record<string, string> = { admin: 'red', chief: 'orange', officer: 'blue', viewer: 'default' }
const roleLabels: Record<string, string> = { admin: 'Sistem Yöneticisi', chief: 'Büro Amiri', officer: 'Personel', viewer: 'Görüntüleyici' }

/* ─── User Form Modal ────────────────────────────────────── */
function UserFormModal({ open, onClose, editUser, onSave, users = [] }: { open: boolean; onClose: () => void; editUser?: any; onSave: (values: any) => void; users?: any[] }) {
  const [form] = Form.useForm()
  const selectedRole = Form.useWatch('role', form)
  const selectedBureau = Form.useWatch('bureau', form)

  useEffect(() => {
    if (open) {
      if (editUser) {
        form.setFieldsValue({
          ...editUser,
          active: editUser.active ?? true,
          role: editUser.role || 'officer',
          bureau: editUser.bureau || (editUser.role === 'admin' ? '' : 'ONL'),
          allowed_bureaus: Array.isArray(editUser.allowed_bureaus) ? editUser.allowed_bureaus : [],
        })
      } else {
        form.resetFields()
        form.setFieldsValue({
          active: true,
          role: 'officer',
          bureau: 'ONL',
          allowed_bureaus: [],
        })
      }
    }
  }, [open, editUser, form])

  const handleOk = () => {
    form.validateFields().then(values => {
      const isDuplicate = users.some(u => 
        (u.sicil_no === values.sicil_no || u.username === values.username || u.email === values.email) && 
        u.id !== editUser?.id
      );

      if (isDuplicate) {
        message.error("Bu Sicil No, Kullanıcı Adı veya E-posta adresi ile kayıtlı başka bir kullanıcı bulunmaktadır.");
        return;
      }

      const cleanedAllowed = Array.isArray(values.allowed_bureaus)
        ? values.allowed_bureaus.filter((b: string) => b && b !== values.bureau)
        : []

      onSave({
        ...values,
        allowed_bureaus: values.role === 'admin' ? [] : cleanedAllowed,
      })
      message.success(editUser ? 'Kullanıcı güncellendi' : 'Kullanıcı oluşturuldu')
      form.resetFields()
      onClose()
    })
  }

  const allBureauKeys = Object.keys(BUREAUS)
  const otherBureauKeys = allBureauKeys.filter(k => k !== selectedBureau)

  return (
    <Modal
      title={
        <span style={{ color: 'var(--text-primary)', fontSize: 15, fontWeight: 700 }}>
          {editUser ? '✏️ Kullanıcı ve Büro Yetkisi Düzenle' : '➕ Yeni Kullanıcı Oluştur'}
        </span>
      }
      open={open}
      onOk={handleOk}
      onCancel={() => { form.resetFields(); onClose() }}
      okText={editUser ? 'Güncelle' : 'Oluştur'}
      cancelText="İptal"
      width={620}
      styles={{
        body: { background: 'var(--bg-surface)', border: '1px solid var(--border-color)' },
        header: { background: 'var(--bg-surface)', borderBottom: '1px solid var(--border-subtle)' },
        footer: { background: 'var(--bg-surface)', borderTop: '1px solid var(--border-subtle)' },
      }}
    >
      <Form
        form={form}
        layout="vertical"
        initialValues={editUser || { active: true, role: 'officer', bureau: 'ONL', allowed_bureaus: [] }}
        style={{ marginTop: 16 }}
      >
        <Row gutter={16}>
          <Col span={12}>
            <Form.Item label="Ad Soyad" name="full_name" rules={[{ required: true }]}>
              <Input placeholder="Ad Soyad" />
            </Form.Item>
          </Col>
          <Col span={12}>
            <Form.Item label="Sicil No" name="sicil_no" rules={[{ required: true }]}>
              <Input placeholder="100001" />
            </Form.Item>
          </Col>
          <Col span={12}>
            <Form.Item label="Kullanıcı Adı" name="username" rules={[{ required: true }]}>
              <Input placeholder="ad.soyad" />
            </Form.Item>
          </Col>
          <Col span={12}>
            <Form.Item label="E-posta" name="email" rules={[{ required: true, type: 'email' }]}>
              <Input placeholder="k@sys.gov.tr" />
            </Form.Item>
          </Col>
          {!editUser && (
            <>
              <Col span={12}>
                <Form.Item label="Şifre" name="password" rules={[{ required: true, min: 3 }]}>
                  <Input.Password placeholder="Şifre" />
                </Form.Item>
              </Col>
              <Col span={12}>
                <Form.Item label="Şifre Tekrar" name="password_confirm" rules={[{ required: true }]}>
                  <Input.Password placeholder="Şifre tekrar" />
                </Form.Item>
              </Col>
            </>
          )}
          <Col span={12}>
            <Form.Item label="Rol" name="role" rules={[{ required: true }]}>
              <Select>
                {roles.map(r => (
                  <Option key={r.key} value={r.key}>
                    <Tag color={r.color} style={{ marginRight: 4 }}>{r.label}</Tag>
                  </Option>
                ))}
              </Select>
            </Form.Item>
          </Col>
          <Col span={12}>
            <Form.Item
              label="Ana Görev Bürosu"
              name="bureau"
              rules={[{ required: selectedRole !== 'admin', message: 'Lütfen büro seçin' }]}
            >
              <Select
                allowClear={selectedRole === 'admin'}
                placeholder="Büro seçin"
                showSearch
                optionFilterProp="label"
                listHeight={420}
              >
                {Object.entries(BUREAUS).map(([k, v]) => (
                  <Option key={k} value={k} label={`${v.short} ${v.name}`}>
                    <span style={{ color: v.color, fontWeight: 600 }}>{v.short}</span>
                    {' — '}{v.name}
                  </Option>
                ))}
              </Select>
            </Form.Item>
          </Col>

          <Col span={24}>
            {selectedRole === 'admin' ? (
              <div style={{
                padding: '10px 14px',
                marginBottom: 16,
                background: 'rgba(248, 81, 73, 0.08)',
                border: '1px solid rgba(248, 81, 73, 0.25)',
                borderRadius: 8,
                color: '#ff7b72',
                fontSize: 12,
              }}>
                🛡️ <strong>Sistem Yöneticisi (Admin)</strong> rolündeki kullanıcılar tüm büroları (ONL, S3 ve diğer tüm bürolar) ve yönetim ekranlarını otomatik olarak görür.
              </div>
            ) : (
              <div style={{
                padding: '12px 14px',
                marginBottom: 16,
                background: 'var(--bg-base)',
                border: '1px solid var(--border-color)',
                borderRadius: 8,
              }}>
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 8, flexWrap: 'wrap', gap: 6 }}>
                  <span style={{ color: 'var(--text-primary)', fontSize: 12.5, fontWeight: 600 }}>
                    🔓 Ek Görüntülenebilir Bürolar (Diğer Büro Erişim Yetkisi)
                  </span>
                  <Space size={6}>
                    <Button
                      size="small"
                      type="link"
                      style={{ padding: 0, height: 'auto', fontSize: 11.5 }}
                      onClick={() => form.setFieldsValue({ allowed_bureaus: otherBureauKeys })}
                    >
                      Tüm Bürolara Yetki Ver
                    </Button>
                    <span style={{ color: 'var(--text-muted)' }}>·</span>
                    <Button
                      size="small"
                      type="link"
                      style={{ padding: 0, height: 'auto', fontSize: 11.5, color: 'var(--text-secondary)' }}
                      onClick={() => form.setFieldsValue({ allowed_bureaus: [] })}
                    >
                      Sadece Kendi Bürosu
                    </Button>
                  </Space>
                </div>
                <Form.Item name="allowed_bureaus" style={{ marginBottom: 6 }}>
                  <Select
                    mode="multiple"
                    allowClear
                    showSearch
                    optionFilterProp="label"
                    listHeight={420}
                    placeholder="Sadece kendi bürosunu görsün (Ek büro seçmek için tıklayın...)"
                    style={{ width: '100%' }}
                  >
                    {otherBureauKeys.map(k => {
                      const v = BUREAUS[k as keyof typeof BUREAUS]
                      return (
                        <Option key={k} value={k} label={`${v.short} ${v.name}`}>
                          <span style={{ color: v.color, fontWeight: 700 }}>{v.short}</span>
                          {' — '}{v.name}
                        </Option>
                      )
                    })}
                  </Select>
                </Form.Item>
                <div style={{ color: 'var(--text-secondary)', fontSize: 11 }}>
                  Kullanıcı (Büro Amiri veya Personel) varsayılan olarak sadece kendi bürosunu ({selectedBureau || '—'}) görür. Başka büroları da (Örn: ONL veya S3) görmesini istiyorsanız yukarıdan seçebilirsiniz.
                </div>
              </div>
            )}
          </Col>

          <Col span={24}>
            <Form.Item label="Hesap Durumu" name="active" valuePropName="checked" style={{ marginBottom: 0 }}>
              <Switch checkedChildren="Aktif" unCheckedChildren="Pasif" />
            </Form.Item>
          </Col>
        </Row>
      </Form>
    </Modal>
  )
}

/* ─── Users Tab ──────────────────────────────────────────── */
function UsersTab({ users, setUsers }: { users: any[], setUsers: (users: any[]) => void }) {
  const [search, setSearch] = useState('')
  const [bureauFilter, setBureauFilter] = useState<string | undefined>()
  const [roleFilter, setRoleFilter] = useState<string | undefined>()
  const [modalOpen, setModalOpen] = useState(false)
  const [editUser, setEditUser] = useState<any>(null)
  const [resetUser, setResetUser] = useState<any>(null)
  const [resetForm] = Form.useForm()
  const [adminDeleteTarget, setAdminDeleteTarget] = useState<any>(null)
  const [adminDeletePassword, setAdminDeletePassword] = useState('')
  const [adminDeleteError, setAdminDeleteError] = useState('')

  const filtered = users.filter(u => {
    if (search && !u.full_name.toLowerCase().includes(search.toLowerCase()) && !u.username.includes(search) && !u.sicil_no.includes(search)) return false
    if (bureauFilter && u.bureau !== bureauFilter) return false
    if (roleFilter && u.role !== roleFilter) return false
    return true
  })

  const columns = [
    {
      title: 'Personel',
      key: 'personel',
      render: (_: any, r: any) => (
        <div style={{ display: 'flex', alignItems: 'center', gap: 10 }}>
          <Avatar
            size={36}
            style={{
              background: r.active ? '#1668dc' : '#434343',
              fontSize: 14, fontWeight: 700, flexShrink: 0,
            }}
          >
            {r.full_name.charAt(0)}
          </Avatar>
          <div>
            <div style={{ color: 'var(--text-primary)', fontSize: 13, fontWeight: 600 }}>{r.full_name}</div>
            <div style={{ color: 'var(--text-secondary)', fontSize: 11 }}>@{r.username} · Sicil: {r.sicil_no}</div>
          </div>
        </div>
      ),
    },
    {
      title: 'E-posta',
      dataIndex: 'email',
      render: (v: string) => <span style={{ color: 'var(--text-secondary)', fontSize: 12 }}>{v}</span>,
    },
    {
      title: 'Büro & Erişim Yetkisi',
      dataIndex: 'bureau',
      width: 220,
      render: (v: string, r: any) => {
        if (r.role === 'admin') {
          return (
            <Tooltip title="Sistem Yöneticisi tüm büroları görebilir">
              <Tag color="red" style={{ fontWeight: 700, fontSize: 11, margin: 0 }}>
                Tüm Bürolar (Admin)
              </Tag>
            </Tooltip>
          )
        }
        const b = BUREAUS[v as keyof typeof BUREAUS]
        const extra = Array.isArray(r.allowed_bureaus)
          ? r.allowed_bureaus.filter((k: string) => k && k !== v)
          : []
        return (
          <div
            onClick={() => { setEditUser(r); setModalOpen(true) }}
            style={{ display: 'flex', flexWrap: 'wrap', gap: 4, alignItems: 'center', cursor: 'pointer' }}
            title="Büro ve ek büro erişim yetkilerini düzenlemek için tıklayın"
          >
            {b ? (
              <Tag style={{ background: `${b.color}18`, color: b.color, borderColor: `${b.color}40`, fontWeight: 700, fontSize: 11, margin: 0 }}>
                {b.short}
              </Tag>
            ) : (
              <span>—</span>
            )}
            {extra.map((ekKey: string) => {
              const eb = BUREAUS[ekKey as keyof typeof BUREAUS]
              return eb ? (
                <Tooltip key={ekKey} title={`Ek Görüntüleme Yetkisi: ${eb.name}`}>
                  <Tag style={{ background: `${eb.color}12`, color: eb.color, borderColor: `${eb.color}35`, fontSize: 10.5, margin: 0, borderStyle: 'dashed' }}>
                    + {eb.short}
                  </Tag>
                </Tooltip>
              ) : null
            })}
          </div>
        )
      },
    },
    {
      title: 'Rol',
      dataIndex: 'role',
      width: 140,
      render: (v: string) => <Tag color={roleColors[v]} style={{ fontSize: 11 }}>{roleLabels[v]}</Tag>,
    },
    {
      title: 'Durum',
      dataIndex: 'active',
      width: 90,
      render: (v: boolean) => v
        ? <Badge status="success" text={<span style={{ color: '#52c41a', fontSize: 12 }}>Aktif</span>} />
        : <Badge status="default" text={<span style={{ color: 'var(--text-secondary)', fontSize: 12 }}>Pasif</span>} />,
    },
    {
      title: 'Son Giriş',
      dataIndex: 'last_login',
      width: 130,
      render: (v: string) => <span style={{ color: 'var(--text-secondary)', fontSize: 11 }}>{v}</span>,
    },
    {
      title: '',
      key: 'actions',
      width: 120,
      render: (_: any, r: any) => (
        <Space size={4}>
          <Tooltip title="Düzenle">
            <Button type="text" size="small" icon={<EditOutlined />}
              onClick={() => { setEditUser(r); setModalOpen(true) }} />
          </Tooltip>
          <Tooltip title="Şifre Sıfırla">
            <Button type="text" size="small" icon={<KeyOutlined />}
              onClick={() => { setResetUser(r); resetForm.resetFields(); }} />
          </Tooltip>
          <Tooltip title={r.active ? 'Pasife Al' : 'Aktif Et'}>
            <Button
              type="text" size="small"
              icon={r.active ? <StopOutlined style={{ color: '#fa8c16' }} /> : <CheckCircleOutlined style={{ color: '#52c41a' }} />}
              onClick={() => {
                setUsers(users.map(u => u.id === r.id ? { ...u, active: !u.active } : u))
                message.success(r.active ? `${r.full_name} pasife alındı` : `${r.full_name} aktif edildi`)
              }}
            />
          </Tooltip>
          <Tooltip title="Sil">
            {r.role === 'admin' ? (
              <Button
                type="text" size="small" danger icon={<DeleteOutlined />}
                onClick={() => {
                  setAdminDeleteTarget(r)
                  setAdminDeletePassword('')
                  setAdminDeleteError('')
                }}
              />
            ) : (
              <Popconfirm
                title="Bu kullanıcıyı silmek istediğinizden emin misiniz?"
                okText="Evet" cancelText="Hayır"
                onConfirm={() => {
                  setUsers(users.filter(u => u.id !== r.id))
                  message.success('Kullanıcı silindi')
                }}
              >
                <Button type="text" size="small" danger icon={<DeleteOutlined />} />
              </Popconfirm>
            )}
          </Tooltip>
        </Space>
      ),
    },
  ]

  const handleAdminDeleteConfirm = () => {
    const adminUser = users.find(u => u.role === 'admin' && u.password === adminDeletePassword)
    if (!adminUser) {
      setAdminDeleteError('Şifre hatalı. Lütfen geçerli bir yönetici şifresi girin.')
      return
    }
    setUsers(users.filter(u => u.id !== adminDeleteTarget.id))
    message.success(`${adminDeleteTarget.full_name} silindi`)
    setAdminDeleteTarget(null)
    setAdminDeletePassword('')
    setAdminDeleteError('')
  }

  return (
    <>
      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 16 }}>
        <Space wrap>
          <Input
            prefix={<SearchOutlined style={{ color: 'var(--text-muted)' }} />}
            placeholder="İsim, kullanıcı adı veya sicil..."
            value={search} onChange={e => setSearch(e.target.value)}
            style={{ width: 260 }} allowClear
          />
          <Select placeholder="Büro" value={bureauFilter} onChange={setBureauFilter} allowClear style={{ width: 130 }}>
            {Object.entries(BUREAUS).map(([k, v]) => <Option key={k} value={k}>{v.short}</Option>)}
          </Select>
          <Select placeholder="Rol" value={roleFilter} onChange={setRoleFilter} allowClear style={{ width: 160 }}>
            {roles.map(r => <Option key={r.key} value={r.key}>{r.label}</Option>)}
          </Select>
        </Space>
        <Button
          type="primary" icon={<PlusOutlined />}
          onClick={() => { setEditUser(null); setModalOpen(true) }}
        >
          Yeni Kullanıcı
        </Button>
      </div>

      <Table dataSource={filtered} columns={columns} size="small" pagination={{ pageSize: 10, showTotal: t => `${t} kullanıcı` }} />

      <UserFormModal
        open={modalOpen}
        onClose={() => { setModalOpen(false); setEditUser(null) }}
        editUser={editUser}
        users={users}
        onSave={(values) => {
          const { password_confirm, ...restValues } = values;
          if (editUser) {
            setUsers(users.map(u => u.id === editUser.id ? { ...u, ...restValues } : u))
          } else {
            const newId = users.length > 0 ? Math.max(...users.map(u => u.id)) + 1 : 1
            setUsers([...users, { ...restValues, id: newId, key: newId, active: restValues.active ?? true, last_login: '—', created: new Date().toLocaleDateString('tr-TR'), password: restValues.password }])
          }
        }}
      />

      <Modal
        title={<span style={{ color: 'var(--text-primary)' }}>🔑 Şifre Sıfırla - {resetUser?.full_name}</span>}
        open={!!resetUser}
        onOk={() => {
          resetForm.validateFields().then(values => {
            setUsers(users.map(u => u.id === resetUser.id ? { ...u, password: values.new_password } : u));
            message.success(`${resetUser.full_name} için şifre başarıyla güncellendi`);
            setResetUser(null);
          })
        }}
        onCancel={() => setResetUser(null)}
        okText="Şifreyi Güncelle"
        cancelText="İptal"
        styles={{ body: { background: 'var(--bg-surface)', border: '1px solid var(--border-color)' }, header: { background: 'var(--bg-surface)', borderBottom: '1px solid var(--border-subtle)' }, footer: { background: 'var(--bg-surface)', borderTop: '1px solid var(--border-subtle)' } }}
      >
        <Form form={resetForm} layout="vertical" style={{ marginTop: 16 }}>
          <Form.Item label="Yeni Şifre" name="new_password" rules={[{ required: true, min: 6, message: 'En az 6 karakter olmalı' }]}>
            <Input.Password placeholder="Yeni şifreyi girin" />
          </Form.Item>
          <Form.Item 
            label="Yeni Şifre (Tekrar)" 
            name="confirm_password" 
            dependencies={['new_password']}
            rules={[
              { required: true, message: 'Lütfen şifreyi tekrar girin' },
              ({ getFieldValue }) => ({
                validator(_, value) {
                  if (!value || getFieldValue('new_password') === value) {
                    return Promise.resolve();
                  }
                  return Promise.reject(new Error('Şifreler eşleşmiyor!'));
                },
              }),
            ]}
          >
            <Input.Password placeholder="Yeni şifreyi tekrar girin" />
          </Form.Item>
        </Form>
      </Modal>

      {/* Admin Kullanıcı Silme - Şifre Doğrulama Modal */}
      <Modal
        title={<span style={{ color: '#ff4d4f', fontSize: 15, fontWeight: 700 }}>🔐 Yönetici Silme Onayı</span>}
        open={!!adminDeleteTarget}
        onOk={handleAdminDeleteConfirm}
        onCancel={() => { setAdminDeleteTarget(null); setAdminDeletePassword(''); setAdminDeleteError('') }}
        okText="Sil"
        okButtonProps={{ danger: true, disabled: !adminDeletePassword }}
        cancelText="İptal"
        styles={{
          body: { background: 'var(--bg-surface)', border: '1px solid var(--border-color)' },
          header: { background: 'var(--bg-surface)', borderBottom: '1px solid var(--border-subtle)' },
          footer: { background: 'var(--bg-surface)', borderTop: '1px solid var(--border-subtle)' },
        }}
      >
        <div style={{ marginBottom: 16, padding: '12px 16px', background: 'rgba(255,77,79,0.08)', border: '1px solid rgba(255,77,79,0.3)', borderRadius: 8 }}>
          <p style={{ color: '#ff4d4f', margin: 0, fontWeight: 600, marginBottom: 4 }}>⚠️ Bu işlem geri alınamaz!</p>
          <p style={{ color: 'var(--text-secondary)', margin: 0, fontSize: 13 }}>
            <strong style={{ color: 'var(--text-primary)' }}>{adminDeleteTarget?.full_name}</strong> adlı yönetici hesabı silinecektir.
            Devam etmek için herhangi bir yönetici şifresini girin.
          </p>
        </div>
        <div style={{ marginBottom: 8 }}>
          <label style={{ color: 'var(--text-secondary)', fontSize: 13, display: 'block', marginBottom: 6 }}>Yönetici Şifresi</label>
          <Input.Password
            placeholder="Yönetici şifrenizi girin..."
            value={adminDeletePassword}
            onChange={e => { setAdminDeletePassword(e.target.value); setAdminDeleteError('') }}
            onPressEnter={handleAdminDeleteConfirm}
            style={{ background: 'var(--bg-base)', borderColor: adminDeleteError ? '#ff4d4f' : 'var(--border-color)', color: 'var(--text-primary)' }}
            autoFocus
          />
          {adminDeleteError && (
            <p style={{ color: '#ff4d4f', fontSize: 12, margin: '6px 0 0' }}>❌ {adminDeleteError}</p>
          )}
        </div>
      </Modal>
    </>
  )
}

/* ─── Roles & Permissions Management ────────────────────── */
const PREDEFINED_PERMISSIONS = [
  'Tüm modüller',
  'Kullanıcı yönetimi',
  'Sistem ayarları',
  'Veritabanı yönetimi',
  'Sistem günlükleri',
  'Raporlar',
  'Raporlama',
  'Büro kayıtları',
  'Personel görünümü',
  'Evrak onaylama',
  'Kayıt oluşturma',
  'Kayıt düzenleme',
  'Kayıt silme',
  'Kayıt görüntüleme',
  'Evrak yükleme',
  'Toplu veri aktarımı (Excel/PDF)',
  'Erişim engelleme',
  'Zimmetleme ve görev dağıtımı',
]

const ROLE_COLORS = [
  { value: 'red', label: 'Kırmızı (Yönetici)' },
  { value: 'orange', label: 'Turuncu (Amir)' },
  { value: 'blue', label: 'Mavi (Standart)' },
  { value: 'green', label: 'Yeşil (Onaylı)' },
  { value: 'purple', label: 'Mor (Özel)' },
  { value: 'gold', label: 'Altın / Sarı' },
  { value: 'cyan', label: 'Camgöbeği' },
  { value: 'default', label: 'Gri (Sınırlı)' },
]

function RolesTab({ users }: { users: any[] }) {
  const [roleList, setRoleList] = useState<any[]>(() => {
    try {
      const saved = localStorage.getItem('system_roles')
      return saved ? JSON.parse(saved) : roles
    } catch {
      return roles
    }
  })

  useEffect(() => {
    axios.get('/api/data/system_roles').then(res => {
      if (Array.isArray(res.data) && res.data.length > 0) {
        setRoleList(res.data)
        localStorage.setItem('system_roles', JSON.stringify(res.data))
      }
    }).catch(() => {})
  }, [])

  const [editModalOpen, setEditModalOpen] = useState(false)
  const [editingRole, setEditingRole] = useState<any>(null)
  const [form] = Form.useForm()

  const [newRoleModalOpen, setNewRoleModalOpen] = useState(false)
  const [newRoleForm] = Form.useForm()

  const handleEdit = (r: any) => {
    setEditingRole(r)
    form.setFieldsValue({
      label: r.label,
      desc: r.desc,
      color: r.color,
      permissions: r.permissions || []
    })
    setEditModalOpen(true)
  }

  const handleSaveEdit = async () => {
    try {
      const values = await form.validateFields()
      const updated = roleList.map(r => {
        if (r.key === editingRole.key) {
          return {
            ...r,
            label: values.label,
            desc: values.desc,
            color: values.color,
            permissions: values.permissions || []
          }
        }
        return r
      })
      setRoleList(updated)
      localStorage.setItem('system_roles', JSON.stringify(updated))
      await axios.post('/api/data/system_roles', updated).catch(() => {})
      message.success(`"${values.label}" rolü ve izinleri başarıyla güncellendi.`)
      setEditModalOpen(false)

      try {
        const logRes = await axios.get('/api/data/system_logs').catch(() => ({ data: [] }))
        const logs = Array.isArray(logRes.data) ? logRes.data : []
        logs.unshift({
          id: String(Math.random()),
          tarih: new Date().toLocaleString('tr-TR'),
          kullanici: 'Yönetici',
          modul: 'Rol & İzin Yönetimi',
          islem: 'Düzenleme',
          detay: `"${values.label}" rolü yetkileri güncellendi (${(values.permissions || []).length} yetki)`
        })
        await axios.post('/api/data/system_logs', logs.slice(0, 1000)).catch(() => {})
      } catch {}
    } catch {}
  }

  const handleCreateNewRole = async () => {
    try {
      const values = await newRoleForm.validateFields()
      const key = 'custom_' + Date.now().toString(36)
      const newRole = {
        key,
        label: values.label,
        desc: values.desc || '',
        color: values.color || 'blue',
        permissions: values.permissions || [],
        isCustom: true
      }
      const updated = [...roleList, newRole]
      setRoleList(updated)
      localStorage.setItem('system_roles', JSON.stringify(updated))
      await axios.post('/api/data/system_roles', updated).catch(() => {})
      message.success(`"${values.label}" rolü başarıyla oluşturuldu.`)
      setNewRoleModalOpen(false)
      newRoleForm.resetFields()
    } catch {}
  }

  const handleDeleteRole = async (key: string) => {
    const target = roleList.find(r => r.key === key)
    const updated = roleList.filter(r => r.key !== key)
    setRoleList(updated)
    localStorage.setItem('system_roles', JSON.stringify(updated))
    await axios.post('/api/data/system_roles', updated).catch(() => {})
    message.success(`"${target?.label || 'Rol'}" başarıyla silindi.`)
  }

  const handleResetToDefaults = async () => {
    setRoleList(roles)
    localStorage.setItem('system_roles', JSON.stringify(roles))
    await axios.post('/api/data/system_roles', roles).catch(() => {})
    message.success('Rol ve izinler sistem varsayılanlarına sıfırlandı.')
  }

  return (
    <div>
      {/* Üst İşlem Butonları */}
      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 16 }}>
        <div style={{ color: 'var(--text-secondary)', fontSize: 13 }}>
          Kullanıcı rolleri ve bu rollere tanımlanmış sistem yetkilerini buradan düzenleyebilirsiniz.
        </div>
        <Space>
          <Popconfirm
            title="Varsayılanlara Dön"
            description="Tüm roller ve yetkiler orijinal fabrika ayarlarına döndürülecek. Emin misiniz?"
            onConfirm={handleResetToDefaults}
            okText="Evet, Sıfırla"
            cancelText="İptal"
          >
            <Button size="small" icon={<ReloadOutlined />}>Varsayılana Dön</Button>
          </Popconfirm>
          <Button
            type="primary"
            size="small"
            icon={<PlusOutlined />}
            onClick={() => setNewRoleModalOpen(true)}
            style={{ background: '#1668dc', borderColor: '#1668dc' }}
          >
            Yeni Rol Ekle
          </Button>
        </Space>
      </div>

      <Row gutter={[16, 16]}>
        {roleList.map(r => (
          <Col xs={24} md={12} key={r.key}>
            <div style={{
              background: 'var(--bg-surface)',
              border: '1px solid var(--border-color)',
              borderRadius: 10,
              padding: 20,
              height: '100%',
              display: 'flex',
              flexDirection: 'column',
              justifyContent: 'space-between'
            }}>
              <div>
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'flex-start', marginBottom: 12 }}>
                  <div>
                    <Tag color={r.color} style={{ fontWeight: 700, fontSize: 13, padding: '2px 10px', marginBottom: 6 }}>
                      {r.label}
                    </Tag>
                    <div style={{ color: 'var(--text-secondary)', fontSize: 12 }}>{r.desc || 'Açıklama belirtilmemiş'}</div>
                  </div>
                  <Space>
                    <Button
                      size="small"
                      icon={<EditOutlined />}
                      style={{ fontSize: 11 }}
                      onClick={() => handleEdit(r)}
                    >
                      Düzenle
                    </Button>
                    {r.isCustom && (
                      <Popconfirm
                        title="Rolü Sil"
                        description={`"${r.label}" rolünü silmek istediğinize emin misiniz?`}
                        onConfirm={() => handleDeleteRole(r.key)}
                        okText="Sil"
                        cancelText="İptal"
                        okButtonProps={{ danger: true }}
                      >
                        <Button size="small" danger icon={<DeleteOutlined />} style={{ fontSize: 11 }} />
                      </Popconfirm>
                    )}
                  </Space>
                </div>

                <Divider style={{ borderColor: 'var(--border-color)', margin: '12px 0' }} />

                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 8 }}>
                  <span style={{ color: 'var(--text-secondary)', fontSize: 11, fontWeight: 600, letterSpacing: '0.05em', textTransform: 'uppercase' }}>
                    Tanımlı İzinler
                  </span>
                  <Tag color="cyan" style={{ fontSize: 10, margin: 0 }}>
                    {(r.permissions || []).length} Yetki
                  </Tag>
                </div>

                <div style={{ display: 'flex', flexWrap: 'wrap', gap: 6, minHeight: 48 }}>
                  {(r.permissions || []).length > 0 ? (
                    r.permissions.map((p: string) => (
                      <span key={p} style={{
                        background: 'var(--bg-elevated)',
                        border: '1px solid var(--border-color)',
                        borderRadius: 4,
                        padding: '2px 8px',
                        fontSize: 11,
                        color: 'var(--text-primary)',
                        display: 'flex',
                        alignItems: 'center',
                        gap: 4,
                      }}>
                        <CheckCircleOutlined style={{ color: '#52c41a', fontSize: 10 }} />
                        {p}
                      </span>
                    ))
                  ) : (
                    <span style={{ color: 'var(--text-secondary)', fontSize: 12, fontStyle: 'italic' }}>
                      Henüz izin tanımlanmamış. "Düzenle" butonundan ekleyebilirsiniz.
                    </span>
                  )}
                </div>
              </div>

              <div style={{ marginTop: 14, paddingTop: 10, borderTop: '1px dashed var(--border-subtle)', display: 'flex', justifyContent: 'space-between', alignItems: 'center', color: 'var(--text-secondary)', fontSize: 11 }}>
                <span>👥 {users.filter(u => u.role === r.key).length} kullanıcı bu rolle atanmış</span>
                <span style={{ fontFamily: 'monospace', color: 'var(--text-muted)' }}>kod: {r.key}</span>
              </div>
            </div>
          </Col>
        ))}
      </Row>

      {/* Rol & İzin Düzenleme Modalı */}
      <Modal
        title={<span style={{ color: 'var(--text-primary)' }}>⚙️ Rol &amp; İzin Düzenle — {editingRole?.label}</span>}
        open={editModalOpen}
        onOk={handleSaveEdit}
        onCancel={() => setEditModalOpen(false)}
        okText="Değişiklikleri Kaydet"
        cancelText="İptal"
        width={650}
        styles={{
          body: { background: 'var(--bg-surface)', border: '1px solid var(--border-color)', padding: 20 },
          header: { background: 'var(--bg-surface)', borderBottom: '1px solid var(--border-subtle)' },
          footer: { background: 'var(--bg-surface)', borderTop: '1px solid var(--border-subtle)' }
        }}
      >
        <Form form={form} layout="vertical" style={{ marginTop: 12 }}>
          <Row gutter={16}>
            <Col span={14}>
              <Form.Item
                label={<span style={{ color: 'var(--text-primary)' }}>Rol Adı</span>}
                name="label"
                rules={[{ required: true, message: 'Lütfen rol adını giriniz' }]}
              >
                <Input placeholder="Örn: Büro Amiri" style={{ background: 'var(--bg-base)', borderColor: 'var(--border-color)', color: 'var(--text-primary)' }} />
              </Form.Item>
            </Col>
            <Col span={10}>
              <Form.Item
                label={<span style={{ color: 'var(--text-primary)' }}>Rol Rengi</span>}
                name="color"
                rules={[{ required: true }]}
              >
                <Select style={{ width: '100%' }}>
                  {ROLE_COLORS.map(c => (
                    <Option key={c.value} value={c.value}>
                      <Tag color={c.value} style={{ marginRight: 6 }}>{c.label}</Tag>
                    </Option>
                  ))}
                </Select>
              </Form.Item>
            </Col>
          </Row>

          <Form.Item
            label={<span style={{ color: 'var(--text-primary)' }}>Rol Açıklaması</span>}
            name="desc"
          >
            <Input.TextArea
              rows={2}
              placeholder="Rolün sistemdeki kapsamı ve görev tanımı..."
              style={{ background: 'var(--bg-base)', borderColor: 'var(--border-color)', color: 'var(--text-primary)' }}
            />
          </Form.Item>

          <Form.Item
            label={<span style={{ color: 'var(--text-primary)' }}>Tanımlı İzinler (Yetkiler)</span>}
            name="permissions"
            tooltip="Listeden seçebilir veya kutuya yazıp Enter'a basarak özel yeni yetki ekleyebilirsiniz."
          >
            <Select
              mode="tags"
              style={{ width: '100%' }}
              placeholder="Yetki seçin veya yeni yazın..."
              tokenSeparators={[',']}
            >
              {PREDEFINED_PERMISSIONS.map(p => (
                <Option key={p} value={p}>{p}</Option>
              ))}
            </Select>
          </Form.Item>

          {/* Hızlı İzin Ekleme Önerileri */}
          <div style={{ marginTop: -8, marginBottom: 12, padding: '10px 12px', background: 'var(--bg-base)', borderRadius: 6, border: '1px solid var(--border-subtle)' }}>
            <div style={{ color: 'var(--text-secondary)', fontSize: 11, marginBottom: 6 }}>
              💡 Hızlı Yetki Ekle (Tıklayarak ekleyebilirsiniz):
            </div>
            <div style={{ display: 'flex', flexWrap: 'wrap', gap: 4 }}>
              {PREDEFINED_PERMISSIONS.map(p => (
                <Tag
                  key={p}
                  style={{ cursor: 'pointer', fontSize: 11, background: 'var(--bg-surface)', borderColor: 'var(--border-color)', color: 'var(--text-primary)' }}
                  onClick={() => {
                    const current = form.getFieldValue('permissions') || []
                    if (!current.includes(p)) {
                      form.setFieldsValue({ permissions: [...current, p] })
                    }
                  }}
                >
                  + {p}
                </Tag>
              ))}
            </div>
          </div>
        </Form>
      </Modal>

      {/* Yeni Rol Ekleme Modalı */}
      <Modal
        title={<span style={{ color: 'var(--text-primary)' }}>➕ Yeni Rol &amp; Yetki Tanımla</span>}
        open={newRoleModalOpen}
        onOk={handleCreateNewRole}
        onCancel={() => setNewRoleModalOpen(false)}
        okText="Rolü Oluştur"
        cancelText="İptal"
        width={650}
        styles={{
          body: { background: 'var(--bg-surface)', border: '1px solid var(--border-color)', padding: 20 },
          header: { background: 'var(--bg-surface)', borderBottom: '1px solid var(--border-subtle)' },
          footer: { background: 'var(--bg-surface)', borderTop: '1px solid var(--border-subtle)' }
        }}
      >
        <Form form={newRoleForm} layout="vertical" style={{ marginTop: 12 }}>
          <Row gutter={16}>
            <Col span={14}>
              <Form.Item
                label={<span style={{ color: 'var(--text-primary)' }}>Rol Adı</span>}
                name="label"
                rules={[{ required: true, message: 'Lütfen rol adını giriniz' }]}
              >
                <Input placeholder="Örn: Nöbetçi Amiri, Büro Memuru" style={{ background: 'var(--bg-base)', borderColor: 'var(--border-color)', color: 'var(--text-primary)' }} />
              </Form.Item>
            </Col>
            <Col span={10}>
              <Form.Item
                label={<span style={{ color: 'var(--text-primary)' }}>Rol Rengi</span>}
                name="color"
                initialValue="blue"
              >
                <Select style={{ width: '100%' }}>
                  {ROLE_COLORS.map(c => (
                    <Option key={c.value} value={c.value}>
                      <Tag color={c.value} style={{ marginRight: 6 }}>{c.label}</Tag>
                    </Option>
                  ))}
                </Select>
              </Form.Item>
            </Col>
          </Row>

          <Form.Item
            label={<span style={{ color: 'var(--text-primary)' }}>Rol Açıklaması</span>}
            name="desc"
          >
            <Input.TextArea
              rows={2}
              placeholder="Rolün sistemdeki kapsamı ve görev tanımı..."
              style={{ background: 'var(--bg-base)', borderColor: 'var(--border-color)', color: 'var(--text-primary)' }}
            />
          </Form.Item>

          <Form.Item
            label={<span style={{ color: 'var(--text-primary)' }}>Tanımlı İzinler (Yetkiler)</span>}
            name="permissions"
            tooltip="Listeden seçebilir veya kutuya yazıp Enter'a basarak özel yeni yetki ekleyebilirsiniz."
          >
            <Select
              mode="tags"
              style={{ width: '100%' }}
              placeholder="Yetki seçin veya yeni yazın..."
              tokenSeparators={[',']}
            >
              {PREDEFINED_PERMISSIONS.map(p => (
                <Option key={p} value={p}>{p}</Option>
              ))}
            </Select>
          </Form.Item>
        </Form>
      </Modal>
    </div>
  )
}

/* ─── Bureaus Management Tab ────────────────────────────── */
const DEFAULT_BUREAU_LIST = Object.entries(BUREAUS).map(([k, v]) => ({
  key: k,
  short: v.short,
  name: v.name,
  color: v.color,
  desc: `${v.name} iş ve işlemleri`,
  amir: k === 'ONL' ? 'Büro Amiri' : '',
  active_cases: k === 'ONL' ? 28 : Math.floor(Math.random() * 30) + 10,
  this_month: Math.floor(Math.random() * 15) + 3,
}))

const BUREAU_PALETTE = [
  { value: '#8c6e4b', label: 'Kahve / Bronz (ONL)' },
  { value: '#096dd9', label: 'Koyu Mavi (S1)' },
  { value: '#389e0d', label: 'Yeşil (S2)' },
  { value: '#fa8c16', label: 'Turuncu (S3)' },
  { value: '#531dab', label: 'Mor (S4)' },
  { value: '#cf1322', label: 'Kırmızı (S5)' },
  { value: '#434343', label: 'Antrasit (TOD)' },
  { value: '#52c41a', label: 'Açık Yeşil (AI)' },
  { value: '#13c2c2', label: 'Camgöbeği (AB)' },
  { value: '#eb2f96', label: 'Pembe' },
  { value: '#722ed1', label: 'Menekşe' },
]

function mergeMissingDefaultBureaus(list: any[]): { merged: any[]; added: boolean } {
  const existingKeys = new Set(
    list.flatMap(b => [String(b?.key || '').toUpperCase(), String(b?.short || '').toUpperCase()]).filter(Boolean)
  )
  const missing = DEFAULT_BUREAU_LIST.filter(
    d => !existingKeys.has(d.key.toUpperCase()) && !existingKeys.has(d.short.toUpperCase())
  )
  if (missing.length === 0) return { merged: list, added: false }
  return { merged: [...list, ...missing], added: true }
}

function BureausTab({ users = [] }: { users?: any[] }) {
  const [bureauList, setBureauList] = useState<any[]>(() => {
    try {
      const saved = localStorage.getItem('system_bureaus')
      if (saved) {
        const parsed = JSON.parse(saved)
        if (Array.isArray(parsed) && parsed.length > 0) {
          return mergeMissingDefaultBureaus(parsed).merged
        }
      }
      return DEFAULT_BUREAU_LIST
    } catch {
      return DEFAULT_BUREAU_LIST
    }
  })

  // Sunucudan ve gerçek suç verilerinden veri çekme
  useEffect(() => {
    axios.get('/api/data/system_bureaus').then(res => {
      if (Array.isArray(res.data) && res.data.length > 0) {
        const { merged, added } = mergeMissingDefaultBureaus(res.data)
        setBureauList(merged)
        localStorage.setItem('system_bureaus', JSON.stringify(merged))
        if (added) {
          axios.post('/api/data/system_bureaus', merged).catch(() => {})
        }
      }
    }).catch(() => {})

    // ONL gerçek suç sayısı (tüm liste yerine sadece toplam sayı çekilir)
    axios.get('/api/query/onl_resen_data', { params: { page: 1, size: 1 } }).then(res => {
      const total = Number(res.data?.total) || 0
      if (total > 0) {
        setBureauList(prev => prev.map(b => b.short === 'ONL' || b.key === 'ONL' ? { ...b, active_cases: total } : b))
      }
    }).catch(() => {})
  }, [])

  const [editModalOpen, setEditModalOpen] = useState(false)
  const [editingBureau, setEditingBureau] = useState<any>(null)
  const [form] = Form.useForm()

  const [newModalOpen, setNewModalOpen] = useState(false)
  const [newForm] = Form.useForm()

  const handleEdit = (r: any) => {
    setEditingBureau(r)
    form.setFieldsValue({
      name: r.name,
      short: r.short,
      color: r.color,
      amir: r.amir || '',
      desc: r.desc || '',
      active_cases: r.active_cases || 0
    })
    setEditModalOpen(true)
  }

  const handleSaveEdit = async () => {
    try {
      const values = await form.validateFields()
      const updated = bureauList.map(b => {
        if (b.key === editingBureau.key) {
          return {
            ...b,
            name: values.name,
            short: values.short,
            color: values.color,
            amir: values.amir,
            desc: values.desc,
            active_cases: values.active_cases !== undefined ? values.active_cases : b.active_cases
          }
        }
        return b
      })
      setBureauList(updated)
      localStorage.setItem('system_bureaus', JSON.stringify(updated))
      await axios.post('/api/data/system_bureaus', updated).catch(() => {})
      message.success(`"${values.name}" bürosu başarıyla güncellendi.`)
      setEditModalOpen(false)

      try {
        const logRes = await axios.get('/api/data/system_logs').catch(() => ({ data: [] }))
        const logs = Array.isArray(logRes.data) ? logRes.data : []
        logs.unshift({
          id: String(Math.random()),
          tarih: new Date().toLocaleString('tr-TR'),
          kullanici: 'Yönetici',
          modul: 'Büro Yönetimi',
          islem: 'Büro Güncelleme',
          detay: `"${values.name}" (${values.short}) büro bilgileri güncellendi.`
        })
        await axios.post('/api/data/system_logs', logs.slice(0, 1000)).catch(() => {})
      } catch {}
    } catch {}
  }

  const handleCreateNewBureau = async () => {
    try {
      const values = await newForm.validateFields()
      const key = values.short.toUpperCase().trim()
      if (bureauList.some(b => b.key === key || b.short === key)) {
        message.error('Bu kısa koda sahip bir büro zaten mevcut!')
        return
      }
      const newBureau = {
        key,
        short: key,
        name: values.name,
        color: values.color || '#13c2c2',
        amir: values.amir || '',
        desc: values.desc || '',
        active_cases: 0,
        this_month: 0,
        isCustom: true
      }
      const updated = [...bureauList, newBureau]
      setBureauList(updated)
      localStorage.setItem('system_bureaus', JSON.stringify(updated))
      await axios.post('/api/data/system_bureaus', updated).catch(() => {})
      message.success(`"${values.name}" bürosu başarıyla oluşturuldu.`)
      setNewModalOpen(false)
      newForm.resetFields()
    } catch {}
  }

  const handleDeleteBureau = async (key: string) => {
    const target = bureauList.find(b => b.key === key)
    const updated = bureauList.filter(b => b.key !== key)
    setBureauList(updated)
    localStorage.setItem('system_bureaus', JSON.stringify(updated))
    await axios.post('/api/data/system_bureaus', updated).catch(() => {})
    message.success(`"${target?.name || 'Büro'}" başarıyla silindi.`)
  }

  const handleResetToDefaults = async () => {
    setBureauList(DEFAULT_BUREAU_LIST)
    localStorage.setItem('system_bureaus', JSON.stringify(DEFAULT_BUREAU_LIST))
    await axios.post('/api/data/system_bureaus', DEFAULT_BUREAU_LIST).catch(() => {})
    message.success('Büro listesi sistem varsayılanlarına sıfırlandı.')
  }

  const columns = [
    {
      title: 'BÜRO',
      key: 'bureau',
      render: (_: any, r: any) => (
        <div style={{ display: 'flex', alignItems: 'center', gap: 12 }}>
          <div style={{
            width: 40, height: 40, borderRadius: 8,
            background: `${r.color}25`,
            border: `2px solid ${r.color}60`,
            display: 'flex', alignItems: 'center', justifyContent: 'center',
            fontSize: 12, fontWeight: 700, color: r.color,
            flexShrink: 0
          }}>
            {r.short}
          </div>
          <div>
            <div style={{ color: 'var(--text-primary)', fontSize: 13, fontWeight: 600 }}>{r.name}</div>
            <div style={{ color: 'var(--text-secondary)', fontSize: 11 }}>
              {r.amir ? `Amir / Sorumlu: ${r.amir}` : (r.desc || 'Açıklama belirtilmemiş')}
            </div>
          </div>
        </div>
      ),
    },
    {
      title: 'PERSONEL',
      key: 'user_count',
      width: 110,
      render: (_: any, r: any) => {
        // Gerçek kullanıcı listesinden büroya ait personelleri say
        const count = users.filter(u => 
          u.bureau?.toLowerCase() === r.short?.toLowerCase() || 
          u.bureau?.toLowerCase() === r.key?.toLowerCase()
        ).length
        return (
          <div style={{ display: 'flex', alignItems: 'center', gap: 6 }}>
            <UserOutlined style={{ color: 'var(--text-secondary)', fontSize: 12 }} />
            <span style={{ color: 'var(--text-primary)', fontWeight: 600 }}>{count > 0 ? count : (r.user_count || 0)}</span>
          </div>
        )
      },
    },
    {
      title: 'AKTİF SUÇ',
      dataIndex: 'active_cases',
      width: 110,
      render: (v: number) => <span style={{ color: '#4096ff', fontWeight: 600 }}>{v || 0}</span>,
    },
    {
      title: 'BU AY',
      dataIndex: 'this_month',
      width: 90,
      render: (v: number) => <span style={{ color: '#52c41a', fontWeight: 600 }}>+{v || 0}</span>,
    },
    {
      title: 'İŞLEM',
      key: 'actions',
      width: 140,
      align: 'right' as const,
      render: (_: any, r: any) => (
        <Space>
          <Button
            size="small"
            icon={<EditOutlined />}
            type="text"
            style={{ color: '#58a6ff' }}
            onClick={() => handleEdit(r)}
          >
            Düzenle
          </Button>
          {r.isCustom && (
            <Popconfirm
              title="Büroyu Sil"
              description={`"${r.name}" bürosunu silmek istediğinize emin misiniz?`}
              onConfirm={() => handleDeleteBureau(r.key)}
              okText="Sil"
              cancelText="İptal"
              okButtonProps={{ danger: true }}
            >
              <Button size="small" danger icon={<DeleteOutlined />} type="text" />
            </Popconfirm>
          )}
        </Space>
      ),
    },
  ]

  return (
    <div>
      {/* Üst İşlem Barı */}
      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 16 }}>
        <div style={{ color: 'var(--text-secondary)', fontSize: 13 }}>
          Şube büroları, görev tanımları ve büro amirlerini buradan düzenleyebilirsiniz.
        </div>
        <Space>
          <Popconfirm
            title="Varsayılanlara Dön"
            description="Tüm bürolar orijinal sistem ayarlarına sıfırlanacak. Emin misiniz?"
            onConfirm={handleResetToDefaults}
            okText="Evet, Sıfırla"
            cancelText="İptal"
          >
            <Button size="small" icon={<ReloadOutlined />}>Varsayılana Dön</Button>
          </Popconfirm>
          <Button
            type="primary"
            size="small"
            icon={<PlusOutlined />}
            onClick={() => setNewModalOpen(true)}
            style={{ background: '#1668dc', borderColor: '#1668dc' }}
          >
            Yeni Büro Ekle
          </Button>
        </Space>
      </div>

      <Table
        dataSource={bureauList}
        columns={columns}
        rowKey="key"
        size="small"
        pagination={false}
        style={{ background: 'var(--bg-surface)', border: '1px solid var(--border-color)', borderRadius: 8 }}
      />

      {/* Büro Düzenleme Modalı */}
      <Modal
        title={<span style={{ color: 'var(--text-primary)' }}>🏢 Büro Düzenle — {editingBureau?.name}</span>}
        open={editModalOpen}
        onOk={handleSaveEdit}
        onCancel={() => setEditModalOpen(false)}
        okText="Değişiklikleri Kaydet"
        cancelText="İptal"
        width={580}
        styles={{
          body: { background: 'var(--bg-surface)', border: '1px solid var(--border-color)', padding: 20 },
          header: { background: 'var(--bg-surface)', borderBottom: '1px solid var(--border-subtle)' },
          footer: { background: 'var(--bg-surface)', borderTop: '1px solid var(--border-subtle)' }
        }}
      >
        <Form form={form} layout="vertical" style={{ marginTop: 12 }}>
          <Row gutter={16}>
            <Col span={16}>
              <Form.Item
                label={<span style={{ color: 'var(--text-primary)' }}>Büro Adı</span>}
                name="name"
                rules={[{ required: true, message: 'Lütfen büro adını giriniz' }]}
              >
                <Input placeholder="Örn: Önleme Büro Amirliği" style={{ background: 'var(--bg-base)', borderColor: 'var(--border-color)', color: 'var(--text-primary)' }} />
              </Form.Item>
            </Col>
            <Col span={8}>
              <Form.Item
                label={<span style={{ color: 'var(--text-primary)' }}>Kısa Kod (Rozet)</span>}
                name="short"
                rules={[{ required: true, message: 'Kısa kod zorunludur' }]}
              >
                <Input placeholder="Örn: ONL, S1" style={{ background: 'var(--bg-base)', borderColor: 'var(--border-color)', color: 'var(--text-primary)' }} />
              </Form.Item>
            </Col>
          </Row>

          <Row gutter={16}>
            <Col span={12}>
              <Form.Item
                label={<span style={{ color: 'var(--text-primary)' }}>Büro Rengi (Rozet Rengi)</span>}
                name="color"
                rules={[{ required: true }]}
              >
                <Select style={{ width: '100%' }}>
                  {BUREAU_PALETTE.map(c => (
                    <Option key={c.value} value={c.value}>
                      <span style={{ display: 'inline-block', width: 12, height: 12, borderRadius: 2, background: c.value, marginRight: 8, verticalAlign: 'middle' }} />
                      {c.label}
                    </Option>
                  ))}
                </Select>
              </Form.Item>
            </Col>
            <Col span={12}>
              <Form.Item
                label={<span style={{ color: 'var(--text-primary)' }}>Büro Amiri / Sorumlusu</span>}
                name="amir"
              >
                <Select
                  placeholder="Personel seçin veya yazın..."
                  allowClear
                  showSearch
                  style={{ width: '100%' }}
                >
                  {users.map(u => (
                    <Option key={u.id} value={u.full_name}>
                      {u.full_name} ({u.bureau || 'Genel'})
                    </Option>
                  ))}
                </Select>
              </Form.Item>
            </Col>
          </Row>

          <Form.Item
            label={<span style={{ color: 'var(--text-primary)' }}>Görev Alanı / Açıklama</span>}
            name="desc"
          >
            <Input.TextArea
              rows={3}
              placeholder="Büronun ana görevleri, baktığı suç alanları ve operasyonel kapsamı..."
              style={{ background: 'var(--bg-base)', borderColor: 'var(--border-color)', color: 'var(--text-primary)' }}
            />
          </Form.Item>
        </Form>
      </Modal>

      {/* Yeni Büro Ekleme Modalı */}
      <Modal
        title={<span style={{ color: 'var(--text-primary)' }}>➕ Yeni Büro Tanımla</span>}
        open={newModalOpen}
        onOk={handleCreateNewBureau}
        onCancel={() => setNewModalOpen(false)}
        okText="Büroyu Oluştur"
        cancelText="İptal"
        width={580}
        styles={{
          body: { background: 'var(--bg-surface)', border: '1px solid var(--border-color)', padding: 20 },
          header: { background: 'var(--bg-surface)', borderBottom: '1px solid var(--border-subtle)' },
          footer: { background: 'var(--bg-surface)', borderTop: '1px solid var(--border-subtle)' }
        }}
      >
        <Form form={newForm} layout="vertical" style={{ marginTop: 12 }}>
          <Row gutter={16}>
            <Col span={16}>
              <Form.Item
                label={<span style={{ color: 'var(--text-primary)' }}>Büro Adı</span>}
                name="name"
                rules={[{ required: true, message: 'Lütfen büro adını giriniz' }]}
              >
                <Input placeholder="Örn: İstihbarat ve Analiz Büro Amirliği" style={{ background: 'var(--bg-base)', borderColor: 'var(--border-color)', color: 'var(--text-primary)' }} />
              </Form.Item>
            </Col>
            <Col span={8}>
              <Form.Item
                label={<span style={{ color: 'var(--text-primary)' }}>Kısa Kod (Rozet)</span>}
                name="short"
                rules={[{ required: true, message: 'Kısa kod zorunludur' }]}
              >
                <Input placeholder="Örn: S6, IAB" style={{ background: 'var(--bg-base)', borderColor: 'var(--border-color)', color: 'var(--text-primary)' }} />
              </Form.Item>
            </Col>
          </Row>

          <Row gutter={16}>
            <Col span={12}>
              <Form.Item
                label={<span style={{ color: 'var(--text-primary)' }}>Büro Rengi</span>}
                name="color"
                initialValue="#13c2c2"
              >
                <Select style={{ width: '100%' }}>
                  {BUREAU_PALETTE.map(c => (
                    <Option key={c.value} value={c.value}>
                      <span style={{ display: 'inline-block', width: 12, height: 12, borderRadius: 2, background: c.value, marginRight: 8, verticalAlign: 'middle' }} />
                      {c.label}
                    </Option>
                  ))}
                </Select>
              </Form.Item>
            </Col>
            <Col span={12}>
              <Form.Item
                label={<span style={{ color: 'var(--text-primary)' }}>Büro Amiri / Sorumlusu</span>}
                name="amir"
              >
                <Select
                  placeholder="Personel seçin..."
                  allowClear
                  showSearch
                  style={{ width: '100%' }}
                >
                  {users.map(u => (
                    <Option key={u.id} value={u.full_name}>
                      {u.full_name} ({u.bureau || 'Genel'})
                    </Option>
                  ))}
                </Select>
              </Form.Item>
            </Col>
          </Row>

          <Form.Item
            label={<span style={{ color: 'var(--text-primary)' }}>Görev Alanı / Açıklama</span>}
            name="desc"
          >
            <Input.TextArea
              rows={2}
              placeholder="Büronun ana görevleri ve operasyonel kapsamı..."
              style={{ background: 'var(--bg-base)', borderColor: 'var(--border-color)', color: 'var(--text-primary)' }}
            />
          </Form.Item>
        </Form>
      </Modal>
    </div>
  )
}

/* ─── Lists Tab ──────────────────────────────────────────── */
function ListsTab() {
  const STORAGE_KEY = 'admin_judicial_units_extra'

  const [extraUnits, setExtraUnits] = useState<string[]>(() => {
    try { return JSON.parse(localStorage.getItem(STORAGE_KEY) || '[]') } catch { return [] }
  })
  const [newUnit, setNewUnit] = useState('')

  const allUnits = [...ONL_JUDICIAL_UNITS.filter(u => u !== 'Diğer Adli Makam'), ...extraUnits, 'Diğer Adli Makam']

  const addUnit = () => {
    const trimmed = newUnit.trim()
    if (!trimmed) return
    if (allUnits.includes(trimmed)) { message.warning('Bu birim zaten listede mevcut.'); return }
    const updated = [...extraUnits, trimmed]
    setExtraUnits(updated)
    localStorage.setItem(STORAGE_KEY, JSON.stringify(updated))
    setNewUnit('')
    message.success('Birim eklendi')
  }

  const removeUnit = (unit: string) => {
    if ((ONL_JUDICIAL_UNITS as readonly string[]).includes(unit)) {
      message.error('Varsayılan birimler silinemez. Sadece admin tarafından eklenen birimler silinebilir.')
      return
    }
    const updated = extraUnits.filter(u => u !== unit)
    setExtraUnits(updated)
    localStorage.setItem(STORAGE_KEY, JSON.stringify(updated))
    message.success('Birim kaldırıldı')
  }

  return (
    <Row gutter={[16, 16]}>
      <Col span={24}>
        <div style={{ background: 'var(--bg-surface)', border: '1px solid var(--border-color)', borderRadius: 10, padding: 24, marginBottom: 16 }}>
          <h3 style={{ color: 'var(--text-primary)', fontSize: 15, fontWeight: 700, marginBottom: 4, display: 'flex', alignItems: 'center', gap: 8 }}>
            <BankOutlined style={{ color: '#8c6e4b' }} /> Suç Konuları Listesi (Önleme Büro & Şube Ortak)
          </h3>
          <p style={{ color: 'var(--text-secondary)', fontSize: 12, marginBottom: 20 }}>
            Önleme Büro ve şube genelinde kullanılan suç konuları listesini buradan yönetebilirsiniz. Buradaki güncellemeler tüm form ve listelerle bağlantılıdır.
          </p>
          <CrimeTypesPanel />
        </div>
      </Col>

      <Col span={24}>
        <div style={{ background: 'var(--bg-surface)', border: '1px solid var(--border-color)', borderRadius: 10, padding: 24 }}>
          <h3 style={{ color: 'var(--text-primary)', fontSize: 14, fontWeight: 700, marginBottom: 4, display: 'flex', alignItems: 'center', gap: 8 }}>
            <BankOutlined style={{ color: '#1668dc' }} /> Adli Birim Listesi Yönetimi
          </h3>
          <p style={{ color: 'var(--text-secondary)', fontSize: 12, marginBottom: 20 }}>
            Gelen Adli Evrak formunda görünecek adli makamları burada yönetin.<br />
            <span style={{ color: 'var(--text-muted)' }}>Gri etiketler varsayılan listedir ve silinemez. Yeşil etiketler sizin eklediklerinizdir.</span>
          </p>

          <div style={{ display: 'flex', gap: 8, marginBottom: 20 }}>
            <Input
              value={newUnit}
              onChange={e => setNewUnit(e.target.value)}
              onPressEnter={addUnit}
              placeholder="Yeni birim adı... (Örn: Tokat Bölge Adliye Mahkemesi)"
              style={{ flex: 1 }}
            />
            <Button type="primary" icon={<PlusOutlined />} onClick={addUnit}>Ekle</Button>
          </div>

          <div style={{ display: 'flex', flexWrap: 'wrap', gap: 8 }}>
            {allUnits.map(unit => {
              const isDefault = (ONL_JUDICIAL_UNITS as readonly string[]).includes(unit)
              return (
                <Tag
                  key={unit}
                  closable={!isDefault}
                  onClose={() => removeUnit(unit)}
                  style={{
                    background: isDefault ? 'var(--bg-elevated)' : 'rgba(82, 196, 26, 0.12)',
                    border: `1px solid ${isDefault ? 'var(--border-color)' : '#52c41a44'}`,
                    color: isDefault ? 'var(--text-secondary)' : '#52c41a',
                    fontSize: 12,
                    padding: '3px 10px',
                    marginBottom: 4,
                  }}
                >
                  {unit}
                </Tag>
              )
            })}
          </div>
          <div style={{ marginTop: 16, color: 'var(--text-muted)', fontSize: 11 }}>
            Toplam {allUnits.length} birim • {extraUnits.length} admin tarafından eklendi
          </div>
        </div>
      </Col>
    </Row>
  )
}

/* ─── System Tab ─────────────────────────────────────────── */
function SystemTab({ users }: { users: any[] }) {
  const { fetchUsers } = useUsersStore()
  const [form] = Form.useForm()
  const [appVersion, setAppVersion] = useState('Yükleniyor...')
  const [updateModalOpen, setUpdateModalOpen] = useState(false)
  const [updateForm] = Form.useForm()
  const [updateLoading, setUpdateLoading] = useState(false)
  const [checkingUpdate, setCheckingUpdate] = useState(false)
  const [downloadModalOpen, setDownloadModalOpen] = useState(false)
  const [downloadForm] = Form.useForm()
  const [rebooting, setRebooting] = useState(false)

  // Sadece Veritabanı (.json) Yükleme State
  const [dbUploadModalOpen, setDbUploadModalOpen] = useState(false)
  const [dbUploadLoading, setDbUploadLoading] = useState(false)
  const [dbUploadInfo, setDbUploadInfo] = useState<{
    fileName: string
    fileSize: number
    rawText: string
    collectionCount: number
    totalRecords: number
    error?: string
    sqliteFile?: File
  } | null>(null)

  const syncParsedDbToLocalStorage = (parsed: Record<string, any>) => {
    try {
      Object.entries(parsed).forEach(([k, v]) => {
        if (k !== 'users' && k !== 'db_change_log' && (Array.isArray(v) || typeof v === 'object')) {
          localStorage.setItem(k, JSON.stringify(v))
        }
      })
    } catch {}
  }

  const handleSelectDbJsonFile = (file: File) => {
    // Dosya içeriği SQLite yedeği ise (otomatik_*.sqlite, yedek_*.sqlite) JSON olarak okumadan doğrudan sunucuya gönderilir
    file.slice(0, 16).arrayBuffer().then((head) => {
      const sig = new TextDecoder('latin1').decode(new Uint8Array(head))
      if (sig === 'SQLite format 3\u0000') {
        setDbUploadInfo({
          fileName: file.name,
          fileSize: file.size,
          rawText: '',
          collectionCount: 0,
          totalRecords: 0,
          sqliteFile: file,
        })
      } else {
        readDbJsonFile(file)
      }
    }).catch(() => readDbJsonFile(file))
    return false
  }

  const readDbJsonFile = (file: File) => {
    const reader = new FileReader()
    reader.onload = (e) => {
      const rawText = String(e.target?.result || '')
      try {
        const parsed = JSON.parse(rawText)
        if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) {
          setDbUploadInfo({
            fileName: file.name,
            fileSize: file.size,
            rawText: '',
            collectionCount: 0,
            totalRecords: 0,
            error: 'Seçilen dosya geçerli bir veritabanı (.json) objesi değil.',
          })
          return
        }
        const keys = Object.keys(parsed)
        const totalRecords = keys.reduce((acc, k) => acc + (Array.isArray(parsed[k]) ? parsed[k].length : 0), 0)
        setDbUploadInfo({
          fileName: file.name,
          fileSize: file.size,
          rawText,
          collectionCount: keys.length,
          totalRecords,
        })
      } catch (err: any) {
        setDbUploadInfo({
          fileName: file.name,
          fileSize: file.size,
          rawText: '',
          collectionCount: 0,
          totalRecords: 0,
          error: 'Geçersiz JSON dosyası: ' + (err?.message || 'Okuma hatası'),
        })
      }
    }
    reader.readAsText(file)
    return false
  }

  const handleDbOnlyUploadSubmit = async () => {
    if (dbUploadInfo?.sqliteFile && !dbUploadInfo.error) {
      setDbUploadLoading(true)
      try {
        const fd = new FormData()
        fd.append('file', dbUploadInfo.sqliteFile)
        fd.append('kullanici', 'admin')
        await axios.post('/api/db/restore-upload', fd, { timeout: 0, maxBodyLength: Infinity, maxContentLength: Infinity })
        message.success('Veritabanı .sqlite yedeğinden başarıyla geri yüklendi (Mevcut veritabanının otomatik ön-yedeği alındı).')
        setDbUploadModalOpen(false)
        setDbUploadInfo(null)
        setTimeout(() => window.location.reload(), 900)
      } catch (err: any) {
        const msg = err.response?.data?.error || err.message || 'Bilinmeyen Hata'
        message.error(`Veritabanı yüklenemedi: ${msg}`)
      } finally {
        setDbUploadLoading(false)
      }
      return
    }
    if (!dbUploadInfo || !dbUploadInfo.rawText || dbUploadInfo.error) {
      message.warning('Lütfen önce geçerli bir veritabanı (.json) dosyası seçin.')
      return
    }
    setDbUploadLoading(true)
    try {
      const parsed = JSON.parse(dbUploadInfo.rawText)
      await axios.post('/api/db/raw', {
        content: dbUploadInfo.rawText,
        kullanici: 'admin',
        islem: 'Veritabanı Yükleme',
        detay: `${dbUploadInfo.fileName} dosyasından veritabanı yüklendi`,
      })
      syncParsedDbToLocalStorage(parsed)
      fetchUsers()
      message.success('Veritabanı başarıyla yüklendi (Mevcut veritabanının otomatik ön-yedeği alındı).')
      setDbUploadModalOpen(false)
      setDbUploadInfo(null)
      setTimeout(() => window.location.reload(), 900)
    } catch (err: any) {
      const msg = err.response?.data?.error || err.message || 'Bilinmeyen Hata'
      message.error(`Veritabanı yüklenemedi: ${msg}`)
    } finally {
      setDbUploadLoading(false)
    }
  }

  const handleClearDatabase = () => {
    Modal.confirm({
      title: 'Veritabanını Temizle',
      icon: <ExclamationCircleOutlined style={{ color: '#f5222d' }} />,
      content: (
        <div>
          <p>
            Kullanıcı hesapları, roller ve sistem ayarları <strong>korunarak</strong> tüm büro kayıtları (Resen Çalışmalar, İstihbarat Notları, Gelen Evraklar, Erişim Engelleme, Kontrol Edilen Hesaplar, PDF Arşivleri ve Sistem Günlükleri) temizlenecektir.
          </p>
          <p style={{ color: '#52c41a', fontSize: 12, marginTop: 8, marginBottom: 0 }}>
            🛡️ İşlem öncesinde mevcut veritabanının tam yedeği otomatik olarak <code>backend/backups/</code> klasörüne kaydedilir.
          </p>
        </div>
      ),
      okText: 'Evet, Veritabanını Temizle',
      okType: 'danger',
      cancelText: 'İptal',
      onOk: async () => {
        try {
          await axios.post('/api/db/clear', { kullanici: 'admin' })
          const keysToClear = [
            'onl_resen_data',
            'onl_istihbarat_data',
            'onl_evrak_data',
            'onl_erisim_engelleme',
            'onl_kontrol_listesi',
            'system_logs',
          ]
          keysToClear.forEach(k => {
            try { localStorage.setItem(k, '[]') } catch {}
          })
          message.success('Veritabanı başarıyla temizlendi (Otomatik yedek alındı).')
          setTimeout(() => window.location.reload(), 900)
        } catch (err: any) {
          message.error('Veritabanı temizlenemedi: ' + (err.response?.data?.error || err.message))
        }
      },
    })
  }

  useEffect(() => {
    axios.get('/api/system/version')
      .then(res => setAppVersion(res.data.version))
      .catch(() => setAppVersion('Hata'))
  }, [])

  const handleUpdateSubmit = async (values: any) => {
    setUpdateLoading(true)
    try {
      const fileList = values.file?.fileList || values.file || [];
      const file = fileList[0]?.originFileObj || fileList[0];
      if (file) {
        const isZip = file.name && (file.name.endsWith('.zip') || file.name.endsWith('.tar') || file.name.endsWith('.patch'));
        if (isZip) {
          setUpdateModalOpen(false);
          setRebooting(true);
          message.info('Güncelleme paketi yükleniyor ve uygulanıyor... Lütfen bekleyin.');

          const formData = new FormData();
          formData.append('file', file);
          formData.append('kullanici', 'admin');

          const upRes = await axios.post('/api/system/update-app', formData, {
            headers: { 'Content-Type': 'multipart/form-data' },
            timeout: 600000 // 10 dakika tolerans
          });
          const prevBootId = upRes.data?.previousBootId;

          let attempts = 0;
          const poll = setInterval(async () => {
            attempts++;
            try {
              if (attempts > 1) {
                const vRes = await axios.get('/api/system/version', { timeout: 2500, params: { t: Date.now() } });
                const newBootId = vRes.data?.bootId;
                // Yeni sunucu sürecinin ayağa kalktığını doğrula (eski sunucu kapanmadan erken yenilemeyi önle)
                if ((prevBootId && newBootId && newBootId !== prevBootId) || (!prevBootId && attempts > 2) || attempts > 15) {
                  clearInterval(poll);
                  try {
                    if ('caches' in window) {
                      const keys = await window.caches.keys();
                      await Promise.all(keys.map(k => window.caches.delete(k)));
                    }
                  } catch {}
                  window.location.replace(`${window.location.pathname}?_u=${Date.now()}`);
                }
              }
            } catch (e) {
              // Yeniden başlatılıyor
            }
          }, 2500);
        } else {
          // JSON veritabanı yedeği ise
          const reader = new FileReader();
          reader.onload = async (e) => {
            try {
              const content = e.target?.result;
              await axios.post('/api/db/raw', { content, kullanici: 'admin' });
              message.success('Veritabanı başarıyla güncellendi (Ön-yedek otomatik olarak alındı).');
              setUpdateModalOpen(false);
              updateForm.resetFields();
              setUpdateLoading(false);
            } catch (err: any) {
              const msg = err.response?.data?.error || err.message || 'Bilinmeyen Hata';
              message.error(`Veritabanı yüklenemedi: ${msg}`);
              setUpdateLoading(false);
            }
          };
          reader.readAsText(file);
        }
      } else {
        message.warning('Lütfen bir güncelleme veya veritabanı dosyası seçin');
        setUpdateLoading(false);
      }
    } catch (err: any) {
      const msg = err.response?.data?.error || err.message || 'Bilinmeyen Hata';
      message.error(`Güncelleme başarısız: ${msg}`);
      setUpdateLoading(false);
      setRebooting(false);
    }
  }
  const [downloadWithoutDb, setDownloadWithoutDb] = useState(false)

  const handleDownloadAppSubmit = (values: any) => {
    const ver = String(values.version || '').trim();
    if (ver) setAppVersion(ver);
    window.location.href = `/api/system/export-app?version=${encodeURIComponent(ver)}${downloadWithoutDb ? '&nodb=true' : ''}`;
    setDownloadModalOpen(false);
  }

  const handleCheckUpdate = () => {
    setCheckingUpdate(true)
    setTimeout(() => {
      setCheckingUpdate(false)
      message.info('Sisteminiz güncel. (Mevcut sürüm: ' + appVersion + ')')
    }, 1500)
  }

  return (
    <Row gutter={[16, 16]}>
      <Col xs={24} lg={14}>
        <div style={{ background: 'var(--bg-surface)', border: '1px solid var(--border-color)', borderRadius: 10, padding: 24 }}>
          <h3 style={{ color: 'var(--text-primary)', fontSize: 14, fontWeight: 700, marginBottom: 20, display: 'flex', alignItems: 'center', gap: 8 }}>
            <SettingOutlined style={{ color: '#1668dc' }} /> Genel Sistem Ayarları
          </h3>
          <Form form={form} layout="vertical" initialValues={{ app_name: 'Şube Yönetim Sistemi', session_timeout: 60, max_login_attempts: 5, enable_2fa: false, enable_audit_log: true }}>
            <Row gutter={16}>
              <Col span={24}>
                <Form.Item label="Sistem Adı" name="app_name">
                  <Input />
                </Form.Item>
              </Col>
              <Col span={12}>
                <Form.Item label="Oturum Zaman Aşımı (dk)" name="session_timeout">
                  <Input type="number" />
                </Form.Item>
              </Col>
              <Col span={12}>
                <Form.Item label="Maks. Giriş Denemesi" name="max_login_attempts">
                  <Input type="number" />
                </Form.Item>
              </Col>
              <Col span={12}>
                <Form.Item label="İki Faktörlü Doğrulama" name="enable_2fa" valuePropName="checked">
                  <Switch checkedChildren="Açık" unCheckedChildren="Kapalı" />
                </Form.Item>
              </Col>
              <Col span={12}>
                <Form.Item label="Denetim Günlüğü" name="enable_audit_log" valuePropName="checked">
                  <Switch checkedChildren="Açık" unCheckedChildren="Kapalı" defaultChecked />
                </Form.Item>
              </Col>
              <Col span={24}>
                <Button type="primary" onClick={() => message.success('Ayarlar kaydedildi')}>
                  Ayarları Kaydet
                </Button>
              </Col>
            </Row>
          </Form>
        </div>
      </Col>

      <Col xs={24} lg={10}>
        <Row gutter={[0, 16]}>
          {/* System Info - Pro Redesign */}
          <Col span={24}>
            <div style={{
              background: 'linear-gradient(145deg, var(--bg-surface) 0%, var(--bg-base) 100%)',
              border: '1px solid var(--border-color)',
              borderRadius: 14,
              overflow: 'hidden',
              boxShadow: '0 4px 24px rgba(0,0,0,0.4)',
            }}>
              {/* Header */}
              <div style={{
                padding: '16px 20px',
                borderBottom: '1px solid var(--border-subtle)',
                background: 'rgba(255,255,255,0.02)',
                display: 'flex',
                alignItems: 'center',
                justifyContent: 'space-between',
              }}>
                <div style={{ display: 'flex', alignItems: 'center', gap: 10 }}>
                  <div style={{
                    width: 32, height: 32, borderRadius: 8,
                    background: 'linear-gradient(135deg, #1668dc, #52c41a)',
                    display: 'flex', alignItems: 'center', justifyContent: 'center',
                  }}>
                    <DatabaseOutlined style={{ color: '#fff', fontSize: 15 }} />
                  </div>
                  <div>
                    <div style={{ color: 'var(--text-primary)', fontSize: 14, fontWeight: 700, lineHeight: 1.2 }}>Sistem Bilgisi</div>
                    <div style={{ color: 'var(--text-muted)', fontSize: 11 }}>Yönetim &amp; Yedekleme Merkezi</div>
                  </div>
                </div>
                <div style={{
                  display: 'flex', alignItems: 'center', gap: 6,
                  background: 'rgba(82,196,26,0.1)', border: '1px solid rgba(82,196,26,0.25)',
                  borderRadius: 20, padding: '3px 10px',
                }}>
                  <div style={{
                    width: 7, height: 7, borderRadius: '50%', background: '#52c41a',
                    boxShadow: '0 0 6px #52c41a', animation: 'pulse 2s infinite',
                  }} />
                  <span style={{ color: '#52c41a', fontSize: 11, fontWeight: 600 }}>Çevrimiçi</span>
                </div>
              </div>

              {/* Stats */}
              <div style={{ padding: '16px 20px', borderBottom: '1px solid var(--border-subtle)' }}>
                <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 10, marginBottom: 12 }}>
                  {[
                    { icon: '📦', label: 'Versiyon', value: appVersion, color: '#4096ff' },
                    { icon: '🖥️', label: 'Ortam', value: 'Geliştirme', color: '#fa8c16' },
                    { icon: '👥', label: 'Kullanıcı', value: `${users.length} toplam`, color: 'var(--text-primary)' },
                    { icon: '✅', label: 'Aktif', value: `${users.filter(u => u.active).length} çevrimiçi`, color: '#52c41a' },
                  ].map(stat => (
                    <div key={stat.label} style={{
                      background: 'rgba(255,255,255,0.03)',
                      border: '1px solid var(--border-subtle)',
                      borderRadius: 10,
                      padding: '10px 12px',
                      display: 'flex',
                      alignItems: 'center',
                      gap: 10,
                      transition: 'border-color 0.2s',
                    }}
                      onMouseEnter={e => (e.currentTarget.style.borderColor = 'var(--border-color)')}
                      onMouseLeave={e => (e.currentTarget.style.borderColor = 'var(--border-subtle)')}
                    >
                      <span style={{ fontSize: 18 }}>{stat.icon}</span>
                      <div>
                        <div style={{ color: 'var(--text-muted)', fontSize: 10, fontWeight: 600, textTransform: 'uppercase', letterSpacing: 0.5 }}>{stat.label}</div>
                        <div style={{ color: stat.color, fontSize: 13, fontWeight: 700 }}>{stat.value}</div>
                      </div>
                    </div>
                  ))}
                </div>
                <div style={{
                  display: 'flex', justifyContent: 'space-between', alignItems: 'center',
                  background: 'rgba(255,255,255,0.02)', borderRadius: 8, padding: '8px 12px',
                }}>
                  <span style={{ color: 'var(--text-secondary)', fontSize: 11 }}>🏢 Büro Sayısı</span>
                  <span style={{ color: 'var(--text-primary)', fontSize: 13, fontWeight: 700 }}>{Object.keys(BUREAUS).length}</span>
                </div>
              </div>

              {/* Action Buttons */}
              <div style={{ padding: '16px 20px' }}>
                {/* Section: İndir & Veritabanı */}
                <div style={{ marginBottom: 10 }}>
                  <div style={{ color: 'var(--text-muted)', fontSize: 10, fontWeight: 700, textTransform: 'uppercase', letterSpacing: 1, marginBottom: 8 }}>⬇⬆ Veritabanı &amp; Yedekleme İşlemleri</div>
                  <div style={{ display: 'flex', flexDirection: 'column', gap: 6 }}>
                    <button
                      onClick={() => window.location.href = '/api/system/export-changes'}
                      style={{
                        width: '100%', padding: '9px 14px', borderRadius: 8, cursor: 'pointer',
                        background: 'rgba(22,104,220,0.1)', border: '1px solid rgba(22,104,220,0.25)',
                        color: '#4096ff', fontSize: 12, fontWeight: 600, textAlign: 'left',
                        display: 'flex', alignItems: 'center', gap: 8, transition: 'all 0.2s',
                      }}
                      onMouseEnter={e => { (e.currentTarget as HTMLButtonElement).style.background = 'rgba(22,104,220,0.18)'; (e.currentTarget as HTMLButtonElement).style.borderColor = 'rgba(22,104,220,0.5)' }}
                      onMouseLeave={e => { (e.currentTarget as HTMLButtonElement).style.background = 'rgba(22,104,220,0.1)'; (e.currentTarget as HTMLButtonElement).style.borderColor = 'rgba(22,104,220,0.25)' }}
                    >
                      <DatabaseOutlined /> Yalnızca Veritabanını İndir (.json)
                    </button>
                    <button
                      onClick={() => {
                        setDbUploadInfo(null)
                        setDbUploadModalOpen(true)
                      }}
                      style={{
                        width: '100%', padding: '9px 14px', borderRadius: 8, cursor: 'pointer',
                        background: 'rgba(19,194,194,0.1)', border: '1px solid rgba(19,194,194,0.28)',
                        color: '#36cfc9', fontSize: 12, fontWeight: 600, textAlign: 'left',
                        display: 'flex', alignItems: 'center', gap: 8, transition: 'all 0.2s',
                      }}
                      onMouseEnter={e => { (e.currentTarget as HTMLButtonElement).style.background = 'rgba(19,194,194,0.18)'; (e.currentTarget as HTMLButtonElement).style.borderColor = 'rgba(19,194,194,0.5)' }}
                      onMouseLeave={e => { (e.currentTarget as HTMLButtonElement).style.background = 'rgba(19,194,194,0.1)'; (e.currentTarget as HTMLButtonElement).style.borderColor = 'rgba(19,194,194,0.28)' }}
                    >
                      <CloudUploadOutlined /> Sadece Veritabanını Yükle (.json)
                    </button>
                    <button
                      onClick={() => { setDownloadWithoutDb(false); downloadForm.setFieldsValue({ version: appVersion }); setDownloadModalOpen(true); }}
                      style={{
                        width: '100%', padding: '9px 14px', borderRadius: 8, cursor: 'pointer',
                        background: 'rgba(82,196,26,0.08)', border: '1px solid rgba(82,196,26,0.2)',
                        color: '#52c41a', fontSize: 12, fontWeight: 600, textAlign: 'left',
                        display: 'flex', alignItems: 'center', gap: 8, transition: 'all 0.2s',
                      }}
                      onMouseEnter={e => { (e.currentTarget as HTMLButtonElement).style.background = 'rgba(82,196,26,0.15)'; (e.currentTarget as HTMLButtonElement).style.borderColor = 'rgba(82,196,26,0.4)' }}
                      onMouseLeave={e => { (e.currentTarget as HTMLButtonElement).style.background = 'rgba(82,196,26,0.08)'; (e.currentTarget as HTMLButtonElement).style.borderColor = 'rgba(82,196,26,0.2)' }}
                    >
                      <HddOutlined /> 💾 Tam Yedek İndir (Uygulama + DB)
                    </button>
                    <button
                      onClick={() => { setDownloadWithoutDb(true); downloadForm.setFieldsValue({ version: appVersion }); setDownloadModalOpen(true); }}
                      style={{
                        width: '100%', padding: '9px 14px', borderRadius: 8, cursor: 'pointer',
                        background: 'rgba(250,140,22,0.08)', border: '1px solid rgba(250,140,22,0.2)',
                        color: '#fa8c16', fontSize: 12, fontWeight: 600, textAlign: 'left',
                        display: 'flex', alignItems: 'center', gap: 8, transition: 'all 0.2s',
                      }}
                      onMouseEnter={e => { (e.currentTarget as HTMLButtonElement).style.background = 'rgba(250,140,22,0.15)'; (e.currentTarget as HTMLButtonElement).style.borderColor = 'rgba(250,140,22,0.4)' }}
                      onMouseLeave={e => { (e.currentTarget as HTMLButtonElement).style.background = 'rgba(250,140,22,0.08)'; (e.currentTarget as HTMLButtonElement).style.borderColor = 'rgba(250,140,22,0.2)' }}
                    >
                      <CloudDownloadOutlined /> 📦 Güncelleme Paketi (DB Hariç)
                    </button>
                    <button
                      onClick={handleClearDatabase}
                      style={{
                        width: '100%', padding: '9px 14px', borderRadius: 8, cursor: 'pointer',
                        background: 'rgba(245,34,45,0.08)', border: '1px solid rgba(245,34,45,0.25)',
                        color: '#ff4d4f', fontSize: 12, fontWeight: 600, textAlign: 'left',
                        display: 'flex', alignItems: 'center', gap: 8, transition: 'all 0.2s',
                      }}
                      onMouseEnter={e => { (e.currentTarget as HTMLButtonElement).style.background = 'rgba(245,34,45,0.16)'; (e.currentTarget as HTMLButtonElement).style.borderColor = 'rgba(245,34,45,0.45)' }}
                      onMouseLeave={e => { (e.currentTarget as HTMLButtonElement).style.background = 'rgba(245,34,45,0.08)'; (e.currentTarget as HTMLButtonElement).style.borderColor = 'rgba(245,34,45,0.25)' }}
                    >
                      <DeleteOutlined /> 🗑️ Veritabanını Temizle (Kayıtları Sıfırla)
                    </button>
                  </div>
                </div>

                {/* Section: Sistem */}
                <div>
                  <div style={{ color: 'var(--text-muted)', fontSize: 10, fontWeight: 700, textTransform: 'uppercase', letterSpacing: 1, marginBottom: 8 }}>⚙ Sistem İşlemleri</div>
                  <div style={{ display: 'flex', gap: 8 }}>
                    <button
                      onClick={handleCheckUpdate}
                      style={{
                        flex: 1, padding: '9px 10px', borderRadius: 8, cursor: 'pointer',
                        background: 'rgba(64,150,255,0.08)', border: '1px solid rgba(64,150,255,0.2)',
                        color: '#4096ff', fontSize: 12, fontWeight: 600,
                        display: 'flex', alignItems: 'center', justifyContent: 'center', gap: 6, transition: 'all 0.2s',
                      }}
                      onMouseEnter={e => { (e.currentTarget as HTMLButtonElement).style.background = 'rgba(64,150,255,0.15)' }}
                      onMouseLeave={e => { (e.currentTarget as HTMLButtonElement).style.background = 'rgba(64,150,255,0.08)' }}
                    >
                      {checkingUpdate ? <Spin size="small" /> : <ReloadOutlined />}
                      Güncelle
                    </button>
                    <button
                      onClick={() => setUpdateModalOpen(true)}
                      style={{
                        flex: 1, padding: '9px 10px', borderRadius: 8, cursor: 'pointer',
                        background: 'linear-gradient(135deg, rgba(82,196,26,0.15), rgba(22,104,220,0.15))',
                        border: '1px solid rgba(82,196,26,0.3)',
                        color: '#52c41a', fontSize: 12, fontWeight: 700,
                        display: 'flex', alignItems: 'center', justifyContent: 'center', gap: 6, transition: 'all 0.2s',
                      }}
                      onMouseEnter={e => { (e.currentTarget as HTMLButtonElement).style.background = 'linear-gradient(135deg, rgba(82,196,26,0.25), rgba(22,104,220,0.25))' }}
                      onMouseLeave={e => { (e.currentTarget as HTMLButtonElement).style.background = 'linear-gradient(135deg, rgba(82,196,26,0.15), rgba(22,104,220,0.15))' }}
                    >
                      <CloudUploadOutlined /> Yükle
                    </button>
                  </div>
                </div>
              </div>
            </div>
          </Col>

          {/* Maintenance */}
          <Col span={24}>
            <div style={{ background: 'var(--bg-surface)', border: '1px solid var(--border-color)', borderRadius: 10, padding: 20 }}>
              <h3 style={{ color: 'var(--text-primary)', fontSize: 14, fontWeight: 700, marginBottom: 16, display: 'flex', alignItems: 'center', gap: 8 }}>
                <ReloadOutlined style={{ color: '#fa8c16' }} /> Bakım İşlemleri
              </h3>
              <Space direction="vertical" style={{ width: '100%' }} size={8}>
                <Button block icon={<DatabaseOutlined />} onClick={() => message.info('Yedekleme başlatıldı')}>
                  Veritabanı Yedekle
                </Button>
                <Button block icon={<ClockCircleOutlined />} onClick={() => message.info('Günlükler temizlendi')}>
                  Eski Günlükleri Temizle
                </Button>
                <Button block icon={<ReloadOutlined />} onClick={() => message.info('Önbellek temizlendi')} >
                  Önbelleği Temizle
                </Button>
                <Popconfirm
                  title="Tüm oturumları sonlandırmak istediğinizden emin misiniz?"
                  okText="Evet" cancelText="Hayır"
                  onConfirm={() => message.warning('Tüm oturumlar sonlandırıldı')}
                >
                  <Button block danger icon={<StopOutlined />}>
                    Tüm Oturumları Sonlandır
                  </Button>
                </Popconfirm>
              </Space>
            </div>
          </Col>
        </Row>
      </Col>

      {/* Audit Log */}
      <Col span={24}>
        <div style={{ background: 'var(--bg-surface)', border: '1px solid var(--border-color)', borderRadius: 10, padding: 20 }}>
          <h3 style={{ color: 'var(--text-primary)', fontSize: 14, fontWeight: 700, marginBottom: 16, display: 'flex', alignItems: 'center', gap: 8 }}>
            <SafetyCertificateOutlined style={{ color: '#722ed1' }} /> Son Sistem Olayları (Denetim Günlüğü)
          </h3>
          <Table
            dataSource={[
              { key: 1, zaman: '25.09.2026 11:30:14', kullanici: 'admin', islem: 'Giriş yapıldı', ip: '10.0.1.5', sonuc: 'Başarılı' },
              { key: 2, zaman: '25.09.2026 10:12:45', kullanici: 'mehmet.k', islem: 'Yeni kayıt oluşturuldu (ONL-2026-0042)', ip: '10.0.1.8', sonuc: 'Başarılı' },
              { key: 3, zaman: '25.09.2026 09:40:22', kullanici: 'ali.d', islem: 'Giriş denemesi başarısız', ip: '10.0.1.12', sonuc: 'Başarısız' },
              { key: 4, zaman: '25.09.2026 09:15:03', kullanici: 'admin', islem: 'Kullanıcı düzenlendi (fatma.s)', ip: '10.0.1.5', sonuc: 'Başarılı' },
              { key: 5, zaman: '24.09.2026 16:42:11', kullanici: 'ahmet.y', islem: 'Dosya indirildi (ONL-E-2026-003)', ip: '10.0.1.9', sonuc: 'Başarılı' },
            ]}
            columns={[
              { title: 'Zaman', dataIndex: 'zaman', width: 160, render: (v: string) => <span style={{ color: 'var(--text-secondary)', fontSize: 11, fontFamily: 'monospace' }}>{v}</span> },
              { title: 'Kullanıcı', dataIndex: 'kullanici', width: 110, render: (v: string) => <span style={{ color: '#4096ff', fontSize: 12 }}>@{v}</span> },
              { title: 'İşlem', dataIndex: 'islem', render: (v: string) => <span style={{ color: 'var(--text-primary)', fontSize: 12 }}>{v}</span> },
              { title: 'IP Adresi', dataIndex: 'ip', width: 110, render: (v: string) => <span style={{ color: 'var(--text-secondary)', fontSize: 11, fontFamily: 'monospace' }}>{v}</span> },
              { title: 'Sonuç', dataIndex: 'sonuc', width: 90, render: (v: string) => <Tag color={v === 'Başarılı' ? 'success' : 'error'} style={{ fontSize: 11 }}>{v}</Tag> },
            ]}
            size="small"
            pagination={{ pageSize: 5 }}
          />
        </div>
      </Col>

      {/* Update Modal */}
      <Modal
        title={<span style={{ color: 'var(--text-primary)' }}>🔄 Sistem Versiyon Güncelleme</span>}
        open={updateModalOpen}
        onCancel={() => setUpdateModalOpen(false)}
        footer={null}
        styles={{ body: { background: 'var(--bg-surface)', border: '1px solid var(--border-color)' }, header: { background: 'var(--bg-surface)', borderBottom: '1px solid var(--border-subtle)' } }}
      >
        <div style={{ color: 'var(--text-secondary)', fontSize: 13, marginBottom: 20 }}>
          Sistem güncelleme modülü, veritabanı yedekleme mantığı ile çalışır. Güncelleme işlemi başlatıldığında <strong>otomatik olarak sistem ön-yedeği alınacak</strong> ve ardından yüklediğiniz sürüm uygulanacaktır.
          <br /><br />
          <span style={{ color: '#4096ff' }}>ℹ️ <strong>Not:</strong> Güncelleme dosyalarını (<code>update.zip</code>) kurum içi ağ adresinden (Örn: <code>http://sunucu/updates</code>) veya uygulamanın resmi dağıtım kanalından bilgisayarınıza indirdikten sonra buraya yükleyebilirsiniz.</span>
        </div>
        <Form form={updateForm} layout="vertical" onFinish={handleUpdateSubmit}>
          <Form.Item
            name="file"
            valuePropName="fileList"
            getValueFromEvent={(e) => (Array.isArray(e) ? e : e?.fileList)}
            label={<span style={{ color: 'var(--text-secondary)' }}>Güncelleme Dosyası (.zip / .json)</span>}
          >
            <Upload.Dragger beforeUpload={() => false} maxCount={1} accept=".zip,.patch,.tar,.json" style={{ background: 'var(--bg-base)', border: '1px dashed var(--border-color)' }}>
              <p className="ant-upload-drag-icon"><CloudUploadOutlined style={{ color: '#1668dc' }} /></p>
              <p className="ant-upload-text" style={{ color: 'var(--text-primary)' }}>Dosyayı buraya sürükleyin veya seçin</p>
            </Upload.Dragger>
          </Form.Item>
          <Button type="primary" htmlType="submit" loading={updateLoading} block style={{ background: '#52c41a', borderColor: '#52c41a', marginTop: 16 }}>
            Güncellemeyi Başlat
          </Button>
        </Form>
      </Modal>

      {/* Sadece Veritabanını Yükle (.json) Modal */}
      <Modal
        title={
          <span style={{ color: 'var(--text-primary)', display: 'flex', alignItems: 'center', gap: 8 }}>
            <DatabaseOutlined style={{ color: '#36cfc9' }} /> Sadece Veritabanını Yükle (.json)
          </span>
        }
        open={dbUploadModalOpen}
        onCancel={() => {
          setDbUploadModalOpen(false)
          setDbUploadInfo(null)
        }}
        footer={null}
        styles={{
          body: { background: 'var(--bg-surface)', border: '1px solid var(--border-color)' },
          header: { background: 'var(--bg-surface)', borderBottom: '1px solid var(--border-subtle)' },
        }}
      >
        <div style={{ color: 'var(--text-secondary)', fontSize: 13, marginBottom: 16 }}>
          Daha önce <strong>Yalnızca Veritabanını İndir (.json)</strong> ile aldığınız veritabanı yedeğini buradan sisteme geri yükleyebilirsiniz.
          <br /><br />
          <span style={{ color: '#36cfc9' }}>
            🛡️ <strong>Güvenlik:</strong> Yükleme öncesinde mevcut veritabanınız <code>backend/backups/</code> klasörüne otomatik olarak yedeklenir.
          </span>
        </div>

        <Upload.Dragger
          accept=".json,.sqlite,application/json,application/x-sqlite3,application/vnd.sqlite3"
          maxCount={1}
          showUploadList={false}
          beforeUpload={(file) => handleSelectDbJsonFile(file)}
          style={{ background: 'var(--bg-base)', border: '1px dashed var(--border-color)', marginBottom: 14 }}
        >
          <p className="ant-upload-drag-icon">
            <CloudUploadOutlined style={{ color: '#36cfc9' }} />
          </p>
          <p className="ant-upload-text" style={{ color: 'var(--text-primary)', fontSize: 13 }}>
            Veritabanı dosyasını (<code>.json</code> veya <code>.sqlite</code>) buraya sürükleyin veya tıklayarak seçin
          </p>
          <p className="ant-upload-hint" style={{ color: 'var(--text-secondary)', fontSize: 11 }}>
            JSON veritabanı dosyaları ve .sqlite yedekleri (otomatik_*.sqlite, yedek_*.sqlite) kabul edilir
          </p>
        </Upload.Dragger>

        {dbUploadInfo && (
          <div
            style={{
              padding: '12px 14px',
              borderRadius: 8,
              marginBottom: 16,
              background: dbUploadInfo.error ? 'rgba(248, 81, 73, 0.1)' : 'rgba(54, 207, 201, 0.08)',
              border: `1px solid ${dbUploadInfo.error ? 'rgba(248, 81, 73, 0.35)' : 'rgba(54, 207, 201, 0.3)'}`,
            }}
          >
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 4 }}>
              <strong style={{ color: 'var(--text-primary)', fontSize: 13 }}>{dbUploadInfo.fileName}</strong>
              <span style={{ color: 'var(--text-secondary)', fontSize: 11 }}>{(dbUploadInfo.fileSize / 1024).toFixed(1)} KB</span>
            </div>
            {dbUploadInfo.error ? (
              <div style={{ color: '#f85149', fontSize: 12 }}>⚠️ {dbUploadInfo.error}</div>
            ) : dbUploadInfo.sqliteFile ? (
              <div style={{ color: '#36cfc9', fontSize: 12 }}>
                ✅ SQLite veritabanı yedeği algılandı — <strong>{(dbUploadInfo.fileSize / 1024 / 1024).toFixed(1)} MB</strong>. Sunucuda doğrulanıp mevcut veritabanının yerine geri yüklenecek.
              </div>
            ) : (
              <div style={{ color: '#36cfc9', fontSize: 12 }}>
                ✅ Geçerli veritabanı dosyası — <strong>{dbUploadInfo.collectionCount}</strong> koleksiyon, toplam <strong>{dbUploadInfo.totalRecords}</strong> kayıt tespit edildi.
              </div>
            )}
          </div>
        )}

        <Button
          type="primary"
          block
          loading={dbUploadLoading}
          disabled={!dbUploadInfo || Boolean(dbUploadInfo.error)}
          onClick={handleDbOnlyUploadSubmit}
          icon={<CloudUploadOutlined />}
          style={{
            background: !dbUploadInfo || dbUploadInfo.error ? undefined : '#13c2c2',
            borderColor: !dbUploadInfo || dbUploadInfo.error ? undefined : '#13c2c2',
            fontWeight: 600,
            height: 38,
          }}
        >
          Veritabanını Yükle ve Uygula
        </Button>
      </Modal>

      {/* Download App Modal */}
      <Modal
        title={
          <span style={{ color: 'var(--text-primary)' }}>
            {downloadWithoutDb ? '⬇️ Güncelleme Paketi İndir (DB Hariç)' : '⬇️ Tam Yedek İndir (Uygulama + DB)'}
          </span>
        }
        open={downloadModalOpen}
        onCancel={() => setDownloadModalOpen(false)}
        footer={null}
        styles={{ body: { background: 'var(--bg-surface)', border: '1px solid var(--border-color)' }, header: { background: 'var(--bg-surface)', borderBottom: '1px solid var(--border-subtle)' } }}
      >
        <div style={{ color: 'var(--text-secondary)', fontSize: 13, marginBottom: 20 }}>
          {downloadWithoutDb
            ? 'Veritabanı hariç tüm uygulama dosyaları paketlenir. Diğer sunuculara güncellemeler dağıtmak için kullanın.'
            : 'Veritabanı dahil tüm uygulama dosyaları paketlenir. Bu paket ile sistemi başka bir bilgisayara tam olarak taşıyabilirsiniz.'
          }
          {' '}İndirilecek pakete verilecek versiyon numarasını belirleyin.
        </div>
        <Form form={downloadForm} layout="vertical" onFinish={handleDownloadAppSubmit}>
          <Form.Item name="version" label={<span style={{ color: 'var(--text-secondary)' }}>Versiyon Numarası (Örn: v1.1.0)</span>} rules={[{ required: true, message: 'Lütfen bir versiyon belirtin' }]}>
            <Input placeholder="v1.1.0" style={{ background: 'var(--bg-base)', color: 'var(--text-primary)', borderColor: 'var(--border-color)' }} />
          </Form.Item>
          <Button type="primary" htmlType="submit" block style={{ background: downloadWithoutDb ? '#1668dc' : '#238636', borderColor: downloadWithoutDb ? '#1668dc' : '#238636', marginTop: 16 }}>
            {downloadWithoutDb ? '📦 Güncelleme Paketini İndir' : '💾 Tam Yedeği İndir'}
          </Button>
        </Form>
      </Modal>

      {/* Rebooting overlay */}
      {rebooting && (
        <div style={{
          position: 'fixed', top: 0, left: 0, right: 0, bottom: 0,
          background: 'rgba(0,0,0,0.85)', zIndex: 9999, display: 'flex',
          flexDirection: 'column', alignItems: 'center', justifyContent: 'center'
        }}>
          <Spin size="large" />
          <h2 style={{ color: 'var(--text-primary)', marginTop: 24 }}>Sistem Yeniden Başlatılıyor...</h2>
          <p style={{ color: 'var(--text-secondary)' }}>Uygulama arka planda güncelleniyor, lütfen sayfayı kapatmayın.</p>
        </div>
      )}
    </Row>
  )
}

/* ─── Logs Tab ─────────────────────────────────────────────── */
function LogsTab() {
  const [logs, setLogs] = React.useState<any[]>([])

  React.useEffect(() => {
    import('axios').then(axios => {
      const fetchLogs = () => {
        axios.default.get('/api/data/system_logs').then(res => {
          if (Array.isArray(res.data)) {
            setLogs(res.data)
          }
        }).catch(() => {})
      }
      fetchLogs()
      const iv = setInterval(fetchLogs, 5000)
      return () => clearInterval(iv)
    })
  }, [])

  return (
    <div style={{ background: 'var(--bg-surface)', border: '1px solid var(--border-color)', borderRadius: 10, padding: 24 }}>
      <h3 style={{ color: 'var(--text-primary)', fontSize: 14, fontWeight: 700, marginBottom: 20, display: 'flex', alignItems: 'center', gap: 8 }}>
        <DeleteOutlined style={{ color: '#f5222d' }} /> Silinen İşlemler (Sistem Günlükleri)
      </h3>
      <Table
        dataSource={logs}
        rowKey="id"
        columns={[
          { title: 'Tarih', dataIndex: 'tarih', width: 150, render: (v: string) => <span style={{ color: 'var(--text-secondary)', fontSize: 12 }}>{v}</span> },
          { title: 'Kullanıcı', dataIndex: 'kullanici', width: 150, render: (v: string) => <span style={{ color: '#4096ff', fontSize: 12 }}>{v}</span> },
          { title: 'Modül', dataIndex: 'modul', width: 150, render: (v: string) => <Tag color="blue">{v}</Tag> },
          { title: 'İşlem', dataIndex: 'islem', width: 100, render: (v: string) => <Tag color="red">{v}</Tag> },
          { title: 'Detay', dataIndex: 'detay', render: (v: string) => <span style={{ color: 'var(--text-primary)', fontSize: 12 }}>{v}</span> },
        ]}
        size="small"
        pagination={{ pageSize: 15 }}
      />
    </div>
  )
}

/* ─── Database Management Tab ──────────────────────────────── */
function DatabaseManagementTab() {
  const { fetchUsers } = useUsersStore()
  const [stats, setStats] = useState<any>(null)
  const [loading, setLoading] = useState(true)
  const [jsonModalVisible, setJsonModalVisible] = useState(false)
  const [jsonData, setJsonData] = useState('')
  const [jsonLoading, setJsonLoading] = useState(false)

  // Generic Collection View State
  const [colModalVisible, setColModalVisible] = useState(false)
  const [activeColKey, setActiveColKey] = useState<string | null>(null)
  const [colData, setColData] = useState<any[] | null>(null)
  const [colLoading, setColLoading] = useState(false)

  // Item Edit State
  const [itemModalVisible, setItemModalVisible] = useState(false)
  const [currentItem, setCurrentItem] = useState<any>(null)
  const [itemJson, setItemJson] = useState('')

  const fetchStats = async () => {
    setLoading(true)
    try {
      const res = await axios.get('/api/db/stats')
      setStats(res.data)
    } catch (err) {
      message.error('Veritabanı bilgileri alınamadı')
    } finally {
      setLoading(false)
    }
  }

  useEffect(() => {
    fetchStats()
  }, [])

  const handleBackup = async () => {
    try {
      await axios.post('/api/db/backup', { kullanici: 'admin' })
      message.success('Yedekleme başarıyla oluşturuldu')
      fetchStats()
    } catch (err) {
      message.error('Yedekleme başarısız')
    }
  }

  const handleClearDbFromTab = () => {
    Modal.confirm({
      title: 'Veritabanını Temizle',
      icon: <ExclamationCircleOutlined style={{ color: '#f5222d' }} />,
      content: 'Kullanıcı hesapları ve sistem ayarları korunarak tüm büro kayıtları sıfırlanacaktır (Öncesinde otomatik yedek alınır). Emin misiniz?',
      okText: 'Evet, Temizle',
      okType: 'danger',
      cancelText: 'İptal',
      onOk: async () => {
        try {
          await axios.post('/api/db/clear', { kullanici: 'admin' })
          ;['onl_resen_data', 'onl_istihbarat_data', 'onl_evrak_data', 'onl_erisim_engelleme', 'onl_kontrol_listesi', 'system_logs'].forEach(k => {
            try { localStorage.setItem(k, '[]') } catch {}
          })
          message.success('Veritabanı başarıyla temizlendi')
          setTimeout(() => window.location.reload(), 900)
        } catch (err: any) {
          message.error('Temizleme başarısız: ' + (err.response?.data?.error || err.message))
        }
      },
    })
  }

  const handleUploadDbFileDirect = (file: File) => {
    const reader = new FileReader()
    reader.onload = (e) => {
      const rawText = String(e.target?.result || '')
      try {
        const parsed = JSON.parse(rawText)
        if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) {
          message.error('Seçilen dosya geçerli bir veritabanı (.json) objesi değil.')
          return
        }
        const keys = Object.keys(parsed)
        const totalRecords = keys.reduce((acc, k) => acc + (Array.isArray(parsed[k]) ? parsed[k].length : 0), 0)
        Modal.confirm({
          title: 'Veritabanı Dosyasını (.json) Yükle',
          icon: <ExclamationCircleOutlined />,
          content: `"${file.name}" (${keys.length} koleksiyon, ${totalRecords} kayıt) dosyasını veritabanı olarak yüklemek istediğinize emin misiniz? Mevcut veritabanının otomatik yedeği alınacaktır.`,
          okText: 'Evet, Yükle',
          cancelText: 'İptal',
          onOk: async () => {
            try {
              await axios.post('/api/db/raw', {
                content: rawText,
                kullanici: 'admin',
                islem: 'Veritabanı Yükleme',
                detay: `${file.name} dosyasından veritabanı yüklendi`,
              })
              Object.entries(parsed).forEach(([k, v]) => {
                if (k !== 'users' && k !== 'db_change_log' && (Array.isArray(v) || typeof v === 'object')) {
                  try { localStorage.setItem(k, JSON.stringify(v)) } catch {}
                }
              })
              fetchUsers()
              message.success('Veritabanı başarıyla yüklendi')
              setTimeout(() => window.location.reload(), 900)
            } catch (err: any) {
              message.error('Yükleme başarısız: ' + (err.response?.data?.error || err.message))
            }
          },
        })
      } catch (err: any) {
        message.error('Geçersiz JSON dosyası: ' + err.message)
      }
    }
    reader.readAsText(file)
    return false
  }

  const handleRestore = (fileName: string) => {
    Modal.confirm({
      title: 'Yedekten Geri Yükle',
      icon: <ExclamationCircleOutlined />,
      content: `${fileName} yedeğinden geri yüklemek istediğinize emin misiniz? Mevcut verilerinizin üzerine yazılacaktır.`,
      okText: 'Evet, Geri Yükle',
      okType: 'danger',
      cancelText: 'İptal',
      onOk: async () => {
        try {
          await axios.post('/api/db/restore', { fileName, kullanici: 'admin' })
          message.success('Veritabanı başarıyla geri yüklendi')
          setTimeout(() => window.location.reload(), 1000)
        } catch (err) {
          message.error('Geri yükleme başarısız')
        }
      }
    })
  }

  const handleDeleteBackup = async (fileName: string) => {
    try {
      await axios.delete(`/api/db/backups/${fileName}`)
      message.success('Yedek silindi')
      fetchStats()
    } catch (err) {
      message.error('Silme işlemi başarısız')
    }
  }

  const openJsonEditor = async () => {
    setJsonLoading(true)
    setJsonModalVisible(true)
    try {
      const res = await axios.get('/api/db/raw')
      setJsonData(res.data.content)
    } catch (err) {
      message.error('Veriler alınamadı')
      setJsonModalVisible(false)
    } finally {
      setJsonLoading(false)
    }
  }

  const saveJsonData = async () => {
    try {
      JSON.parse(jsonData) // Validate JSON
      await axios.post('/api/db/raw', { content: jsonData, kullanici: 'admin' })
      message.success('Veritabanı başarıyla güncellendi')
      setJsonModalVisible(false)
      fetchStats()
      // Her zaman users store'u senkronize et
      fetchUsers()
    } catch (err: any) {
      message.error('Geçersiz JSON formatı: ' + err.message)
    }
  }

  // --- Collection CRUD Functions ---
  const viewCollection = async (key: string) => {
    setActiveColKey(key)
    setColModalVisible(true)
    setColLoading(true)
    try {
      const res = await axios.get(`/api/collection/${key}`)
      setColData(Array.isArray(res.data) ? res.data : [res.data])
    } catch (err) {
      message.error('Koleksiyon alınamadı')
    } finally {
      setColLoading(false)
    }
  }

  const handleDeleteItem = async (item: any) => {
    if (!activeColKey) return
    const id = item.id || item.key
    if (!id) {
      message.error('Kayıt ID bulunamadı')
      return
    }
    try {
      await axios.delete(`/api/collection/${activeColKey}/${id}`)
      message.success('Kayıt silindi')
      viewCollection(activeColKey)
    } catch (err) {
      message.error('Kayıt silinemedi')
    }
  }

  const openItemEditor = (item?: any) => {
    setCurrentItem(item || null)
    setItemJson(item ? JSON.stringify(item, null, 2) : '{\n  "id": "",\n  "key": ""\n}')
    setItemModalVisible(true)
  }

  const saveItem = async () => {
    if (!activeColKey) return
    try {
      let parsed = JSON.parse(itemJson)

      // password_confirm alanını frontend tarafında da temizle
      if (activeColKey === 'users' && parsed.password_confirm !== undefined) {
        const { password_confirm, ...clean } = parsed
        parsed = clean
      }

      if (currentItem) {
        const id = currentItem.id || currentItem.key
        await axios.put(`/api/collection/${activeColKey}/${id}`, { data: parsed, kullanici: 'admin' })
      } else {
        await axios.post(`/api/collection/${activeColKey}`, { data: parsed, kullanici: 'admin' })
      }
      message.success('Kayıt kaydedildi')
      setItemModalVisible(false)
      viewCollection(activeColKey)
      fetchStats()
      // users koleksiyonu güncellendiyse store'u senkronize et
      if (activeColKey === 'users') fetchUsers()
    } catch (err: any) {
      message.error('Hata: ' + err.message)
    }
  }

  if (loading && !stats) return <div style={{ padding: 40, textAlign: 'center' }}><Spin size="large" /></div>

  return (
    <div style={{ display: 'flex', flexDirection: 'column', gap: 16 }}>
      <Row gutter={[16, 16]}>
        <Col span={16}>
          <div style={{ background: 'var(--bg-surface)', border: '1px solid var(--border-color)', borderRadius: 10, padding: 24, height: '100%' }}>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 20 }}>
              <h3 style={{ color: 'var(--text-primary)', fontSize: 14, fontWeight: 700, margin: 0, display: 'flex', alignItems: 'center', gap: 8 }}>
                <DatabaseOutlined style={{ color: '#1668dc' }} /> Veritabanı Koleksiyonları
              </h3>
              <Space>
                <Upload accept=".json,application/json" showUploadList={false} beforeUpload={handleUploadDbFileDirect}>
                  <Button icon={<CloudUploadOutlined />}>Veritabanı Yükle (.json)</Button>
                </Upload>
                <Button icon={<CodeOutlined />} onClick={openJsonEditor}>Ham JSON Düzenle</Button>
                <Button danger icon={<DeleteOutlined />} onClick={handleClearDbFromTab}>Veritabanını Temizle</Button>
                <Button icon={<ReloadOutlined />} onClick={fetchStats} type="text" />
              </Space>
            </div>
            <Table
              dataSource={stats?.collections || []}
              rowKey="key"
              size="small"
              pagination={false}
              columns={[
                { title: 'Koleksiyon Adı', dataIndex: 'key', render: (v: string) => <strong style={{ color: 'var(--text-primary)' }}>{v}</strong> },
                { title: 'Tipi', dataIndex: 'type', width: 100, render: (v: string) => <Tag color={v === 'array' ? 'blue' : 'orange'}>{v}</Tag> },
                { title: 'Kayıt Sayısı', dataIndex: 'count', width: 100, render: (v: number) => <span style={{ color: '#52c41a', fontWeight: 'bold' }}>{v}</span> },
                { title: '', key: 'actions', width: 80, render: (_: any, r: any) => (
                  <Button size="small" type="primary" ghost onClick={() => viewCollection(r.key)}>
                    İncele
                  </Button>
                )},
              ]}
            />
            <div style={{ marginTop: 16, color: 'var(--text-secondary)', fontSize: 12 }}>
              Dosya Yolu: <span style={{ fontFamily: 'monospace' }}>{stats?.dbPath}</span>
              <br />
              Boyut: {(stats?.dosyaBoyutu / 1024).toFixed(2)} KB
            </div>
          </div>
        </Col>

        <Col span={8}>
          <div style={{ background: 'var(--bg-surface)', border: '1px solid var(--border-color)', borderRadius: 10, padding: 24, height: '100%' }}>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 20 }}>
              <h3 style={{ color: 'var(--text-primary)', fontSize: 14, fontWeight: 700, margin: 0, display: 'flex', alignItems: 'center', gap: 8 }}>
                <HddOutlined style={{ color: '#722ed1' }} /> Yedekleme
              </h3>
              <Button type="primary" icon={<PlusOutlined />} size="small" onClick={handleBackup}>Yedek Al</Button>
            </div>
            
            <div style={{ maxHeight: 400, overflowY: 'auto' }}>
              {stats?.backups?.length === 0 ? (
                <div style={{ textAlign: 'center', color: 'var(--text-secondary)', padding: 20 }}>Henüz yedek bulunmuyor.</div>
              ) : (
                stats?.backups?.map((b: any) => (
                  <div key={b.name} style={{ display: 'flex', flexDirection: 'column', gap: 4, padding: '12px 0', borderBottom: '1px solid var(--border-color)' }}>
                    <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                      <span style={{ color: 'var(--text-primary)', fontWeight: 600, fontSize: 13, wordBreak: 'break-all' }}>{b.name}</span>
                      <Space size="small">
                        <Tooltip title="Geri Yükle">
                          <Button size="small" type="text" icon={<CloudUploadOutlined style={{ color: '#fa8c16' }} />} onClick={() => handleRestore(b.name)} />
                        </Tooltip>
                        <Tooltip title="İndir">
                          <Button size="small" type="text" icon={<CloudDownloadOutlined style={{ color: '#52c41a' }} />} onClick={() => window.open(`/api/db/backups/${b.name}/download`)} />
                        </Tooltip>
                        <Tooltip title="Sil">
                          <Popconfirm title="Silinecek?" onConfirm={() => handleDeleteBackup(b.name)}>
                            <Button size="small" type="text" danger icon={<DeleteOutlined />} />
                          </Popconfirm>
                        </Tooltip>
                      </Space>
                    </div>
                    <div style={{ color: 'var(--text-secondary)', fontSize: 11 }}>
                      {b.tarih} • {(b.size / 1024).toFixed(2)} KB
                    </div>
                  </div>
                ))
              )}
            </div>
          </div>
        </Col>
      </Row>

      <Modal
        title={<span><CodeOutlined /> Ham Veritabanı Düzenleyici</span>}
        open={jsonModalVisible}
        onCancel={() => setJsonModalVisible(false)}
        onOk={saveJsonData}
        width={800}
        okText="Değişiklikleri Kaydet"
        cancelText="İptal"
        styles={{ body: { padding: '16px 0' } }}
      >
        <Spin spinning={jsonLoading}>
          <div style={{ marginBottom: 12, color: '#fa8c16', fontSize: 12, padding: '0 16px' }}>
            <ExclamationCircleOutlined /> <strong>Uyarı:</strong> Bu alanda yapılan değişiklikler doğrudan veritabanına yansıyacaktır. Lütfen JSON formatının doğru olduğundan emin olun. Kaydetmeden önce otomatik yedek alınır.
          </div>
          <TextArea
            value={jsonData}
            onChange={(e) => setJsonData(e.target.value)}
            autoSize={{ minRows: 20, maxRows: 30 }}
            style={{
              fontFamily: 'monospace',
              fontSize: 13,
              backgroundColor: 'var(--bg-base)',
              color: 'var(--text-primary)',
              border: 'none',
              borderRadius: 0,
              padding: 16,
            }}
          />
        </Spin>
      </Modal>

      {/* Generic Collection View Modal */}
      <Modal
        title={<span>Koleksiyon: <strong style={{ color: '#1668dc' }}>{activeColKey}</strong></span>}
        open={colModalVisible}
        onCancel={() => setColModalVisible(false)}
        footer={null}
        width={900}
        styles={{ body: { padding: '16px', maxHeight: '70vh', overflowY: 'auto' } }}
      >
        <div style={{ marginBottom: 16, display: 'flex', justifyContent: 'flex-end' }}>
          <Button type="primary" icon={<PlusOutlined />} onClick={() => openItemEditor()}>
            Yeni Kayıt Ekle
          </Button>
        </div>
        <Table
          loading={colLoading}
          dataSource={colData || []}
          rowKey={(r: any) => r.id || r.key || Math.random().toString()}
          size="small"
          pagination={{ pageSize: 10 }}
          columns={[
            { title: 'ID', key: 'id', width: 120, render: (_: any, r: any) => <Tag>{r.id || r.key || 'YOK'}</Tag> },
            { title: 'İçerik Özeti', key: 'content', render: (_: any, r: any) => (
                <div style={{ color: 'var(--text-secondary)', fontSize: 11, fontFamily: 'monospace', whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis', maxWidth: 450 }}>
                  {JSON.stringify(r).substring(0, 100)}...
                </div>
            )},
            { title: 'İşlemler', key: 'actions', width: 100, render: (_: any, r: any) => (
                <Space size="small">
                  <Button size="small" type="text" icon={<EditOutlined style={{ color: '#1668dc' }} />} onClick={() => openItemEditor(r)} />
                  <Popconfirm title="Kayıt silinecek, emin misiniz?" onConfirm={() => handleDeleteItem(r)}>
                    <Button size="small" type="text" danger icon={<DeleteOutlined />} />
                  </Popconfirm>
                </Space>
            )}
          ]}
        />
      </Modal>

      {/* Generic Item Edit Modal */}
      <Modal
        title={currentItem ? 'Kayıt Düzenle' : 'Yeni Kayıt'}
        open={itemModalVisible}
        onCancel={() => setItemModalVisible(false)}
        onOk={saveItem}
        okText="Kaydet"
        cancelText="İptal"
        width={700}
      >
        <div style={{ marginBottom: 8, color: 'var(--text-secondary)', fontSize: 12 }}>
          Bu kaydı JSON formatında düzenleyin. Eğer <Tag>id</Tag> veya <Tag>key</Tag> alanlarını değiştirirseniz yeni bir kayıt olarak algılanabilir (sadece string/sayı kullanın).
        </div>
        <TextArea
          value={itemJson}
          onChange={(e) => setItemJson(e.target.value)}
          autoSize={{ minRows: 15, maxRows: 25 }}
          style={{ fontFamily: 'monospace', backgroundColor: 'var(--bg-base)', color: 'var(--text-primary)' }}
        />
      </Modal>
    </div>
  )
}

/* ─── Main AdminPage ─────────────────────────────────────── */
export default function AdminPage() {
  const { users, setUsers } = useUsersStore()
  const activeUsers = users.filter(u => u.active).length

  return (
    <div className="fade-in">
      <div className="page-header">
        <div>
          <h1 className="page-header__title">
            <SettingOutlined style={{ color: '#1668dc' }} /> Yönetim Paneli
          </h1>
          <p className="page-header__subtitle">Kullanıcı, rol, büro ve sistem yönetimi</p>
        </div>
      </div>

      {/* Summary Cards */}
      <Row gutter={[16, 16]} style={{ marginBottom: 24 }}>
        {[
          { label: 'Toplam Kullanıcı', value: users.length, icon: <UserOutlined />, color: '#1668dc' },
          { label: 'Aktif Kullanıcı', value: activeUsers, icon: <CheckCircleOutlined />, color: '#52c41a' },
          { label: 'Pasif Kullanıcı', value: users.length - activeUsers, icon: <StopOutlined />, color: 'var(--text-secondary)' },
          { label: 'Büro Sayısı', value: Object.keys(BUREAUS).length, icon: <BankOutlined />, color: '#722ed1' },
        ].map(c => (
          <Col xs={12} lg={6} key={c.label}>
            <div
              className="stat-card"
              style={{ '--card-accent': c.color, '--card-accent-bg': `${c.color}18` } as React.CSSProperties}
            >
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                <div>
                  <div className="stat-card__value" style={{ color: c.color }}>{c.value}</div>
                  <div className="stat-card__label">{c.label}</div>
                </div>
                <div className="stat-card__icon">{c.icon}</div>
              </div>
            </div>
          </Col>
        ))}
      </Row>

      {/* Tabs */}
      <Tabs
        defaultActiveKey="users"
        items={[
          {
            key: 'users',
            label: <span><UserOutlined /> Kullanıcılar ({users.length})</span>,
            children: <UsersTab users={users} setUsers={setUsers} />,
          },
          {
            key: 'roles',
            label: <span><SafetyCertificateOutlined /> Roller & İzinler</span>,
            children: <RolesTab users={users} />,
          },
          {
            key: 'bureaus',
            label: <span><BankOutlined /> Bürolar</span>,
            children: <BureausTab users={users} />,
          },
          {
            key: 'lists',
            label: <span><DatabaseOutlined /> Listeler</span>,
            children: <ListsTab />,
          },
          {
            key: 'system',
            label: <span><SettingOutlined /> Sistem Ayarları</span>,
            children: <SystemTab users={users} />,
          },
          {
            key: 'database',
            label: <span><HddOutlined /> Veritabanı Yönetimi</span>,
            children: <DatabaseManagementTab />,
          },
          {
            key: 'logs',
            label: <span><SafetyCertificateOutlined /> Sistem Günlükleri</span>,
            children: <LogsTab />,
          },
        ]}
      />
    </div>
  )
}
