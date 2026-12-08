import React, { useState, useMemo } from 'react'
import { UserOutlined, LockOutlined } from '@ant-design/icons'
import { useAuthStore, useUsersStore, isUserAdmin } from '../store'
import { Descriptions, Avatar, Button, Form, Input, message, Divider } from 'antd'
import ProfileActivityStats from './ProfileActivityStats'

export default function ProfilePage() {
  const user = useAuthStore(s => s.user)
  const { users, setUsers } = useUsersStore()
  const [form] = Form.useForm()
  const [loading, setLoading] = useState(false)

  const bureauText = useMemo(() => {
    if (!user) return '-'
    if (typeof user.bureau === 'string' && user.bureau.trim()) return user.bureau
    if (user.bureau && typeof user.bureau === 'object') {
      const bObj = user.bureau as any
      if (bObj.name && typeof bObj.name === 'string' && bObj.name.trim()) return bObj.name
      if (bObj.short_name && typeof bObj.short_name === 'string' && bObj.short_name.trim()) return bObj.short_name
      if (bObj.id && typeof bObj.id === 'string' && bObj.id.trim()) return bObj.id
    }
    return isUserAdmin(user) ? 'Tüm Şube (Yönetici)' : 'Genel'
  }, [user])

  const roleText = useMemo(() => {
    if (!user) return '-'
    const r0 = user.roles?.[0]
    if (r0 && typeof r0 === 'object' && r0.display_name) return r0.display_name
    if (typeof user.role === 'string' && user.role) {
      if (user.role === 'admin') return 'Yönetici'
      if (user.role === 'chief') return 'Büro Amiri'
      if (user.role === 'officer') return 'Personel'
      return user.role
    }
    if (typeof (user as any).role === 'object' && (user as any).role?.name) return (user as any).role.name
    return isUserAdmin(user) ? 'Yönetici' : 'Kullanıcı'
  }, [user])

  const handleChangePassword = async (values: any) => {
    if (values.newPassword !== values.confirmPassword) {
      message.error('Yeni şifreler eşleşmiyor!');
      return;
    }
    setLoading(true);
    
    // Geçerli kullanıcıyı state'den bul
    const currentUserIndex = users.findIndex(u => u.username === user?.username || u.sicil_no === user?.sicil_no);
    
    if (currentUserIndex === -1) {
      message.error('Kullanıcı bulunamadı.');
      setLoading(false);
      return;
    }

    const targetUser = users[currentUserIndex];

    // Eski şifreyi doğrula
    if (targetUser.password && targetUser.password !== values.oldPassword) {
      // Eğer şifresi daha önce atanmamışsa veya 123 ise, eski şifre 123 veya tanımsız olabilir
      if (!(values.oldPassword === '123' && (!targetUser.password || targetUser.password === '123'))) {
        message.error('Eski şifreniz yanlış!');
        setLoading(false);
        return;
      }
    }

    // Yeni şifreyi ayarla ve kaydet
    const updatedUsers = [...users];
    updatedUsers[currentUserIndex] = { ...targetUser, password: values.newPassword };
    
    await setUsers(updatedUsers);
    
    message.success('Şifreniz başarıyla değiştirildi.');
    form.resetFields();
    setLoading(false);
  }

  return (
    <div className="fade-in">
      <div className="page-header">
        <h1 className="page-header__title"><UserOutlined style={{ color: '#1668dc' }} /> Profil</h1>
      </div>
      <div style={{ display: 'flex', gap: 24, alignItems: 'flex-start', flexWrap: 'wrap' }}>
      <div style={{ background: 'var(--bg-surface)', border: '1px solid var(--border-color)', borderRadius: 12, padding: 32, maxWidth: 600, flex: '0 1 600px' }}>
        <div style={{ display: 'flex', alignItems: 'center', gap: 16, marginBottom: 24 }}>
          <Avatar size={64} style={{ background: '#1668dc', fontSize: 24, fontWeight: 700 }}>
            {user?.full_name?.charAt(0) ?? 'U'}
          </Avatar>
          <div>
            <div style={{ color: 'var(--text-primary)', fontSize: 18, fontWeight: 700 }}>{user?.full_name}</div>
            <div style={{ color: 'var(--text-secondary)', fontSize: 13 }}>{bureauText}</div>
          </div>
        </div>
        <Descriptions
          bordered
          size="small"
          styles={{ label: { background: 'var(--bg-elevated)', color: 'var(--text-secondary)' }, content: { background: 'var(--bg-surface)', color: 'var(--text-primary)' } }}
        >
          <Descriptions.Item label="Kullanıcı Adı" span={2}>{user?.username || '-'}</Descriptions.Item>
          <Descriptions.Item label="Sicil No" span={2}>{user?.sicil_no || '-'}</Descriptions.Item>
          <Descriptions.Item label="E-Posta" span={2}>{user?.email || '-'}</Descriptions.Item>
          <Descriptions.Item label="Büro" span={2}>{bureauText}</Descriptions.Item>
          <Descriptions.Item label="Rol" span={2}>{roleText}</Descriptions.Item>
        </Descriptions>

        <Divider style={{ borderColor: 'var(--border-color)', margin: '32px 0' }} />

        <div style={{ maxWidth: 400 }}>
          <h2 style={{ color: 'var(--text-primary)', fontSize: 16, marginBottom: 16 }}><LockOutlined /> Şifre Değiştir</h2>
          <Form form={form} layout="vertical" onFinish={handleChangePassword}>
            <Form.Item name="oldPassword" label={<span style={{ color: 'var(--text-secondary)' }}>Mevcut Şifre</span>} rules={[{ required: true, message: 'Mevcut şifrenizi girin' }]}>
              <Input.Password placeholder="Mevcut şifreniz..." style={{ background: 'var(--bg-base)', color: 'var(--text-primary)', borderColor: 'var(--border-color)' }} />
            </Form.Item>
            <Form.Item name="newPassword" label={<span style={{ color: 'var(--text-secondary)' }}>Yeni Şifre</span>} rules={[{ required: true, message: 'Yeni şifrenizi girin' }]}>
              <Input.Password placeholder="Yeni şifreniz..." style={{ background: 'var(--bg-base)', color: 'var(--text-primary)', borderColor: 'var(--border-color)' }} />
            </Form.Item>
            <Form.Item name="confirmPassword" label={<span style={{ color: 'var(--text-secondary)' }}>Yeni Şifre (Tekrar)</span>} rules={[{ required: true, message: 'Yeni şifrenizi tekrar girin' }]}>
              <Input.Password placeholder="Yeni şifrenizi doğrulayın..." style={{ background: 'var(--bg-base)', color: 'var(--text-primary)', borderColor: 'var(--border-color)' }} />
            </Form.Item>
            <Form.Item>
              <Button type="primary" htmlType="submit" loading={loading} style={{ background: '#52c41a', borderColor: '#52c41a' }}>
                Şifreyi Güncelle
              </Button>
            </Form.Item>
          </Form>
        </div>
      </div>
      <ProfileActivityStats
        kullanici={user?.full_name}
        sicil={user?.sicil_no}
        username={user?.username}
      />
      </div>
    </div>
  )
}
