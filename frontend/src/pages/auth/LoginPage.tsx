import React, { useState } from 'react'
import { Form, Input, Button, Checkbox, message } from 'antd'
import { UserOutlined, LockOutlined, EyeInvisibleOutlined, EyeTwoTone } from '@ant-design/icons'
import { useNavigate } from 'react-router-dom'
import { useAuthStore, useUsersStore, getUserDefaultPath } from '../../store'
import { BUREAUS } from '../../constants'
import axios from 'axios'

export default function LoginPage() {
  const navigate = useNavigate()
  const { login } = useAuthStore()
  const [loading, setLoading] = useState(false)

  const onFinish = async (values: { username: string; password: string }) => {
    setLoading(true)

    let serverUsers: any[] = []
    
    try {
      // Her zaman kesin olarak arka plandan (veritabanından) çek
      const res = await axios.get('/api/users')
      if (Array.isArray(res.data) && res.data.length > 0) {
        serverUsers = res.data
        // Store'daki setUsers() fonksiyonunu çağırma, çünkü o DB'ye geri yazıyor (üzerine yazma riski)
        // Sadece Zustand'ın lokal state'ini güncelle
        useUsersStore.setState({ users: serverUsers })
      } else {
        // Hata/boş gelirse cache'ten dene
        serverUsers = useUsersStore.getState().users
      }
    } catch (e) {
      console.error("Kullanıcılar veritabanından çekilemedi, cache kullanılıyor:", e)
      serverUsers = useUsersStore.getState().users
    }

    const user = serverUsers.find((u: any) => u.username === values.username || u.sicil_no === values.username)

    if (serverUsers.length === 0) {
      message.error('Sunucuya bağlanılamadı. Ağ bağlantınızı kontrol edin.')
      setLoading(false)
      return
    }

    if (user && user.active && values.password === (user.password || '123')) {
      const bureauData = BUREAUS[user.bureau as keyof typeof BUREAUS]
      const authUser = {
        id: user.id,
        username: user.username,
        full_name: user.full_name,
        sicil_no: user.sicil_no,
        email: user.email,
        bureau_id: user.bureau,
        bureau: { id: user.bureau, name: bureauData?.name || user.bureau, short_name: bureauData?.short || user.bureau, color: bureauData?.color || '#8c6e4b', is_active: true },
        allowed_bureaus: Array.isArray(user.allowed_bureaus) ? user.allowed_bureaus : [],
        role: user.role,
        roles: [{ id: 1, name: user.role, display_name: user.role, level: 5 }],
        is_active: true,
      }

      login(authUser as any, 'mock-jwt-token')
      message.success('Giriş başarılı')
      navigate(getUserDefaultPath(authUser))
    } else {
      if (user && !user.active) {
        message.error('Hesabınız pasife alınmış. Lütfen yöneticiyle iletişime geçin.')
      } else {
        message.error('Kullanıcı adı veya şifre hatalı')
      }
    }
    setLoading(false)
  }

  return (
    <div
      style={{
        minHeight: '100vh',
        background: 'var(--bg-base)',
        display: 'flex',
        alignItems: 'center',
        justifyContent: 'center',
        position: 'relative',
        overflow: 'hidden',
      }}
    >
      {/* Background grid */}
      <div
        style={{
          position: 'absolute',
          inset: 0,
          backgroundImage: `
            linear-gradient(rgba(22, 104, 220, 0.03) 1px, transparent 1px),
            linear-gradient(90deg, rgba(22, 104, 220, 0.03) 1px, transparent 1px)
          `,
          backgroundSize: '40px 40px',
        }}
      />
      {/* Glow */}
      <div
        style={{
          position: 'absolute',
          top: '30%',
          left: '50%',
          transform: 'translate(-50%, -50%)',
          width: 600,
          height: 600,
          background: 'radial-gradient(circle, rgba(22, 104, 220, 0.08) 0%, transparent 70%)',
          pointerEvents: 'none',
        }}
      />

      <div style={{ position: 'relative', width: 420 }}>
        {/* Logo / Header */}
        <div style={{ textAlign: 'center', marginBottom: 32 }}>
          <div
            style={{
              width: 64,
              height: 64,
              background: 'linear-gradient(135deg, #1668dc, #003d99)',
              borderRadius: 16,
              display: 'flex',
              alignItems: 'center',
              justifyContent: 'center',
              fontSize: 24,
              fontWeight: 800,
              color: '#fff',
              margin: '0 auto 16px',
              boxShadow: '0 8px 24px rgba(22, 104, 220, 0.4)',
            }}
          >
            ŞY
          </div>
          <h1 style={{ color: 'var(--text-primary)', fontSize: 20, fontWeight: 700, margin: 0 }}>
            Şube Yönetim Sistemi
          </h1>
          <p style={{ color: 'var(--text-secondary)', fontSize: 13, marginTop: 4 }}>
            Siber Suçlarla Mücadele Şube Müdürlüğü
          </p>
        </div>

        {/* Login Card */}
        <div
          style={{
            background: 'var(--bg-surface)',
            border: '1px solid var(--border-color)',
            borderRadius: 12,
            padding: '32px',
            boxShadow: '0 16px 48px rgba(0,0,0,0.6)',
          }}
        >
          <h2 style={{ color: 'var(--text-primary)', fontSize: 16, fontWeight: 600, marginBottom: 24 }}>
            Sisteme Giriş
          </h2>

          <Form
            name="login"
            onFinish={onFinish}
            layout="vertical"
            size="large"
          >
            <Form.Item
              name="username"
              label={<span style={{ color: 'var(--text-secondary)', fontSize: 13 }}>Kullanıcı Adı</span>}
              rules={[{ required: true, message: 'Kullanıcı adı zorunlu' }]}
            >
              <Input
                prefix={<UserOutlined style={{ color: 'var(--text-muted)' }} />}
                placeholder="Kullanıcı adı"
                style={{
                  background: 'var(--bg-elevated)',
                  border: '1px solid var(--border-color)',
                  borderRadius: 6,
                  color: 'var(--text-primary)',
                }}
              />
            </Form.Item>

            <Form.Item
              name="password"
              label={<span style={{ color: 'var(--text-secondary)', fontSize: 13 }}>Şifre</span>}
              rules={[{ required: true, message: 'Şifre zorunlu' }]}
            >
              <Input.Password
                prefix={<LockOutlined style={{ color: 'var(--text-muted)' }} />}
                placeholder="Şifre"
                iconRender={(visible) =>
                  visible ? (
                    <EyeTwoTone twoToneColor="#1668dc" />
                  ) : (
                    <EyeInvisibleOutlined style={{ color: 'var(--text-muted)' }} />
                  )
                }
                style={{
                  background: 'var(--bg-elevated)',
                  border: '1px solid var(--border-color)',
                  borderRadius: 6,
                  color: 'var(--text-primary)',
                }}
              />
            </Form.Item>

            <div style={{ display: 'flex', justifyContent: 'space-between', marginBottom: 20, alignItems: 'center' }}>
              <Checkbox style={{ color: 'var(--text-secondary)', fontSize: 12 }}>Beni hatırla</Checkbox>
              <Button type="link" style={{ padding: 0, fontSize: 12, color: '#4096ff' }}>
                Şifremi unuttum
              </Button>
            </div>

            <Form.Item>
              <Button
                type="primary"
                htmlType="submit"
                block
                loading={loading}
                style={{
                  height: 44,
                  fontSize: 14,
                  fontWeight: 600,
                  background: 'linear-gradient(135deg, #1668dc, #0052cc)',
                  border: 'none',
                  borderRadius: 6,
                  boxShadow: '0 4px 12px rgba(22, 104, 220, 0.4)',
                }}
              >
                Giriş Yap
              </Button>
            </Form.Item>
          </Form>
        </div>

        <p style={{ textAlign: 'center', color: 'var(--text-muted)', fontSize: 11, marginTop: 20 }}>
          © 2026 Siber Suçlarla Mücadele Şube Müdürlüğü — Gizlilik Dereceli Sistem
        </p>
      </div>
    </div>
  )
}
