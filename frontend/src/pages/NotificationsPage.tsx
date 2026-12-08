import React, { useState, useEffect } from 'react'
import { 
  BellOutlined, PlusOutlined, DeleteOutlined, 
  CheckCircleOutlined, UserOutlined, WarningOutlined 
} from '@ant-design/icons'
import { Button, List, Avatar, Modal, Form, Select, Input, Tag, Space, message, Typography, Popconfirm } from 'antd'
import axios from 'axios'
import dayjs from 'dayjs'
import { useAuthStore, useUsersStore } from '../store'

const { Option } = Select
const { Text } = Typography

export interface NotificationRecord {
  id: string
  sender: string
  recipient: string // 'Herkese', 'Admin', veya kişi adı
  type: string
  message: string
  date: string
  readBy: string[] // Okuyan kişilerin listesi
}

export default function NotificationsPage() {
  const { user } = useAuthStore()
  const { users } = useUsersStore()
  
  const userRole = (user as any)?.role || user?.roles?.[0]?.name
  const isAdmin = userRole === 'admin'
  const isChief = userRole === 'chief' || userRole === 'buro_amiri'
  const canBroadcast = isAdmin || isChief

  const [data, setData] = useState<NotificationRecord[]>([])
  const [isModalOpen, setIsModalOpen] = useState(false)
  const [form] = Form.useForm()

  const fetchNotifications = async () => {
    try {
      const res = await axios.get('/api/data/notifications')
      if (Array.isArray(res.data)) {
        setData(res.data)
      }
    } catch (error) {
      console.error('Bildirimler alınamadı', error)
    }
  }

  useEffect(() => {
    fetchNotifications()
    const interval = setInterval(fetchNotifications, 5000)
    return () => clearInterval(interval)
  }, [])

  const handleSend = async (values: any) => {
    // Alıcıları diziye çevir (çoklu seçim olduğu için)
    const recipients = Array.isArray(values.recipient) ? values.recipient : [values.recipient]
    let newNotifs: NotificationRecord[] = []

    // Eğer 'Herkese' seçiliyse, tek bir Herkese bildirimi yeterli
    if (recipients.includes('Herkese')) {
      newNotifs.push({
        id: String(Math.random()),
        sender: user?.full_name || 'Bilinmeyen',
        recipient: 'Herkese',
        type: values.type,
        message: values.message,
        date: dayjs().format('DD.MM.YYYY HH:mm'),
        readBy: []
      })
    } else {
      // Seçilen her kişi/rol için ayrı bildirim oluştur
      recipients.forEach((rec: string) => {
        newNotifs.push({
          id: String(Math.random()),
          sender: user?.full_name || 'Bilinmeyen',
          recipient: rec,
          type: values.type,
          message: values.message,
          date: dayjs().format('DD.MM.YYYY HH:mm'),
          readBy: []
        })
      })
    }

    const updated = [...newNotifs, ...data]
    try {
      await axios.post('/api/data/notifications', updated)
      setData(updated)
      message.success('Bildirim başarıyla gönderildi.')
      setIsModalOpen(false)
      form.resetFields()
      
      // Diğer sekmelerde / layout'ta anlık güncellenmesi için event fırlat
      window.dispatchEvent(new Event('notifications_updated'))
    } catch (err) {
      message.error('Bildirim gönderilemedi.')
    }
  }

  const handleMarkAsRead = async (id: string) => {
    const updated = data.map(n => {
      if (n.id === id) {
        return { ...n, readBy: [...(n.readBy || []), user?.full_name || ''] }
      }
      return n
    })
    try {
      await axios.post('/api/data/notifications', updated)
      setData(updated)
      window.dispatchEvent(new Event('notifications_updated'))
    } catch (err) {
      message.error('Okundu işaretlenemedi.')
    }
  }

  const handleDelete = async (id: string) => {
    const updated = data.filter(n => n.id !== id)
    try {
      await axios.post('/api/data/notifications', updated)
      setData(updated)
      message.success('Bildirim silindi.')
      window.dispatchEvent(new Event('notifications_updated'))
    } catch (err) {
      message.error('Bildirim silinemedi.')
    }
  }

  // Kullanıcıya ait bildirimleri filtrele
  const myNotifications = data.filter(n => 
    n.recipient === user?.full_name || 
    n.recipient === 'Herkese' || 
    (n.recipient === 'Admin' && isAdmin) ||
    (n.recipient === 'Büro Amiri' && isChief) ||
    n.sender === user?.full_name // Kendi gönderdiklerini de görsün
  )

  const getTypeColor = (type: string) => {
    switch(type) {
      case 'Duyuru': return 'blue'
      case 'Uyarı': return 'volcano'
      case 'Hata Bildirimi': return 'red'
      case 'İstek/Talep': return 'green'
      default: return 'default'
    }
  }

  const getIcon = (type: string) => {
    if (type === 'Uyarı' || type === 'Hata Bildirimi') return <WarningOutlined />
    return <BellOutlined />
  }

  return (
    <div className="fade-in">
      <div className="page-header" style={{ display: 'flex', justifyContent: 'space-between', flexWrap: 'wrap', gap: 16 }}>
        <div>
          <h1 className="page-header__title"><BellOutlined style={{ color: '#1668dc' }} /> Bildirim Merkezi</h1>
          <p className="page-header__subtitle">Sistem içi iletişim, duyuru ve talepler</p>
        </div>
        <Button type="primary" icon={<PlusOutlined />} onClick={() => setIsModalOpen(true)}>
          Yeni Bildirim Gönder
        </Button>
      </div>

      <div style={{ background: 'var(--bg-surface)', border: '1px solid var(--border-color)', borderRadius: 8, padding: 24 }}>
        <List
          itemLayout="horizontal"
          dataSource={myNotifications}
          locale={{ emptyText: 'Henüz hiçbir bildiriminiz bulunmuyor.' }}
          renderItem={(item) => {
            const isRead = item.readBy?.includes(user?.full_name || '')
            const isMine = item.sender === user?.full_name

            return (
              <List.Item
                style={{ 
                  background: isRead ? 'transparent' : 'rgba(22, 104, 220, 0.10)', 
                  borderRadius: 6, 
                  padding: '12px 16px',
                  marginBottom: 8,
                  border: isRead ? '1px solid var(--border-color)' : '1px solid rgba(22, 104, 220, 0.35)'
                }}
                actions={[
                  !isRead && !isMine && (
                    <Button type="link" size="small" icon={<CheckCircleOutlined />} onClick={() => handleMarkAsRead(item.id)}>
                      Okundu
                    </Button>
                  ),
                  (isMine || isAdmin) && (
                    <Popconfirm title="Bildirimi silmek istediğinize emin misiniz?" onConfirm={() => handleDelete(item.id)}>
                      <Button type="text" danger size="small" icon={<DeleteOutlined />} />
                    </Popconfirm>
                  )
                ].filter(Boolean) as any}
              >
                <List.Item.Meta
                  avatar={<Avatar icon={getIcon(item.type)} style={{ background: isRead ? 'var(--text-muted)' : '#1668dc' }} />}
                  title={
                    <Space wrap>
                      <Text strong style={{ color: 'var(--text-primary)' }}>{item.sender}</Text>
                      <span style={{ color: 'var(--text-secondary)', fontSize: 12 }}>{item.recipient === 'Herkese' ? '→ Herkese' : `→ ${item.recipient}`}</span>
                      <Tag color={getTypeColor(item.type)}>{item.type}</Tag>
                      {!isRead && !isMine && <Tag color="error">Yeni</Tag>}
                      <span style={{ color: 'var(--text-secondary)', fontSize: 12, marginLeft: 8 }}>{item.date}</span>
                    </Space>
                  }
                  description={<div style={{ color: isRead ? 'var(--text-secondary)' : 'var(--text-primary)', marginTop: 4, whiteSpace: 'pre-wrap' }}>{item.message}</div>}
                />
              </List.Item>
            )
          }}
        />
      </div>

      <Modal
        title={<span><PlusOutlined style={{ color: '#1668dc', marginRight: 8 }}/> Yeni Bildirim Gönder</span>}
        open={isModalOpen}
        onCancel={() => { setIsModalOpen(false); form.resetFields() }}
        onOk={() => form.submit()}
        okText="Gönder"
        cancelText="İptal"
      >
        <Form form={form} layout="vertical" onFinish={handleSend} style={{ marginTop: 16 }}>
          <Form.Item name="recipient" label="Alıcı" rules={[{ required: true, message: 'Lütfen en az bir alıcı seçin' }]}>
            <Select mode="multiple" placeholder="Kime gönderilecek? (Birden fazla seçebilirsiniz)" showSearch maxTagCount="responsive">
              {canBroadcast && <Option value="Herkese" style={{ fontWeight: 'bold', color: '#1668dc' }}>📣 Tüm Personel (Herkese)</Option>}
              <Option value="Admin" style={{ fontWeight: 'bold', color: '#d9363e' }}>🛡️ Sistem Yöneticisi (Admin)</Option>
              <Option value="Büro Amiri" style={{ fontWeight: 'bold', color: '#fa8c16' }}>👮 Büro Amiri</Option>
              {canBroadcast && users.filter(u => u.full_name !== user?.full_name).map(u => (
                <Option key={u.full_name} value={u.full_name}>👤 {u.full_name}</Option>
              ))}
            </Select>
          </Form.Item>
          
          <Form.Item name="type" label="Bildirim Türü" rules={[{ required: true, message: 'Lütfen tür seçin' }]}>
            <Select placeholder="Tür seçin">
              {canBroadcast && <Option value="Duyuru">Duyuru</Option>}
              {canBroadcast && <Option value="Uyarı">Uyarı</Option>}
              <Option value="İstek/Talep">İstek / Talep</Option>
              <Option value="Hata Bildirimi">Hata Bildirimi</Option>
              <Option value="Eksiklik">Eksiklik</Option>
              <Option value="Diğer">Diğer</Option>
            </Select>
          </Form.Item>

          <Form.Item name="message" label="Mesajınız" rules={[{ required: true, message: 'Lütfen mesajınızı yazın' }]}>
            <Input.TextArea rows={4} placeholder="İletmek istediğiniz mesaj..." />
          </Form.Item>
        </Form>
      </Modal>
    </div>
  )
}
