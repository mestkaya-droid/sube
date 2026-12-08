import React from 'react'
import { Result, Button } from 'antd'
import { BuildOutlined } from '@ant-design/icons'
import { useNavigate } from 'react-router-dom'
import { BUREAUS } from '../constants'

interface Props {
  bureauId: keyof typeof BUREAUS
}

export default function BureauPlaceholder({ bureauId }: Props) {
  const navigate = useNavigate()
  const bureau = BUREAUS[bureauId]

  return (
    <div className="fade-in">
      <div style={{
        display: 'flex',
        flexDirection: 'column',
        alignItems: 'center',
        justifyContent: 'center',
        minHeight: 500,
        gap: 24,
      }}>
        <div style={{
          width: 80,
          height: 80,
          borderRadius: 20,
          background: `${bureau.color}20`,
          border: `2px solid ${bureau.color}40`,
          display: 'flex',
          alignItems: 'center',
          justifyContent: 'center',
          fontSize: 32,
        }}>
          <BuildOutlined style={{ color: bureau.color }} />
        </div>

        <div style={{ textAlign: 'center' }}>
          <h2 style={{ color: 'var(--text-primary)', fontSize: 22, fontWeight: 700, margin: 0 }}>
            {bureau.short} — {bureau.name}
          </h2>
          <p style={{ color: 'var(--text-secondary)', marginTop: 8, fontSize: 14 }}>
            Bu büronun özel modülü henüz geliştirme aşamasında.
          </p>
        </div>

        <div style={{
          background: 'var(--bg-surface)',
          border: '1px solid var(--border-color)',
          borderRadius: 12,
          padding: '20px 32px',
          textAlign: 'center',
          maxWidth: 400,
        }}>
          <div style={{ color: '#faad14', fontWeight: 600, marginBottom: 8 }}>
            🚧 Yakında
          </div>
          <p style={{ color: 'var(--text-secondary)', fontSize: 13, margin: 0 }}>
            Bu büronun iş akışı, özel form alanları ve istatistik modülü planlama aşamasına göre
            sıradaki sprint'te tamamlanacak.
          </p>
        </div>

        <div style={{ display: 'flex', gap: 12 }}>
          <Button
            type="primary"
            onClick={() => navigate('/cases?bureau=' + bureauId.toLowerCase())}
          >
            {bureau.short} SUÇLARINI Görüntüle
          </Button>
          <Button onClick={() => navigate('/dashboard')}>
            Dashboard'a Dön
          </Button>
        </div>
      </div>
    </div>
  )
}
