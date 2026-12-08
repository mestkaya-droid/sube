import React from 'react'
import { Card, Empty, Tag } from 'antd'

interface AISectionPlaceholderProps {
  title: string
  subtitle?: string
  icon?: React.ReactNode
}

export default function AISectionPlaceholder({ title, subtitle, icon }: AISectionPlaceholderProps) {
  return (
    <div className="fade-in" style={{ padding: 4 }}>
      <Card
        size="small"
        style={{ borderTop: '3px solid #52c41a' }}
        title={
          <div style={{ display: 'flex', alignItems: 'center', gap: 10 }}>
            {icon}
            <span style={{ fontWeight: 700, fontSize: 16 }}>{title}</span>
            <Tag color="green">AI — Adli İşlemler Büro Amirliği</Tag>
          </div>
        }
      >
        <div style={{ padding: '48px 16px' }}>
          <Empty
            description={
              <div style={{ display: 'flex', flexDirection: 'column', gap: 4 }}>
                <span style={{ fontWeight: 600, fontSize: 15 }}>{title}</span>
                {subtitle && <span style={{ opacity: 0.75, fontSize: 13 }}>{subtitle}</span>}
              </div>
            }
          />
        </div>
      </Card>
    </div>
  )
}
