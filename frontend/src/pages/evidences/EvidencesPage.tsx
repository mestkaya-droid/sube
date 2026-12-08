import React from 'react'
import { SafetyOutlined } from '@ant-design/icons'

export default function EvidencesPage() {
  return (
    <div className="fade-in">
      <div className="page-header">
        <h1 className="page-header__title"><SafetyOutlined style={{ color: '#1668dc' }} /> Dijital Delil Takibi</h1>
      </div>
      <div style={{ background: 'var(--bg-surface)', border: '1px solid var(--border-color)', borderRadius: 12, padding: 32, textAlign: 'center', color: 'var(--text-secondary)' }}>
        Dijital delil yönetimi modülü
      </div>
    </div>
  )
}
