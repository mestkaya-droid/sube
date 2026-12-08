import React from 'react'
import { FileTextOutlined } from '@ant-design/icons'

export default function DocumentsPage() {
  return (
    <div className="fade-in">
      <div className="page-header">
        <h1 className="page-header__title"><FileTextOutlined style={{ color: '#1668dc' }} /> Evrak Yönetimi</h1>
      </div>
      <div style={{ background: 'var(--bg-surface)', border: '1px solid var(--border-color)', borderRadius: 12, padding: 32, textAlign: 'center', color: 'var(--text-secondary)' }}>
        Evrak listesi yükleniyor...
      </div>
    </div>
  )
}
