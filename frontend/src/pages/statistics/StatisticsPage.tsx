import React from 'react'
import { BarChartOutlined } from '@ant-design/icons'

export default function StatisticsPage() {
  return (
    <div className="fade-in">
      <div className="page-header">
        <h1 className="page-header__title"><BarChartOutlined style={{ color: '#1668dc' }} /> İstatistik ve Raporlama</h1>
      </div>
      <div style={{ background: 'var(--bg-surface)', border: '1px solid var(--border-color)', borderRadius: 12, padding: 32, textAlign: 'center', color: 'var(--text-secondary)' }}>
        İstatistik modülü yükleniyor...
      </div>
    </div>
  )
}
