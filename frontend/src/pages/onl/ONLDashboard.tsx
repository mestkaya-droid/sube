import React, { useState, useEffect } from 'react'
import { Row, Col, Card, Statistic, Table, Tag, Progress, Badge, Modal, InputNumber } from 'antd'
import { useNavigate } from 'react-router-dom'
import ReactECharts from 'echarts-for-react'
import axios from 'axios'
import dayjs from 'dayjs'
import { fetchCollectionData } from '../../utils/dataCache'
import { useThemeColors } from '../../utils/themeColors'
import {
  RadarChartOutlined,
  EyeOutlined,
  FileTextOutlined,
  StopOutlined,
  TeamOutlined,
  RiseOutlined,
} from '@ant-design/icons'

const akibetColor: Record<string, string> = {
  'Gözaltı': 'orange', 'Tutuklandı': 'red', 'Adli Kontrol': 'purple',
  'Serbest Bırakıldı': 'default', 'İdari Para Cezası': 'gold', 'Devam Ediyor': 'blue',
  'Tutuklu': 'red', 'Serbest': 'default', 'Gönderildi': 'green',
}

export default function ONLDashboard() {
  const tc = useThemeColors()
  const navigate = useNavigate()
  
  const [stats, setStats] = useState({
    resen: 0,
    evrak: 0,
    engelleme: 0,
  })
  const [recentResen, setRecentResen] = useState<any[]>([])
  const [kontrolEdilenCount, setKontrolEdilenCount] = useState(0)

  // Chart states
  const [pieData, setPieData] = useState<any[]>([])
  const [barData, setBarData] = useState<number[]>([0,0,0,0,0,0,0])

  useEffect(() => {
    let active = true
    const loadData = async () => {
      if (typeof document !== 'undefined' && document.hidden) return // Sekme arka plandaysa yoklama yapma
      try {
        // Sunucu taraflı SQL sorguları: tüm koleksiyon yerine sadece 5 satır ve özet istatistikler çekilir
        const [resenQuery, pieQuery, evrakQuery, engellemeQuery, kontrolQuery] = await Promise.all([
          axios.get('/api/query/onl_resen_data', { params: { page: 1, size: 5, sort: 'd1', order: 'desc' } }).catch(() => null),
          axios.get('/api/query/onl_resen_data/group', { params: { field: 'suc_konusu' } }).catch(() => null),
          axios.get('/api/query/onl_evrak_data', { params: { page: 1, size: 1 } }).catch(() => null),
          axios.get('/api/query/onl_erisim_engelleme', { params: { page: 1, size: 1 } }).catch(() => null),
          axios.get('/api/query/onl_kontrol_listesi/stats').catch(() => null),
        ])

        if (!active) return

        if (resenQuery?.data) {
          const items = Array.isArray(resenQuery.data.items) ? resenQuery.data.items : []
          setRecentResen(items)
          setStats(prev => ({ ...prev, resen: Number(resenQuery.data.total) || 0 }))
        }

        if (pieQuery?.data && typeof pieQuery.data === 'object') {
          const pData = Object.entries(pieQuery.data)
            .filter(([name]) => name && name !== '—')
            .map(([name, value]) => ({ name, value: Number(value) }))
            .sort((a, b) => b.value - a.value)
          const TOP = 6
          const top = pData.slice(0, TOP)
          const restTotal = pData.slice(TOP).reduce((s, p) => s + p.value, 0)
          if (restTotal > 0) top.push({ name: 'Diğer', value: restTotal })
          setPieData(top.length > 0 ? top : [{ name: 'Veri Yok', value: 0 }])
        }

        if (evrakQuery?.data) {
          setStats(prev => ({ ...prev, evrak: Number(evrakQuery.data.total) || 0 }))
        }

        if (engellemeQuery?.data) {
          setStats(prev => ({ ...prev, engelleme: Number(engellemeQuery.data.total) || 0 }))
        }

        if (kontrolQuery?.data) {
          setKontrolEdilenCount(Number(kontrolQuery.data.totalHesap) || Number(kontrolQuery.data.totalCount) || 0)
        }

        // Son 7 günün çalışmaları için sadece son 7 günün kayıtlarını çek (50.000 kayıt yerine en çok birkaç düzine)
        const sevenDaysAgo = dayjs().subtract(7, 'day').format('YYYY-MM-DD')
        const weekRes = await axios.get('/api/query/onl_resen_data', {
          params: { dateCol: 'd1', from: sevenDaysAgo, size: 500 }
        }).catch(() => null)

        if (active && weekRes?.data && Array.isArray(weekRes.data.items)) {
          const days = [0, 0, 0, 0, 0, 0, 0]
          weekRes.data.items.forEach((d: any) => {
            if (d.rapor_tarihi) {
              const date = dayjs(d.rapor_tarihi, 'DD.MM.YYYY')
              if (date.isValid() && date.isAfter(dayjs().subtract(7, 'day'))) {
                const dayIdx = date.day() === 0 ? 6 : date.day() - 1
                days[dayIdx]++
              }
            }
          })
          setBarData(days)
        }
      } catch (err) {
        console.error('ONLDashboard verisi alınamadı:', err)
      }
    }

    loadData()
    const iv = setInterval(loadData, 10000)
    return () => {
      active = false
      clearInterval(iv)
    }
  }, [])

  const crimeOption = {
    backgroundColor: 'transparent',
    color: ['#5b8def', '#c6e03b', '#f5a524', '#2dd4bf', '#f472b6', '#a78bfa', '#94a3b8'],
    tooltip: {
      trigger: 'item',
      confine: true,
      backgroundColor: tc.bgElevated,
      borderColor: tc.border,
      textStyle: { color: tc.text, fontSize: 12 },
      extraCssText: 'max-width:280px;white-space:normal;border-radius:8px;box-shadow:0 4px 12px rgba(0,0,0,0.1);',
      formatter: (p: any) => `${p.marker} <span style="color:var(--text-primary)">${p.name}</span><br/><b style="color:var(--text-primary)">${p.value}</b> <span style="color:var(--text-secondary)">kayıt (%${p.percent})</span>`,
    },
    legend: {
      type: 'scroll',
      orient: 'vertical',
      right: 0,
      top: 'middle',
      itemWidth: 10,
      itemHeight: 10,
      itemGap: 8,
      pageTextStyle: { color: tc.textSecondary },
      textStyle: { color: tc.textSecondary, fontSize: 11, width: 140, overflow: 'truncate' },
      tooltip: { show: true },
      formatter: (name: string) => {
        const item = pieData.find((d: any) => d.name === name)
        const label = name.length > 20 ? name.slice(0, 19) + '…' : name
        return item ? `${label} (${item.value})` : label
      },
    },
    series: [{
      type: 'pie',
      radius: ['45%', '70%'],
      center: ['30%', '50%'],
      avoidLabelOverlap: true,
      itemStyle: { borderColor: tc.bgElevated, borderWidth: 2 },
      label: { show: false },
      emphasis: { scale: true, scaleSize: 4 },
      data: pieData,
    }],
  }

  const weeklyOption = {
    backgroundColor: 'transparent',
    tooltip: { trigger: 'axis', backgroundColor: tc.bgElevated, borderColor: tc.border, textStyle: { color: tc.text } },
    grid: { left: 10, right: 10, bottom: 20, top: 20, containLabel: true },
    xAxis: {
      type: 'category',
      data: ['Pzt', 'Sal', 'Çar', 'Per', 'Cum', 'Cmt', 'Paz'],
      axisLabel: { color: tc.textSecondary },
      axisLine: { lineStyle: { color: tc.border } },
    },
    yAxis: { type: 'value', axisLabel: { color: tc.textSecondary }, splitLine: { lineStyle: { color: tc.borderSubtle } }, minInterval: 1 },
    series: [{
      type: 'bar',
      data: barData,
      itemStyle: { color: '#8c6e4b', borderRadius: [4, 4, 0, 0] },
      barMaxWidth: 32,
    }],
  }

  const tableColumns = [
    { title: 'Rapor No', dataIndex: 'rapor_no', key: 'rapor_no', render: (v: string) => <span style={{ color: '#4096ff', fontFamily: 'monospace', fontSize: 11 }}>{v}</span> },
    { title: 'Tarih', dataIndex: 'rapor_tarihi', key: 'tarih', render: (v: string) => <span style={{ color: 'var(--text-secondary)', fontSize: 12 }}>{v}</span> },
    { title: 'Platform', dataIndex: 'platform', key: 'platform', render: (v: string) => <Tag style={{ fontSize: 11 }}>{v}</Tag> },
    { title: 'Suç Konusu', dataIndex: 'suc_konusu', key: 'suc', render: (v: string) => <span style={{ color: 'var(--text-primary)', fontSize: 12 }}>{v}</span> },
    { title: 'Akıbet', dataIndex: 'adli_akibet', key: 'akibet', render: (v: string) => <Tag color={akibetColor[v]}>{v}</Tag> },
    { title: 'Personel', dataIndex: 'personel', key: 'personel', render: (v: string) => <span style={{ color: 'var(--text-secondary)', fontSize: 12 }}>{v}</span> },
  ]

  return (
    <div className="fade-in">
      <div className="page-header">
        <div>
          <h1 className="page-header__title">
            <RadarChartOutlined style={{ color: '#8c6e4b' }} />
            Önleme Büro Amirliği — Dashboard
          </h1>
          <p className="page-header__subtitle">Siber Devriye Takip Paneli — Eylül 2026</p>
        </div>
      </div>

      {/* Stat Cards */}
      <Row gutter={[16, 16]} style={{ marginBottom: 20 }}>
        {[
          { key: 'resen', label: 'Resen Çalışma', value: stats.resen, icon: <EyeOutlined />, color: '#8c6e4b', sub: 'Tüm zamanlar', path: '/onl/resen' },
          { key: 'evrak', label: 'Adli/Diğer Evrak', value: stats.evrak, icon: <FileTextOutlined />, color: '#1668dc', sub: 'Tüm zamanlar', path: '/onl/evrak' },
          { key: 'engelleme', label: 'Engelleme Talebi', value: stats.engelleme, icon: <StopOutlined />, color: '#fa8c16', sub: 'Tüm zamanlar', path: '/onl/engelleme' },
          { key: 'kontrol', label: 'Kontrol Edilen Hesap', value: kontrolEdilenCount, icon: <TeamOutlined />, color: '#52c41a', sub: 'Tüm zamanlar', path: '/onl/kontrol' },
        ].map((card) => (
          <Col xs={24} sm={12} lg={6} key={card.label}>
            <div
              className="stat-card"
              style={{ 
                '--card-accent': card.color, 
                '--card-accent-bg': `${card.color}18`,
                cursor: 'pointer'
              } as React.CSSProperties}
              onClick={() => navigate(card.path)}
            >
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'flex-start' }}>
                <div>
                  <div className="stat-card__value" style={{ color: card.color }}>{card.value}</div>
                  <div className="stat-card__label">{card.label}</div>
                </div>
                <div className="stat-card__icon">{card.icon}</div>
              </div>
              <div style={{ marginTop: 12, display: 'flex', alignItems: 'center', gap: 4, fontSize: 12 }}>
                <RiseOutlined style={{ color: '#52c41a' }} />
                <span style={{ color: 'var(--text-secondary)' }}>{card.sub}</span>
              </div>
            </div>
          </Col>
        ))}
      </Row>

      <Row gutter={[16, 16]}>
        <Col xs={24} lg={14}>
          <Card
            title={<span style={{ color: 'var(--text-primary)', fontSize: 14, fontWeight: 600 }}>Son Resen Çalışmalar</span>}
            extra={<a onClick={() => navigate('/onl/resen')} style={{ fontSize: 12, color: '#8c6e4b' }}>Tümü →</a>}
            styles={{ body: { padding: 0 }, header: { borderBottom: '1px solid var(--border-color)' } }}
          >
            <Table dataSource={recentResen} columns={tableColumns} pagination={false} size="small" />
          </Card>
        </Col>
        <Col xs={24} lg={10}>
          <Row gutter={[0, 16]}>
            <Col span={24}>
              <Card
                title={<span style={{ color: 'var(--text-primary)', fontSize: 14, fontWeight: 600 }}>Suç Konusu Dağılımı</span>}
                styles={{ body: { padding: '8px 12px' }, header: { borderBottom: '1px solid var(--border-color)' } }}
              >
                <ReactECharts option={crimeOption} style={{ height: 240 }} />
              </Card>
            </Col>
            <Col span={24}>
              <Card
                title={<span style={{ color: 'var(--text-primary)', fontSize: 14, fontWeight: 600 }}>Haftalık Çalışma</span>}
                styles={{ body: { padding: '8px 12px' }, header: { borderBottom: '1px solid var(--border-color)' } }}
              >
                <ReactECharts option={weeklyOption} style={{ height: 160 }} />
              </Card>
            </Col>
          </Row>
        </Col>
      </Row>
    </div>
  )
}
