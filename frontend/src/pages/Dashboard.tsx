import React from 'react'
import axios from 'axios'
import dayjs from 'dayjs'
import { Row, Col, Card, Statistic, Tag, Table, Badge, Segmented } from 'antd'
import {
  DashboardOutlined,
  FolderOutlined,
  AlertOutlined,
  FileTextOutlined,
  ClockCircleOutlined,
  RiseOutlined,
  FallOutlined,
  PieChartOutlined,
  BarChartOutlined,
} from '@ant-design/icons'
import ReactECharts from 'echarts-for-react'
import { fetchCollectionData } from '../utils/dataCache'
import { useThemeColors } from '../utils/themeColors'

const recentCases = [
  { key: 1, no: '2026-ONL-0042', title: 'Twitter Hesabı Terör Propagandası', bureau: 'ONL', status: 'investigation', priority: 'high', date: '25.09.2026' },
  { key: 2, no: '2026-S1-0089', title: 'Kripto Dolandırıcılık', bureau: 'S1', status: 'new', priority: 'urgent', date: '25.09.2026' },
  { key: 3, no: '2026-S2-0034', title: 'Yasa Dışı Bahis Sitesi', bureau: 'S2', status: 'waiting', priority: 'normal', date: '24.09.2026' },
  { key: 4, no: '2026-ONL-0041', title: 'Telegram FETÖ Grubu', bureau: 'ONL', status: 'done', priority: 'high', date: '24.09.2026' },
  { key: 5, no: '2026-S5-0012', title: 'DDoS Saldırısı Tespiti', bureau: 'S5', status: 'judicial', priority: 'urgent', date: '23.09.2026' },
]

const statusMap: Record<string, { color: string; label: string }> = {
  new: { color: '#1668dc', label: 'Yeni' },
  investigation: { color: '#fa8c16', label: 'Soruşturma' },
  waiting: { color: '#faad14', label: 'Beklemede' },
  judicial: { color: '#f5222d', label: 'Adli İşlem' },
  done: { color: '#52c41a', label: 'Sonuçlandı' },
}

const priorityMap: Record<string, { color: string; label: string }> = {
  urgent: { color: 'red', label: 'Acil' },
  high: { color: 'orange', label: 'Yüksek' },
  normal: { color: 'blue', label: 'Normal' },
  low: { color: 'default', label: 'Düşük' },
}

const bureauColors: Record<string, string> = {
  ONL: '#8c6e4b', S1: '#096dd9', S2: '#389e0d', S3: '#fa8c16', S4: '#531dab', S5: '#cf1322', TOD: '#434343', AI: '#52c41a', AB: '#13c2c2',
}

export default function Dashboard() {
  const tc = useThemeColors()
  const [stats, setStats] = React.useState({ toplamSuc: 0, acikSuc: 0, bugunEvrak: 0, suresiDolan: 0 })
  const [liveRecentCases, setLiveRecentCases] = React.useState<any[]>([])
  const [pieData, setPieData] = React.useState<any[]>([])
  const [bureauCounts, setBureauCounts] = React.useState<number[]>([0,0,0,0,0,0,0,0,0])

  React.useEffect(() => {
    let active = true
    const loadData = async () => {
      if (typeof document !== 'undefined' && document.hidden) return
      try {
        const [resenRes, pieRes, evrakRes] = await Promise.all([
          axios.get('/api/query/onl_resen_data', { params: { page: 1, size: 5, sort: 'd1', order: 'desc' } }).catch(() => null),
          axios.get('/api/query/onl_resen_data/group', { params: { field: 'suc_konusu' } }).catch(() => null),
          axios.get('/api/query/onl_evrak_data', { params: { page: 1, size: 1 } }).catch(() => null),
        ])

        if (!active) return

        if (resenRes?.data) {
          const total = Number(resenRes.data.total) || 0
          const items = Array.isArray(resenRes.data.items) ? resenRes.data.items : []
          setStats(prev => ({
            ...prev,
            toplamSuc: total,
            acikSuc: total, // SQL tarafından sağlanan aktif sayı
          }))

          const mapped = items.map((d: any, i: number) => ({
            key: d.id || i,
            no: d.rapor_no || `ONL-${i}`,
            title: d.suc_konusu || 'Belirtilmemiş',
            bureau: 'ONL',
            status: d.adli_akibet === 'Sonuçlandı' ? 'done' : d.adli_akibet === 'Devam Ediyor' ? 'investigation' : 'new',
            priority: 'normal',
            date: d.rapor_tarihi || '-',
          }))
          setLiveRecentCases(mapped)
          setBureauCounts([0, 0, 0, 0, 0, 0, 0, 0, total])
        }

        if (pieRes?.data && typeof pieRes.data === 'object') {
          const pData = Object.entries(pieRes.data).map(([name, value]) => ({ name, value: Number(value) }))
          setPieData(pData.length > 0 ? pData : [{ name: 'Veri Yok', value: 0 }])
        }

        if (evrakRes?.data) {
          setStats(prev => ({ ...prev, bugunEvrak: Number(evrakRes.data.total) || 0 }))
        }
      } catch (err) {
        console.error('Dashboard verisi çekilemedi:', err)
      }
    }

    loadData()
    const iv = setInterval(loadData, 15000)
    return () => {
      active = false
      clearInterval(iv)
    }
  }, [])

  const monthlyOption = {
    backgroundColor: 'transparent',
    tooltip: { trigger: 'axis', backgroundColor: tc.bgElevated, borderColor: tc.border, textStyle: { color: tc.text } },
    legend: { data: ['SUÇLAR', 'Evrak'], textStyle: { color: tc.textSecondary } },
    grid: { left: 20, right: 20, bottom: 20, top: 40, containLabel: true },
    xAxis: {
      type: 'category',
      data: ['Eki', 'Kas', 'Ara', 'Oca', 'Şub', 'Mar', 'Nis', 'May', 'Haz', 'Tem', 'Ağu', 'Eyl'],
      axisLine: { lineStyle: { color: tc.border } },
      axisLabel: { color: tc.textSecondary, fontSize: 11 },
    },
    yAxis: {
      type: 'value',
      splitLine: { lineStyle: { color: tc.borderSubtle } },
      axisLabel: { color: tc.textSecondary, fontSize: 11 },
    },
    series: [
      {
        name: 'SUÇLAR',
        type: 'line',
        smooth: true,
        data: [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, stats.toplamSuc],
        itemStyle: { color: '#1668dc' },
        areaStyle: { color: { type: 'linear', x: 0, y: 0, x2: 0, y2: 1, colorStops: [{ offset: 0, color: 'rgba(22,104,220,0.3)' }, { offset: 1, color: 'rgba(22,104,220,0)' }] } },
        lineStyle: { width: 2 },
      },
      {
        name: 'Evrak',
        type: 'line',
        smooth: true,
        data: [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, stats.bugunEvrak],
        itemStyle: { color: '#8c6e4b' },
        lineStyle: { width: 2, type: 'dashed' },
      },
    ],
  }

  const bureauOption = {
    backgroundColor: 'transparent',
    tooltip: { trigger: 'axis', backgroundColor: tc.bgElevated, borderColor: tc.border, textStyle: { color: tc.text } },
    grid: { left: 20, right: 20, bottom: 20, top: 20, containLabel: true },
    xAxis: {
      type: 'value',
      splitLine: { lineStyle: { color: tc.borderSubtle } },
      axisLabel: { color: tc.textSecondary, fontSize: 11 },
    },
    yAxis: {
      type: 'category',
      data: ['AB', 'AI', 'TOD', 'S4', 'S3', 'S5', 'S2', 'S1', 'ONL'],
      axisLabel: { color: tc.textSecondary, fontSize: 12, fontWeight: 600 },
      axisLine: { lineStyle: { color: tc.border } },
    },
    series: [{
      type: 'bar',
      data: bureauCounts.map((v, i) => ({ value: v, itemStyle: { color: ['#13c2c2', '#52c41a', '#434343', '#531dab', '#fa8c16', '#cf1322', '#389e0d', '#096dd9', '#8c6e4b'][i] } })),
      barMaxWidth: 20,
      borderRadius: [0, 4, 4, 0],
    }],
  }

  const [sucChartType, setSucChartType] = React.useState<'donut' | 'bar'>('donut')

  const pieColors = [
    '#388bfd', '#2ea043', '#f0883e', '#a371f7', '#f85149',
    '#56d4dd', '#e3b341', '#db61a2', '#7ee787', '#79c0ff'
  ]

  const totalSucSayisi = pieData.reduce((acc, curr) => acc + (curr.value || 0), 0)

  const pieOption = {
    backgroundColor: 'transparent',
    color: pieColors,
    tooltip: {
      trigger: 'item',
      backgroundColor: tc.bgSurface,
      borderColor: tc.border,
      borderWidth: 1,
      padding: [8, 12],
      textStyle: { color: tc.text, fontSize: 12 },
      formatter: (params: any) => {
        return `
          <div style="font-weight:600; color:#58a6ff; margin-bottom:4px; max-width:260px; white-space:normal; word-break:break-word;">
            ${params.name}
          </div>
          <div style="display:flex; justify-content:space-between; gap:16px; color:${tc.textSecondary}; font-size:12px;">
            <span>Kayıt Sayısı:</span>
            <strong style="color:${tc.text}">${params.value} adet</strong>
          </div>
          <div style="display:flex; justify-content:space-between; gap:16px; color:${tc.textSecondary}; font-size:12px;">
            <span>Oran:</span>
            <strong style="color:#3fb950">%${params.percent}</strong>
          </div>
        `
      }
    },
    legend: {
      type: 'scroll',
      orient: 'vertical',
      right: 6,
      top: 15,
      bottom: 15,
      width: '46%',
      itemWidth: 10,
      itemHeight: 10,
      itemGap: 8,
      pageIconColor: '#58a6ff',
      pageIconInactiveColor: tc.border,
      pageTextStyle: { color: tc.textSecondary, fontSize: 11 },
      textStyle: {
        color: tc.text,
        fontSize: 11,
        overflow: 'truncate',
        width: 140,
      },
      tooltip: {
        show: true
      },
      formatter: (name: string) => {
        const item = pieData.find(d => d.name === name)
        const val = item ? item.value : 0
        return `${name} (${val})`
      }
    },
    title: {
      text: `${totalSucSayisi}`,
      subtext: 'Toplam Suç',
      left: '27%',
      top: '39%',
      textAlign: 'center',
      textStyle: {
        color: tc.text,
        fontSize: 20,
        fontWeight: 'bold',
        fontFamily: 'system-ui, -apple-system'
      },
      subtextStyle: {
        color: tc.textSecondary,
        fontSize: 11,
        lineHeight: 14
      }
    },
    series: [{
      type: 'pie',
      radius: ['52%', '76%'],
      center: ['27%', '52%'],
      avoidLabelOverlap: false,
      itemStyle: {
        borderColor: tc.bgBase,
        borderWidth: 2,
        borderRadius: 4
      },
      label: { show: false },
      emphasis: {
        scale: true,
        scaleSize: 6,
      },
      data: pieData,
    }],
  }

  // Sıralı En Çok İşlenen Suçlar (Yatay Bar)
  const sortedSucData = [...pieData]
    .filter(d => d.value > 0 && d.name !== 'Veri Yok')
    .sort((a, b) => a.value - b.value)
    .slice(-6)

  const sucBarOption = {
    backgroundColor: 'transparent',
    tooltip: {
      trigger: 'axis',
      axisPointer: { type: 'shadow' },
      backgroundColor: tc.bgSurface,
      borderColor: tc.border,
      textStyle: { color: tc.text, fontSize: 12 },
      formatter: (params: any) => {
        const p = params[0]
        if (!p) return ''
        const percent = totalSucSayisi > 0 ? Math.round((p.value / totalSucSayisi) * 100) : 0
        return `
          <div style="font-weight:600; color:#58a6ff; margin-bottom:4px; max-width:240px; white-space:normal;">
            ${p.name}
          </div>
          <div style="display:flex; justify-content:space-between; gap:16px;">
            <span style="color:${tc.textSecondary}">Adet:</span>
            <strong style="color:${tc.text}">${p.value}</strong>
          </div>
          <div style="display:flex; justify-content:space-between; gap:16px;">
            <span style="color:${tc.textSecondary}">Pay:</span>
            <strong style="color:#3fb950">%${percent}</strong>
          </div>
        `
      }
    },
    grid: { left: 8, right: 35, top: 10, bottom: 10, containLabel: true },
    xAxis: {
      type: 'value',
      splitLine: { lineStyle: { color: tc.borderSubtle } },
      axisLabel: { color: tc.textSecondary, fontSize: 10 },
    },
    yAxis: {
      type: 'category',
      data: sortedSucData.map(d => d.name),
      axisLine: { lineStyle: { color: tc.border } },
      axisLabel: {
        color: tc.text,
        fontSize: 11,
        formatter: (val: string) => val.length > 20 ? val.substring(0, 18) + '…' : val
      }
    },
    series: [
      {
        type: 'bar',
        data: sortedSucData.map((d, idx) => ({
          value: d.value,
          itemStyle: {
            color: pieColors[idx % pieColors.length],
            borderRadius: [0, 4, 4, 0]
          }
        })),
        barMaxWidth: 16,
        label: {
          show: true,
          position: 'right',
          color: tc.text,
          fontSize: 11,
          formatter: '{c}'
        }
      }
    ]
  }

  const tableColumns = [
    {
      title: 'Suç No',
      dataIndex: 'no',
      key: 'no',
      render: (v: string) => <span style={{ color: '#4096ff', fontFamily: 'monospace', fontSize: 12 }}>{v}</span>,
    },
    {
      title: 'Başlık',
      dataIndex: 'title',
      key: 'title',
      render: (v: string) => <span style={{ color: 'var(--text-primary)', fontSize: 13 }}>{v}</span>,
    },
    {
      title: 'Büro',
      dataIndex: 'bureau',
      key: 'bureau',
      render: (v: string) => (
        <Tag style={{ background: `${bureauColors[v]}20`, color: bureauColors[v], border: `1px solid ${bureauColors[v]}40`, fontWeight: 600 }}>
          {v}
        </Tag>
      ),
    },
    {
      title: 'Durum',
      dataIndex: 'status',
      key: 'status',
      render: (v: string) => (
        <Badge color={statusMap[v]?.color} text={<span style={{ color: 'var(--text-primary)', fontSize: 12 }}>{statusMap[v]?.label}</span>} />
      ),
    },
    {
      title: 'Öncelik',
      dataIndex: 'priority',
      key: 'priority',
      render: (v: string) => <Tag color={priorityMap[v]?.color}>{priorityMap[v]?.label}</Tag>,
    },
    {
      title: 'Tarih',
      dataIndex: 'date',
      key: 'date',
      render: (v: string) => <span style={{ color: 'var(--text-secondary)', fontSize: 12 }}>{v}</span>,
    },
  ]

  return (
    <div className="fade-in">
      <div className="page-header">
        <div>
          <h1 className="page-header__title">
            <DashboardOutlined style={{ color: '#1668dc' }} />
            Genel Bakış
          </h1>
          <p className="page-header__subtitle">Tüm bürolar — 25 Eylül 2026</p>
        </div>
      </div>

      {/* Stat Cards */}
      <Row gutter={[16, 16]} style={{ marginBottom: 24 }}>
        {[
          { label: 'Toplam SUÇ', value: stats.toplamSuc, icon: <FolderOutlined />, color: '#1668dc', change: 'Geçen aya göre', up: true },
          { label: 'Açık SUÇLAR', value: stats.acikSuc, icon: <AlertOutlined />, color: '#fa8c16', change: 'Bekleyen işler', up: true },
          { label: 'Bugünkü Evrak', value: stats.bugunEvrak, icon: <FileTextOutlined />, color: '#52c41a', change: 'Bugün eklenen', up: false },
          { label: 'Süresi Dolan', value: stats.suresiDolan, icon: <ClockCircleOutlined />, color: '#f5222d', change: 'Gecikmiş', up: true },
        ].map((card) => (
          <Col xs={24} sm={12} lg={6} key={card.label}>
            <div
              className="stat-card"
              style={{ '--card-accent': card.color, '--card-accent-bg': `${card.color}18` } as React.CSSProperties}
            >
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'flex-start' }}>
                <div>
                  <div className="stat-card__value" style={{ color: card.color }}>{card.value}</div>
                  <div className="stat-card__label">{card.label}</div>
                </div>
                <div className="stat-card__icon">{card.icon}</div>
              </div>
              <div style={{ marginTop: 12, display: 'flex', alignItems: 'center', gap: 4, fontSize: 12 }}>
                <span style={{ color: 'var(--text-secondary)' }}>{card.change}</span>
              </div>
            </div>
          </Col>
        ))}
      </Row>

      {/* Charts Row */}
      <Row gutter={[16, 16]} style={{ marginBottom: 24 }}>
        <Col xs={24} lg={14}>
          <Card
            title={<span style={{ color: 'var(--text-primary)', fontSize: 14, fontWeight: 600 }}>Aylık Trend</span>}
            styles={{ body: { padding: '12px 16px' }, header: { borderBottom: '1px solid var(--border-subtle)' } }}
          >
            <ReactECharts option={monthlyOption} style={{ height: 250 }} />
          </Card>
        </Col>
        <Col xs={24} lg={10}>
          <Card
            title={<span style={{ color: 'var(--text-primary)', fontSize: 14, fontWeight: 600 }}>Suç Türü Dağılımı</span>}
            extra={
              <Segmented
                size="small"
                value={sucChartType}
                onChange={(val) => setSucChartType(val as 'donut' | 'bar')}
                options={[
                  { label: 'Halka', value: 'donut', icon: <PieChartOutlined /> },
                  { label: 'Sıralı', value: 'bar', icon: <BarChartOutlined /> },
                ]}
                style={{ background: 'var(--bg-base)', border: '1px solid var(--border-color)' }}
              />
            }
            styles={{ body: { padding: '12px 16px' }, header: { borderBottom: '1px solid var(--border-subtle)' } }}
          >
            <ReactECharts
              option={sucChartType === 'donut' ? pieOption : sucBarOption}
              style={{ height: 250 }}
            />
          </Card>
        </Col>
      </Row>

      <Row gutter={[16, 16]}>
        <Col xs={24} lg={8}>
          <Card
            title={<span style={{ color: 'var(--text-primary)', fontSize: 14, fontWeight: 600 }}>Büro Bazlı SUÇ Sayısı</span>}
            styles={{ body: { padding: '12px 16px' }, header: { borderBottom: '1px solid var(--border-subtle)' } }}
          >
            <ReactECharts option={bureauOption} style={{ height: 240 }} />
          </Card>
        </Col>
        <Col xs={24} lg={16}>
          <Card
            title={<span style={{ color: 'var(--text-primary)', fontSize: 14, fontWeight: 600 }}>Son Eklenen SUÇLAR</span>}
            styles={{ body: { padding: 0 }, header: { borderBottom: '1px solid var(--border-subtle)' } }}
          >
            <Table
              dataSource={liveRecentCases}
              columns={tableColumns}
              pagination={false}
              size="small"
              style={{ background: 'transparent' }}
            />
          </Card>
        </Col>
      </Row>
    </div>
  )
}
