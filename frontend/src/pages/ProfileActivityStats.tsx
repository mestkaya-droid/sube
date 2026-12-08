import React, { useCallback, useEffect, useMemo, useState } from 'react'
import axios from 'axios'
import dayjs from 'dayjs'
import ReactECharts from 'echarts-for-react'
import { Segmented, Button, Empty, Spin, Tooltip, Tag } from 'antd'
import {
  BarChartOutlined, ReloadOutlined, CalendarOutlined, ClockCircleOutlined,
  FieldTimeOutlined, ScheduleOutlined, HistoryOutlined, AppstoreOutlined,
  FileSearchOutlined, FileProtectOutlined, StopOutlined, CheckCircleOutlined,
} from '@ant-design/icons'
import { useThemeColors } from '../utils/themeColors'

type Donem = 'gunluk' | 'haftalik' | 'aylik' | 'yillik' | 'tumu'

interface DonemOzet {
  toplam: number
  moduller: Record<string, number>
  kategoriler: Record<string, number>
  resen: { toplam: number; tespitli: number; tespitsiz: number }
  evrak: { toplam: number; tamamlanan: number; islenen: number; zimmetli: number; eklendi: number }
  erisim: { toplam: number; urlSayisi: number }
}

type ModulSeri = Record<string, number[]>

interface IstatistikYaniti {
  kullanici: string
  targets: string[]
  simdi: number
  moduller: string[]
  donemler: Record<Donem, DonemOzet>
  seriler: {
    saatlik: ModulSeri
    son7: ModulSeri
    son30: ModulSeri
    aylik12: ModulSeri
    son7Basi: number
    son30Basi: number
  }
  sonIslemler: {
    id: string
    ts: number
    tarihStr: string
    modul: string
    islem: string
    kategori: string
    detay: string
  }[]
  genelToplam: {
    resen: number
    evrak: number
    erisim: number
    toplam: number
  }
}

const DONEM_TANIM: { key: Donem; label: string; ozet: string; grafik: string; renk: string; icon: React.ReactNode }[] = [
  { key: 'gunluk', label: 'Günlük', ozet: 'Bugün', grafik: 'Bugünkü İşlemler (Saatlik)', renk: '#1668dc', icon: <ClockCircleOutlined /> },
  { key: 'haftalik', label: 'Haftalık', ozet: 'Bu Hafta', grafik: 'Son 7 Günlük İşlemler', renk: '#52c41a', icon: <FieldTimeOutlined /> },
  { key: 'aylik', label: 'Aylık', ozet: 'Bu Ay', grafik: 'Son 30 Günlük İşlemler', renk: '#fa8c16', icon: <CalendarOutlined /> },
  { key: 'yillik', label: 'Yıllık', ozet: 'Bu Yıl', grafik: 'Bu Yılın Aylık Dağılımı', renk: '#9254de', icon: <ScheduleOutlined /> },
  { key: 'tumu', label: 'Tümü', ozet: 'Tüm Zamanlar', grafik: 'Tüm Zamanlar Genel Dağılımı', renk: '#13c2c2', icon: <AppstoreOutlined /> },
]

const MODUL_CONFIG: Record<string, { renk: string; icon: React.ReactNode; bg: string; border: string }> = {
  'Resen Çalışmalar': { renk: '#1668dc', icon: <FileSearchOutlined />, bg: 'rgba(22, 104, 220, 0.08)', border: '#1668dc44' },
  'Adli Evrak':        { renk: '#52c41a', icon: <FileProtectOutlined />, bg: 'rgba(82, 196, 26, 0.08)', border: '#52c41a44' },
  'Erişim Engelleme':  { renk: '#ff4d4f', icon: <StopOutlined />, bg: 'rgba(255, 77, 79, 0.08)', border: '#ff4d4f44' },
}

const AYLAR = ['Oca', 'Şub', 'Mar', 'Nis', 'May', 'Haz', 'Tem', 'Ağu', 'Eyl', 'Eki', 'Kas', 'Ara']
const GUNLER = ['Paz', 'Pzt', 'Sal', 'Çar', 'Per', 'Cum', 'Cmt']

const kartStyle: React.CSSProperties = {
  background: 'var(--bg-base)',
  border: '1px solid var(--border-color)',
  borderRadius: 10,
  padding: 16,
}

interface Props {
  kullanici?: string
  sicil?: string
  username?: string
}

export default function ProfileActivityStats({ kullanici, sicil, username }: Props) {
  const tc = useThemeColors()
  const [donem, setDonem] = useState<Donem>('gunluk')
  const [veri, setVeri] = useState<IstatistikYaniti | null>(null)
  const [yukleniyor, setYukleniyor] = useState(false)
  const [hata, setHata] = useState<string | null>(null)

  const yukle = useCallback(async () => {
    if (!kullanici && !sicil && !username) return
    setYukleniyor(true)
    setHata(null)
    try {
      const res = await axios.get('/api/profile/activity-stats', {
        params: { kullanici, sicil, username }
      })
      setVeri(res.data)
    } catch (e: any) {
      setHata(e?.response?.data?.error || 'İstatistikler alınamadı.')
    } finally {
      setYukleniyor(false)
    }
  }, [kullanici, sicil, username])

  useEffect(() => {
    yukle()
    const t = setInterval(() => { if (!document.hidden) yukle() }, 30000)
    return () => clearInterval(t)
  }, [yukle])

  const aktifTanim = DONEM_TANIM.find(d => d.key === donem) || DONEM_TANIM[0]
  const ozet = veri?.donemler?.[donem]

  // Zaman / Modül Dağılım Çubuk Grafiği
  const grafikSecenek = useMemo(() => {
    if (!veri) return null
    const s = veri.seriler
    const moduller = ['Resen Çalışmalar', 'Adli Evrak', 'Erişim Engelleme']
    let etiketler: string[] = []
    let kaynak: ModulSeri = {}

    if (donem === 'gunluk') {
      etiketler = Array.from({ length: 24 }, (_, i) => `${String(i).padStart(2, '0')}:00`)
      kaynak = s.saatlik
    } else if (donem === 'haftalik') {
      etiketler = Array.from({ length: 7 }, (_, i) => {
        const d = dayjs(s.son7Basi).add(i, 'day')
        return `${GUNLER[d.day()]} ${d.format('DD.MM')}`
      })
      kaynak = s.son7
    } else if (donem === 'aylik') {
      etiketler = Array.from({ length: 30 }, (_, i) => dayjs(s.son30Basi).add(i, 'day').format('DD.MM'))
      kaynak = s.son30
    } else if (donem === 'yillik') {
      etiketler = AYLAR
      kaynak = s.aylik12
    } else {
      etiketler = AYLAR
      kaynak = s.aylik12
    }

    return {
      backgroundColor: 'transparent',
      grid: { left: 40, right: 16, top: 36, bottom: 28 },
      legend: {
        top: 4,
        right: 0,
        textStyle: { color: tc.textSecondary, fontSize: 11 },
        itemWidth: 10,
        itemHeight: 10
      },
      tooltip: {
        trigger: 'axis',
        axisPointer: { type: 'shadow' },
        backgroundColor: tc.bgSurface,
        borderColor: tc.border,
        textStyle: { color: tc.text },
      },
      xAxis: {
        type: 'category',
        data: etiketler,
        axisLine: { lineStyle: { color: tc.border } },
        axisLabel: {
          color: tc.textSecondary,
          fontSize: 10,
          interval: donem === 'gunluk' ? 2 : donem === 'aylik' ? 4 : 0
        },
      },
      yAxis: {
        type: 'value',
        minInterval: 1,
        splitLine: { lineStyle: { color: tc.borderSubtle } },
        axisLabel: { color: tc.textSecondary, fontSize: 10 },
      },
      series: moduller.map((m, idx) => ({
        name: m,
        type: 'bar',
        stack: 'toplam',
        data: kaynak?.[m] || [],
        barMaxWidth: 24,
        itemStyle: {
          color: MODUL_CONFIG[m]?.renk || '#8c8c8c',
          borderRadius: idx === moduller.length - 1 ? [4, 4, 0, 0] : 0
        },
      })),
    }
  }, [veri, donem, tc])

  // Pasta Grafiği: Seçili Dönem İçinde 3 Modül Oranı
  const pastaSecenek = useMemo(() => {
    if (!ozet || !ozet.toplam) return null
    const moduller = ['Resen Çalışmalar', 'Adli Evrak', 'Erişim Engelleme']
    const data = moduller
      .map(m => ({
        name: m,
        value: ozet.moduller[m] || 0,
        itemStyle: { color: MODUL_CONFIG[m]?.renk || '#8c8c8c' }
      }))
      .filter(x => x.value > 0)

    if (!data.length) return null

    return {
      backgroundColor: 'transparent',
      tooltip: {
        trigger: 'item',
        backgroundColor: tc.bgSurface,
        borderColor: tc.border,
        textStyle: { color: tc.text },
        formatter: '{b}: <b>{c}</b> ({d}%)',
      },
      legend: {
        orient: 'vertical',
        right: 0,
        top: 'middle',
        textStyle: { color: tc.textSecondary, fontSize: 11 },
        itemWidth: 10,
        itemHeight: 10
      },
      series: [{
        type: 'pie',
        radius: ['52%', '80%'],
        center: ['35%', '50%'],
        avoidLabelOverlap: true,
        label: {
          show: true,
          position: 'center',
          formatter: () => `${ozet.toplam}`,
          color: tc.text,
          fontSize: 22,
          fontWeight: 700
        },
        labelLine: { show: false },
        itemStyle: { borderColor: tc.bgBase, borderWidth: 2 },
        data,
      }],
    }
  }, [ozet, tc])

  return (
    <div style={{ background: 'var(--bg-surface)', border: '1px solid var(--border-color)', borderRadius: 12, padding: 24, flex: '1 1 500px', minWidth: 0 }}>
      {/* Başlık ve Filtre */}
      <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: 12, flexWrap: 'wrap', marginBottom: 16 }}>
        <div>
          <h2 style={{ color: 'var(--text-primary)', fontSize: 16, margin: 0, display: 'flex', alignItems: 'center', gap: 8 }}>
            <BarChartOutlined style={{ color: '#1668dc' }} /> İşlem İstatistiklerim
          </h2>
          <div style={{ color: 'var(--text-secondary)', fontSize: 12, marginTop: 2 }}>
            Resen Çalışmalar, Adli Evrak ve Erişim Engelleme verileri
          </div>
        </div>
        <div style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
          <Segmented
            value={donem}
            onChange={(v) => setDonem(v as Donem)}
            options={DONEM_TANIM.map(d => ({ label: d.label, value: d.key }))}
          />
          <Tooltip title="Yenile">
            <Button size="small" icon={<ReloadOutlined spin={yukleniyor} />} onClick={yukle} />
          </Tooltip>
        </div>
      </div>

      {hata && <div style={{ color: '#ff4d4f', marginBottom: 12 }}>{hata}</div>}

      <Spin spinning={yukleniyor && !veri}>
        {/* 1. Dönem Özet Kutuları (Tıklanabilir) */}
        <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(110px, 1fr))', gap: 10, marginBottom: 16 }}>
          {DONEM_TANIM.map(d => {
            const aktif = d.key === donem
            const val = veri?.donemler?.[d.key]?.toplam ?? 0
            return (
              <div
                key={d.key}
                onClick={() => setDonem(d.key)}
                style={{
                  ...kartStyle,
                  cursor: 'pointer',
                  padding: '12px 14px',
                  borderColor: aktif ? d.renk : 'var(--border-color)',
                  boxShadow: aktif ? `0 0 0 1px ${d.renk}66` : undefined,
                  transition: 'all .2s',
                }}
              >
                <div style={{ color: 'var(--text-secondary)', fontSize: 12, display: 'flex', alignItems: 'center', gap: 6 }}>
                  <span style={{ color: d.renk }}>{d.icon}</span> {d.ozet}
                </div>
                <div style={{ color: 'var(--text-primary)', fontSize: 24, fontWeight: 700, lineHeight: 1.3, marginTop: 4 }}>
                  {val}
                </div>
                <div style={{ color: 'var(--text-tertiary)', fontSize: 11 }}>işlem</div>
              </div>
            )
          })}
        </div>

        {/* 2. Modül Bazında Detay Kartları (3 Ana Modül) */}
        <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(180px, 1fr))', gap: 12, marginBottom: 16 }}>
          {/* Resen Çalışmalar */}
          <div style={{ ...kartStyle, background: 'rgba(22, 104, 220, 0.05)', borderColor: '#1668dc44' }}>
            <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', marginBottom: 6 }}>
              <span style={{ color: '#1668dc', fontSize: 13, fontWeight: 600, display: 'flex', alignItems: 'center', gap: 6 }}>
                <FileSearchOutlined /> Resen Çalışmalar
              </span>
              <Tag color="blue">{aktifTanim.ozet}</Tag>
            </div>
            <div style={{ color: 'var(--text-primary)', fontSize: 22, fontWeight: 700 }}>
              {ozet?.resen?.toplam ?? 0}
            </div>
            <div style={{ display: 'flex', gap: 12, marginTop: 6, fontSize: 11, color: 'var(--text-secondary)' }}>
              <span>Tespitli: <strong style={{ color: '#52c41a' }}>{ozet?.resen?.tespitli ?? 0}</strong></span>
              <span>Tespitsiz: <strong style={{ color: '#faad14' }}>{ozet?.resen?.tespitsiz ?? 0}</strong></span>
            </div>
          </div>

          {/* Adli Evrak */}
          <div style={{ ...kartStyle, background: 'rgba(82, 196, 26, 0.05)', borderColor: '#52c41a44' }}>
            <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', marginBottom: 6 }}>
              <span style={{ color: '#52c41a', fontSize: 13, fontWeight: 600, display: 'flex', alignItems: 'center', gap: 6 }}>
                <FileProtectOutlined /> Adli Evrak
              </span>
              <Tag color="green">{aktifTanim.ozet}</Tag>
            </div>
            <div style={{ color: 'var(--text-primary)', fontSize: 22, fontWeight: 700 }}>
              {ozet?.evrak?.toplam ?? 0}
            </div>
            <div style={{ display: 'flex', gap: 12, marginTop: 6, fontSize: 11, color: 'var(--text-secondary)' }}>
              <span>Tamamlanan: <strong style={{ color: '#52c41a' }}>{ozet?.evrak?.tamamlanan ?? 0}</strong></span>
              <span>İşlenen: <strong style={{ color: '#1668dc' }}>{ozet?.evrak?.islenen ?? 0}</strong></span>
              <span>Zimmetli: <strong style={{ color: '#fa8c16' }}>{ozet?.evrak?.zimmetli ?? 0}</strong></span>
            </div>
          </div>

          {/* Erişim Engelleme */}
          <div style={{ ...kartStyle, background: 'rgba(255, 77, 79, 0.05)', borderColor: '#ff4d4f44' }}>
            <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', marginBottom: 6 }}>
              <span style={{ color: '#ff4d4f', fontSize: 13, fontWeight: 600, display: 'flex', alignItems: 'center', gap: 6 }}>
                <StopOutlined /> Erişim Engelleme
              </span>
              <Tag color="red">{aktifTanim.ozet}</Tag>
            </div>
            <div style={{ color: 'var(--text-primary)', fontSize: 22, fontWeight: 700 }}>
              {ozet?.erisim?.toplam ?? 0}
            </div>
            <div style={{ display: 'flex', gap: 12, marginTop: 6, fontSize: 11, color: 'var(--text-secondary)' }}>
              <span>Talep URL Sayısı: <strong style={{ color: 'var(--text-primary)' }}>{ozet?.erisim?.urlSayisi ?? 0}</strong></span>
            </div>
          </div>
        </div>

        {/* 3. Zaman Grafiği (Çubuk Grafik) */}
        <div style={{ ...kartStyle, marginBottom: 16 }}>
          <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', marginBottom: 4 }}>
            <span style={{ color: 'var(--text-secondary)', fontSize: 12 }}>{aktifTanim.grafik}</span>
            <span style={{ color: 'var(--text-tertiary)', fontSize: 11 }}>Modül Bazında Dağılım</span>
          </div>
          {grafikSecenek && <ReactECharts option={grafikSecenek} style={{ height: 210 }} notMerge />}
        </div>

        {/* 4. Modül Pasta Dağılımı ve Genel İstatistik */}
        <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(240px, 1fr))', gap: 16, marginBottom: 16 }}>
          <div style={kartStyle}>
            <div style={{ color: 'var(--text-secondary)', fontSize: 12, marginBottom: 4 }}>
              Modül Payı ({aktifTanim.ozet})
            </div>
            {pastaSecenek ? (
              <ReactECharts option={pastaSecenek} style={{ height: 180 }} notMerge />
            ) : (
              <Empty
                image={Empty.PRESENTED_IMAGE_SIMPLE}
                description={<span style={{ color: 'var(--text-tertiary)' }}>Bu dönemde işlem bulunamadı</span>}
              />
            )}
          </div>

          <div style={kartStyle}>
            <div style={{ color: 'var(--text-secondary)', fontSize: 12, marginBottom: 10 }}>
              Tüm Zamanlar Genel Toplamlarım
            </div>
            <div style={{ display: 'flex', flexDirection: 'column', gap: 10 }}>
              <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', padding: '6px 10px', background: 'var(--bg-surface)', borderRadius: 6 }}>
                <span style={{ color: 'var(--text-primary)', fontSize: 12, display: 'flex', alignItems: 'center', gap: 6 }}>
                  <FileSearchOutlined style={{ color: '#1668dc' }} /> Resen Çalışmalar
                </span>
                <strong style={{ color: 'var(--text-primary)' }}>{veri?.genelToplam?.resen ?? 0}</strong>
              </div>
              <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', padding: '6px 10px', background: 'var(--bg-surface)', borderRadius: 6 }}>
                <span style={{ color: 'var(--text-primary)', fontSize: 12, display: 'flex', alignItems: 'center', gap: 6 }}>
                  <FileProtectOutlined style={{ color: '#52c41a' }} /> Adli Evrak
                </span>
                <strong style={{ color: 'var(--text-primary)' }}>{veri?.genelToplam?.evrak ?? 0}</strong>
              </div>
              <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', padding: '6px 10px', background: 'var(--bg-surface)', borderRadius: 6 }}>
                <span style={{ color: 'var(--text-primary)', fontSize: 12, display: 'flex', alignItems: 'center', gap: 6 }}>
                  <StopOutlined style={{ color: '#ff4d4f' }} /> Erişim Engelleme
                </span>
                <strong style={{ color: 'var(--text-primary)' }}>{veri?.genelToplam?.erisim ?? 0}</strong>
              </div>
              <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', padding: '6px 10px', background: 'var(--border-subtle)', borderRadius: 6, marginTop: 2 }}>
                <span style={{ color: 'var(--text-primary)', fontSize: 12, fontWeight: 600 }}>Genel Toplam İşlem</span>
                <strong style={{ color: '#52c41a', fontSize: 14 }}>{veri?.genelToplam?.toplam ?? 0}</strong>
              </div>
            </div>
          </div>
        </div>

        {/* 5. Son İşlemlerim */}
        <div style={kartStyle}>
          <div style={{ color: 'var(--text-secondary)', fontSize: 12, marginBottom: 8, display: 'flex', alignItems: 'center', justifyContent: 'space-between' }}>
            <span style={{ display: 'flex', alignItems: 'center', gap: 6 }}>
              <HistoryOutlined /> Son İşlemlerim ({veri?.sonIslemler?.length || 0})
            </span>
            <span style={{ color: 'var(--text-tertiary)', fontSize: 11 }}>En son 15 işlem</span>
          </div>

          {veri?.sonIslemler?.length ? (
            veri.sonIslemler.map((s, i) => {
              const cfg = MODUL_CONFIG[s.modul] || { renk: '#8c8c8c', icon: <CheckCircleOutlined /> }
              return (
                <div
                  key={s.id || i}
                  style={{
                    display: 'flex',
                    alignItems: 'center',
                    gap: 10,
                    padding: '8px 0',
                    borderTop: i ? '1px solid var(--border-subtle)' : undefined,
                  }}
                >
                  <span style={{ color: cfg.renk, fontSize: 14, flexShrink: 0 }}>
                    {cfg.icon}
                  </span>
                  <span style={{ color: 'var(--text-tertiary)', fontSize: 11, width: 110, flexShrink: 0 }}>
                    {s.ts ? dayjs(s.ts).format('DD.MM.YYYY HH:mm') : (s.tarihStr || '-')}
                  </span>
                  <Tag color={s.modul === 'Resen Çalışmalar' ? 'blue' : s.modul === 'Adli Evrak' ? 'green' : 'red'} style={{ margin: 0, flexShrink: 0 }}>
                    {s.modul}
                  </Tag>
                  <span style={{ color: 'var(--text-primary)', fontSize: 12, fontWeight: 600, flexShrink: 0 }}>
                    {s.islem}
                  </span>
                  <Tooltip title={s.detay}>
                    <span style={{ color: 'var(--text-secondary)', fontSize: 11, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap', flex: 1 }}>
                      {s.detay}
                    </span>
                  </Tooltip>
                </div>
              )
            })
          ) : (
            <Empty
              image={Empty.PRESENTED_IMAGE_SIMPLE}
              description={<span style={{ color: 'var(--text-tertiary)' }}>Henüz kayıtlı işlem bulunmuyor</span>}
            />
          )}
        </div>
      </Spin>
    </div>
  )
}
