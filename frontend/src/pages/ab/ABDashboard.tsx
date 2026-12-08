import React, { useEffect, useMemo, useState } from 'react'
import { Row, Col, Card, Statistic, Table, Tag, Button, Space, Empty, Spin, message, Tooltip } from 'antd'
import { useNavigate } from 'react-router-dom'
import ReactECharts from 'echarts-for-react'
import {
  ExperimentOutlined,
  FolderOpenOutlined,
  CalendarOutlined,
  BarChartOutlined,
  DownloadOutlined,
  CheckCircleOutlined,
  ClockCircleOutlined,
  TeamOutlined,
  MobileOutlined,
  HddOutlined,
  SafetyCertificateOutlined,
  RightOutlined,
} from '@ant-design/icons'
import { useThemeColors } from '../../utils/themeColors'
import {
  ABDosyaKaydi,
  ABHaftalikDonem,
  ABAylikTablolar,
  ABYillikTablo,
  AB_DURUM_META,
  calcAyToplamMateryal,
  calcDosyaGenelToplam,
  calcDosyaMobilToplam,
  calcDosyaVeriToplam,
  calcHareketBitenMateryal,
  calcHareketYeniMateryal,
  exportABKurumsalExcel,
  formatNumberTr,
  loadABAllData,
  toNum,
} from './abTypesAndHelpers'

export default function ABDashboard() {
  const tc = useThemeColors()
  const navigate = useNavigate()

  const [loading, setLoading] = useState(true)
  const [exporting, setExporting] = useState(false)
  const [dosyalar, setDosyalar] = useState<ABDosyaKaydi[]>([])
  const [haftaliklar, setHaftaliklar] = useState<ABHaftalikDonem[]>([])
  const [aylikTablolar, setAylikTablolar] = useState<ABAylikTablolar>({})
  const [yillikTablo, setYillikTablo] = useState<ABYillikTablo>({})
  const [sahisToplam, setSahisToplam] = useState<number>(0)

  useEffect(() => {
    let mounted = true
    loadABAllData()
      .then((res) => {
        if (!mounted) return
        setDosyalar(res.dosyalar)
        setHaftaliklar(res.haftaliklar)
        setAylikTablolar(res.aylikTablolar)
        setYillikTablo(res.yillikTablo)
        setSahisToplam(res.sahisToplam)
      })
      .finally(() => {
        if (mounted) setLoading(false)
      })
    return () => {
      mounted = false
    }
  }, [])

  const sonHafta = haftaliklar[0] || null

  const aktifYil = useMemo(() => {
    const years = Object.keys(aylikTablolar).sort((a, b) => Number(b) - Number(a))
    return years[0] || String(new Date().getFullYear())
  }, [aylikTablolar])

  const aktifYilSonAyToplam = useMemo(() => {
    const yd = aylikTablolar[aktifYil]
    if (!yd) return toNum(yillikTablo[aktifYil]?.toplam)
    for (let m = 12; m >= 1; m--) {
      const rec = yd[String(m)]
      if (rec && (rec.girildi || calcAyToplamMateryal(rec) > 0)) {
        return calcAyToplamMateryal(rec)
      }
    }
    return toNum(yillikTablo[aktifYil]?.toplam)
  }, [aylikTablolar, yillikTablo, aktifYil])

  // Grafik 1: Mobil vs Veri Kümülatif Materyal Dağılımı
  const donutOption = useMemo(() => {
    const m = sonHafta?.mobil?.biten
    const v = sonHafta?.veri?.biten
    const rawData = [
      { name: 'Cep Telefonu', value: toNum(m?.cep_telefonu) },
      { name: 'SİM Kart', value: toNum(m?.sim_kart) },
      { name: 'Bilgisayar & HDD', value: toNum(v?.pc_hdd) },
      { name: 'DVD / CD / Kamera / DVR', value: toNum(v?.diger_veri) },
      { name: 'Flash Bellek', value: toNum(v?.flash_disk) },
      { name: 'Hafıza Kartı (Mobil)', value: toNum(m?.mobil_hafiza_karti) },
      { name: 'Hafıza Kartı (Veri)', value: toNum(v?.veri_hafiza_karti) },
      { name: 'Tablet', value: toNum(m?.tablet) },
    ].filter((d) => d.value > 0)
    const data = rawData.length > 0 ? rawData : [{ name: 'Henüz Veri Girilmedi', value: 0 }]

    return {
      backgroundColor: 'transparent',
      tooltip: {
        trigger: 'item',
        backgroundColor: tc.bgElevated,
        borderColor: tc.border,
        textStyle: { color: tc.text },
        formatter: (p: any) =>
          `<b>${p.name}</b><br/>Adet: <b>${formatNumberTr(p.value)}</b> (%${p.percent})`,
      },
      legend: {
        orient: 'vertical',
        right: 4,
        top: 'middle',
        textStyle: { color: tc.textSecondary, fontSize: 12 },
      },
      color: ['#13c2c2', '#1668dc', '#722ed1', '#fa8c16', '#52c41a', '#eb2f96', '#2f54eb', '#faad14'],
      series: [
        {
          name: 'Biten Materyal',
          type: 'pie',
          radius: ['46%', '74%'],
          center: ['33%', '50%'],
          avoidLabelOverlap: true,
          itemStyle: {
            borderRadius: 6,
            borderColor: tc.bgSurface,
            borderWidth: 2,
          },
          label: { show: false },
          data,
        },
      ],
    }
  }, [sonHafta, tc])

  // Grafik 2: Aktif Yıl Aylık Kümülatif İnceleme Seyri
  const aylikOption = useMemo(() => {
    const yd = aylikTablolar[aktifYil] || {}
    const labels = Array.from({ length: 12 }, (_, i) => `${i + 1}. Ay`)
    const kumulatif = Array.from({ length: 12 }, (_, i) => {
      const r = yd[String(i + 1)]
      return r && r.girildi ? calcAyToplamMateryal(r) : null
    })
    const gelenEvrak = Array.from({ length: 12 }, (_, i) => {
      const r = yd[String(i + 1)]
      return r && (r.girildi || toNum(r.gelen_evrak) > 0) ? toNum(r.gelen_evrak) : null
    })

    return {
      backgroundColor: 'transparent',
      tooltip: {
        trigger: 'axis',
        backgroundColor: tc.bgElevated,
        borderColor: tc.border,
        textStyle: { color: tc.text },
      },
      legend: {
        top: 0,
        textStyle: { color: tc.textSecondary, fontSize: 12 },
      },
      grid: { left: 48, right: 24, top: 36, bottom: 28 },
      xAxis: {
        type: 'category',
        data: labels,
        axisLabel: { color: tc.textSecondary, fontSize: 11 },
        axisLine: { lineStyle: { color: tc.border } },
      },
      yAxis: {
        type: 'value',
        axisLabel: { color: tc.textSecondary, fontSize: 11 },
        splitLine: { lineStyle: { color: tc.borderSubtle, type: 'dashed' } },
      },
      series: [
        {
          name: 'Kümülatif İncelenen Materyal',
          type: 'bar',
          barMaxWidth: 26,
          itemStyle: { color: '#13c2c2', borderRadius: [4, 4, 0, 0] },
          data: kumulatif,
        },
        {
          name: 'Kümülatif Gelen Fiziki Evrak (Şahıs)',
          type: 'line',
          smooth: true,
          symbolSize: 7,
          itemStyle: { color: '#fa8c16' },
          lineStyle: { width: 3, color: '#fa8c16' },
          data: gelenEvrak,
        },
      ],
    }
  }, [aylikTablolar, aktifYil, tc])

  // Grafik 3: Yıllar Arası Suç Unsuru Karşılaştırması (2013 - 2026+)
  const yillikOption = useMemo(() => {
    const years = Object.keys(yillikTablo).sort((a, b) => Number(a) - Number(b))
    const totals = years.map((y) => toNum(yillikTablo[y]?.toplam))
    const baskanlik = years.map((y) => {
      const v = yillikTablo[y]?.baskanliga_gonderilen
      return v !== null && v !== undefined ? toNum(v) : null
    })

    return {
      backgroundColor: 'transparent',
      tooltip: {
        trigger: 'axis',
        backgroundColor: tc.bgElevated,
        borderColor: tc.border,
        textStyle: { color: tc.text },
      },
      legend: {
        top: 0,
        textStyle: { color: tc.textSecondary, fontSize: 12 },
      },
      grid: { left: 52, right: 24, top: 36, bottom: 28 },
      xAxis: {
        type: 'category',
        data: years,
        axisLabel: { color: tc.textSecondary, fontSize: 11 },
        axisLine: { lineStyle: { color: tc.border } },
      },
      yAxis: {
        type: 'value',
        axisLabel: { color: tc.textSecondary, fontSize: 11 },
        splitLine: { lineStyle: { color: tc.borderSubtle, type: 'dashed' } },
      },
      series: [
        {
          name: 'Yıllık İncelenen Suç Unsuru Toplamı',
          type: 'bar',
          barMaxWidth: 32,
          itemStyle: {
            color: '#1668dc',
            borderRadius: [4, 4, 0, 0],
          },
          label: {
            show: true,
            position: 'top',
            color: tc.textSecondary,
            fontSize: 10,
            formatter: (p: any) => formatNumberTr(p.value),
          },
          data: totals,
        },
        {
          name: 'Başkanlığa / Bölgeye Gönderilen',
          type: 'line',
          smooth: true,
          symbolSize: 7,
          itemStyle: { color: '#eb2f96' },
          lineStyle: { width: 2.5, color: '#eb2f96' },
          data: baskanlik,
        },
      ],
    }
  }, [yillikTablo, tc])

  const handleExportExcel = async () => {
    setExporting(true)
    try {
      await exportABKurumsalExcel({
        dosyalar,
        haftaliklar,
        aylikTablolar,
        yillikTablo,
        seciliYil: aktifYil,
      })
      message.success('5 sayfalı kurumsal Adli Bilişim Excel raporu indirildi.')
    } catch (err: any) {
      message.error('Excel oluşturulurken hata oluştu: ' + (err?.message || ''))
    } finally {
      setExporting(false)
    }
  }

  if (loading) {
    return (
      <div style={{ padding: 48, textAlign: 'center' }}>
        <Spin size="large" tip="Adli Bilişim verileri yükleniyor..." />
      </div>
    )
  }

  const sonHaftaBitenMat = calcHareketBitenMateryal(sonHafta?.hareket)
  const sonHaftaYeniMat = calcHareketYeniMateryal(sonHafta?.hareket)

  return (
    <div style={{ display: 'flex', flexDirection: 'column', gap: 16 }}>
      {/* Üst Başlık ve Hızlı İşlem Çubuğu */}
      <Card
        size="small"
        style={{
          borderLeft: '4px solid #13c2c2',
          background: tc.bgSurface,
        }}
      >
        <div
          style={{
            display: 'flex',
            flexWrap: 'wrap',
            justifyContent: 'space-between',
            alignItems: 'center',
            gap: 12,
          }}
        >
          <div>
            <div style={{ display: 'flex', alignItems: 'center', gap: 10 }}>
              <ExperimentOutlined style={{ fontSize: 22, color: '#13c2c2' }} />
              <span style={{ fontSize: 18, fontWeight: 700, color: tc.text }}>
                Adli Bilişim Büro Amirliği — Yönetim ve İstatistik Paneli
              </span>
              {sonHafta && (
                <Tag color="cyan" style={{ marginLeft: 4 }}>
                  Son Dönem: {sonHafta.donem_etiketi}
                </Tag>
              )}
            </div>
            <div style={{ fontSize: 12, color: tc.textSecondary, marginTop: 4 }}>
              Delil &amp; Bitenler Defteri, Haftalık Kümülatif Bakiye Devri, Suç Unsuru Aylık/Yıllık (2013–{aktifYil}) İstatistikleri ve Şahıs Rapor Arşivi
            </div>
          </div>

          <Space wrap>
            <Button
              type="primary"
              icon={<FolderOpenOutlined />}
              style={{ background: '#13c2c2', borderColor: '#13c2c2' }}
              onClick={() => navigate('/ab/kayitlar')}
            >
              Dosya &amp; Materyal Defteri
            </Button>
            <Button icon={<CalendarOutlined />} onClick={() => navigate('/ab/haftalik')}>
              Haftalık İstatistik Gir
            </Button>
            <Button icon={<BarChartOutlined />} onClick={() => navigate('/ab/istatistik')}>
              Aylık &amp; Yıllık Raporlar
            </Button>
            <Button
              icon={<DownloadOutlined />}
              loading={exporting}
              onClick={handleExportExcel}
            >
              Kurumsal Excel İndir
            </Button>
          </Space>
        </div>
      </Card>

      {/* 6'lı Özet KPI Kartları */}
      <Row gutter={[14, 14]}>
        <Col xs={24} sm={12} xl={4}>
          <Card size="small" hoverable onClick={() => navigate('/ab/haftalik')}>
            <Statistic
              title="Toplam Biten Materyal"
              value={toNum(sonHafta?.genel_toplam?.biten_materyal)}
              formatter={(v) => formatNumberTr(Number(v))}
              prefix={<CheckCircleOutlined style={{ color: '#13c2c2' }} />}
              valueStyle={{ color: '#13c2c2', fontWeight: 700, fontSize: 22 }}
            />
            <div style={{ fontSize: 11, color: tc.textSecondary, marginTop: 6 }}>
              Mobil: <b>{formatNumberTr(sonHafta?.mobil?.biten?.toplam)}</b> • Veri:{' '}
              <b>{formatNumberTr(sonHafta?.veri?.biten?.toplam)}</b>
            </div>
          </Card>
        </Col>

        <Col xs={24} sm={12} xl={4}>
          <Card size="small" hoverable onClick={() => navigate('/ab/haftalik')}>
            <Statistic
              title="Bekleyen Materyal"
              value={toNum(sonHafta?.genel_toplam?.bekleyen_materyal)}
              formatter={(v) => formatNumberTr(Number(v))}
              prefix={<ClockCircleOutlined style={{ color: '#fa8c16' }} />}
              valueStyle={{ color: '#fa8c16', fontWeight: 700, fontSize: 22 }}
            />
            <div style={{ fontSize: 11, color: tc.textSecondary, marginTop: 6 }}>
              Mobil: <b>{formatNumberTr(sonHafta?.mobil?.bekleyen?.toplam)}</b> • Veri:{' '}
              <b>{formatNumberTr(sonHafta?.veri?.bekleyen?.toplam)}</b> • Şahıs:{' '}
              <b>{formatNumberTr(sonHafta?.genel_toplam?.bekleyen_sahis)}</b>
            </div>
          </Card>
        </Col>

        <Col xs={24} sm={12} xl={4}>
          <Card size="small" hoverable onClick={() => navigate('/ab/haftalik')}>
            <Statistic
              title="Biten Şahıs (Kümülatif)"
              value={toNum(sonHafta?.genel_toplam?.biten_sahis)}
              formatter={(v) => formatNumberTr(Number(v))}
              prefix={<TeamOutlined style={{ color: '#1668dc' }} />}
              valueStyle={{ color: '#1668dc', fontWeight: 700, fontSize: 22 }}
            />
            <div style={{ fontSize: 11, color: tc.textSecondary, marginTop: 6 }}>
              Toplam İşlem Gören: <b>{formatNumberTr(sonHafta?.genel_toplam?.toplam_sahis)}</b> şahıs
            </div>
          </Card>
        </Col>

        <Col xs={24} sm={12} xl={4}>
          <Card size="small" hoverable onClick={() => navigate('/ab/istatistik')}>
            <Statistic
              title={`${aktifYil} Yılı İncelenen`}
              value={aktifYilSonAyToplam}
              formatter={(v) => formatNumberTr(Number(v))}
              prefix={<HddOutlined style={{ color: '#52c41a' }} />}
              valueStyle={{ color: '#52c41a', fontWeight: 700, fontSize: 22 }}
            />
            <div style={{ fontSize: 11, color: tc.textSecondary, marginTop: 6 }}>
              {aktifYil} yılı kümülatif suç unsuru toplamı
            </div>
          </Card>
        </Col>

        <Col xs={24} sm={12} xl={4}>
          <Card size="small" hoverable onClick={() => navigate('/ab/haftalik')}>
            <Statistic
              title="Son Hafta Biten / Gelen"
              value={sonHaftaBitenMat}
              suffix={
                <span style={{ fontSize: 13, color: tc.textSecondary }}>
                  / +{formatNumberTr(sonHaftaYeniMat)} yeni
                </span>
              }
              prefix={<MobileOutlined style={{ color: '#722ed1' }} />}
              valueStyle={{ color: '#722ed1', fontWeight: 700, fontSize: 22 }}
            />
            <div style={{ fontSize: 11, color: tc.textSecondary, marginTop: 6 }}>
              Şahıs: <b>{toNum(sonHafta?.hareket?.biten_sahis)}</b> biten /{' '}
              <b>+{toNum(sonHafta?.hareket?.yeni_sahis)}</b> yeni
            </div>
          </Card>
        </Col>

        <Col xs={24} sm={12} xl={4}>
          <Card size="small" hoverable onClick={() => navigate('/ab/kayitlar?sekme=tc')}>
            <Statistic
              title="TC Şahıs Rapor Arşivi"
              value={sahisToplam}
              formatter={(v) => formatNumberTr(Number(v))}
              prefix={<SafetyCertificateOutlined style={{ color: '#eb2f96' }} />}
              valueStyle={{ color: '#eb2f96', fontWeight: 700, fontSize: 22 }}
            />
            <div style={{ fontSize: 11, color: tc.textSecondary, marginTop: 6 }}>
              Rapor tutulan kayıtlı şahıs listesi
            </div>
          </Card>
        </Col>
      </Row>

      {/* Grafikler Satır 1: Pasta Dağılım + Aktif Yıl Aylık Kümülatif */}
      <Row gutter={[16, 16]}>
        <Col xs={24} lg={10}>
          <Card
            size="small"
            title="Kümülatif İncelenen Materyal Dağılımı (Mobil & Veri)"
            extra={
              <Button type="link" size="small" onClick={() => navigate('/ab/haftalik')}>
                Detay <RightOutlined />
              </Button>
            }
          >
            <ReactECharts option={donutOption} style={{ height: 285 }} />
          </Card>
        </Col>

        <Col xs={24} lg={14}>
          <Card
            size="small"
            title={`${aktifYil} Yılı Aylık Kümülatif Suç Unsuru ve Evrak Seyri`}
            extra={
              <Button type="link" size="small" onClick={() => navigate('/ab/istatistik')}>
                Tabloyu Aç <RightOutlined />
              </Button>
            }
          >
            <ReactECharts option={aylikOption} style={{ height: 285 }} />
          </Card>
        </Col>
      </Row>

      {/* Grafikler Satır 2: 2013 - 2026 Yıllar Arası Karşılaştırma */}
      <Card
        size="small"
        title={`Yıllar Arası İncelenen Suç Unsuru Karşılaştırması (2013 – ${aktifYil})`}
        extra={
          <Button type="link" size="small" onClick={() => navigate('/ab/istatistik?sekme=yillik')}>
            Yıllar Arası Tablo <RightOutlined />
          </Button>
        }
      >
        <ReactECharts option={yillikOption} style={{ height: 270 }} />
      </Card>

      {/* Alt Özet Tabloları: Son Haftalık Dönemler & Son Dosya Kayıtları */}
      <Row gutter={[16, 16]}>
        <Col xs={24} lg={12}>
          <Card
            size="small"
            title="Son Haftalık İstatistik Dönemleri"
            extra={
              <Button type="link" size="small" onClick={() => navigate('/ab/haftalik')}>
                Tüm Dönemler ({haftaliklar.length}) <RightOutlined />
              </Button>
            }
          >
            <Table
              size="small"
              rowKey="id"
              pagination={false}
              dataSource={haftaliklar.slice(0, 6)}
              columns={[
                {
                  title: 'Dönem Tarih Aralığı',
                  dataIndex: 'donem_etiketi',
                  key: 'donem_etiketi',
                  render: (val: string, r: ABHaftalikDonem) => (
                    <div>
                      <span style={{ fontWeight: 600 }}>{val}</span>
                      {r.not ? (
                        <div>
                          <Tag color="gold" style={{ fontSize: 10, marginTop: 2 }}>
                            {r.not}
                          </Tag>
                        </div>
                      ) : null}
                    </div>
                  ),
                },
                {
                  title: 'Haftalık Biten',
                  key: 'h_biten',
                  align: 'center',
                  render: (_: any, r: ABHaftalikDonem) => (
                    <Tag color="green">
                      {calcHareketBitenMateryal(r.hareket)} mat. / {toNum(r.hareket?.biten_sahis)} şahıs
                    </Tag>
                  ),
                },
                {
                  title: 'Yeni Gelen',
                  key: 'h_yeni',
                  align: 'center',
                  render: (_: any, r: ABHaftalikDonem) => (
                    <Tag color="blue">
                      +{calcHareketYeniMateryal(r.hareket)} mat. / +{toNum(r.hareket?.yeni_sahis)} şahıs
                    </Tag>
                  ),
                },
                {
                  title: 'Bekleyen Bakiye',
                  key: 'bekleyen',
                  align: 'right',
                  render: (_: any, r: ABHaftalikDonem) => (
                    <Tooltip title={`Mobil: ${r.mobil.bekleyen.toplam} | Veri: ${r.veri.bekleyen.toplam}`}>
                      <span style={{ fontWeight: 600, color: '#fa8c16' }}>
                        {formatNumberTr(r.genel_toplam.bekleyen_materyal)} mat.
                      </span>
                    </Tooltip>
                  ),
                },
              ]}
            />
          </Card>
        </Col>

        <Col xs={24} lg={12}>
          <Card
            size="small"
            title="Dosya & Materyal Defteri — Son Kayıtlar"
            extra={
              <Button type="link" size="small" onClick={() => navigate('/ab/kayitlar')}>
                Defteri Aç ({dosyalar.length}) <RightOutlined />
              </Button>
            }
          >
            {dosyalar.length === 0 ? (
              <Empty description="Henüz dosya kaydı yok" />
            ) : (
              <Table
                size="small"
                rowKey="id"
                pagination={false}
                dataSource={dosyalar.slice(0, 6)}
                columns={[
                  {
                    title: 'Birim / Sor. No',
                    key: 'birim',
                    render: (_: any, r: ABDosyaKaydi) => (
                      <div>
                        <div style={{ fontWeight: 600 }}>{r.birim || '—'}</div>
                        <div style={{ fontSize: 11, color: tc.textSecondary }}>
                          {r.sorusturma_no || '—'} {r.evrak_rafi ? `• Raf: ${r.evrak_rafi}` : ''}
                        </div>
                      </div>
                    ),
                  },
                  {
                    title: 'Şüpheli',
                    dataIndex: 'supheli',
                    key: 'supheli',
                    render: (v: string, r: ABDosyaKaydi) => (
                      <div>
                        <div>{v || '—'}</div>
                        {r.tc_kimlik && (
                          <div style={{ fontSize: 11, color: tc.textSecondary }}>{r.tc_kimlik}</div>
                        )}
                      </div>
                    ),
                  },
                  {
                    title: 'Materyal',
                    key: 'mat',
                    align: 'center',
                    render: (_: any, r: ABDosyaKaydi) => (
                      <Tooltip
                        title={`Mobil: ${calcDosyaMobilToplam(r)} | Veri: ${calcDosyaVeriToplam(r)}`}
                      >
                        <Tag color="cyan">{calcDosyaGenelToplam(r)} adet</Tag>
                      </Tooltip>
                    ),
                  },
                  {
                    title: 'Durum',
                    dataIndex: 'durum',
                    key: 'durum',
                    align: 'center',
                    render: (d: ABDosyaKaydi['durum']) => {
                      const meta = AB_DURUM_META[d] || AB_DURUM_META.beklemede
                      return <Tag color={meta.color}>{meta.label}</Tag>
                    },
                  },
                ]}
              />
            )}
          </Card>
        </Col>
      </Row>
    </div>
  )
}
