import React, { useState, useMemo, useEffect } from 'react'
import { Row, Col, Card, Table, Radio, Button, Statistic, Tag, Tabs, DatePicker, Select, Space } from 'antd'
const { RangePicker } = DatePicker;
import { DownloadOutlined, FilterOutlined } from '@ant-design/icons'
import dayjs from 'dayjs'
import isBetween from 'dayjs/plugin/isBetween'
import isSameOrAfter from 'dayjs/plugin/isSameOrAfter'
import isSameOrBefore from 'dayjs/plugin/isSameOrBefore'
import customParseFormat from 'dayjs/plugin/customParseFormat'
import axios from 'axios'
import * as XLSX from 'xlsx'
import ExcelJS from 'exceljs'
import { cleanGonderilenBirim } from '../../utils/resenExcelParser'
import { getCachedData, fetchCollectionData } from '../../utils/dataCache'

dayjs.extend(isBetween)
dayjs.extend(isSameOrAfter)
dayjs.extend(isSameOrBefore)
dayjs.extend(customParseFormat)

export default function ONLStatistik() {
  const [activeTab, setActiveTab] = useState('1')
  const [period, setPeriod] = useState('tumu')
  const [evrakDateFilterType, setEvrakDateFilterType] = useState<'evrak' | 'yukleme' | 'gonderilme'>('evrak')
  const [customRange, setCustomRange] = useState<any>([null, null])
  
  // States (bellek önbelleğinden 0ms başlangıç)
  const [resenData, setResenData] = useState<any[]>(() => getCachedData('onl_resen_data', []))
  const [evrakData, setEvrakData] = useState<any[]>(() => getCachedData('onl_evrak_data', []))
  const [engellemeData, setEngellemeData] = useState<any[]>(() => getCachedData('onl_erisim_engelleme', []))
  const [kontrolData, setKontrolData] = useState<any[]>(() => getCachedData('onl_kontrol_listesi', []))

  useEffect(() => {
    fetchCollectionData<any[]>('onl_resen_data').then(res => {
      if (Array.isArray(res.data)) setResenData(res.data)
    }).catch(() => {})

    fetchCollectionData<any[]>('onl_evrak_data').then(res => {
      if (Array.isArray(res.data)) setEvrakData(res.data)
    }).catch(() => {})

    fetchCollectionData<any[]>('onl_erisim_engelleme').then(res => {
      if (Array.isArray(res.data)) setEngellemeData(res.data)
    }).catch(() => {})

    fetchCollectionData<any[]>('onl_kontrol_listesi').then(res => {
      if (Array.isArray(res.data)) setKontrolData(res.data)
    }).catch(() => {})
  }, [])

  const parseTurkishDate = (raw: any): dayjs.Dayjs | null => {
    if (!raw || raw === '—' || raw === '-') return null
    const dateStr = String(raw).trim().split(' ')[0]
    if (!dateStr) return null

    // GG.AA.YYYY, G.A.YYYY, GG/AA/YYYY, GG-AA-YYYY
    const dmyMatch = dateStr.match(/^(\d{1,2})[./-](\d{1,2})[./-](\d{4})$/)
    if (dmyMatch) {
      const [, d, m, y] = dmyMatch
      const parsed = dayjs(`${y}-${m.padStart(2, '0')}-${d.padStart(2, '0')}`, 'YYYY-MM-DD', true)
      if (parsed.isValid()) return parsed
    }

    // YYYY-AA-GG, YYYY.AA.GG, YYYY/AA/GG
    const ymdMatch = dateStr.match(/^(\d{4})[./-](\d{1,2})[./-](\d{1,2})$/)
    if (ymdMatch) {
      const [, y, m, d] = ymdMatch
      const parsed = dayjs(`${y}-${m.padStart(2, '0')}-${d.padStart(2, '0')}`, 'YYYY-MM-DD', true)
      if (parsed.isValid()) return parsed
    }

    const strict = dayjs(dateStr, ['DD.MM.YYYY', 'D.M.YYYY', 'DD/MM/YYYY', 'D/M/YYYY', 'YYYY-MM-DD'], true)
    return strict.isValid() ? strict : null
  }

  const filterByPeriod = (data: any[], dateField: string, _format?: string[]) => {
    if (period === 'tumu') return data
    if (period === 'ozel' && (!customRange || !customRange[0] || !customRange[1])) {
      return data
    }
    const now = dayjs()
    const startRange = period === 'ozel' && customRange?.[0] ? dayjs(customRange[0]).startOf('day') : null
    const endRange = period === 'ozel' && customRange?.[1] ? dayjs(customRange[1]).endOf('day') : null

    return data.filter(d => {
      const rawVal = (d[dateField] && d[dateField] !== '—' && d[dateField] !== '-')
        ? d[dateField]
        : (d.yukleme_tarihi || d.tarih || d.rapor_tarihi)
      const itemDate = parseTurkishDate(rawVal)
      if (!itemDate) return false

      if (period === 'gunluk') return itemDate.isSame(now, 'day')
      if (period === 'haftalik') return itemDate.isSameOrAfter(now.startOf('week')) && itemDate.isSameOrBefore(now.endOf('week'))
      if (period === 'aylik') return itemDate.isSame(now, 'month')
      if (period === 'yillik') return itemDate.isSame(now, 'year')
      if (period === 'ozel' && startRange && endRange) {
        return itemDate.isSameOrAfter(startRange) && itemDate.isSameOrBefore(endRange)
      }
      return true
    })
  }

  // --- RESEN ---
  const filteredResen = useMemo(() => filterByPeriod(resenData, 'rapor_tarihi'), [resenData, period, customRange])
  const resenStats = useMemo(() => {
    const bySuc: Record<string, number> = {}
    const byPlatform: Record<string, number> = {}
    const byPersonel: Record<string, number> = {}
    const byBirim: Record<string, number> = {}
    const byBirimIlIci: Record<string, number> = {}
    const byBirimIlDisi: Record<string, number> = {}
    let birimIlIciTotal = 0
    let birimIlDisiTotal = 0
    let materyalCount = 0;
    let ipcCount = 0;

    filteredResen.forEach(d => {
      bySuc[d.suc_konusu || 'Bilinmiyor'] = (bySuc[d.suc_konusu || 'Bilinmiyor'] || 0) + 1
      byPlatform[d.platform || 'Bilinmiyor'] = (byPlatform[d.platform || 'Bilinmiyor'] || 0) + 1
      byPersonel[d.personel || 'Bilinmiyor'] = (byPersonel[d.personel || 'Bilinmiyor'] || 0) + 1
      const cleanedBirim = cleanGonderilenBirim(d.gonderilen_birim)
      if (cleanedBirim && cleanedBirim !== '—' && cleanedBirim !== '-') {
        byBirim[cleanedBirim] = (byBirim[cleanedBirim] || 0) + 1
        const gb = cleanedBirim.toLocaleLowerCase('tr-TR')
        const isIlDisi =
          (gb.includes('ssm') && !gb.startsWith('tokat')) ||
          gb.includes('daire') ||
          gb.includes('iller') ||
          gb.includes('baskanlig') ||
          gb.includes('başkanlığ')
        if (isIlDisi) {
          byBirimIlDisi[cleanedBirim] = (byBirimIlDisi[cleanedBirim] || 0) + 1
          birimIlDisiTotal++
        } else {
          byBirimIlIci[cleanedBirim] = (byBirimIlIci[cleanedBirim] || 0) + 1
          birimIlIciTotal++
        }
      }
      if (d.ele_gecen_malzeme && d.ele_gecen_malzeme.trim() !== '') materyalCount++
      if (d.ipc_durumu === 'İPC Uygulandı' || d.ipc_durumu === 'İPC Kesildi' || d.ipc_durumu === 'İPC Yazıldı' || (d.ipc_tutari && String(d.ipc_tutari).trim() !== '')) ipcCount++
    })

    return {
      total: filteredResen.length,
      suc: Object.entries(bySuc).map(([name, value]) => ({ name, value })).sort((a,b) => b.value - a.value),
      platform: Object.entries(byPlatform).map(([name, value]) => ({ name, value })).sort((a,b) => b.value - a.value),
      personel: Object.entries(byPersonel).map(([name, value]) => ({ name, value })).sort((a,b) => b.value - a.value),
      birim: Object.entries(byBirim).map(([name, value]) => ({ name, value })).sort((a,b) => b.value - a.value),
      birimIlIci: Object.entries(byBirimIlIci).map(([name, value]) => ({ name, value })).sort((a,b) => b.value - a.value),
      birimIlDisi: Object.entries(byBirimIlDisi).map(([name, value]) => ({ name, value })).sort((a,b) => b.value - a.value),
      birimIlIciTotal,
      birimIlDisiTotal,
      materyalCount,
      ipcCount
    }
  }, [filteredResen])

  // --- EVRAK ---
  const resolveEvrakDateRaw = (d: any, mode: 'evrak' | 'yukleme' | 'gonderilme'): string | null => {
    if (mode === 'evrak') return d?.tarih || d?.yukleme_tarihi || null
    if (mode === 'yukleme') return d?.yukleme_tarihi || d?.tarih || null
    if (d?.gonderilme && d.gonderilme !== '-' && d.gonderilme !== '—') {
      return String(d.gonderilme)
    }
    if ((d?.durum === 'gonderildi' || d?.durum === 'tamamlandi') && Array.isArray(d.log)) {
      for (let i = d.log.length - 1; i >= 0; i--) {
        const islem = String(d.log[i]?.islem || '').toLocaleLowerCase('tr-TR')
        if (islem.includes('gönderildi') || islem.includes('sevk edildi')) {
          return d.log[i]?.zaman || null
        }
      }
    }
    return null
  }

  const filteredEvrak = useMemo(() => {
    if (period === 'tumu') return evrakData
    if (period === 'ozel' && (!customRange || !customRange[0] || !customRange[1])) {
      return evrakData
    }
    const now = dayjs()
    const startRange = period === 'ozel' && customRange?.[0] ? dayjs(customRange[0]).startOf('day') : null
    const endRange = period === 'ozel' && customRange?.[1] ? dayjs(customRange[1]).endOf('day') : null

    return evrakData.filter(d => {
      const rawVal = resolveEvrakDateRaw(d, evrakDateFilterType)
      const itemDate = parseTurkishDate(rawVal)
      if (!itemDate) return false

      if (period === 'gunluk') return itemDate.isSame(now, 'day')
      if (period === 'haftalik') return itemDate.isSameOrAfter(now.startOf('week')) && itemDate.isSameOrBefore(now.endOf('week'))
      if (period === 'aylik') return itemDate.isSame(now, 'month')
      if (period === 'yillik') return itemDate.isSame(now, 'year')
      if (period === 'ozel' && startRange && endRange) {
        return itemDate.isSameOrAfter(startRange) && itemDate.isSameOrBefore(endRange)
      }
      return true
    })
  }, [evrakData, period, customRange, evrakDateFilterType])
  const evrakStats = useMemo(() => {
    const byTip: Record<string, number> = {}
    const byDurum: Record<string, number> = {}
    const byPersonel: Record<string, number> = {}
    const byGonderen: Record<string, number> = {}
    let tespitli = 0, tespitsiz = 0, toplamSahis = 0, tamamlanan = 0, bekleyen = 0
    filteredEvrak.forEach(d => {
      byTip[d.tip || 'Bilinmiyor'] = (byTip[d.tip || 'Bilinmiyor'] || 0) + 1
      byDurum[d.durum || 'Bilinmiyor'] = (byDurum[d.durum || 'Bilinmiyor'] || 0) + 1
      byPersonel[d.atanan_personel || 'Atanmamış'] = (byPersonel[d.atanan_personel || 'Atanmamış'] || 0) + 1
      if (d.gonderen && d.gonderen !== '-' && d.gonderen !== '—') {
        byGonderen[d.gonderen] = (byGonderen[d.gonderen] || 0) + 1
      }
      if (d.tespit_durumu === 'Tespitli') { tespitli++; toplamSahis += Number(d.sahis_sayisi) || 0 }
      else if (d.tespit_durumu === 'Tespitsiz') tespitsiz++
      if (d.durum === 'tamamlandi' || d.durum === 'gonderildi') tamamlanan++
      else bekleyen++
    })
    return {
      total: filteredEvrak.length,
      tamamlanan, bekleyen, tespitli, tespitsiz, toplamSahis,
      tip: Object.entries(byTip).map(([name, value]) => ({ name, value })).sort((a,b) => b.value - a.value),
      durum: Object.entries(byDurum).map(([name, value]) => ({ name, value })).sort((a,b) => b.value - a.value),
      personel: Object.entries(byPersonel).map(([name, value]) => ({ name, value })).sort((a,b) => b.value - a.value),
      gonderen: Object.entries(byGonderen).map(([name, value]) => ({ name, value })).sort((a,b) => b.value - a.value),
    }
  }, [filteredEvrak])

  // --- ENGELLEME ---
  const getEngellemeEvrakKey = (d: any, idx: number): string => {
    const raw = String(d?.mahkeme_karar_no ?? '').trim()
    if (!raw || raw === '—' || raw === '-') {
      return `__tekil_${d?.id ?? idx}`
    }
    const norm = raw
      .toLocaleLowerCase('tr-TR')
      .replace(/\s*\/\s*/g, '/')
      .replace(/[.,;:]+/g, ' ')
      .replace(/\s+/g, ' ')
      .trim()
    if (!norm || norm === 'yok' || norm === 'beklemede' || norm === 'belirtilmedi') {
      return `__tekil_${d?.id ?? idx}`
    }
    const cleaned = norm
      .replace(/\bkarar\s*(no|numarası|numarasi)?$/i, '')
      .replace(/\s+/g, ' ')
      .trim()
    return `karar:${cleaned || norm}`
  }

  const filteredEngelleme = useMemo(() => filterByPeriod(engellemeData, 'talep_tarihi'), [engellemeData, period, customRange])
  const engellemeStats = useMemo(() => {
    const uniqueEvrakSet = new Set<string>()
    const bySucSets: Record<string, Set<string>> = {}
    const byKurumSets: Record<string, Set<string>> = {}
    let totalTalep = 0
    let totalKabul = 0
    filteredEngelleme.forEach((d, idx) => {
      const evrakKey = getEngellemeEvrakKey(d, idx)
      uniqueEvrakSet.add(evrakKey)

      const sucName = d.suc_konusu || 'Bilinmiyor'
      if (!bySucSets[sucName]) bySucSets[sucName] = new Set<string>()
      bySucSets[sucName].add(evrakKey)

      const kurumName = d.kurum || 'Bilinmiyor'
      if (!byKurumSets[kurumName]) byKurumSets[kurumName] = new Set<string>()
      byKurumSets[kurumName].add(evrakKey)

      totalTalep += Number(d.talep_url_sayisi) || 0
      totalKabul += Number(d.kabul_sayisi) || 0
    })
    return {
      total: uniqueEvrakSet.size,
      totalTalep,
      totalKabul,
      suc: Object.entries(bySucSets).map(([name, set]) => ({ name, value: set.size })).sort((a, b) => b.value - a.value),
      kurum: Object.entries(byKurumSets).map(([name, set]) => ({ name, value: set.size })).sort((a, b) => b.value - a.value),
    }
  }, [filteredEngelleme])

  const tipLabels: Record<string, string> = {
    adli_evrak:  'Gelen Adli Evrak',
    diger_birim: 'Gelen Diğer Birim',
  }
  const durumLabels: Record<string, string> = {
    beklemede:   'Beklemede',
    zimmetlendi: 'Zimmetlendi',
    isleniyor:   'İşleniyor',
    gonderildi:  'Gönderildi',
    tamamlandi:  'Tamamlandı',
  }

  const statCols = [
    {
      title: 'Kategori', dataIndex: 'name',
      render: (v: string) => tipLabels[v] || durumLabels[v] || v,
    },
    { title: 'Sayı', dataIndex: 'value', render: (v: number) => <Tag color="blue">{v}</Tag> }
  ]

  const resenColumns = [
    { title: 'Rapor Düzenleme Tarihi', dataIndex: 'rapor_tarihi', width: 130 },
    { title: 'Suç Konusu(TCK Madde)', dataIndex: 'suc_konusu', width: 180 },
    { title: 'PLATFORM', dataIndex: 'platform', width: 100 },
    { title: 'KULLANICI ADI', dataIndex: 'kullanici', width: 120 },
    { title: 'URL ADRESİ', dataIndex: 'url', width: 150, render: (v:string) => <div style={{maxWidth:150, overflow:'hidden', textOverflow:'ellipsis', whiteSpace:'nowrap'}}>{v}</div> },
    { title: 'ADI SOYADI', dataIndex: 'supheli', width: 150 },
    { title: 'TC Kimlik No', dataIndex: 'tc_kimlik', width: 110, render: (v:string) => v || '-' },
    { title: 'ADRES', dataIndex: 'adres', width: 150, render: (v:string) => <div style={{maxWidth:150, overflow:'hidden', textOverflow:'ellipsis', whiteSpace:'nowrap'}}>{v || '-'}</div> },
    { title: 'BİRİM / ŞUBE', dataIndex: 'gonderilen_birim', width: 150 },
    { title: 'GİDEN EVRAK EBYS', dataIndex: 'ebys_no', width: 130, render: (v:string) => v || '-' },
    { title: 'AKIBETİ - NETİCESİ', dataIndex: 'adli_akibet', width: 150 },
    { title: 'ADLİ TEDBİR DURUMU', dataIndex: 'adli_tedbir', width: 150, render: (v:string) => v || '-' },
    { title: 'DÜZENLEYEN PERSONEL', dataIndex: 'personel', width: 150 },
  ]

  const handleExportExcel = () => {
    const wb = XLSX.utils.book_new()

    // 1. Resen Data (Detay)
    const resenFormatted = filteredResen.map(r => ({
      'Rapor Düzenleme Tarihi': r.rapor_tarihi || '-',
      'Suç Konusu(TCK Madde)': r.suc_konusu || '-',
      'PLATFORM': r.platform || '-',
      'KULLANICI ADI': r.kullanici || '-',
      'URL ADRESİ': r.url || '-',
      'ADI SOYADI': r.supheli || '-',
      'TC Kimlik No': r.tc_kimlik || '-',
      'ADRES': r.adres || '-',
      'BİRİM / ŞUBE': r.gonderilen_birim || '-',
      'GİDEN EVRAK EBYS': r.ebys_no || '-',
      'AKIBETİ - NETİCESİ': r.adli_akibet || '-',
      'ADLİ TEDBİR DURUMU': r.adli_tedbir || '-',
      'DÜZENLEYEN PERSONEL': r.personel || '-',
      'BİRİMLERE DÜZENLENEN RAPOR': r.birim_rapor || '-',
      'SUÇLARA GÖRE DÜZENLENEN': r.suc_rapor || '-',
      'ELE GEÇİRİLEN MATERYAL': r.ele_gecen_malzeme || '-',
      'İDARİ PARA CEZALARI': r.ipc_tutari || '-',
    }))
    const ws1 = XLSX.utils.json_to_sheet(resenFormatted)
    XLSX.utils.book_append_sheet(wb, ws1, "Resen_Calismalar")

    // 2. Evrak Data
    const evrakFormatted = filteredEvrak.map(e => ({
      'Tarih': e.tarih || '-',
      'Yükleme Tarihi': e.yukleme_tarihi || e.tarih || '-',
      'Gönderilme Tarihi': resolveEvrakDateRaw(e, 'gonderilme') || '-',
      'Evrak Türü': tipLabels[e.tip] || e.tip || '-',
      'Talep Eden Birim': e.gonderen || '-',
      'Durum': durumLabels[e.durum] || e.durum || '-',
      'Atanan Personel': e.atanan_personel || '-',
      'Özet': e.konu || e.ozet || '-'
    }))
    const ws2 = XLSX.utils.json_to_sheet(evrakFormatted)
    XLSX.utils.book_append_sheet(wb, ws2, "Adli_Evraklar")

    // 3. Erişim Engelleme
    const engellemeFormatted = filteredEngelleme.map(e => ({
      'Talep Tarihi': e.talep_tarihi || '-',
      'Suç Konusu': e.suc_konusu || '-',
      'Talep URL Sayısı': e.talep_url_sayisi || 0,
      'Kabul Edilen URL': e.kabul_sayisi || 0,
      'Reddedilen URL': e.red_sayisi || 0,
      'Kurum': e.kurum || '-',
      'Durum': e.durum || '-',
      'Mahkeme Karar No': e.mahkeme_karar_no || '-'
    }))
    const ws3 = XLSX.utils.json_to_sheet(engellemeFormatted)
    XLSX.utils.book_append_sheet(wb, ws3, "Erisim_Engelleme")

    XLSX.writeFile(wb, `Sube_Istatistik_${dayjs().format('DD_MM_YYYY')}.xlsx`)
  }

  const getPeriodRangeLabel = () => {
    const now = dayjs()
    if (period === 'gunluk') return now.format('DD.MM.YYYY')
    if (period === 'haftalik') return `${now.startOf('week').format('DD.MM.YYYY')}-${now.endOf('week').format('DD.MM.YYYY')}`
    if (period === 'aylik') return `${now.startOf('month').format('DD.MM.YYYY')}-${now.endOf('month').format('DD.MM.YYYY')}`
    if (period === 'yillik') return `${now.startOf('year').format('DD.MM.YYYY')}-${now.endOf('year').format('DD.MM.YYYY')}`
    if (period === 'ozel' && customRange?.[0] && customRange?.[1]) {
      return `${dayjs(customRange[0]).format('DD.MM.YYYY')}-${dayjs(customRange[1]).format('DD.MM.YYYY')}`
    }
    return 'TÜM DÖNEMLER'
  }

  const handleExportSayisalExcel = async () => {
    const wb = new ExcelJS.Workbook()
    const donemMetni = getPeriodRangeLabel()
    const evrakKriterEtiketi =
      evrakDateFilterType === 'gonderilme'
        ? 'Gönderilme Tarihine Göre'
        : evrakDateFilterType === 'yukleme'
          ? 'Yükleme Tarihine Göre'
          : 'Evrak Tarihine Göre'

    const thinBorder: Partial<ExcelJS.Borders> = {
      top: { style: 'thin', color: { argb: 'FF000000' } },
      left: { style: 'thin', color: { argb: 'FF000000' } },
      bottom: { style: 'thin', color: { argb: 'FF000000' } },
      right: { style: 'thin', color: { argb: 'FF000000' } },
    }
    const headerFill: ExcelJS.Fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FFE9EDF4' },
    }
    const subHeaderFill: ExcelJS.Fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FFF6F8FA' },
    }
    const blueAccentFill: ExcelJS.Fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FFC5D9F1' },
    }

    const styleRange = (
      ws: ExcelJS.Worksheet,
      rowIdx: number,
      colStart: number,
      colEnd: number,
      opts?: {
        bold?: boolean
        center?: boolean
        fill?: ExcelJS.Fill
        wrap?: boolean
        fontSize?: number
      }
    ) => {
      const row = ws.getRow(rowIdx)
      for (let c = colStart; c <= colEnd; c++) {
        const cell = row.getCell(c)
        cell.border = thinBorder
        cell.font = {
          name: 'Calibri',
          size: opts?.fontSize || 11,
          bold: Boolean(opts?.bold),
        }
        cell.alignment = {
          vertical: 'middle',
          horizontal: opts?.center ? 'center' : (typeof cell.value === 'number' ? 'right' : 'left'),
          wrapText: opts?.wrap ?? true,
        }
        if (opts?.fill) cell.fill = opts.fill
      }
    }

    const appendDistTable = (
      ws: ExcelJS.Worksheet,
      title: string,
      rows: { name: string; value: number }[],
      labelMapper?: (raw: string) => string
    ) => {
      ws.addRow([])
      const titleRow = ws.addRow([title, ''])
      ws.mergeCells(titleRow.number, 1, titleRow.number, 2)
      styleRange(ws, titleRow.number, 1, 2, { bold: true, center: true, fill: headerFill })
      titleRow.height = 22

      const colHeaderRow = ws.addRow(['KATEGORİ', 'SAYI'])
      styleRange(ws, colHeaderRow.number, 1, 2, { bold: true, fill: subHeaderFill })
      colHeaderRow.getCell(2).alignment = { vertical: 'middle', horizontal: 'center' }

      if (rows.length === 0) {
        const emptyRow = ws.addRow(['Kayıt bulunmuyor', 0])
        styleRange(ws, emptyRow.number, 1, 2)
        emptyRow.getCell(2).alignment = { vertical: 'middle', horizontal: 'center' }
      } else {
        let sum = 0
        rows.forEach(item => {
          sum += item.value
          const r = ws.addRow([labelMapper ? labelMapper(item.name) : item.name, item.value])
          styleRange(ws, r.number, 1, 2)
          r.getCell(2).alignment = { vertical: 'middle', horizontal: 'center' }
        })
        const totalRow = ws.addRow(['Toplam', sum])
        styleRange(ws, totalRow.number, 1, 2, { bold: true, fill: subHeaderFill })
        totalRow.getCell(2).alignment = { vertical: 'middle', horizontal: 'center' }
      }
    }

    // ── 1. Kontrol Edilen Hesap, Resen Tespit ve Adli/Diğer Birim Evrak hesaplamaları ──
    const filteredKontrol = filterByPeriod(kontrolData, 'tarih', ['DD.MM.YYYY'])
    const totalKontrolHesap = filteredKontrol.reduce((acc, k) => acc + (Number(k.hesap_sayisi) || 0), 0)

    // K sütunu ("TESPİTLERİN GÖNDERİLDİĞİ BİRİMLER") için kurumsal birim kısaltıcı
    const kisaltGonderilenBirim = (rawBirim: string): string => {
      const s = String(rawBirim || '').trim().replace(/\s+/g, ' ')
      if (!s) return s
      const lower = s.toLocaleLowerCase('tr-TR')

      // 1. Tam baş harf kısaltmalı özel birimler (TEM, KOM, OYİ, TDP, SSM)
      if (lower === 'terörle mücadele şube müdürlüğü') return 'TEM Şb. Md.'
      if (lower.startsWith('kaçakçılık ve organize suçlarla mücadele şube müdürlüğü')) return 'KOM Şb. Md.'
      if (lower === 'olay yeri inceleme şube müdürlüğü') return 'OYİ Şb. Md.'
      if (lower === 'toplum destekli polislik şube müdürlüğü') return 'TDP Şb. Md.'
      if (lower === 'siber suçlarla mücadele daire başkanlığı') return 'SSM Daire Bşk.'
      if (lower === 'siber suçlarla mücadele şube müdürlüğü') return 'SSM Şb. Md.'
      if (/\bssm$/i.test(s)) return s

      // 2. Polis Merkezi Amirliği -> ... PMA.
      if (lower.endsWith('polis merkezi amirliği')) {
        return s.replace(/\s*[Pp]olis\s+[Mm]erkezi\s+[Aa]mirli[ğg]i$/u, ' PMA.')
      }

      // 3. İlçe Emniyet Amirliği / Müdürlüğü
      if (lower.endsWith('ilçe emniyet amirliği')) {
        return s.replace(/\s*[İiIı]lçe\s+[Ee]mniyet\s+[Aa]mirli[ğg]i$/u, ' İlçe Emn. A.')
      }
      if (lower.endsWith('ilçe emniyet müdürlüğü')) {
        return s.replace(/\s*[İiIı]lçe\s+[Ee]mniyet\s+[Mm]üdürlü[ğg]ü$/u, ' İlçe Emn. Md.')
      }

      // 4. Diğer Şube Müdürlükleri (Mücadele -> Müc., Şube Müdürlüğü -> Şb. Md.)
      let out = s
        .replace(/\b[Mm]ücadele\b/gu, 'Müc.')
        .replace(/\bVe\b/g, 've')

      const outLower = out.toLocaleLowerCase('tr-TR')
      if (outLower.endsWith('şube müdürlüğü')) {
        return out.replace(/\s*[Şş]ube\s+[Mm]üdürlü[ğg]ü$/u, ' Şb. Md.')
      }

      // 5. Büro Amirlikleri -> ... Büro A.
      if (outLower.endsWith('büro amirliği')) {
        return out.replace(/\s*[Bb]üro\s+[Aa]mirli[ğg]i$/u, ' Büro A.')
      }

      // 6. Adli Makamlar ve Diğer Kurumlar
      out = out.replace(/[Cc]umhuriyet\s+[Bb]aşsavcılı[ğg]ı/gu, 'C.Başsavcılığı')
      out = out.replace(/[Hh][âa]kimli[ğg]i$/u, 'Hâk.')
      out = out.replace(/[Mm]ahkemesi$/u, 'Mah.')
      out = out.replace(/[Kk]omutanlı[ğg]ı$/u, 'K.lığı')
      out = out.replace(/[Bb]aşkanlı[ğg]ı$/u, 'Bşk.')
      out = out.replace(/[Mm]üdürlü[ğg]ü$/u, 'Md.')
      out = out.replace(/[Aa]mirli[ğg]i$/u, 'A.')

      return out.trim()
    }

    // Resen ve Adli/Diğer Evrak için ayrı gönderilen birim haritaları (kendi K sütunlarında kısaltılarak toplanır)
    const resenBirimMap: Record<string, number> = {}
    const evrakBirimMap: Record<string, number> = {}
    const addBirimCount = (targetMap: Record<string, number>, rawBirim: any) => {
      if (!rawBirim || rawBirim === '-' || rawBirim === '—') return
      const cleaned = cleanGonderilenBirim(String(rawBirim).trim()) || String(rawBirim).trim()
      if (!cleaned || cleaned === '-' || cleaned === '—' || cleaned === 'Belirtilmemiş Birim') return
      const shortLabel = kisaltGonderilenBirim(cleaned)
      targetMap[shortLabel] = (targetMap[shortLabel] || 0) + 1
    }

    // RESEN TESPİT kırılımı: Suç Konusu -> Gönderilen Birim (adet + şahıs)
    const resenBySuc: Record<
      string,
      { total: number; sahis: number; birimler: Record<string, { count: number; sahis: number }> }
    > = {}
    let totalResen = 0
    let totalResenSahis = 0

    filteredResen.forEach(r => {
      const suc = (r.suc_konusu && r.suc_konusu !== '—' && r.suc_konusu !== '-')
        ? String(r.suc_konusu).trim()
        : 'Belirtilmemiş Suç Konusu'
      const cleanedBirim = cleanGonderilenBirim(r.gonderilen_birim)
      const birim = (cleanedBirim && cleanedBirim !== '—' && cleanedBirim !== '-')
        ? cleanedBirim
        : 'Belirtilmemiş Birim'
      const sahis = r.tespit_durumu === 'Tespitsiz' ? 0 : (Number(r.sahis_sayisi) || 0)

      if (!resenBySuc[suc]) resenBySuc[suc] = { total: 0, sahis: 0, birimler: {} }
      resenBySuc[suc].total++
      resenBySuc[suc].sahis += sahis
      if (!resenBySuc[suc].birimler[birim]) resenBySuc[suc].birimler[birim] = { count: 0, sahis: 0 }
      resenBySuc[suc].birimler[birim].count++
      resenBySuc[suc].birimler[birim].sahis += sahis

      totalResen++
      totalResenSahis += sahis
      if (birim !== 'Belirtilmemiş Birim') addBirimCount(resenBirimMap, birim)
    })

    // ADLİ VE DİĞER BİRİMLER kırılımı: Suç Konusu -> Birim (adet + şahıs)
    const filteredEvrakForSayisal = filteredEvrak.filter(
      e => !e.tip || e.tip === 'adli_evrak' || e.tip === 'diger_birim'
    )
    const evrakBySuc: Record<
      string,
      { total: number; sahis: number; birimler: Record<string, { count: number; sahis: number }> }
    > = {}
    let totalAdli = 0
    let totalAdliSahis = 0

    filteredEvrakForSayisal.forEach(e => {
      totalAdli++
      const suc = (e.suc_konusu && e.suc_konusu !== '-' && e.suc_konusu !== '—')
        ? String(e.suc_konusu).trim()
        : ((e.konu && e.konu !== '-' && e.konu !== '—')
          ? String(e.konu).trim()
          : 'Belirtilmemiş Suç Konusu')
      const birim = (e.gonderen && e.gonderen !== '-' && e.gonderen !== '—')
        ? String(e.gonderen).trim()
        : 'Belirtilmemiş Birim'
      const sahis = e.tespit_durumu === 'Tespitsiz' ? 0 : (Number(e.sahis_sayisi) || 0)

      if (!evrakBySuc[suc]) evrakBySuc[suc] = { total: 0, sahis: 0, birimler: {} }
      evrakBySuc[suc].total++
      evrakBySuc[suc].sahis += sahis
      if (!evrakBySuc[suc].birimler[birim]) evrakBySuc[suc].birimler[birim] = { count: 0, sahis: 0 }
      evrakBySuc[suc].birimler[birim].count++
      evrakBySuc[suc].birimler[birim].sahis += sahis

      totalAdliSahis += sahis
      if (birim !== 'Belirtilmemiş Birim') addBirimCount(evrakBirimMap, birim)
    })

    const genelToplamSahis = totalResenSahis + totalAdliSahis

    const resenBirimEntries = Object.entries(resenBirimMap).sort((a, b) => a[0].localeCompare(b[0], 'tr-TR'))
    const resenBirimListStr = resenBirimEntries.map(([b, count]) => `${b} (${count})`).join('\n')

    const evrakBirimEntries = Object.entries(evrakBirimMap).sort((a, b) => a[0].localeCompare(b[0], 'tr-TR'))
    const evrakBirimListStr = evrakBirimEntries.map(([b, count]) => `${b} (${count})`).join('\n')

    // ═══════════════════════════════════════════════════════════════════════
    // SAYFA 1: Resen Çalışmalar (Sütunlar A..K; A:F birleşik kategori alanı)
    // ═══════════════════════════════════════════════════════════════════════
    const wsResen = wb.addWorksheet('Resen Çalışmalar')
    wsResen.columns = [
      { width: 38 },  // A (1)
      { width: 2.2 }, // B (2)
      { width: 2.2 }, // C (3)
      { width: 2.2 }, // D (4)
      { width: 2.2 }, // E (5)
      { width: 2.2 }, // F (6) -> A:F birleşik
      { width: 15 },  // G (7) -> RESEN TESPİT
      { width: 34 },  // H (8) -> ADLİ VE DİĞER BİRİMLER TALEBİ ÜZERİNE ARAŞTIRMA RAPORU
      { width: 15 },  // I (9) -> BİLGİ NOTU
      { width: 25 },  // J (10) -> TESPİT EDİLEN KİŞİ SAYISI
      { width: 38 },  // K (11) -> TESPİTLERİN GÖNDERİLDİĞİ BİRİMLER
    ]

    const empty11 = () => ['', '', '', '', '', '', '', '', '', '', '']

    // Satır 1: ÖNLEME FAALİYETLERİ (A1:K1)
    const rTitle1 = wsResen.addRow(['ÖNLEME FAALİYETLERİ', '', '', '', '', '', '', '', '', '', ''])
    wsResen.mergeCells(rTitle1.number, 1, rTitle1.number, 11)
    styleRange(wsResen, rTitle1.number, 1, 11, { bold: true, center: true, fill: headerFill, fontSize: 11 })
    rTitle1.height = 24

    // Satır 2: Dönem (A2:K2)
    const rPeriod1 = wsResen.addRow([donemMetni, '', '', '', '', '', '', '', '', '', ''])
    wsResen.mergeCells(rPeriod1.number, 1, rPeriod1.number, 11)
    styleRange(wsResen, rPeriod1.number, 1, 11, { bold: true, center: true, fill: headerFill })
    rPeriod1.height = 20

    // Satır 3: DÜZENLENEN (A3:K3)
    const rGroupHdr = wsResen.addRow(['DÜZENLENEN', '', '', '', '', '', '', '', '', '', ''])
    wsResen.mergeCells(rGroupHdr.number, 1, rGroupHdr.number, 11)
    styleRange(wsResen, rGroupHdr.number, 1, 11, { bold: true, center: true, fill: headerFill })
    rGroupHdr.height = 20

    // Satır 4: Sütun Başlıkları (A4:F4 birleşik + G4..K4)
    const rColHdr = wsResen.addRow([
      'KONTROL EDİLEN HESAP', '', '', '', '', '',
      'RESEN TESPİT',
      'ADLİ VE DİĞER BİRİMLER TALEBİ ÜZERİNE ARAŞTIRMA RAPORU',
      'BİLGİ NOTU',
      'TESPİT EDİLEN KİŞİ SAYISI',
      'TESPİTLERİN GÖNDERİLDİĞİ BİRİMLER',
    ])
    wsResen.mergeCells(rColHdr.number, 1, rColHdr.number, 6)
    styleRange(wsResen, rColHdr.number, 1, 11, { bold: true, center: true, fill: headerFill, wrap: true })
    rColHdr.getCell(1).alignment = { vertical: 'middle', horizontal: 'left', wrapText: true }
    rColHdr.height = 30

    // Satır 5..N: Üst Özet Değer Kutusu (K sütununda yalnızca Resen birimleri)
    const boxRowSpan = Math.max(3, resenBirimEntries.length)
    const rMainVals = wsResen.addRow([
      totalKontrolHesap, '', '', '', '', '',
      totalResen,
      totalAdli,
      '',
      genelToplamSahis,
      resenBirimListStr,
    ])
    rMainVals.height = 19
    styleRange(wsResen, rMainVals.number, 1, 11, { bold: true, center: true, wrap: true })
    for (let i = 1; i < boxRowSpan; i++) {
      const extraRow = wsResen.addRow(empty11())
      extraRow.height = 19
      styleRange(wsResen, extraRow.number, 1, 11, { bold: true, center: true, wrap: true })
    }
    const startBoxRow = rMainVals.number
    const endBoxRow = startBoxRow + boxRowSpan - 1
    wsResen.mergeCells(startBoxRow, 1, endBoxRow, 6) // A:F
    if (boxRowSpan > 1) {
      wsResen.mergeCells(startBoxRow, 7, endBoxRow, 7)   // G
      wsResen.mergeCells(startBoxRow, 8, endBoxRow, 8)   // H
      wsResen.mergeCells(startBoxRow, 9, endBoxRow, 9)   // I
      wsResen.mergeCells(startBoxRow, 10, endBoxRow, 10) // J
      wsResen.mergeCells(startBoxRow, 11, endBoxRow, 11) // K
    }
    wsResen.getCell(startBoxRow, 11).font = { name: 'Calibri', size: 11, bold: false }
    wsResen.getCell(startBoxRow, 11).alignment = { vertical: 'middle', horizontal: 'left', wrapText: true }

    // 1 satır boşluk
    wsResen.addRow([])

    // ── ALT TABLO 1: RESEN TESPİT (A..J) ──
    const rResenHdr = wsResen.addRow(['RESEN TESPİT', '', '', '', '', '', '', '', '', ''])
    wsResen.mergeCells(rResenHdr.number, 1, rResenHdr.number, 10)
    styleRange(wsResen, rResenHdr.number, 1, 10, { bold: true, center: true, fill: headerFill })
    rResenHdr.height = 21

    Object.keys(resenBySuc).sort((a, b) => a.localeCompare(b, 'tr-TR')).forEach(suc => {
      const info = resenBySuc[suc]
      const rSuc = wsResen.addRow([suc, '', '', '', '', '', info.total, '', '', info.sahis])
      wsResen.mergeCells(rSuc.number, 1, rSuc.number, 6)
      styleRange(wsResen, rSuc.number, 1, 10, { bold: true, fill: blueAccentFill })
      rSuc.getCell(1).alignment = { vertical: 'middle', horizontal: 'left', wrapText: true }
      rSuc.getCell(7).alignment = { vertical: 'middle', horizontal: 'center' }
      rSuc.getCell(10).alignment = { vertical: 'middle', horizontal: 'center' }

      Object.keys(info.birimler).sort((a, b) => a.localeCompare(b, 'tr-TR')).forEach(birim => {
        const bInfo = info.birimler[birim]
        const rBirim = wsResen.addRow(['  ' + birim, '', '', '', '', '', bInfo.count, '', '', bInfo.sahis])
        wsResen.mergeCells(rBirim.number, 1, rBirim.number, 6)
        styleRange(wsResen, rBirim.number, 1, 10)
        rBirim.getCell(1).alignment = { vertical: 'middle', horizontal: 'left', wrapText: true }
        rBirim.getCell(7).alignment = { vertical: 'middle', horizontal: 'center' }
        rBirim.getCell(10).alignment = { vertical: 'middle', horizontal: 'center' }
      })
    })

    const rResenTotal = wsResen.addRow(['Genel Toplam', '', '', '', '', '', totalResen, '', '', totalResenSahis])
    wsResen.mergeCells(rResenTotal.number, 1, rResenTotal.number, 6)
    styleRange(wsResen, rResenTotal.number, 1, 10, { bold: true, fill: blueAccentFill })
    rResenTotal.getCell(1).alignment = { vertical: 'middle', horizontal: 'left' }
    rResenTotal.getCell(7).alignment = { vertical: 'middle', horizontal: 'center' }
    rResenTotal.getCell(10).alignment = { vertical: 'middle', horizontal: 'center' }

    // 2 satır boşluk
    wsResen.addRow([])
    wsResen.addRow([])

    // ── ALT TABLO 2: ADLİ VE DİĞER BİRİMLER TALEBİ ÜZERİNE ARAŞTIRMA RAPORU (A..K) ──
    const rAdliHdr = wsResen.addRow([
      'ADLİ VE DİĞER BİRİMLER TALEBİ ÜZERİNE ARAŞTIRMA RAPORU',
      '', '', '', '', '', '', '', '', '',
      'TESPİTLERİN GÖNDERİLDİĞİ BİRİMLER',
    ])
    wsResen.mergeCells(rAdliHdr.number, 1, rAdliHdr.number, 10)
    styleRange(wsResen, rAdliHdr.number, 1, 11, { bold: true, center: true, fill: headerFill, wrap: true })
    rAdliHdr.height = 28

    let adliBodyStartRow = 0
    Object.keys(evrakBySuc).sort((a, b) => a.localeCompare(b, 'tr-TR')).forEach(suc => {
      const info = evrakBySuc[suc]
      const rSuc = wsResen.addRow([suc, '', '', '', '', '', info.total, '', '', info.sahis, ''])
      if (!adliBodyStartRow) adliBodyStartRow = rSuc.number
      wsResen.mergeCells(rSuc.number, 1, rSuc.number, 6)
      styleRange(wsResen, rSuc.number, 1, 10, { bold: true, fill: blueAccentFill })
      rSuc.getCell(1).alignment = { vertical: 'middle', horizontal: 'left', wrapText: true }
      rSuc.getCell(7).alignment = { vertical: 'middle', horizontal: 'center' }
      rSuc.getCell(10).alignment = { vertical: 'middle', horizontal: 'center' }
      rSuc.getCell(11).border = thinBorder

      Object.keys(info.birimler).sort((a, b) => a.localeCompare(b, 'tr-TR')).forEach(birim => {
        const bInfo = info.birimler[birim]
        const rBirim = wsResen.addRow(['  ' + birim, '', '', '', '', '', bInfo.count, '', '', bInfo.sahis, ''])
        wsResen.mergeCells(rBirim.number, 1, rBirim.number, 6)
        styleRange(wsResen, rBirim.number, 1, 10)
        rBirim.getCell(1).alignment = { vertical: 'middle', horizontal: 'left', wrapText: true }
        rBirim.getCell(7).alignment = { vertical: 'middle', horizontal: 'center' }
        rBirim.getCell(10).alignment = { vertical: 'middle', horizontal: 'center' }
        rBirim.getCell(11).border = thinBorder
      })
    })

    const rAdliTotal = wsResen.addRow(['Genel Toplam', '', '', '', '', '', totalAdli, '', '', totalAdliSahis, ''])
    if (!adliBodyStartRow) adliBodyStartRow = rAdliTotal.number
    wsResen.mergeCells(rAdliTotal.number, 1, rAdliTotal.number, 6)
    styleRange(wsResen, rAdliTotal.number, 1, 10, { bold: true, fill: blueAccentFill })
    rAdliTotal.getCell(1).alignment = { vertical: 'middle', horizontal: 'left' }
    rAdliTotal.getCell(7).alignment = { vertical: 'middle', horizontal: 'center' }
    rAdliTotal.getCell(10).alignment = { vertical: 'middle', horizontal: 'center' }
    rAdliTotal.getCell(11).border = thinBorder

    // Adli/Diğer Evrak K sütununu ilk suç satırından Genel Toplam satırına kadar tek beyaz kutu yap
    if (rAdliTotal.number > adliBodyStartRow) {
      wsResen.mergeCells(adliBodyStartRow, 11, rAdliTotal.number, 11)
    }
    const adliBirimCell = wsResen.getCell(adliBodyStartRow, 11)
    adliBirimCell.value = evrakBirimListStr
    adliBirimCell.border = thinBorder
    adliBirimCell.font = { name: 'Calibri', size: 11, bold: false }
    adliBirimCell.alignment = { vertical: 'middle', horizontal: 'left', wrapText: true }

    // ═══════════════════════════════════════════════════════════════════════
    // SAYFA 2: Adli-Diğer Evraklar
    // ═══════════════════════════════════════════════════════════════════════
    const wsEvrak = wb.addWorksheet('Adli-Diğer Evraklar')
    wsEvrak.columns = [
      { width: 42 }, // A
      { width: 22 }, // B
      { width: 22 }, // C
      { width: 18 }, // D
      { width: 18 }, // E
      { width: 24 }, // F
    ]

    const rTitle2 = wsEvrak.addRow(['ADLİ VE DİĞER BİRİM EVRAKLARI — SAYISAL İSTATİSTİK', '', '', '', '', ''])
    wsEvrak.mergeCells(rTitle2.number, 1, rTitle2.number, 6)
    styleRange(wsEvrak, rTitle2.number, 1, 6, { bold: true, center: true, fill: headerFill, fontSize: 12 })
    rTitle2.height = 24

    const rPeriod2 = wsEvrak.addRow([`${donemMetni} (${evrakKriterEtiketi})`, '', '', '', '', ''])
    wsEvrak.mergeCells(rPeriod2.number, 1, rPeriod2.number, 6)
    styleRange(wsEvrak, rPeriod2.number, 1, 6, { bold: true, center: true, fill: subHeaderFill })
    rPeriod2.height = 20

    wsEvrak.addRow([])

    const rEvrakCardsHdr = wsEvrak.addRow([
      'TOPLAM EVRAK',
      'TAMAMLANAN / GÖNDERİLEN',
      'BEKLEYEN / İŞLEMDE',
      'TESPİTLİ',
      'TESPİTSİZ',
      'TESPİT EDİLEN ŞAHIS',
    ])
    styleRange(wsEvrak, rEvrakCardsHdr.number, 1, 6, { bold: true, center: true, fill: headerFill })
    rEvrakCardsHdr.height = 24

    const rEvrakCardsVal = wsEvrak.addRow([
      evrakStats.total,
      evrakStats.tamamlanan,
      evrakStats.bekleyen,
      evrakStats.tespitli,
      evrakStats.tespitsiz,
      evrakStats.toplamSahis,
    ])
    styleRange(wsEvrak, rEvrakCardsVal.number, 1, 6, { bold: true, center: true })

    appendDistTable(wsEvrak, 'EVRAK TÜRÜNE GÖRE DAĞILIM', evrakStats.tip, raw => tipLabels[raw] || raw)
    appendDistTable(wsEvrak, 'DURUMA GÖRE DAĞILIM', evrakStats.durum, raw => durumLabels[raw] || raw)
    appendDistTable(wsEvrak, 'ZİMMETLİ PERSONELE GÖRE DAĞILIM', evrakStats.personel)
    appendDistTable(wsEvrak, 'TALEP EDEN BİRİME GÖRE DAĞILIM', evrakStats.gonderen)

    // ═══════════════════════════════════════════════════════════════════════
    // SAYFA 3: Erişim Engelleme
    // ═══════════════════════════════════════════════════════════════════════
    const wsEngel = wb.addWorksheet('Erişim Engelleme')
    wsEngel.columns = [
      { width: 46 }, // A
      { width: 30 }, // B
      { width: 30 }, // C
    ]

    const rTitle3 = wsEngel.addRow(['ERİŞİM ENGELLEME — SAYISAL İSTATİSTİK', '', ''])
    wsEngel.mergeCells(rTitle3.number, 1, rTitle3.number, 3)
    styleRange(wsEngel, rTitle3.number, 1, 3, { bold: true, center: true, fill: headerFill, fontSize: 12 })
    rTitle3.height = 24

    const rPeriod3 = wsEngel.addRow([donemMetni, '', ''])
    wsEngel.mergeCells(rPeriod3.number, 1, rPeriod3.number, 3)
    styleRange(wsEngel, rPeriod3.number, 1, 3, { bold: true, center: true, fill: subHeaderFill })
    rPeriod3.height = 20

    wsEngel.addRow([])

    const rEngelCardsHdr = wsEngel.addRow([
      'TOPLAM TALEP EVRAKI',
      'TOPLAM URL (TALEP EDİLEN)',
      'TOPLAM URL (KABUL EDİLEN)',
    ])
    styleRange(wsEngel, rEngelCardsHdr.number, 1, 3, { bold: true, center: true, fill: headerFill })
    rEngelCardsHdr.height = 24

    const rEngelCardsVal = wsEngel.addRow([
      engellemeStats.total,
      engellemeStats.totalTalep,
      engellemeStats.totalKabul,
    ])
    styleRange(wsEngel, rEngelCardsVal.number, 1, 3, { bold: true, center: true })

    appendDistTable(wsEngel, 'SUÇ KONUSUNA GÖRE TALEPLER', engellemeStats.suc)
    appendDistTable(wsEngel, 'KURUMLARA GÖRE TALEPLER', engellemeStats.kurum)

    // Dosyayı oluştur ve indir
    const buffer = await wb.xlsx.writeBuffer()
    const blob = new Blob([buffer], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    })
    const url = URL.createObjectURL(blob)
    const link = document.createElement('a')
    link.href = url
    link.download = `Sayisal_Istatistik_${dayjs().format('DD_MM_YYYY')}.xlsx`
    document.body.appendChild(link)
    link.click()
    document.body.removeChild(link)
    URL.revokeObjectURL(url)
  }

  const items = [
    {
      key: '1',
      label: 'Resen Çalışmalar',
      children: (
        <div>
          <Row gutter={16} style={{ marginBottom: 20 }}>
            <Col span={6}>
              <div style={{ background: 'var(--bg-elevated)', padding: 16, borderRadius: 8, border: '1px solid var(--border-color)' }}>
                <Statistic title={<span style={{color: 'var(--text-secondary)'}}>Toplam Rapor</span>} value={resenStats.total} valueStyle={{ color: '#58a6ff', fontWeight: 'bold' }} />
              </div>
            </Col>
            <Col span={6}>
              <div style={{ background: 'var(--bg-elevated)', padding: 16, borderRadius: 8, border: '1px solid var(--border-color)' }}>
                <Statistic title={<span style={{color: 'var(--text-secondary)'}}>Ele Geçirilen Materyal (Adet)</span>} value={resenStats.materyalCount} valueStyle={{ color: '#faad14', fontWeight: 'bold' }} />
              </div>
            </Col>
            <Col span={6}>
              <div style={{ background: 'var(--bg-elevated)', padding: 16, borderRadius: 8, border: '1px solid var(--border-color)' }}>
                <Statistic title={<span style={{color: 'var(--text-secondary)'}}>İdari Para Cezası (Adet)</span>} value={resenStats.ipcCount} valueStyle={{ color: '#f5222d', fontWeight: 'bold' }} />
              </div>
            </Col>
          </Row>
          <Row gutter={[16, 16]}>
            <Col span={8}>
              <Card title="Suçlara Göre" styles={{ header: { borderBottom: '1px solid var(--border-color)' }, body: { padding: 0 } }}>
                <Table dataSource={resenStats.suc} columns={statCols} pagination={false} size="small" rowKey="name" />
              </Card>
            </Col>
            <Col span={8}>
              <Card title="Platformlara Göre" styles={{ header: { borderBottom: '1px solid var(--border-color)' }, body: { padding: 0 } }}>
                <Table dataSource={resenStats.platform} columns={statCols} pagination={false} size="small" rowKey="name" />
              </Card>
            </Col>
            <Col span={8}>
              <Card title="Personele Göre" styles={{ header: { borderBottom: '1px solid var(--border-color)' }, body: { padding: 0 } }}>
                <Table dataSource={resenStats.personel} columns={statCols} pagination={false} size="small" rowKey="name" />
              </Card>
            </Col>
            <Col span={16}>
              <Card
                title={
                  <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', flexWrap: 'wrap', gap: 8 }}>
                    <span>Birimlere Düzenlenen Raporlar</span>
                    <div style={{ display: 'flex', alignItems: 'center', gap: 8, fontSize: 12, fontWeight: 500 }}>
                      <Tag color="green" style={{ margin: 0 }}>İl İçi: {resenStats.birimIlIciTotal}</Tag>
                      <Tag color="blue" style={{ margin: 0 }}>İl Dışı: {resenStats.birimIlDisiTotal}</Tag>
                      <Tag color="purple" style={{ margin: 0 }}>Toplam: {resenStats.birimIlIciTotal + resenStats.birimIlDisiTotal}</Tag>
                    </div>
                  </div>
                }
                styles={{ header: { borderBottom: '1px solid var(--border-color)' }, body: { padding: 0 } }}
              >
                <Row gutter={0}>
                  <Col xs={24} md={12} style={{ borderRight: '1px solid var(--border-color)' }}>
                    <div style={{
                      padding: '10px 14px',
                      background: 'rgba(63, 185, 80, 0.08)',
                      borderBottom: '1px solid var(--border-color)',
                      display: 'flex',
                      alignItems: 'center',
                      justifyContent: 'space-between',
                    }}>
                      <span style={{ color: '#3fb950', fontWeight: 700, fontSize: 13 }}>
                        İl İçi Birimler
                      </span>
                      <Tag color="green" style={{ margin: 0, fontWeight: 600 }}>
                        {resenStats.birimIlIciTotal} Rapor ({resenStats.birimIlIci.length} Birim)
                      </Tag>
                    </div>
                    <Table
                      dataSource={resenStats.birimIlIci}
                      columns={statCols}
                      pagination={false}
                      size="small"
                      rowKey="name"
                      locale={{ emptyText: 'İl içi rapor kaydı bulunmuyor' }}
                    />
                  </Col>
                  <Col xs={24} md={12}>
                    <div style={{
                      padding: '10px 14px',
                      background: 'rgba(88, 166, 255, 0.08)',
                      borderBottom: '1px solid var(--border-color)',
                      display: 'flex',
                      alignItems: 'center',
                      justifyContent: 'space-between',
                    }}>
                      <span style={{ color: '#58a6ff', fontWeight: 700, fontSize: 13 }}>
                        İl Dışı Birimler
                      </span>
                      <Tag color="blue" style={{ margin: 0, fontWeight: 600 }}>
                        {resenStats.birimIlDisiTotal} Rapor ({resenStats.birimIlDisi.length} Birim)
                      </Tag>
                    </div>
                    <Table
                      dataSource={resenStats.birimIlDisi}
                      columns={statCols}
                      pagination={false}
                      size="small"
                      rowKey="name"
                      locale={{ emptyText: 'İl dışı rapor kaydı bulunmuyor' }}
                    />
                  </Col>
                </Row>
              </Card>
            </Col>
          </Row>
        </div>
      )
    },
    {
      key: '2',
      label: 'Adli / Diğer Evraklar',
      children: (
        <div>
          {/* Üst stat kartları */}
          <Row gutter={[16, 16]} style={{ marginBottom: 20 }}>
            {[
              { label: 'Toplam Evrak', value: evrakStats.total, color: '#58a6ff' },
              { label: 'Tamamlanan', value: evrakStats.tamamlanan, color: '#52c41a' },
              { label: 'Bekleyen / İşlemde', value: evrakStats.bekleyen, color: '#faad14' },
              { label: 'Tespitli', value: evrakStats.tespitli, color: '#f5222d' },
              { label: 'Tespitsiz', value: evrakStats.tespitsiz, color: '#52c41a' },
              { label: 'Tespit Edilen Şahıs', value: evrakStats.toplamSahis, color: '#fa8c16' },
            ].map(s => (
              <Col span={4} key={s.label}>
                <div style={{ background: 'var(--bg-elevated)', padding: 16, borderRadius: 8, border: '1px solid var(--border-color)' }}>
                  <Statistic
                    title={<span style={{ color: 'var(--text-secondary)', fontSize: 12 }}>{s.label}</span>}
                    value={s.value}
                    valueStyle={{ color: s.color, fontWeight: 'bold' }}
                  />
                </div>
              </Col>
            ))}
          </Row>

          {/* Dağılım tabloları */}
          <Row gutter={[16, 16]} style={{ marginBottom: 16 }}>
            <Col span={6}>
              <Card title="Evrak Türüne Göre" styles={{ header: { borderBottom: '1px solid var(--border-color)' }, body: { padding: 0 } }}>
                <Table dataSource={evrakStats.tip} columns={statCols} pagination={false} size="small" rowKey="name" />
              </Card>
            </Col>
            <Col span={6}>
              <Card title="Duruma Göre" styles={{ header: { borderBottom: '1px solid var(--border-color)' }, body: { padding: 0 } }}>
                <Table dataSource={evrakStats.durum} columns={statCols} pagination={false} size="small" rowKey="name" />
              </Card>
            </Col>
            <Col span={6}>
              <Card title="Zimmetli Personele Göre" styles={{ header: { borderBottom: '1px solid var(--border-color)' }, body: { padding: 0 } }}>
                <Table dataSource={evrakStats.personel} columns={statCols} pagination={false} size="small" rowKey="name" />
              </Card>
            </Col>
            <Col span={6}>
              <Card title="Talep Eden Birime Göre" styles={{ header: { borderBottom: '1px solid var(--border-color)' }, body: { padding: 0 } }}>
                <Table dataSource={evrakStats.gonderen} columns={statCols} pagination={false} size="small" rowKey="name" />
              </Card>
            </Col>
          </Row>

        </div>
      )
    },
    {
      key: '3',
      label: 'Erişim Engelleme',
      children: (
        <div>
          <Row gutter={16} style={{ marginBottom: 20 }}>
            <Col span={6}>
              <div style={{ background: 'var(--bg-elevated)', padding: 16, borderRadius: 8, border: '1px solid var(--border-color)' }}>
                <Statistic title={<span style={{color: 'var(--text-secondary)'}}>Toplam Talep Evrakı</span>} value={engellemeStats.total} valueStyle={{ color: '#58a6ff', fontWeight: 'bold' }} />
              </div>
            </Col>
            <Col span={6}>
              <div style={{ background: 'var(--bg-elevated)', padding: 16, borderRadius: 8, border: '1px solid var(--border-color)' }}>
                <Statistic title={<span style={{color: 'var(--text-secondary)'}}>Toplam URL (Talep Edilen)</span>} value={engellemeStats.totalTalep} valueStyle={{ color: '#fa8c16', fontWeight: 'bold' }} />
              </div>
            </Col>
            <Col span={6}>
              <div style={{ background: 'var(--bg-elevated)', padding: 16, borderRadius: 8, border: '1px solid var(--border-color)' }}>
                <Statistic title={<span style={{color: 'var(--text-secondary)'}}>Toplam URL (Kabul Edilen)</span>} value={engellemeStats.totalKabul} valueStyle={{ color: '#52c41a', fontWeight: 'bold' }} />
              </div>
            </Col>
          </Row>
          <Row gutter={[16, 16]}>
            <Col span={12}>
              <Card title="Suç Konusuna Göre Talepler" styles={{ header: { borderBottom: '1px solid var(--border-color)' }, body: { padding: 0 } }}>
                <Table dataSource={engellemeStats.suc} columns={statCols} pagination={false} size="small" rowKey="name" />
              </Card>
            </Col>
            <Col span={12}>
              <Card title="Kurumlara Göre Talepler" styles={{ header: { borderBottom: '1px solid var(--border-color)' }, body: { padding: 0 } }}>
                <Table dataSource={engellemeStats.kurum} columns={statCols} pagination={false} size="small" rowKey="name" />
              </Card>
            </Col>
          </Row>
        </div>
      )
    }
  ]

  return (
    <div className="fade-in">
      <div className="page-header" style={{ marginBottom: 20 }}>
        <div>
          <h1 className="page-header__title" style={{ color: '#722ed1' }}>
            📊 Şube İstatistikleri
          </h1>
          <p className="page-header__subtitle">Seçili döneme ait modül bazlı detaylı istatistikler</p>
        </div>
        <div style={{ display: 'flex', gap: 12, alignItems: 'center', flexWrap: 'wrap' }}>
          {activeTab === '2' ? (
            <Space.Compact>
              <Select
                value={evrakDateFilterType}
                onChange={setEvrakDateFilterType}
                style={{ width: 210 }}
              >
                <Select.Option value="evrak">Evrak Tarihine Göre</Select.Option>
                <Select.Option value="yukleme">Yükleme Tarihine Göre</Select.Option>
                <Select.Option value="gonderilme">Gönderilme Tarihine Göre</Select.Option>
              </Select>
              <Radio.Group value={period} onChange={e => setPeriod(e.target.value)} buttonStyle="solid">
                <Radio.Button value="gunluk">Günlük</Radio.Button>
                <Radio.Button value="haftalik">Haftalık</Radio.Button>
                <Radio.Button value="aylik">Aylık</Radio.Button>
                <Radio.Button value="yillik">Yıllık</Radio.Button>
                <Radio.Button value="tumu">Tümü</Radio.Button>
                <Radio.Button value="ozel">Tarih Seç</Radio.Button>
              </Radio.Group>
            </Space.Compact>
          ) : (
            <Radio.Group value={period} onChange={e => setPeriod(e.target.value)} buttonStyle="solid">
              <Radio.Button value="gunluk">Günlük</Radio.Button>
              <Radio.Button value="haftalik">Haftalık</Radio.Button>
              <Radio.Button value="aylik">Aylık</Radio.Button>
              <Radio.Button value="yillik">Yıllık</Radio.Button>
              <Radio.Button value="tumu">Tümü</Radio.Button>
              <Radio.Button value="ozel">Tarih Seç</Radio.Button>
            </Radio.Group>
          )}
          {period === 'ozel' && (
            <RangePicker 
              format="DD.MM.YYYY" 
              value={customRange} 
              onChange={(dates) => setCustomRange(dates)} 
              style={{ background: 'var(--bg-base)', color: 'var(--text-primary)', borderColor: 'var(--border-color)' }}
            />
          )}
          <Button type="primary" onClick={handleExportExcel} icon={<DownloadOutlined />} style={{ background: '#238636', borderColor: '#238636' }}>
            Excel'e Aktar
          </Button>
          <Button type="primary" onClick={handleExportSayisalExcel} icon={<DownloadOutlined />} style={{ background: '#0969da', borderColor: '#0969da' }}>
            Sayısal İstatistik Aktar
          </Button>
        </div>
      </div>

      <Card styles={{ body: { padding: 0 } }}>
        <Tabs 
          activeKey={activeTab}
          onChange={setActiveTab}
          items={items} 
          style={{ padding: '0 20px' }} 
          size="large"
          tabBarStyle={{ marginBottom: 20 }}
        />
      </Card>
    </div>
  )
}
