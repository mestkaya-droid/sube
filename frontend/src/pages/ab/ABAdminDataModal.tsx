import React, { useEffect, useMemo, useState } from 'react'
import {
  Alert,
  Button,
  Card,
  Col,
  Divider,
  Form,
  InputNumber,
  Modal,
  Popconfirm,
  Row,
  Select,
  Space,
  Tabs,
  Tag,
  message,
} from 'antd'
import {
  ControlOutlined,
  DeleteOutlined,
  SafetyCertificateOutlined,
  WarningOutlined,
} from '@ant-design/icons'
import axios from 'axios'
import { isUserAdmin, useAuthStore } from '../../store'
import { setCachedData } from '../../utils/dataCache'
import { useThemeColors } from '../../utils/themeColors'
import {
  ABAylikTablolar,
  ABDosyaKaydi,
  ABHaftalikDonem,
  ABYillikTablo,
  AB_AY_ISIMLERI,
  AB_COLL_DOSYA,
  AB_COLL_HAFTALIK,
  AB_COLL_SAHIS,
  appendABSystemLog,
  calcAyToplamMateryal,
  createEmptyAyVerisi,
  formatNumberTr,
  loadABAllData,
  parseTrDateMs,
  resolveHaftalikYilAy,
  saveABAylikAndYillik,
  sortAndCascadeHaftalik,
  syncYillikFromAylikYear,
  toNum,
} from './abTypesAndHelpers'

export type ABAdminTabKey = 'dosya' | 'haftalik' | 'aylik' | 'kalibre'

interface Props {
  open: boolean
  defaultTab?: ABAdminTabKey
  onClose: () => void
  onDataChanged: () => void | Promise<void>
}

export default function ABAdminDataModal({
  open,
  defaultTab = 'dosya',
  onClose,
  onDataChanged,
}: Props) {
  const tc = useThemeColors()
  const user = useAuthStore((s) => s.user)
  const admin = isUserAdmin(user)
  const aktifKullanici = user?.full_name || user?.username || 'Admin'

  const [activeTab, setActiveTab] = useState<ABAdminTabKey>(defaultTab)
  const [busy, setBusy] = useState(false)
  const [dosyalar, setDosyalar] = useState<ABDosyaKaydi[]>([])
  const [sahisToplam, setSahisToplam] = useState(0)
  const [haftaliklar, setHaftaliklar] = useState<ABHaftalikDonem[]>([])
  const [aylikTablolar, setAylikTablolar] = useState<ABAylikTablolar>({})
  const [yillikTablo, setYillikTablo] = useState<ABYillikTablo>({})

  // Dosya seçici durumları
  const [dosyaListeTuru, setDosyaListeTuru] = useState<'TUMU' | 'delil' | 'biten'>('TUMU')
  const [dosyaYil, setDosyaYil] = useState<string>('TUMU')
  const [dosyaAy, setDosyaAy] = useState<string>('TUMU')

  // Haftalık seçici durumları
  const [hYilForWeek, setHYilForWeek] = useState<string>('TUMU')
  const [selectedWeekIds, setSelectedWeekIds] = useState<string[]>([])
  const [hDelMonthYil, setHDelMonthYil] = useState<string>('')
  const [hDelMonthAy, setHDelMonthAy] = useState<number>(1)
  const [hDelYil, setHDelYil] = useState<string>('')

  // Aylık & Yıllık seçici durumları
  const [ayDelYil, setAyDelYil] = useState<string>('')
  const [ayDelAy, setAyDelAy] = useState<number>(1)
  const [yillikDelYil, setYillikDelYil] = useState<string>('')

  // Bekleyen Bakiye Kalibrasyonu Formu
  const [calibrateForm] = Form.useForm()
  const calibrateWatched = Form.useWatch([], calibrateForm)

  const reloadLocal = async () => {
    const res = await loadABAllData(true)
    setDosyalar(res.dosyalar)
    setSahisToplam(res.sahisToplam)
    setHaftaliklar(res.haftaliklar)
    setAylikTablolar(res.aylikTablolar)
    setYillikTablo(res.yillikTablo)

    const hYears = Array.from(
      new Set(res.haftaliklar.map((w) => String(resolveHaftalikYilAy(w).yil)))
    ).sort((a, b) => Number(b) - Number(a))
    if (hYears.length > 0) {
      setHDelMonthYil((prev) => (prev && hYears.includes(prev) ? prev : hYears[0]))
      setHDelYil((prev) => (prev && hYears.includes(prev) ? prev : hYears[0]))
    } else {
      setHDelMonthYil('')
      setHDelYil('')
    }

    const ayYears = Array.from(
      new Set([...Object.keys(res.aylikTablolar || {}), ...Object.keys(res.yillikTablo || {})])
    ).sort((a, b) => Number(b) - Number(a))
    if (ayYears.length > 0) {
      setAyDelYil((prev) => (prev && ayYears.includes(prev) ? prev : ayYears[0]))
      setYillikDelYil((prev) => (prev && ayYears.includes(prev) ? prev : ayYears[0]))
    } else {
      setAyDelYil('')
      setYillikDelYil('')
    }

    // Kalibrasyon formunu en güncel dönemin bekleyen değerleriyle doldur
    const chrono = [...res.haftaliklar].sort(
      (a, b) => (parseTrDateMs(a.bitis_tarihi) || a.sira_no) - (parseTrDateMs(b.bitis_tarihi) || b.sira_no)
    )
    const latest = chrono[chrono.length - 1]
    if (latest) {
      calibrateForm.setFieldsValue({
        bekleyen_sahis: toNum(latest.genel_toplam?.bekleyen_sahis),
        cep_telefonu: toNum(latest.mobil?.bekleyen?.cep_telefonu),
        sim_kart: toNum(latest.mobil?.bekleyen?.sim_kart),
        mobil_hafiza_karti: toNum(latest.mobil?.bekleyen?.mobil_hafiza_karti),
        tablet: toNum(latest.mobil?.bekleyen?.tablet),
        pc_hdd: toNum(latest.veri?.bekleyen?.pc_hdd),
        flash_disk: toNum(latest.veri?.bekleyen?.flash_disk),
        veri_hafiza_karti: toNum(latest.veri?.bekleyen?.veri_hafiza_karti),
        diger_veri: toNum(latest.veri?.bekleyen?.diger_veri),
      })
    }
  }

  useEffect(() => {
    if (open && admin) {
      setActiveTab(defaultTab)
      setSelectedWeekIds([])
      reloadLocal()
    }
  }, [open, admin, defaultTab])

  if (!admin) return null

  const runAction = async (fn: () => Promise<void>) => {
    setBusy(true)
    try {
      await fn()
      await reloadLocal()
      await onDataChanged()
    } catch (err: any) {
      message.error('İşlem sırasında hata oluştu: ' + (err?.message || ''))
    } finally {
      setBusy(false)
    }
  }

  // ── 1. DOSYA & MATERYAL DEFTERİ HESAPLARI ──
  const delilSayisi = useMemo(
    () => dosyalar.filter((d) => d.liste_turu !== 'biten').length,
    [dosyalar]
  )
  const bitenSayisi = useMemo(
    () => dosyalar.filter((d) => d.liste_turu === 'biten').length,
    [dosyalar]
  )
  const dosyaYillari = useMemo(() => {
    const s = new Set<string>()
    dosyalar.forEach((d) => {
      const ms = parseTrDateMs(d.gelis_tarihi) || parseTrDateMs(d.bitis_tarihi) || parseTrDateMs(d.tarih)
      if (ms) s.add(String(new Date(ms).getFullYear()))
    })
    return Array.from(s).sort((a, b) => Number(b) - Number(a))
  }, [dosyalar])

  const matchedDosyalar = useMemo(() => {
    return dosyalar.filter((d) => {
      if (dosyaListeTuru !== 'TUMU') {
        const tur = d.liste_turu === 'biten' ? 'biten' : 'delil'
        if (tur !== dosyaListeTuru) return false
      }
      const ms = parseTrDateMs(d.gelis_tarihi) || parseTrDateMs(d.bitis_tarihi) || parseTrDateMs(d.tarih)
      if (dosyaYil !== 'TUMU') {
        if (!ms || String(new Date(ms).getFullYear()) !== dosyaYil) return false
      }
      if (dosyaAy !== 'TUMU') {
        if (!ms || String(new Date(ms).getMonth() + 1) !== dosyaAy) return false
      }
      return true
    })
  }, [dosyalar, dosyaListeTuru, dosyaYil, dosyaAy])

  // ── 2. HAFTALIK İSTATİSTİK HESAPLARI ──
  const haftalikYillari = useMemo(() => {
    const s = new Set<string>()
    haftaliklar.forEach((w) => s.add(String(resolveHaftalikYilAy(w).yil)))
    return Array.from(s).sort((a, b) => Number(b) - Number(a))
  }, [haftaliklar])

  const weekOptions = useMemo(() => {
    return haftaliklar
      .filter((w) => hYilForWeek === 'TUMU' || String(resolveHaftalikYilAy(w).yil) === hYilForWeek)
      .map((w) => ({
        value: w.id,
        label: `${w.donem_etiketi} (${resolveHaftalikYilAy(w).ay}. Ay / ${resolveHaftalikYilAy(w).yil})`,
      }))
  }, [haftaliklar, hYilForWeek])

  const matchedHaftalikMonth = useMemo(() => {
    if (!hDelMonthYil) return []
    return haftaliklar.filter((w) => {
      const { yil, ay } = resolveHaftalikYilAy(w)
      return String(yil) === hDelMonthYil && ay === hDelMonthAy
    })
  }, [haftaliklar, hDelMonthYil, hDelMonthAy])

  const matchedHaftalikYear = useMemo(() => {
    if (!hDelYil) return []
    return haftaliklar.filter((w) => String(resolveHaftalikYilAy(w).yil) === hDelYil)
  }, [haftaliklar, hDelYil])

  // ── 3. AYLIK & YILLIK HESAPLARI ──
  const aylikYillari = useMemo(() => {
    return Array.from(
      new Set([...Object.keys(aylikTablolar || {}), ...Object.keys(yillikTablo || {})])
    ).sort((a, b) => Number(b) - Number(a))
  }, [aylikTablolar, yillikTablo])

  const selectedMonthPreviewTotal = useMemo(() => {
    if (!ayDelYil) return 0
    const rec = aylikTablolar[ayDelYil]?.[String(ayDelAy)]
    return rec ? calcAyToplamMateryal(rec) : 0
  }, [aylikTablolar, ayDelYil, ayDelAy])

  // ── 4. BEKLEYEN BAKİYE KALİBRASYONU HESAPLARI ──
  const chronoHaftaliklar = useMemo(
    () =>
      [...haftaliklar].sort(
        (a, b) => (parseTrDateMs(a.bitis_tarihi) || a.sira_no) - (parseTrDateMs(b.bitis_tarihi) || b.sira_no)
      ),
    [haftaliklar]
  )
  const latestChronoPeriod = useMemo(
    () => (chronoHaftaliklar.length > 0 ? chronoHaftaliklar[chronoHaftaliklar.length - 1] : null),
    [chronoHaftaliklar]
  )

  const handleCalibrateFixNegatives = () => {
    const cur = calibrateForm.getFieldsValue()
    const next: Record<string, number> = {}
    Object.keys(cur).forEach((k) => {
      next[k] = Math.max(0, toNum(cur[k]))
    })
    calibrateForm.setFieldsValue(next)
  }

  const handleCalibrateZeroAll = () => {
    calibrateForm.setFieldsValue({
      bekleyen_sahis: 0,
      cep_telefonu: 0,
      sim_kart: 0,
      mobil_hafiza_karti: 0,
      tablet: 0,
      pc_hdd: 0,
      flash_disk: 0,
      veri_hafiza_karti: 0,
      diger_veri: 0,
    })
  }

  const handleSaveCalibration = async () => {
    if (!chronoHaftaliklar.length || !latestChronoPeriod) return
    await runAction(async () => {
      const vals = await calibrateForm.validateFields()
      const oldest = chronoHaftaliklar[0]
      const latest = latestChronoPeriod

      const dSahis = toNum(vals.bekleyen_sahis) - toNum(latest.genel_toplam?.bekleyen_sahis)
      const dCep = toNum(vals.cep_telefonu) - toNum(latest.mobil?.bekleyen?.cep_telefonu)
      const dSim = toNum(vals.sim_kart) - toNum(latest.mobil?.bekleyen?.sim_kart)
      const dMhaf = toNum(vals.mobil_hafiza_karti) - toNum(latest.mobil?.bekleyen?.mobil_hafiza_karti)
      const dTab = toNum(vals.tablet) - toNum(latest.mobil?.bekleyen?.tablet)
      const dPc = toNum(vals.pc_hdd) - toNum(latest.veri?.bekleyen?.pc_hdd)
      const dFl = toNum(vals.flash_disk) - toNum(latest.veri?.bekleyen?.flash_disk)
      const dVhaf = toNum(vals.veri_hafiza_karti) - toNum(latest.veri?.bekleyen?.veri_hafiza_karti)
      const dDig = toNum(vals.diger_veri) - toNum(latest.veri?.bekleyen?.diger_veri)

      const curAcilis = oldest.acilis_bakiyesi
      const mBiten = {
        cep_telefonu: toNum(curAcilis?.mobil?.biten?.cep_telefonu),
        sim_kart: toNum(curAcilis?.mobil?.biten?.sim_kart),
        mobil_hafiza_karti: toNum(curAcilis?.mobil?.biten?.mobil_hafiza_karti),
        tablet: toNum(curAcilis?.mobil?.biten?.tablet),
        toplam: 0,
      }
      mBiten.toplam = mBiten.cep_telefonu + mBiten.sim_kart + mBiten.mobil_hafiza_karti + mBiten.tablet

      const mBek = {
        cep_telefonu: toNum(curAcilis?.mobil?.bekleyen?.cep_telefonu) + dCep,
        sim_kart: toNum(curAcilis?.mobil?.bekleyen?.sim_kart) + dSim,
        mobil_hafiza_karti: toNum(curAcilis?.mobil?.bekleyen?.mobil_hafiza_karti) + dMhaf,
        tablet: toNum(curAcilis?.mobil?.bekleyen?.tablet) + dTab,
        toplam: 0,
      }
      mBek.toplam = mBek.cep_telefonu + mBek.sim_kart + mBek.mobil_hafiza_karti + mBek.tablet

      const vBiten = {
        pc_hdd: toNum(curAcilis?.veri?.biten?.pc_hdd),
        flash_disk: toNum(curAcilis?.veri?.biten?.flash_disk),
        veri_hafiza_karti: toNum(curAcilis?.veri?.biten?.veri_hafiza_karti),
        diger_veri: toNum(curAcilis?.veri?.biten?.diger_veri),
        toplam: 0,
      }
      vBiten.toplam = vBiten.pc_hdd + vBiten.flash_disk + vBiten.veri_hafiza_karti + vBiten.diger_veri

      const vBek = {
        pc_hdd: toNum(curAcilis?.veri?.bekleyen?.pc_hdd) + dPc,
        flash_disk: toNum(curAcilis?.veri?.bekleyen?.flash_disk) + dFl,
        veri_hafiza_karti: toNum(curAcilis?.veri?.bekleyen?.veri_hafiza_karti) + dVhaf,
        diger_veri: toNum(curAcilis?.veri?.bekleyen?.diger_veri) + dDig,
        toplam: 0,
      }
      vBek.toplam = vBek.pc_hdd + vBek.flash_disk + vBek.veri_hafiza_karti + vBek.diger_veri

      const bitenSahis = toNum(curAcilis?.genel_toplam?.biten_sahis)
      const bekSahis = toNum(curAcilis?.genel_toplam?.bekleyen_sahis) + dSahis
      const bitenMat = mBiten.toplam + vBiten.toplam
      const bekMat = mBek.toplam + vBek.toplam

      const nextAcilis: NonNullable<ABHaftalikDonem['acilis_bakiyesi']> = {
        mobil: { biten: mBiten, bekleyen: mBek, toplam: mBiten.toplam + mBek.toplam },
        veri: { biten: vBiten, bekleyen: vBek, toplam: vBiten.toplam + vBek.toplam },
        genel_toplam: {
          biten_sahis: bitenSahis,
          bekleyen_sahis: bekSahis,
          toplam_sahis: bitenSahis + bekSahis,
          biten_materyal: bitenMat,
          bekleyen_materyal: bekMat,
          toplam_materyal: bitenMat + bekMat,
        },
      }

      const updatedRaw = haftaliklar.map((w) =>
        w.id === oldest.id ? { ...w, acilis_bakiyesi: nextAcilis } : w
      )
      const cascaded = sortAndCascadeHaftalik(updatedRaw, oldest.id)
      await axios.post(`/api/data/${AB_COLL_HAFTALIK}`, cascaded)
      setCachedData(AB_COLL_HAFTALIK, cascaded)

      const targetMatToplam =
        toNum(vals.cep_telefonu) +
        toNum(vals.sim_kart) +
        toNum(vals.mobil_hafiza_karti) +
        toNum(vals.tablet) +
        toNum(vals.pc_hdd) +
        toNum(vals.flash_disk) +
        toNum(vals.veri_hafiza_karti) +
        toNum(vals.diger_veri)

      await appendABSystemLog(
        aktifKullanici,
        'Admin Bekleyen Bakiye Kalibrasyonu',
        `${latest.donem_etiketi} sonu bekleyen bakiye ${toNum(vals.bekleyen_sahis)} şahıs / ${targetMatToplam} materyal olarak kalibre edildi.`
      )
      message.success(
        `Bekleyen bakiye kalibre edildi: ${toNum(vals.bekleyen_sahis)} şahıs, ${targetMatToplam} materyal.`
      )
    })
  }

  // ── İŞLEM HANDLERLARI ──
  const saveDosyalar = async (next: ABDosyaKaydi[], logMsg: string, toastMsg: string) => {
    await axios.post(`/api/data/${AB_COLL_DOSYA}`, next)
    setCachedData(AB_COLL_DOSYA, next)
    await appendABSystemLog(aktifKullanici, 'Admin Veri Silme (Defter)', logMsg)
    message.success(toastMsg)
  }

  const saveHaftaliklar = async (nextRaw: ABHaftalikDonem[], logMsg: string, toastMsg: string) => {
    let next = nextRaw
    if (nextRaw.length > 0) {
      const chrono = [...nextRaw].sort(
        (a, b) => (parseTrDateMs(a.bitis_tarihi) || a.sira_no) - (parseTrDateMs(b.bitis_tarihi) || b.sira_no)
      )
      next = sortAndCascadeHaftalik(nextRaw, chrono[0].id)
    }
    await axios.post(`/api/data/${AB_COLL_HAFTALIK}`, next)
    setCachedData(AB_COLL_HAFTALIK, next)
    await appendABSystemLog(aktifKullanici, 'Admin Veri Silme (Haftalık)', logMsg)
    message.success(toastMsg)
  }

  return (
    <Modal
      open={open}
      onCancel={onClose}
      footer={<Button onClick={onClose}>Kapat</Button>}
      width={860}
      destroyOnClose
      title={
        <Space>
          <SafetyCertificateOutlined style={{ color: '#ff4d4f' }} />
          <span>Adli Bilişim Veri Yönetimi — Silme &amp; Sıfırlama (Yalnızca Admin)</span>
        </Space>
      }
    >
      <Alert
        type="warning"
        showIcon
        icon={<WarningOutlined />}
        style={{ marginBottom: 14 }}
        message="Bu ekran yalnızca sistem yöneticisi (Admin) tarafından görülebilir."
        description="Silinen veya sıfırlanan kayıtlar ab.sqlite veritabanından kalıcı olarak kaldırılır. Her işlem sistem günlüğüne (log) kaydedilir."
      />

      <Tabs
        activeKey={activeTab}
        onChange={(k) => setActiveTab(k as ABAdminTabKey)}
        items={[
          {
            key: 'dosya',
            label: `📂 Dosya & Materyal Defteri (${dosyalar.length})`,
            children: (
              <div style={{ display: 'flex', flexDirection: 'column', gap: 12 }}>
                <Space wrap>
                  <Tag color="blue">Delil Listesi: <b>{delilSayisi}</b></Tag>
                  <Tag color="green">Bitenler Listesi: <b>{bitenSayisi}</b></Tag>
                  <Tag color="purple">TC Şahıs Arşivi: <b>{sahisToplam}</b></Tag>
                </Space>

                {/* Belirli Yıl / Ay Silme */}
                <Card size="small" title="Belirli Yıl / Ay Kayıtlarını Sil">
                  <Row gutter={[10, 10]} align="middle">
                    <Col xs={24} sm={7}>
                      <Select
                        value={dosyaListeTuru}
                        onChange={setDosyaListeTuru}
                        style={{ width: '100%' }}
                        options={[
                          { value: 'TUMU', label: 'Tüm Listeler (Delil + Biten)' },
                          { value: 'delil', label: 'Sadece Delil Listesi' },
                          { value: 'biten', label: 'Sadece Bitenler Listesi' },
                        ]}
                      />
                    </Col>
                    <Col xs={12} sm={5}>
                      <Select
                        value={dosyaYil}
                        onChange={setDosyaYil}
                        style={{ width: '100%' }}
                        options={[
                          { value: 'TUMU', label: 'Tüm Yıllar' },
                          ...dosyaYillari.map((y) => ({ value: y, label: `${y} Yılı` })),
                        ]}
                      />
                    </Col>
                    <Col xs={12} sm={5}>
                      <Select
                        value={dosyaAy}
                        onChange={setDosyaAy}
                        style={{ width: '100%' }}
                        options={[
                          { value: 'TUMU', label: 'Tüm Aylar' },
                          ...AB_AY_ISIMLERI.map((ad, i) => ({ value: String(i + 1), label: `${i + 1}. Ay (${ad})` })),
                        ]}
                      />
                    </Col>
                    <Col xs={24} sm={7}>
                      <Popconfirm
                        title={`${matchedDosyalar.length} dosya kaydı kalıcı olarak silinsin mi?`}
                        okText="Evet, Sil"
                        cancelText="Vazgeç"
                        okButtonProps={{ danger: true }}
                        disabled={matchedDosyalar.length === 0}
                        onConfirm={() =>
                          runAction(async () => {
                            const delIds = new Set(matchedDosyalar.map((d) => d.id))
                            const next = dosyalar.filter((d) => !delIds.has(d.id))
                            await saveDosyalar(
                              next,
                              `Filtreli silme (${dosyaListeTuru}, Yıl:${dosyaYil}, Ay:${dosyaAy}): ${delIds.size} kayıt silindi.`,
                              `${delIds.size} dosya kaydı silindi.`
                            )
                          })
                        }
                      >
                        <Button
                          danger
                          block
                          loading={busy}
                          disabled={matchedDosyalar.length === 0}
                          icon={<DeleteOutlined />}
                        >
                          Eşleşenleri Sil ({matchedDosyalar.length})
                        </Button>
                      </Popconfirm>
                    </Col>
                  </Row>
                </Card>

                {/* Ayrı Ayrı Sıfırlama */}
                <Card size="small" title="Defter Bölümlerini Ayrı Ayrı Sıfırla" style={{ borderColor: '#ff4d4f55' }}>
                  <Space wrap>
                    <Popconfirm
                      title={`Delil Listesindeki ${delilSayisi} kayıt silinsin mi?`}
                      okText="Evet, Sıfırla"
                      cancelText="Vazgeç"
                      okButtonProps={{ danger: true }}
                      disabled={delilSayisi === 0}
                      onConfirm={() =>
                        runAction(async () => {
                          const next = dosyalar.filter((d) => d.liste_turu === 'biten')
                          await saveDosyalar(next, `Delil Listesi sıfırlandı (${delilSayisi} kayıt).`, 'Delil Listesi sıfırlandı.')
                        })
                      }
                    >
                      <Button danger loading={busy} disabled={delilSayisi === 0} icon={<DeleteOutlined />}>
                        Delil Listesini Sıfırla ({delilSayisi})
                      </Button>
                    </Popconfirm>

                    <Popconfirm
                      title={`Bitenler Listesindeki ${bitenSayisi} kayıt silinsin mi?`}
                      okText="Evet, Sıfırla"
                      cancelText="Vazgeç"
                      okButtonProps={{ danger: true }}
                      disabled={bitenSayisi === 0}
                      onConfirm={() =>
                        runAction(async () => {
                          const next = dosyalar.filter((d) => d.liste_turu !== 'biten')
                          await saveDosyalar(next, `Bitenler Listesi sıfırlandı (${bitenSayisi} kayıt).`, 'Bitenler Listesi sıfırlandı.')
                        })
                      }
                    >
                      <Button danger loading={busy} disabled={bitenSayisi === 0} icon={<DeleteOutlined />}>
                        Bitenler Listesini Sıfırla ({bitenSayisi})
                      </Button>
                    </Popconfirm>

                    <Popconfirm
                      title={`TC Şahıs Arşivindeki ${sahisToplam} kayıt silinsin mi?`}
                      okText="Evet, Sıfırla"
                      cancelText="Vazgeç"
                      okButtonProps={{ danger: true }}
                      disabled={sahisToplam === 0}
                      onConfirm={() =>
                        runAction(async () => {
                          await axios.post(`/api/data/${AB_COLL_SAHIS}`, [])
                          setCachedData(AB_COLL_SAHIS, [])
                          await appendABSystemLog(aktifKullanici, 'Admin Veri Sıfırlama', `TC Şahıs Arşivi sıfırlandı (${sahisToplam} kayıt).`)
                          message.success('TC Şahıs Arşivi sıfırlandı.')
                        })
                      }
                    >
                      <Button danger loading={busy} disabled={sahisToplam === 0} icon={<DeleteOutlined />}>
                        TC Şahıs Arşivini Sıfırla ({sahisToplam})
                      </Button>
                    </Popconfirm>

                    <Popconfirm
                      title={`Tüm Dosya & Materyal Defteri (${dosyalar.length} kayıt) sıfırlansın mı?`}
                      okText="Evet, Tamamını Sıfırla"
                      cancelText="Vazgeç"
                      okButtonProps={{ danger: true }}
                      disabled={dosyalar.length === 0}
                      onConfirm={() =>
                        runAction(async () => {
                          await saveDosyalar([], `Dosya & Materyal Defteri tamamen sıfırlandı (${dosyalar.length} kayıt).`, 'Dosya & Materyal Defteri tamamen sıfırlandı.')
                        })
                      }
                    >
                      <Button type="primary" danger loading={busy} disabled={dosyalar.length === 0} icon={<DeleteOutlined />}>
                        Tüm Defteri Sıfırla ({dosyalar.length})
                      </Button>
                    </Popconfirm>
                  </Space>
                </Card>
              </div>
            ),
          },
          {
            key: 'haftalik',
            label: `📅 Haftalık İstatistik (${haftaliklar.length})`,
            children: (
              <div style={{ display: 'flex', flexDirection: 'column', gap: 12 }}>
                {/* Belirli Hafta(ları) Sil */}
                <Card size="small" title="Belirli Hafta(ları) Seçerek Sil">
                  <Row gutter={[10, 10]} align="middle">
                    <Col xs={24} sm={5}>
                      <Select
                        value={hYilForWeek}
                        onChange={(v) => {
                          setHYilForWeek(v)
                          setSelectedWeekIds([])
                        }}
                        style={{ width: '100%' }}
                        options={[
                          { value: 'TUMU', label: 'Tüm Yıllar' },
                          ...haftalikYillari.map((y) => ({ value: y, label: `${y} Yılı` })),
                        ]}
                      />
                    </Col>
                    <Col xs={24} sm={13}>
                      <Select
                        mode="multiple"
                        allowClear
                        showSearch
                        optionFilterProp="label"
                        placeholder="Silinecek haftalık dönem(ler)i seçin..."
                        value={selectedWeekIds}
                        onChange={setSelectedWeekIds}
                        style={{ width: '100%' }}
                        maxTagCount="responsive"
                        options={weekOptions}
                      />
                    </Col>
                    <Col xs={24} sm={6}>
                      <Popconfirm
                        title={`Seçili ${selectedWeekIds.length} haftalık dönem silinsin mi?`}
                        okText="Evet, Sil"
                        cancelText="Vazgeç"
                        okButtonProps={{ danger: true }}
                        disabled={selectedWeekIds.length === 0}
                        onConfirm={() =>
                          runAction(async () => {
                            const delSet = new Set(selectedWeekIds)
                            const next = haftaliklar.filter((w) => !delSet.has(w.id))
                            await saveHaftaliklar(
                              next,
                              `Seçili ${delSet.size} haftalık dönem silindi.`,
                              `${delSet.size} haftalık dönem silindi ve bakiye zinciri güncellendi.`
                            )
                            setSelectedWeekIds([])
                          })
                        }
                      >
                        <Button
                          danger
                          block
                          loading={busy}
                          disabled={selectedWeekIds.length === 0}
                          icon={<DeleteOutlined />}
                        >
                          Seçili Haftaları Sil ({selectedWeekIds.length})
                        </Button>
                      </Popconfirm>
                    </Col>
                  </Row>
                </Card>

                {/* Belirli Ayı / Yılı Sil */}
                <Row gutter={12}>
                  <Col xs={24} md={12}>
                    <Card size="small" title="Belirli Ayın Haftalarını Sil">
                      <Space direction="vertical" style={{ width: '100%' }}>
                        <Space style={{ width: '100%' }}>
                          <Select
                            value={hDelMonthYil || undefined}
                            onChange={setHDelMonthYil}
                            placeholder="Yıl"
                            style={{ width: 110 }}
                            options={haftalikYillari.map((y) => ({ value: y, label: `${y}` }))}
                          />
                          <Select
                            value={hDelMonthAy}
                            onChange={setHDelMonthAy}
                            style={{ width: 160 }}
                            options={AB_AY_ISIMLERI.map((ad, i) => ({ value: i + 1, label: `${i + 1}. Ay (${ad})` }))}
                          />
                        </Space>
                        <Popconfirm
                          title={`${hDelMonthYil} / ${hDelMonthAy}. ayındaki ${matchedHaftalikMonth.length} haftalık dönem silinsin mi?`}
                          okText="Evet, Sil"
                          cancelText="Vazgeç"
                          okButtonProps={{ danger: true }}
                          disabled={matchedHaftalikMonth.length === 0}
                          onConfirm={() =>
                            runAction(async () => {
                              const delSet = new Set(matchedHaftalikMonth.map((w) => w.id))
                              const next = haftaliklar.filter((w) => !delSet.has(w.id))
                              await saveHaftaliklar(
                                next,
                                `${hDelMonthYil} yılı ${hDelMonthAy}. ayı (${delSet.size} hafta) silindi.`,
                                `${hDelMonthYil} / ${hDelMonthAy}. ayındaki ${delSet.size} haftalık dönem silindi.`
                              )
                            })
                          }
                        >
                          <Button
                            danger
                            block
                            loading={busy}
                            disabled={matchedHaftalikMonth.length === 0}
                            icon={<DeleteOutlined />}
                          >
                            Bu Ayın Haftalarını Sil ({matchedHaftalikMonth.length} hafta)
                          </Button>
                        </Popconfirm>
                      </Space>
                    </Card>
                  </Col>

                  <Col xs={24} md={12}>
                    <Card size="small" title="Belirli Yılın Tüm Haftalarını Sil">
                      <Space direction="vertical" style={{ width: '100%' }}>
                        <Select
                          value={hDelYil || undefined}
                          onChange={setHDelYil}
                          placeholder="Yıl seçin"
                          style={{ width: '100%' }}
                          options={haftalikYillari.map((y) => ({ value: y, label: `${y} Yılı` }))}
                        />
                        <Popconfirm
                          title={`${hDelYil} yılına ait ${matchedHaftalikYear.length} haftalık dönem silinsin mi?`}
                          okText="Evet, Yılı Sil"
                          cancelText="Vazgeç"
                          okButtonProps={{ danger: true }}
                          disabled={matchedHaftalikYear.length === 0}
                          onConfirm={() =>
                            runAction(async () => {
                              const delSet = new Set(matchedHaftalikYear.map((w) => w.id))
                              const next = haftaliklar.filter((w) => !delSet.has(w.id))
                              await saveHaftaliklar(
                                next,
                                `${hDelYil} yılının tamamı (${delSet.size} hafta) silindi.`,
                                `${hDelYil} yılına ait ${delSet.size} haftalık dönem silindi.`
                              )
                            })
                          }
                        >
                          <Button
                            danger
                            block
                            loading={busy}
                            disabled={matchedHaftalikYear.length === 0}
                            icon={<DeleteOutlined />}
                          >
                            Seçili Yılın Haftalarını Sil ({matchedHaftalikYear.length} hafta)
                          </Button>
                        </Popconfirm>
                      </Space>
                    </Card>
                  </Col>
                </Row>

                {/* Tamamen Sıfırla */}
                <Card size="small" style={{ borderColor: '#ff4d4f55' }}>
                  <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: 10 }}>
                    <span style={{ fontSize: 13, color: tc.text }}>
                      Tüm <b>Haftalık İstatistik</b> dönemlerini ({haftaliklar.length} dönem) tek seferde sıfırla:
                    </span>
                    <Popconfirm
                      title={`Tüm Haftalık İstatistik verileri (${haftaliklar.length} dönem) kalıcı olarak silinsin mi?`}
                      okText="Evet, Tamamını Sıfırla"
                      cancelText="Vazgeç"
                      okButtonProps={{ danger: true }}
                      disabled={haftaliklar.length === 0}
                      onConfirm={() =>
                        runAction(async () => {
                          await saveHaftaliklar([], `Tüm Haftalık İstatistik sıfırlandı (${haftaliklar.length} dönem).`, 'Tüm Haftalık İstatistik verileri sıfırlandı.')
                        })
                      }
                    >
                      <Button type="primary" danger loading={busy} disabled={haftaliklar.length === 0} icon={<DeleteOutlined />}>
                        Tüm Haftalık İstatistiği Sıfırla ({haftaliklar.length})
                      </Button>
                    </Popconfirm>
                  </div>
                </Card>
              </div>
            ),
          },
          {
            key: 'aylik',
            label: `📊 Aylık & Yıllık İstatistik (${aylikYillari.length} Yıl)`,
            children: (
              <div style={{ display: 'flex', flexDirection: 'column', gap: 12 }}>
                <Row gutter={12}>
                  {/* Belirli Ayı Sıfırla */}
                  <Col xs={24} md={12}>
                    <Card size="small" title="Belirli Ayı Sıfırla">
                      <Space direction="vertical" style={{ width: '100%' }}>
                        <Space style={{ width: '100%' }}>
                          <Select
                            value={ayDelYil || undefined}
                            onChange={setAyDelYil}
                            placeholder="Yıl"
                            style={{ width: 110 }}
                            options={aylikYillari.map((y) => ({ value: y, label: `${y}` }))}
                          />
                          <Select
                            value={ayDelAy}
                            onChange={setAyDelAy}
                            style={{ width: 165 }}
                            options={AB_AY_ISIMLERI.map((ad, i) => ({ value: i + 1, label: `${i + 1}. Ay (${ad})` }))}
                          />
                        </Space>
                        <div style={{ fontSize: 12, color: tc.textSecondary }}>
                          Mevcut ay toplamı: <b>{formatNumberTr(selectedMonthPreviewTotal)}</b> materyal
                        </div>
                        <Popconfirm
                          title={`${ayDelYil} yılı ${ayDelAy}. ay verisi sıfırlansın mı?`}
                          okText="Evet, Ayı Sıfırla"
                          cancelText="Vazgeç"
                          okButtonProps={{ danger: true }}
                          disabled={!ayDelYil}
                          onConfirm={() =>
                            runAction(async () => {
                              const prevY = aylikTablolar[ayDelYil] || {}
                              const nextAylik: ABAylikTablolar = {
                                ...aylikTablolar,
                                [ayDelYil]: {
                                  ...prevY,
                                  [String(ayDelAy)]: createEmptyAyVerisi(false),
                                },
                              }
                              const nextYillik = syncYillikFromAylikYear(nextAylik, yillikTablo, ayDelYil)
                              await saveABAylikAndYillik(nextAylik, nextYillik)
                              await appendABSystemLog(aktifKullanici, 'Admin Veri Silme (Aylık)', `${ayDelYil} yılı ${ayDelAy}. ay verisi sıfırlandı.`)
                              message.success(`${ayDelYil} / ${ayDelAy}. ay verisi sıfırlandı.`)
                            })
                          }
                        >
                          <Button danger block loading={busy} disabled={!ayDelYil} icon={<DeleteOutlined />}>
                            Seçili Ayı Sıfırla
                          </Button>
                        </Popconfirm>
                      </Space>
                    </Card>
                  </Col>

                  {/* Belirli Yılı Sil */}
                  <Col xs={24} md={12}>
                    <Card size="small" title="Belirli Yılı Tamamen Sil">
                      <Space direction="vertical" style={{ width: '100%' }}>
                        <Select
                          value={yillikDelYil || undefined}
                          onChange={setYillikDelYil}
                          placeholder="Silinecek yılı seçin"
                          style={{ width: '100%' }}
                          options={aylikYillari.map((y) => ({ value: y, label: `${y} Yılı` }))}
                        />
                        <div style={{ fontSize: 12, color: tc.textSecondary }}>
                          Seçili yıl hem Aylık tablodan hem Yıllar Arası tablodan kaldırılır.
                        </div>
                        <Popconfirm
                          title={`${yillikDelYil} yılı Aylık ve Yıllık tablolardan kalıcı olarak silinsin mi?`}
                          okText="Evet, Yılı Sil"
                          cancelText="Vazgeç"
                          okButtonProps={{ danger: true }}
                          disabled={!yillikDelYil}
                          onConfirm={() =>
                            runAction(async () => {
                              const nextAylik = { ...aylikTablolar }
                              const nextYillik = { ...yillikTablo }
                              delete nextAylik[yillikDelYil]
                              delete nextYillik[yillikDelYil]
                              await saveABAylikAndYillik(nextAylik, nextYillik)
                              await appendABSystemLog(aktifKullanici, 'Admin Veri Silme (Yıllık)', `${yillikDelYil} yılı Aylık & Yıllık tablodan silindi.`)
                              message.success(`${yillikDelYil} yılı silindi.`)
                            })
                          }
                        >
                          <Button danger block loading={busy} disabled={!yillikDelYil} icon={<DeleteOutlined />}>
                            Seçili Yılı Sil ({yillikDelYil || '—'})
                          </Button>
                        </Popconfirm>
                      </Space>
                    </Card>
                  </Col>
                </Row>

                <Divider style={{ margin: '4px 0' }} />

                {/* Ayrı Ayrı Sıfırlama */}
                <Card size="small" title="Aylık & Yıllık Tabloları Sıfırla" style={{ borderColor: '#ff4d4f55' }}>
                  <Space wrap>
                    <Popconfirm
                      title="Tüm yılların Aylık Kümülatif Tabloları sıfırlansın mı?"
                      okText="Evet, Sıfırla"
                      cancelText="Vazgeç"
                      okButtonProps={{ danger: true }}
                      onConfirm={() =>
                        runAction(async () => {
                          await saveABAylikAndYillik({}, yillikTablo)
                          await appendABSystemLog(aktifKullanici, 'Admin Veri Sıfırlama', 'Tüm Aylık İstatistik tabloları sıfırlandı.')
                          message.success('Tüm Aylık İstatistik tabloları sıfırlandı.')
                        })
                      }
                    >
                      <Button danger loading={busy} icon={<DeleteOutlined />}>
                        Sadece Aylık Tabloları Sıfırla
                      </Button>
                    </Popconfirm>

                    <Popconfirm
                      title="Yıllar Arası Genel Tablonun tamamı sıfırlansın mı?"
                      okText="Evet, Sıfırla"
                      cancelText="Vazgeç"
                      okButtonProps={{ danger: true }}
                      onConfirm={() =>
                        runAction(async () => {
                          await saveABAylikAndYillik(aylikTablolar, {})
                          await appendABSystemLog(aktifKullanici, 'Admin Veri Sıfırlama', 'Yıllar Arası Genel Tablo sıfırlandı.')
                          message.success('Yıllar Arası Genel Tablo sıfırlandı.')
                        })
                      }
                    >
                      <Button danger loading={busy} icon={<DeleteOutlined />}>
                        Sadece Yıllık Tabloyu Sıfırla
                      </Button>
                    </Popconfirm>

                    <Popconfirm
                      title="Aylık ve Yıllık İstatistik tablolarının TAMAMI sıfırlansın mı?"
                      okText="Evet, Tamamını Sıfırla"
                      cancelText="Vazgeç"
                      okButtonProps={{ danger: true }}
                      onConfirm={() =>
                        runAction(async () => {
                          await saveABAylikAndYillik({}, {})
                          await appendABSystemLog(aktifKullanici, 'Admin Veri Sıfırlama', 'Aylık & Yıllık İstatistik tabloları tamamen sıfırlandı.')
                          message.success('Aylık & Yıllık İstatistik tabloları tamamen sıfırlandı.')
                        })
                      }
                    >
                      <Button type="primary" danger loading={busy} icon={<DeleteOutlined />}>
                        Aylık &amp; Yıllık Tamamını Sıfırla
                      </Button>
                    </Popconfirm>
                  </Space>
                </Card>
              </div>
            ),
          },
          {
            key: 'kalibre',
            label: (
              <span>
                <ControlOutlined /> Bekleyen Bakiye Kalibrasyonu
              </span>
            ),
            children: !latestChronoPeriod ? (
              <Alert
                type="info"
                showIcon
                message="Kalibre edilecek haftalık dönem bulunamadı."
                description="Önce Haftalık İstatistik verisi ekledikten veya Excel'den aktardıktan sonra buradan bekleyen şahıs ve materyal bakiyelerini kalibre edebilirsiniz."
              />
            ) : (
              <div style={{ display: 'flex', flexDirection: 'column', gap: 12 }}>
                <Alert
                  type="info"
                  showIcon
                  message={`Son Dönem: ${latestChronoPeriod.donem_etiketi} — Geçmiş Yeni Gelen / Biten ve Kümülatif Biten sayıları değişmez.`}
                  description="Yalnızca başlangıç devri dengelenerek son dönemdeki bekleyen şahıs ve materyal bakiyeleri bürodaki fiili bekleyen sayılara eşitlenir."
                />

                <div style={{ display: 'flex', justifyContent: 'flex-end', gap: 8 }}>
                  <Button size="small" onClick={handleCalibrateFixNegatives}>
                    Eksi Değerleri 0 Yap
                  </Button>
                  <Button size="small" danger onClick={handleCalibrateZeroAll}>
                    Tümünü 0 Yap
                  </Button>
                </div>

                <Form form={calibrateForm} layout="vertical" size="middle">
                  <div
                    style={{
                      padding: '10px 14px',
                      marginBottom: 12,
                      borderRadius: 8,
                      border: `1px solid ${tc.border}`,
                      background: tc.bgElevated,
                      display: 'flex',
                      alignItems: 'center',
                      justifyContent: 'space-between',
                      flexWrap: 'wrap',
                      gap: 12,
                    }}
                  >
                    <div>
                      <div style={{ fontWeight: 700, fontSize: 13 }}>👤 Fiili Bekleyen Şahıs Sayısı</div>
                      <div style={{ fontSize: 12, color: tc.textSecondary }}>
                        Mevcut hesaplanan:{' '}
                        <b
                          style={{
                            color:
                              toNum(latestChronoPeriod.genel_toplam?.bekleyen_sahis) < 0
                                ? '#ff4d4f'
                                : '#fa8c16',
                          }}
                        >
                          {formatNumberTr(toNum(latestChronoPeriod.genel_toplam?.bekleyen_sahis))}
                        </b>
                      </div>
                    </div>
                    <Form.Item name="bekleyen_sahis" style={{ marginBottom: 0 }}>
                      <InputNumber min={0} style={{ width: 140 }} />
                    </Form.Item>
                  </div>

                  <Row gutter={12}>
                    <Col xs={24} md={12}>
                      <div
                        style={{
                          border: `1px solid ${tc.border}`,
                          borderRadius: 8,
                          overflow: 'hidden',
                          marginBottom: 12,
                        }}
                      >
                        <div style={{ background: '#0f4c5c', color: '#fff', padding: '7px 12px', fontWeight: 700, fontSize: 12.5 }}>
                          📱 MOBİL MATERYAL (BEKLEYEN)
                        </div>
                        <div style={{ padding: '10px 12px', display: 'flex', flexDirection: 'column', gap: 8 }}>
                          {[
                            { name: 'cep_telefonu', label: 'Cep Telefonu', cur: toNum(latestChronoPeriod.mobil?.bekleyen?.cep_telefonu) },
                            { name: 'sim_kart', label: 'SİM Kart', cur: toNum(latestChronoPeriod.mobil?.bekleyen?.sim_kart) },
                            { name: 'mobil_hafiza_karti', label: 'Hafıza Kartı (Mobil)', cur: toNum(latestChronoPeriod.mobil?.bekleyen?.mobil_hafiza_karti) },
                            { name: 'tablet', label: 'Tablet', cur: toNum(latestChronoPeriod.mobil?.bekleyen?.tablet) },
                          ].map((item) => (
                            <div key={item.name} style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: 8 }}>
                              <div style={{ fontSize: 13 }}>
                                <div>{item.label}</div>
                                <div style={{ fontSize: 11, color: tc.textSecondary }}>
                                  Mevcut:{' '}
                                  <span style={{ color: item.cur < 0 ? '#ff4d4f' : tc.textSecondary }}>
                                    {formatNumberTr(item.cur)}
                                  </span>
                                </div>
                              </div>
                              <Form.Item name={item.name} style={{ marginBottom: 0 }}>
                                <InputNumber min={0} style={{ width: 110 }} />
                              </Form.Item>
                            </div>
                          ))}
                        </div>
                      </div>
                    </Col>

                    <Col xs={24} md={12}>
                      <div
                        style={{
                          border: `1px solid ${tc.border}`,
                          borderRadius: 8,
                          overflow: 'hidden',
                          marginBottom: 12,
                        }}
                      >
                        <div style={{ background: '#0f4c5c', color: '#fff', padding: '7px 12px', fontWeight: 700, fontSize: 12.5 }}>
                          💻 VERİ MATERYAL (BEKLEYEN)
                        </div>
                        <div style={{ padding: '10px 12px', display: 'flex', flexDirection: 'column', gap: 8 }}>
                          {[
                            { name: 'pc_hdd', label: 'PC ve HDD', cur: toNum(latestChronoPeriod.veri?.bekleyen?.pc_hdd) },
                            { name: 'flash_disk', label: 'Flash Disk', cur: toNum(latestChronoPeriod.veri?.bekleyen?.flash_disk) },
                            { name: 'veri_hafiza_karti', label: 'Hafıza Kartı (Veri)', cur: toNum(latestChronoPeriod.veri?.bekleyen?.veri_hafiza_karti) },
                            { name: 'diger_veri', label: 'DVD / Kamera / DVR / Diğer', cur: toNum(latestChronoPeriod.veri?.bekleyen?.diger_veri) },
                          ].map((item) => (
                            <div key={item.name} style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: 8 }}>
                              <div style={{ fontSize: 13 }}>
                                <div>{item.label}</div>
                                <div style={{ fontSize: 11, color: tc.textSecondary }}>
                                  Mevcut:{' '}
                                  <span style={{ color: item.cur < 0 ? '#ff4d4f' : tc.textSecondary }}>
                                    {formatNumberTr(item.cur)}
                                  </span>
                                </div>
                              </div>
                              <Form.Item name={item.name} style={{ marginBottom: 0 }}>
                                <InputNumber min={0} style={{ width: 110 }} />
                              </Form.Item>
                            </div>
                          ))}
                        </div>
                      </div>
                    </Col>
                  </Row>

                  <div
                    style={{
                      padding: '10px 14px',
                      borderRadius: 6,
                      background: tc.bgElevated,
                      border: `1px solid ${tc.border}`,
                      display: 'flex',
                      flexWrap: 'wrap',
                      justifyContent: 'space-between',
                      alignItems: 'center',
                      gap: 10,
                      fontSize: 13,
                    }}
                  >
                    <span>
                      Hedef Bekleyen Şahıs:{' '}
                      <b style={{ color: '#fa8c16' }}>{formatNumberTr(toNum(calibrateWatched?.bekleyen_sahis))}</b>
                    </span>
                    <span>
                      Toplam Bekleyen Materyal:{' '}
                      <b style={{ color: '#52c41a' }}>
                        {formatNumberTr(
                          toNum(calibrateWatched?.cep_telefonu) +
                            toNum(calibrateWatched?.sim_kart) +
                            toNum(calibrateWatched?.mobil_hafiza_karti) +
                            toNum(calibrateWatched?.tablet) +
                            toNum(calibrateWatched?.pc_hdd) +
                            toNum(calibrateWatched?.flash_disk) +
                            toNum(calibrateWatched?.veri_hafiza_karti) +
                            toNum(calibrateWatched?.diger_veri)
                        )}
                      </b>
                    </span>
                    <Button
                      type="primary"
                      icon={<ControlOutlined />}
                      loading={busy}
                      style={{ background: '#13c2c2', borderColor: '#13c2c2' }}
                      onClick={handleSaveCalibration}
                    >
                      Bakiyeyi Kalibre Et ve Kaydet
                    </Button>
                  </div>
                </Form>
              </div>
            ),
          },
        ]}
      />
    </Modal>
  )
}
