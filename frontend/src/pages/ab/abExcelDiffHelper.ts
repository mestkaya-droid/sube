/**
 * abExcelDiffHelper.ts
 *
 * Adli Bilişim Büro Amirliği — Excel İçe Aktarım Eski ↔ Yeni Karşılaştırma (Diff)
 * ve Seçmeli Ekleme / Güncelleme / Kaldırma Motoru
 */

import {
  ABAylikAyVerisi,
  ABAylikTablolar,
  ABDosyaKaydi,
  ABExcelImportResult,
  ABHaftalikDonem,
  ABSahisRaporu,
  ABYillikKayit,
  ABYillikTablo,
  AB_AY_ISIMLERI,
  AB_SUC_UNSURU_SATIRLARI,
  calcAyToplamMateryal,
  calcDosyaGenelToplam,
  calcHareketBitenMateryal,
  calcHareketMobilMateryal,
  calcHareketVeriMateryal,
  calcHareketYeniMateryal,
  computeHaftalikBalances,
  createEmptyYilAylikTablo,
  parseTrDateMs,
  sortAndCascadeHaftalik,
  syncYillikFromAylikYear,
  toNum,
} from './abTypesAndHelpers'

export type ABDiffStatus = 'new' | 'changed' | 'only_existing' | 'same'
export type ABDiffModuleKey = 'delil' | 'biten' | 'tc' | 'haftalik' | 'aylik' | 'yillik'

export interface ABDiffField {
  label: string
  oldVal: string | number
  newVal: string | number
}

export interface ABDiffItem<T = any> {
  uid: string
  module: ABDiffModuleKey
  status: ABDiffStatus
  title: string
  subtitle: string
  diffs: ABDiffField[]
  existingItem?: T
  incomingItem?: T
  meta?: { yil?: string; ay?: string }
}

export interface ABDiffCounts {
  total: number
  newCount: number
  changedCount: number
  onlyExistingCount: number
  sameCount: number
}

export interface ABFullDiffReport {
  delil: ABDiffItem<ABDosyaKaydi>[]
  biten: ABDiffItem<ABDosyaKaydi>[]
  tc: ABDiffItem<ABSahisRaporu>[]
  haftalik: ABDiffItem<ABHaftalikDonem>[]
  aylik: ABDiffItem<ABAylikAyVerisi>[]
  yillik: ABDiffItem<ABYillikKayit>[]
  counts: Record<ABDiffModuleKey, ABDiffCounts> & { all: ABDiffCounts }
  defaultSelectedUids: string[]
}

const normKey = (s: any) =>
  String(s ?? '')
    .toLocaleLowerCase('tr-TR')
    .replace(/ı/g, 'i')
    .replace(/ğ/g, 'g')
    .replace(/ü/g, 'u')
    .replace(/ş/g, 's')
    .replace(/ö/g, 'o')
    .replace(/ç/g, 'c')
    .replace(/\s+/g, ' ')
    .trim()

const cleanStr = (s: any) => String(s ?? '').trim()

function buildDosyaMatchKey(d: ABDosyaKaydi): string {
  const sor = normKey(d.sorusturma_no)
  const sup = normKey(d.supheli)
  const tc = String(d.tc_kimlik || '').replace(/\D/g, '')
  const birim = normKey(d.birim)
  const raf = normKey(d.evrak_rafi)
  if (sor && (tc || sup)) return `s:${sor}|p:${tc || sup}`
  if (sor && birim) return `s:${sor}|b:${birim}`
  if (raf && sup) return `r:${raf}|p:${sup}`
  return `b:${birim}|p:${tc || sup}|t:${normKey(d.gelis_tarihi || d.bitis_tarihi)}`
}

function diffDosyaFields(oldD: ABDosyaKaydi, newD: ABDosyaKaydi): ABDiffField[] {
  const diffs: ABDiffField[] = []
  const cmpStr = (label: string, a: any, b: any) => {
    const sa = cleanStr(a)
    const sb = cleanStr(b)
    if (sb && normKey(sa) !== normKey(sb)) {
      diffs.push({ label, oldVal: sa || '—', newVal: sb })
    }
  }
  const cmpNum = (label: string, a: any, b: any) => {
    const na = toNum(a)
    const nb = toNum(b)
    if (na !== nb) {
      diffs.push({ label, oldVal: na, newVal: nb })
    }
  }

  cmpStr('Birim', oldD.birim, newD.birim)
  cmpStr('Soruşturma No', oldD.sorusturma_no, newD.sorusturma_no)
  cmpStr('Şüpheli', oldD.supheli, newD.supheli)
  cmpStr('TC Kimlik', oldD.tc_kimlik, newD.tc_kimlik)
  cmpStr('Evrak Rafı', oldD.evrak_rafi, newD.evrak_rafi)
  cmpStr('Açıklama', oldD.aciklama, newD.aciklama)
  cmpNum('Cep Tel.', oldD.cep_telefonu, newD.cep_telefonu)
  cmpNum('SİM Kart', oldD.sim_kart, newD.sim_kart)
  cmpNum('H.Kartı (M)', oldD.mobil_hafiza_karti, newD.mobil_hafiza_karti)
  cmpNum('Tablet', oldD.tablet, newD.tablet)
  cmpNum('PC', oldD.pc, newD.pc)
  cmpNum('HDD', oldD.hdd, newD.hdd)
  cmpNum('Flash Disk', oldD.flash_disk, newD.flash_disk)
  cmpNum('H.Kartı (V)', oldD.veri_hafiza_karti, newD.veri_hafiza_karti)
  cmpNum('Fotoğraf Mak.', oldD.fotograf_makinesi, newD.fotograf_makinesi)
  cmpNum('CD/DVD', oldD.cd_dvd_disket, newD.cd_dvd_disket)
  cmpNum('DVR', oldD.dvr, newD.dvr)
  cmpNum('Diğer', oldD.mp3_navigasyon_diger, newD.mp3_navigasyon_diger)
  return diffs
}

function buildSahisMatchKey(s: ABSahisRaporu): string {
  const tc = String(s.tc_kimlik || '').replace(/\D/g, '')
  if (tc.length >= 9) return `tc:${tc}`
  return `ad:${normKey(s.ad_soyad)}`
}

function diffSahisFields(oldS: ABSahisRaporu, newS: ABSahisRaporu): ABDiffField[] {
  const diffs: ABDiffField[] = []
  const cmpStr = (label: string, a: any, b: any) => {
    const sa = cleanStr(a)
    const sb = cleanStr(b)
    if (sb && normKey(sa) !== normKey(sb)) {
      diffs.push({ label, oldVal: sa || '—', newVal: sb })
    }
  }
  cmpStr('Ad Soyad', oldS.ad_soyad, newS.ad_soyad)
  cmpStr('TC Kimlik', oldS.tc_kimlik, newS.tc_kimlik)
  cmpStr('Birim', oldS.birim, newS.birim)
  cmpStr('Soruşturma No', oldS.sorusturma_no, newS.sorusturma_no)
  cmpStr('Rapor Tarihi', oldS.rapor_tarihi, newS.rapor_tarihi)
  return diffs
}

function diffHaftalikFields(oldW: ABHaftalikDonem, newW: ABHaftalikDonem): ABDiffField[] {
  const diffs: ABDiffField[] = []
  const oh = oldW.hareket
  const nh = newW.hareket
  const cmpNum = (label: string, a: any, b: any) => {
    const na = toNum(a)
    const nb = toNum(b)
    if (na !== nb) diffs.push({ label, oldVal: na, newVal: nb })
  }
  cmpNum('Yeni Şahıs', oh?.yeni_sahis, nh?.yeni_sahis)
  cmpNum('Biten Şahıs', oh?.biten_sahis, nh?.biten_sahis)
  // 📱 MOBİL MATERYAL alan bazlı karşılaştırma
  cmpNum('Yeni Cep Tel. (Mobil)', oh?.yeni_cep_telefonu, nh?.yeni_cep_telefonu)
  cmpNum('Biten Cep Tel. (Mobil)', oh?.biten_cep_telefonu, nh?.biten_cep_telefonu)
  cmpNum('Yeni SİM Kart (Mobil)', oh?.yeni_sim_kart, nh?.yeni_sim_kart)
  cmpNum('Biten SİM Kart (Mobil)', oh?.biten_sim_kart, nh?.biten_sim_kart)
  cmpNum('Yeni H.Kartı (Mobil)', oh?.yeni_mobil_hafiza, nh?.yeni_mobil_hafiza)
  cmpNum('Biten H.Kartı (Mobil)', oh?.biten_mobil_hafiza, nh?.biten_mobil_hafiza)
  cmpNum('Yeni Tablet (Mobil)', oh?.yeni_tablet, nh?.yeni_tablet)
  cmpNum('Biten Tablet (Mobil)', oh?.biten_tablet, nh?.biten_tablet)
  // 💻 VERİ MATERYAL alan bazlı karşılaştırma
  cmpNum('Yeni PC/HDD (Veri)', oh?.yeni_pc_hdd, nh?.yeni_pc_hdd)
  cmpNum('Biten PC/HDD (Veri)', oh?.biten_pc_hdd, nh?.biten_pc_hdd)
  cmpNum('Yeni Flash Disk (Veri)', oh?.yeni_flash_disk, nh?.yeni_flash_disk)
  cmpNum('Biten Flash Disk (Veri)', oh?.biten_flash_disk, nh?.biten_flash_disk)
  cmpNum('Yeni Hafıza Kartı (Veri)', oh?.yeni_veri_hafiza, nh?.yeni_veri_hafiza)
  cmpNum('Biten Hafıza Kartı (Veri)', oh?.biten_veri_hafiza, nh?.biten_veri_hafiza)
  cmpNum('Yeni Diğer Veri', oh?.yeni_diger_veri, nh?.yeni_diger_veri)
  cmpNum('Biten Diğer Veri', oh?.biten_diger_veri, nh?.biten_diger_veri)

  if (cleanStr(newW.not) && normKey(oldW.not) !== normKey(newW.not)) {
    diffs.push({ label: 'Not', oldVal: cleanStr(oldW.not) || '—', newVal: cleanStr(newW.not) })
  }
  return diffs
}

function diffAyFields(oldA: ABAylikAyVerisi, newA: ABAylikAyVerisi): ABDiffField[] {
  const diffs: ABDiffField[] = []
  for (const rowDef of AB_SUC_UNSURU_SATIRLARI) {
    const oa = toNum((oldA as any)?.[rowDef.key])
    const na = toNum((newA as any)?.[rowDef.key])
    if (oa !== na) diffs.push({ label: rowDef.shortLabel, oldVal: oa, newVal: na })
  }
  if (toNum(oldA?.gelen_evrak) !== toNum(newA?.gelen_evrak)) {
    diffs.push({ label: 'Gelen Evrak', oldVal: toNum(oldA?.gelen_evrak), newVal: toNum(newA?.gelen_evrak) })
  }
  if (toNum(oldA?.giden_evrak) !== toNum(newA?.giden_evrak)) {
    diffs.push({ label: 'Giden Evrak', oldVal: toNum(oldA?.giden_evrak), newVal: toNum(newA?.giden_evrak) })
  }
  return diffs
}

function diffYilFields(oldY: ABYillikKayit, newY: ABYillikKayit): ABDiffField[] {
  const diffs: ABDiffField[] = []
  for (const rowDef of AB_SUC_UNSURU_SATIRLARI) {
    const oy = toNum((oldY as any)?.[rowDef.key])
    const ny = toNum((newY as any)?.[rowDef.key])
    if (oy !== ny) diffs.push({ label: rowDef.shortLabel, oldVal: oy, newVal: ny })
  }
  const ob = oldY?.baskanliga_gonderilen ?? null
  const nb = newY?.baskanliga_gonderilen ?? null
  if (ob !== nb && nb !== null) {
    diffs.push({ label: 'Başkanlığa Gönd.', oldVal: ob ?? '—', newVal: nb })
  }
  return diffs
}

function summarizeCounts(items: ABDiffItem[]): ABDiffCounts {
  let newCount = 0
  let changedCount = 0
  let onlyExistingCount = 0
  let sameCount = 0
  for (const it of items) {
    if (it.status === 'new') newCount++
    else if (it.status === 'changed') changedCount++
    else if (it.status === 'only_existing') onlyExistingCount++
    else sameCount++
  }
  return { total: items.length, newCount, changedCount, onlyExistingCount, sameCount }
}

/**
 * Mevcut sistem verileri ile Excel'den çözümlenen verileri 6 alt modülde karşılaştırır.
 */
export function computeABExcelDiff(
  existing: {
    dosyalar: ABDosyaKaydi[]
    sahislar: ABSahisRaporu[]
    haftaliklar: ABHaftalikDonem[]
    aylikTablolar: ABAylikTablolar
    yillikTablo: ABYillikTablo
  },
  incoming: ABExcelImportResult,
  activeSheets: {
    delil: boolean
    biten: boolean
    tc: boolean
    haftalik: boolean
    genel: boolean
  }
): ABFullDiffReport {
  const diffDosyaGroup = (
    listeTuru: 'delil' | 'biten',
    enabled: boolean
  ): ABDiffItem<ABDosyaKaydi>[] => {
    if (!enabled) return []
    const oldList = existing.dosyalar.filter((d) => d.liste_turu === listeTuru)
    const newList = incoming.dosyaKayitlari.filter((d) => d.liste_turu === listeTuru)
    const oldMap = new Map<string, ABDosyaKaydi[]>()
    oldList.forEach((d) => {
      const k = buildDosyaMatchKey(d)
      const arr = oldMap.get(k) || []
      arr.push(d)
      oldMap.set(k, arr)
    })

    const matchedOldIds = new Set<string>()
    const out: ABDiffItem<ABDosyaKaydi>[] = []

    newList.forEach((inc, idx) => {
      const k = buildDosyaMatchKey(inc)
      const candidates = oldMap.get(k) || []
      const match = candidates.find((c) => !matchedOldIds.has(c.id))
      const title = `${inc.sorusturma_no || 'S.No Yok'} — ${inc.supheli || inc.birim || 'Kayıt'}`
      const subtitle = `${inc.birim || '—'}${inc.evrak_rafi ? ` • Raf: ${inc.evrak_rafi}` : ''} • ${calcDosyaGenelToplam(inc)} Materyal`

      if (!match) {
        out.push({
          uid: `${listeTuru}_new_${idx}_${inc.id}`,
          module: listeTuru,
          status: 'new',
          title,
          subtitle,
          diffs: [],
          incomingItem: inc,
        })
      } else {
        matchedOldIds.add(match.id)
        const diffs = diffDosyaFields(match, inc)
        out.push({
          uid: `${listeTuru}_upd_${match.id}`,
          module: listeTuru,
          status: diffs.length > 0 ? 'changed' : 'same',
          title,
          subtitle,
          diffs,
          existingItem: match,
          incomingItem: { ...inc, id: match.id },
        })
      }
    })

    oldList.forEach((old) => {
      if (matchedOldIds.has(old.id)) return
      out.push({
        uid: `${listeTuru}_old_${old.id}`,
        module: listeTuru,
        status: 'only_existing',
        title: `${old.sorusturma_no || 'S.No Yok'} — ${old.supheli || old.birim || 'Kayıt'}`,
        subtitle: `${old.birim || '—'}${old.evrak_rafi ? ` • Raf: ${old.evrak_rafi}` : ''} • ${calcDosyaGenelToplam(old)} Materyal`,
        diffs: [],
        existingItem: old,
      })
    })

    return out
  }

  // 1 & 2. Delil ve Bitenler
  const delil = diffDosyaGroup('delil', activeSheets.delil)
  const biten = diffDosyaGroup('biten', activeSheets.biten)

  // 3. TC Şahıs Arşivi
  const tc: ABDiffItem<ABSahisRaporu>[] = []
  if (activeSheets.tc) {
    const oldMap = new Map<string, ABSahisRaporu>()
    existing.sahislar.forEach((s) => oldMap.set(buildSahisMatchKey(s), s))
    const matchedOldIds = new Set<string>()

    incoming.sahisRaporlari.forEach((inc, idx) => {
      const k = buildSahisMatchKey(inc)
      const match = oldMap.get(k)
      const title = `${inc.ad_soyad || '—'}${inc.tc_kimlik ? ` (${inc.tc_kimlik})` : ''}`
      const subtitle = `${inc.birim || '—'}${inc.sorusturma_no ? ` • ${inc.sorusturma_no}` : ''}`

      if (!match) {
        tc.push({
          uid: `tc_new_${idx}_${inc.id}`,
          module: 'tc',
          status: 'new',
          title,
          subtitle,
          diffs: [],
          incomingItem: inc,
        })
      } else {
        matchedOldIds.add(match.id)
        const diffs = diffSahisFields(match, inc)
        tc.push({
          uid: `tc_upd_${match.id}`,
          module: 'tc',
          status: diffs.length > 0 ? 'changed' : 'same',
          title,
          subtitle,
          diffs,
          existingItem: match,
          incomingItem: { ...inc, id: match.id },
        })
      }
    })

    existing.sahislar.forEach((old) => {
      if (matchedOldIds.has(old.id)) return
      tc.push({
        uid: `tc_old_${old.id}`,
        module: 'tc',
        status: 'only_existing',
        title: `${old.ad_soyad || '—'}${old.tc_kimlik ? ` (${old.tc_kimlik})` : ''}`,
        subtitle: `${old.birim || '—'}${old.sorusturma_no ? ` • ${old.sorusturma_no}` : ''}`,
        diffs: [],
        existingItem: old,
      })
    })
  }

  // 4. Haftalık İstatistik
  const haftalik: ABDiffItem<ABHaftalikDonem>[] = []
  if (activeSheets.haftalik) {
    const oldMap = new Map<string, ABHaftalikDonem[]>()
    existing.haftaliklar.forEach((w) => {
      const k = normKey(w.donem_etiketi)
      const arr = oldMap.get(k) || []
      arr.push(w)
      oldMap.set(k, arr)
    })
    const matchedOldIds = new Set<string>()

    const buildHaftalikSubtitle = (w: ABHaftalikDonem) => {
      const m = calcHareketMobilMateryal(w.hareket)
      const v = calcHareketVeriMateryal(w.hareket)
      return `Şahıs: +${toNum(w.hareket?.yeni_sahis)} / ${toNum(w.hareket?.biten_sahis)} • 📱 MOBİL: +${m.yeni} / ${m.biten} • 💻 VERİ: +${v.yeni} / ${v.biten} (Toplam: +${calcHareketYeniMateryal(w.hareket)} / ${calcHareketBitenMateryal(w.hareket)})`
    }

    incoming.haftalikDonemler.forEach((inc, idx) => {
      const k = normKey(inc.donem_etiketi)
      const candidates = oldMap.get(k) || []
      const match = candidates.find((c) => !matchedOldIds.has(c.id))
      const subtitle = buildHaftalikSubtitle(inc)

      if (!match) {
        haftalik.push({
          uid: `haftalik_new_${idx}_${inc.id}`,
          module: 'haftalik',
          status: 'new',
          title: inc.donem_etiketi,
          subtitle,
          diffs: [],
          incomingItem: inc,
        })
      } else {
        matchedOldIds.add(match.id)
        const diffs = diffHaftalikFields(match, inc)
        haftalik.push({
          uid: `haftalik_upd_${match.id}`,
          module: 'haftalik',
          status: diffs.length > 0 ? 'changed' : 'same',
          title: inc.donem_etiketi,
          subtitle,
          diffs,
          existingItem: match,
          incomingItem: { ...inc, id: match.id },
        })
      }
    })

    existing.haftaliklar.forEach((old) => {
      if (matchedOldIds.has(old.id)) return
      haftalik.push({
        uid: `haftalik_old_${old.id}`,
        module: 'haftalik',
        status: 'only_existing',
        title: old.donem_etiketi,
        subtitle: buildHaftalikSubtitle(old),
        diffs: [],
        existingItem: old,
      })
    })
  }

  // 5. Genel İstatistik — Aylık Kümülatif Tablolar
  const aylik: ABDiffItem<ABAylikAyVerisi>[] = []
  if (activeSheets.genel && Object.keys(incoming.aylikTablolar).length > 0) {
    const allYears = Array.from(
      new Set([...Object.keys(existing.aylikTablolar), ...Object.keys(incoming.aylikTablolar)])
    ).sort((a, b) => Number(b) - Number(a))

    for (const yil of allYears) {
      const oldY = existing.aylikTablolar[yil]
      const newY = incoming.aylikTablolar[yil]
      for (let m = 1; m <= 12; m++) {
        const mStr = String(m)
        const oldRec = oldY?.[mStr]
        const newRec = newY?.[mStr]
        const oldActive = Boolean(oldRec && (oldRec.girildi || calcAyToplamMateryal(oldRec) > 0))
        const newActive = Boolean(newRec && (newRec.girildi || calcAyToplamMateryal(newRec) > 0))
        if (!oldActive && !newActive) continue

        const title = `${yil} / ${m}. Ay (${AB_AY_ISIMLERI[m - 1]})`
        if (!oldActive && newActive && newRec) {
          aylik.push({
            uid: `aylik_new_${yil}_${mStr}`,
            module: 'aylik',
            status: 'new',
            title,
            subtitle: `Kümülatif Toplam: ${calcAyToplamMateryal(newRec)} Materyal`,
            diffs: [],
            incomingItem: newRec,
            meta: { yil, ay: mStr },
          })
        } else if (oldActive && !newActive && oldRec) {
          aylik.push({
            uid: `aylik_old_${yil}_${mStr}`,
            module: 'aylik',
            status: 'only_existing',
            title,
            subtitle: `Sistemdeki Toplam: ${calcAyToplamMateryal(oldRec)} Materyal`,
            diffs: [],
            existingItem: oldRec,
            meta: { yil, ay: mStr },
          })
        } else if (oldRec && newRec) {
          const diffs = diffAyFields(oldRec, newRec)
          aylik.push({
            uid: `aylik_upd_${yil}_${mStr}`,
            module: 'aylik',
            status: diffs.length > 0 ? 'changed' : 'same',
            title,
            subtitle: `Sistem: ${calcAyToplamMateryal(oldRec)} → Excel: ${calcAyToplamMateryal(newRec)} Materyal`,
            diffs,
            existingItem: oldRec,
            incomingItem: newRec,
            meta: { yil, ay: mStr },
          })
        }
      }
    }
  }

  // 6. Genel İstatistik — Yıllar Arası Tablo
  const yillik: ABDiffItem<ABYillikKayit>[] = []
  if (activeSheets.genel && Object.keys(incoming.yillikTablo).length > 0) {
    const allYears = Array.from(
      new Set([...Object.keys(existing.yillikTablo), ...Object.keys(incoming.yillikTablo)])
    ).sort((a, b) => Number(b) - Number(a))

    for (const yil of allYears) {
      const oldRec = existing.yillikTablo[yil]
      const newRec = incoming.yillikTablo[yil]
      const oldActive = Boolean(oldRec && (toNum(oldRec.toplam) > 0 || oldRec.baskanliga_gonderilen !== null))
      const newActive = Boolean(newRec && (toNum(newRec.toplam) > 0 || newRec.baskanliga_gonderilen !== null))
      if (!oldActive && !newActive) continue

      if (!oldActive && newActive && newRec) {
        yillik.push({
          uid: `yillik_new_${yil}`,
          module: 'yillik',
          status: 'new',
          title: `${yil} Yılı Genel İstatistik`,
          subtitle: `Toplam: ${toNum(newRec.toplam)} Materyal`,
          diffs: [],
          incomingItem: newRec,
          meta: { yil },
        })
      } else if (oldActive && !newActive && oldRec) {
        yillik.push({
          uid: `yillik_old_${yil}`,
          module: 'yillik',
          status: 'only_existing',
          title: `${yil} Yılı Genel İstatistik`,
          subtitle: `Sistemdeki Toplam: ${toNum(oldRec.toplam)} Materyal`,
          diffs: [],
          existingItem: oldRec,
          meta: { yil },
        })
      } else if (oldRec && newRec) {
        const diffs = diffYilFields(oldRec, newRec)
        yillik.push({
          uid: `yillik_upd_${yil}`,
          module: 'yillik',
          status: diffs.length > 0 ? 'changed' : 'same',
          title: `${yil} Yılı Genel İstatistik`,
          subtitle: `Sistem: ${toNum(oldRec.toplam)} → Excel: ${toNum(newRec.toplam)} Materyal`,
          diffs,
          existingItem: oldRec,
          incomingItem: newRec,
          meta: { yil },
        })
      }
    }
  }

  const allItems: ABDiffItem[] = [...delil, ...biten, ...tc, ...haftalik, ...aylik, ...yillik]
  const counts = {
    delil: summarizeCounts(delil),
    biten: summarizeCounts(biten),
    tc: summarizeCounts(tc),
    haftalik: summarizeCounts(haftalik),
    aylik: summarizeCounts(aylik),
    yillik: summarizeCounts(yillik),
    all: summarizeCounts(allItems),
  }

  // Varsayılan seçim: Yalnızca Yeni ve Farklı kayıtlar (Sadece Sistemde olanlar GÜVENLİK için seçilmez!)
  const defaultSelectedUids = allItems
    .filter((it) => it.status === 'new' || it.status === 'changed')
    .map((it) => it.uid)

  return { delil, biten, tc, haftalik, aylik, yillik, counts, defaultSelectedUids }
}

/**
 * Kullanıcının seçtiği diff satırlarını mevcut verilere uygular ve kaydedilecek son dizileri döndürür.
 */
export function applySelectedABDiffs(
  existing: {
    dosyalar: ABDosyaKaydi[]
    sahislar: ABSahisRaporu[]
    haftaliklar: ABHaftalikDonem[]
    aylikTablolar: ABAylikTablolar
    yillikTablo: ABYillikTablo
  },
  report: ABFullDiffReport,
  selectedUids: Set<string>
): {
  nextDosyalar: ABDosyaKaydi[]
  nextSahislar: ABSahisRaporu[]
  nextHaftaliklar: ABHaftalikDonem[]
  nextAylik: ABAylikTablolar
  nextYillik: ABYillikTablo
  touched: {
    dosya: boolean
    sahis: boolean
    haftalik: boolean
    aylikYillik: boolean
  }
  stats: { added: number; updated: number; removed: number }
} {
  let added = 0
  let updated = 0
  let removed = 0

  // 1. Delil & Bitenler
  const dosyaDiffs = [...report.delil, ...report.biten]
  let nextDosyalar = [...existing.dosyalar]
  let dosyaTouched = false
  const dosyaUpdates = new Map<string, ABDosyaKaydi>()
  const dosyaRemoves = new Set<string>()
  const dosyaAdds: ABDosyaKaydi[] = []

  for (const it of dosyaDiffs) {
    if (!selectedUids.has(it.uid)) continue
    if (it.status === 'new' && it.incomingItem) {
      dosyaAdds.push(it.incomingItem)
      added++
      dosyaTouched = true
    } else if (it.status === 'changed' && it.existingItem && it.incomingItem) {
      dosyaUpdates.set(it.existingItem.id, { ...it.existingItem, ...it.incomingItem, id: it.existingItem.id })
      updated++
      dosyaTouched = true
    } else if (it.status === 'only_existing' && it.existingItem) {
      dosyaRemoves.add(it.existingItem.id)
      removed++
      dosyaTouched = true
    }
  }
  if (dosyaTouched) {
    nextDosyalar = [
      ...dosyaAdds,
      ...nextDosyalar
        .filter((d) => !dosyaRemoves.has(d.id))
        .map((d) => dosyaUpdates.get(d.id) || d),
    ]
  }

  // 2. TC Şahıs Arşivi
  let nextSahislar = [...existing.sahislar]
  let sahisTouched = false
  const sahisUpdates = new Map<string, ABSahisRaporu>()
  const sahisRemoves = new Set<string>()
  const sahisAdds: ABSahisRaporu[] = []

  for (const it of report.tc) {
    if (!selectedUids.has(it.uid)) continue
    if (it.status === 'new' && it.incomingItem) {
      sahisAdds.push(it.incomingItem)
      added++
      sahisTouched = true
    } else if (it.status === 'changed' && it.existingItem && it.incomingItem) {
      sahisUpdates.set(it.existingItem.id, { ...it.existingItem, ...it.incomingItem, id: it.existingItem.id })
      updated++
      sahisTouched = true
    } else if (it.status === 'only_existing' && it.existingItem) {
      sahisRemoves.add(it.existingItem.id)
      removed++
      sahisTouched = true
    }
  }
  if (sahisTouched) {
    nextSahislar = [
      ...sahisAdds,
      ...nextSahislar
        .filter((s) => !sahisRemoves.has(s.id))
        .map((s) => sahisUpdates.get(s.id) || s),
    ]
  }

  // 3. Haftalık İstatistik
  let nextHaftaliklar = [...existing.haftaliklar]
  let haftalikTouched = false
  const haftUpdates = new Map<string, ABHaftalikDonem>()
  const haftRemoves = new Set<string>()
  const haftAdds: ABHaftalikDonem[] = []

  for (const it of report.haftalik) {
    if (!selectedUids.has(it.uid)) continue
    if (it.status === 'new' && it.incomingItem) {
      haftAdds.push(it.incomingItem)
      added++
      haftalikTouched = true
    } else if (it.status === 'changed' && it.existingItem && it.incomingItem) {
      // Mevcut en eski dönemde elle/yönetici kalibrasyonu ile ayarlanmış açılış bakiyesi varsa, Excel içe aktarımında koru
      const keepCalibratedOpening =
        it.existingItem.acilis_bakiyesi &&
        it.incomingItem.acilis_bakiyesi &&
        toNum(it.existingItem.acilis_bakiyesi.genel_toplam?.bekleyen_materyal) >
          toNum(it.incomingItem.acilis_bakiyesi.genel_toplam?.bekleyen_materyal)
          ? { acilis_bakiyesi: it.existingItem.acilis_bakiyesi }
          : {}
      haftUpdates.set(it.existingItem.id, {
        ...it.existingItem,
        ...it.incomingItem,
        ...keepCalibratedOpening,
        id: it.existingItem.id,
      })
      updated++
      haftalikTouched = true
    } else if (it.status === 'only_existing' && it.existingItem) {
      haftRemoves.add(it.existingItem.id)
      removed++
      haftalikTouched = true
    }
  }
  if (haftalikTouched) {
    const merged = [
      ...haftAdds,
      ...nextHaftaliklar
        .filter((w) => !haftRemoves.has(w.id))
        .map((w) => haftUpdates.get(w.id) || w),
    ]
    const chrono = [...merged].sort((a, b) => {
      const da = parseTrDateMs(a.bitis_tarihi) || parseTrDateMs(a.baslangic_tarihi) || a.sira_no
      const db = parseTrDateMs(b.bitis_tarihi) || parseTrDateMs(b.baslangic_tarihi) || b.sira_no
      if (da !== db) return da - db
      return toNum(a.sira_no) - toNum(b.sira_no)
    })
    const oldestId = chrono[0]?.id
    const hasOwnCum = chrono.some((w) => toNum(w.genel_toplam?.biten_materyal) > 0)
    if (hasOwnCum) {
      for (let idx = 0; idx < chrono.length; idx++) {
        const cur = chrono[idx]
        if (toNum(cur.genel_toplam?.biten_materyal) === 0) {
          const prev = idx > 0 ? chrono[idx - 1] : ((cur.acilis_bakiyesi as any) || null)
          const filled = computeHaftalikBalances(prev, cur.hareket, {
            imaji_alinan: cur.alt_ozet?.imaji_alinan ?? null,
            imaji_alinmayan: cur.alt_ozet?.imaji_alinmayan ?? null,
          })
          chrono[idx] = { ...cur, ...filled }
        }
      }
      nextHaftaliklar = sortAndCascadeHaftalik(chrono)
    } else {
      nextHaftaliklar = sortAndCascadeHaftalik(merged, oldestId)
    }
  }

  // 4. Aylık & Yıllık İstatistik
  const nextAylik: ABAylikTablolar = { ...existing.aylikTablolar }
  let nextYillik: ABYillikTablo = { ...existing.yillikTablo }
  let aylikYillikTouched = false
  const touchedAylikYears = new Set<string>()

  for (const it of report.aylik) {
    if (!selectedUids.has(it.uid) || !it.meta?.yil || !it.meta?.ay) continue
    const { yil, ay } = it.meta
    const yObj = { ...(nextAylik[yil] || createEmptyYilAylikTablo()) }
    if ((it.status === 'new' || it.status === 'changed') && it.incomingItem) {
      yObj[ay] = { ...it.incomingItem, girildi: true }
      nextAylik[yil] = yObj
      touchedAylikYears.add(yil)
      if (it.status === 'new') added++
      else updated++
      aylikYillikTouched = true
    } else if (it.status === 'only_existing') {
      yObj[ay] = {
        girildi: false,
        bilgisayar_hdd: 0,
        cd_dvd_disket: 0,
        fotograf_kamera: 0,
        hafiza_flash: 0,
        dvr: 0,
        tablet: 0,
        sim_kart: 0,
        cep_telefonu: 0,
        gelen_evrak: 0,
        giden_evrak: 0,
      }
      nextAylik[yil] = yObj
      touchedAylikYears.add(yil)
      removed++
      aylikYillikTouched = true
    }
  }

  for (const yil of touchedAylikYears) {
    nextYillik = syncYillikFromAylikYear(nextAylik, nextYillik, yil)
  }

  for (const it of report.yillik) {
    if (!selectedUids.has(it.uid) || !it.meta?.yil) continue
    const yil = it.meta.yil
    if ((it.status === 'new' || it.status === 'changed') && it.incomingItem) {
      nextYillik = {
        ...nextYillik,
        [yil]: {
          ...it.incomingItem,
          baskanliga_gonderilen:
            it.incomingItem.baskanliga_gonderilen ?? nextYillik[yil]?.baskanliga_gonderilen ?? null,
        },
      }
      if (it.status === 'new') added++
      else updated++
      aylikYillikTouched = true
    } else if (it.status === 'only_existing') {
      const copy = { ...nextYillik }
      delete copy[yil]
      nextYillik = copy
      removed++
      aylikYillikTouched = true
    }
  }

  return {
    nextDosyalar,
    nextSahislar,
    nextHaftaliklar,
    nextAylik,
    nextYillik,
    touched: {
      dosya: dosyaTouched,
      sahis: sahisTouched,
      haftalik: haftalikTouched,
      aylikYillik: aylikYillikTouched,
    },
    stats: { added, updated, removed },
  }
}
