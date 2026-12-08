import { useEffect, useState, useCallback } from 'react'
import axios from 'axios'
import { ONL_CRIME_TYPES } from '../constants'

/**
 * ONL suç konuları listesi (sunucuda 'onl_suc_konulari' anahtarında saklanır).
 * Sunucuda kayıt yoksa constants içindeki ONL_CRIME_TYPES ile ilk kez doldurulur.
 * Listeden silinen bir suç konusu eski kayıtlarda aynen kalır.
 */
export interface CrimeType { value: string; label: string }

const KEY = 'onl_suc_konulari'
const DEFAULTS: CrimeType[] = ONL_CRIME_TYPES.map(c => ({ value: c.value, label: c.label }))

let cache: CrimeType[] = DEFAULTS
let loaded = false
let loading: Promise<void> | null = null
const listeners = new Set<(l: CrimeType[]) => void>()

const emit = () => listeners.forEach(fn => fn(cache))

async function load(force = false) {
  if (loaded && !force) return
  if (loading) return loading
  loading = (async () => {
    try {
      const res = await axios.get(`/api/data/${KEY}`)
      if (Array.isArray(res.data) && res.data.length > 0) {
        cache = res.data
      } else {
        cache = DEFAULTS
        await axios.post(`/api/data/${KEY}`, DEFAULTS).catch(() => {})
      }
      loaded = true
      emit()
    } catch {
      // Sunucuya ulaşılamazsa varsayılan liste kullanılır
    } finally {
      loading = null
    }
  })()
  return loading
}

async function persist(next: CrimeType[]) {
  cache = next
  emit()
  await axios.post(`/api/data/${KEY}`, next)
}

export function useCrimeTypes() {
  const [list, setList] = useState<CrimeType[]>(cache)

  useEffect(() => {
    listeners.add(setList)
    load()
    return () => { listeners.delete(setList) }
  }, [])

  const add = useCallback(async (name: string): Promise<boolean> => {
    const v = name.trim()
    if (!v) return false
    if (cache.some(c => c.value.toLocaleLowerCase('tr') === v.toLocaleLowerCase('tr'))) return false
    await persist([...cache, { value: v, label: v }])
    return true
  }, [])

  const remove = useCallback(async (value: string) => {
    await persist(cache.filter(c => c.value !== value))
  }, [])

  /** Birden çok suç konusu ekler (mükerrerleri atlar). Dönüş: eklenen ve atlanan sayısı. */
  const addMany = useCallback(async (names: string[]): Promise<{ added: number; skipped: number }> => {
    const next = [...cache]
    let added = 0
    let skipped = 0
    for (const raw of names) {
      const v = raw.trim()
      if (!v) continue
      if (next.some(c => c.value.toLocaleLowerCase('tr') === v.toLocaleLowerCase('tr'))) { skipped++; continue }
      next.push({ value: v, label: v })
      added++
    }
    if (added) await persist(next)
    return { added, skipped }
  }, [])

  /**
   * Listedeki adı değiştirir ve Resen / İstihbarat / Evrak / Erişim Engelleme
   * kayıtlarındaki eski değeri de yenisiyle günceller.
   * Dönüş: güncellenen kayıt sayısı, geçersizse null.
   */
  const update = useCallback(async (oldValue: string, newName: string): Promise<number | null> => {
    const v = newName.trim()
    if (!v) return null
    if (cache.some(c => c.value !== oldValue && c.value.toLocaleLowerCase('tr') === v.toLocaleLowerCase('tr'))) return null
    await persist(cache.map(c => c.value === oldValue ? { value: v, label: v } : c))
    const res = await axios.post('/api/onl/suc-konusu-guncelle', { eski: oldValue, yeni: v })
    return Number(res.data?.total) || 0
  }, [])

  const reload = useCallback(() => load(true), [])

  return { crimeTypes: list, add, addMany, remove, update, reload }
}
