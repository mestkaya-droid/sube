import axios from 'axios'

/**
 * Uygulama genelinde büyük veri koleksiyonları (onl_resen_data, onl_istihbarat_data vb.)
 * için bellek içi (RAM) önbellek ve akıllı ETag/değişiklik algılama katmanı.
 *
 * Neden gerekli?
 * - localStorage üzerinde her 5 saniyede bir megabaytlarca veriye JSON.stringify / JSON.parse
 *   yapılması tarayıcı ana iş parçacığını (main thread) dondurur ve 5 MB kotasını doldurur.
 * - Sunucuda veri değişmediğinde her 5 saniyede bir yeni dizi referansı ile setData() çağrılması
 *   tüm tabloların ve grafiklerin gereksiz yere yeniden hesaplanmasına yol açar.
 */

const memoryDataCache = new Map<string, any>()
const memoryEtagCache = new Map<string, string>()
const inFlightFetches = new Map<string, Promise<{ data: any; changed: boolean }>>()

const LARGE_COLLECTION_KEYS = [
  'onl_resen_data',
  'onl_istihbarat_data',
  'onl_evrak_data',
  'onl_kontrol_listesi',
  'onl_erisim_engelleme',
  'ab_sahis_raporlari',
  'ab_haftalik_donemler',
  'system_logs',
]

let cleanedUpOnce = false

/**
 * Açılışta localStorage'ı şişiren eski büyük koleksiyon önbelleklerini temizler.
 * Böylece uygulama açılırken megabaytlarca JSON.parse yapılması önlenir ve kota açılır.
 */
export function cleanupBloatedLocalStorage(): void {
  if (cleanedUpOnce) return
  cleanedUpOnce = true
  try {
    for (const key of LARGE_COLLECTION_KEYS) {
      const raw = localStorage.getItem(key)
      if (raw && raw.length > 50_000) {
        // Büyük eski localStorage koleksiyonunu ana iş parçacığını dondurmadan hemen sil
        try {
          localStorage.removeItem(key)
        } catch {}
      }
    }
  } catch {}
}

/**
 * Sayfa geçişlerinde 0ms'de senkron başlangıç verisi döndürür.
 */
export function getCachedData<T = any[]>(key: string, fallback: T): T {
  cleanupBloatedLocalStorage()
  if (memoryDataCache.has(key)) {
    return memoryDataCache.get(key) as T
  }
  try {
    const saved = localStorage.getItem(key)
    if (saved) {
      const parsed = JSON.parse(saved)
      memoryDataCache.set(key, parsed)
      if (saved.length > 150_000) {
        try {
          localStorage.removeItem(key)
        } catch {}
      }
      return parsed as T
    }
  } catch {}
  return fallback
}

/**
 * Veriyi bellek önbelleğine yazar. Yalnızca küçük verileri (50 KB altı) localStorage'a yazar;
 * büyük koleksiyonlarda ana iş parçacığını kilitleyen JSON.stringify işlemini atlar.
 */
export function setCachedData(key: string, value: any): void {
  memoryDataCache.set(key, value)
  // Değişiklik olduğunda ETag önbelleğini sıfırla ki bir sonraki sunucu kontrolü güncel olsun
  memoryEtagCache.delete(key)

  if (LARGE_COLLECTION_KEYS.includes(key)) {
    // Büyük koleksiyonlarda yalnızca kayıt sayısı azsa hafif bir yedek tut, büyüdükçe localStorage'ı yorma
    if (Array.isArray(value) && value.length > 80) {
      try {
        localStorage.removeItem(key)
      } catch {}
      return
    }
  }

  try {
    const slim = Array.isArray(value)
      ? value.map(({ _preview, ...rest }: any) => rest)
      : value
    const str = JSON.stringify(slim)
    if (str.length <= 120_000) {
      localStorage.setItem(key, str)
    } else {
      localStorage.removeItem(key)
    }
  } catch {
    try {
      localStorage.removeItem(key)
    } catch {}
  }
}

/**
 * Düzenleme (Edit) sayfasına geçerken kaydı kota hatasına takılmadan güvenle aktarır.
 */
export function setEditingRecord(storageKey: string, record: any): void {
  memoryDataCache.set(storageKey, record)
  try {
    const { _preview, ...slim } = record || {}
    localStorage.setItem(storageKey, JSON.stringify(slim))
  } catch {
    try {
      localStorage.removeItem(storageKey)
    } catch {}
  }
}

export function getEditingRecord(storageKey: string): any {
  if (memoryDataCache.has(storageKey)) {
    return memoryDataCache.get(storageKey)
  }
  try {
    const raw = localStorage.getItem(storageKey)
    return raw ? JSON.parse(raw) : null
  } catch {
    return null
  }
}

export function clearEditingRecord(storageKey: string): void {
  memoryDataCache.delete(storageKey)
  try {
    localStorage.removeItem(storageKey)
  } catch {}
}

/**
 * Hızlı içerik imzası (sunucu ETag dönmese bile verinin değişip değişmediğini O(1) sürede anlar)
 */
function computeArraySignature(arr: any[]): string {
  const len = arr.length
  if (len === 0) return '0'
  const first = arr[0]
  const mid = arr[len >> 1]
  const last = arr[len - 1]
  return `${len}:${first?.id ?? first?.key ?? ''}:${first?.tespit_durumu ?? ''}:${first?.personel ?? ''}:${first?.adli_akibet ?? ''}:${mid?.id ?? ''}:${last?.id ?? last?.key ?? ''}`
}

/**
 * `/api/data/:key` uç noktasından ETag ve istek birleştirme (deduplication) ile veri çeker.
 * Veri değişmemişse `changed: false` ve mevcut bellek referansını döndürür (gereksiz render'ı önler).
 */
export async function fetchCollectionData<T = any[]>(
  key: string,
  options?: { force?: boolean }
): Promise<{ data: T; changed: boolean }> {
  // Arka plandaki sekmede rutin yoklama yapılıyorsa ve önbellekte veri varsa ağ isteğini atla
  if (!options?.force && typeof document !== 'undefined' && document.hidden && memoryDataCache.has(key)) {
    return { data: memoryDataCache.get(key) as T, changed: false }
  }

  const existingPromise = inFlightFetches.get(key)
  if (existingPromise && !options?.force) {
    return existingPromise as Promise<{ data: T; changed: boolean }>
  }

  const prevEtag = options?.force ? undefined : memoryEtagCache.get(key)
  const headers: Record<string, string> = {}
  if (prevEtag && memoryDataCache.has(key)) {
    headers['If-None-Match'] = prevEtag
  }

  const promise = axios
    .get(`/api/data/${key}`, {
      headers,
      validateStatus: (status) => (status >= 200 && status < 300) || status === 304,
    })
    .then((res) => {
      if (res.status === 304 && memoryDataCache.has(key)) {
        return { data: memoryDataCache.get(key) as T, changed: false }
      }

      const newEtag = res.headers?.['etag'] || res.headers?.['ETag']
      const incoming = res.data
      const prevData = memoryDataCache.get(key)

      if (newEtag && prevEtag && newEtag === prevEtag && prevData !== undefined) {
        return { data: prevData as T, changed: false }
      }

      if (Array.isArray(incoming) && Array.isArray(prevData)) {
        const prevSig = computeArraySignature(prevData)
        const nextSig = computeArraySignature(incoming)
        if (prevSig === nextSig && !newEtag) {
          return { data: prevData as T, changed: false }
        }
      }

      if (newEtag) {
        memoryEtagCache.set(key, newEtag)
      }
      memoryDataCache.set(key, incoming)
      return { data: incoming as T, changed: true }
    })
    .finally(() => {
      inFlightFetches.delete(key)
    })

  inFlightFetches.set(key, promise)
  return promise
}
