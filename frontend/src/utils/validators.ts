/**
 * Ortak doğrulama yardımcıları — PDF/OCR ile okunan değerlerin
 * "gerçekten doğru" olup olmadığını kontrol etmek için kullanılır.
 */

/** Rakam beklenen bağlamda sık görülen OCR karakter hatalarını düzeltir */
export function fixOcrDigits(s: string): string {
  return s
    .replace(/[Oo]/g, '0')
    .replace(/[IlL|]/g, '1')
    .replace(/[Ss]/g, '5')
    .replace(/B/g, '8')
    .replace(/[Zz]/g, '2')
}

/** T.C. Kimlik No algoritma kontrolü (11 hane, ilk hane ≠ 0, 10. ve 11. hane) */
export function isValidTC(tc?: string): boolean {
  if (!tc || !/^\d{11}$/.test(tc) || tc[0] === '0') return false
  const d = tc.split('').map(Number)
  const odd = d[0] + d[2] + d[4] + d[6] + d[8]
  const even = d[1] + d[3] + d[5] + d[7]
  const d10 = (((odd * 7 - even) % 10) + 10) % 10
  const d11 = d.slice(0, 10).reduce((a, b) => a + b, 0) % 10
  return d[9] === d10 && d[10] === d11
}

/** "GG.AA.YYYY", "G.A.YYYY", "GG/AA/YYYY" veya sadece "YYYY" → Date (geçersizse null) */
export function parseTrDate(s?: string): Date | null {
  const trimmed = s?.trim()
  if (!trimmed) return null
  if (/^\d{4}$/.test(trimmed)) {
    const yy = Number(trimmed)
    if (yy >= 1900 && yy <= 2100) return new Date(yy, 0, 1)
  }
  const m = trimmed.match(/^(\d{1,2})[\.\/\-](\d{1,2})[\.\/\-](\d{4})$/)
  if (!m) return null
  const [dd, mm, yy] = [Number(m[1]), Number(m[2]), Number(m[3])]
  const date = new Date(yy, mm - 1, dd)
  if (date.getFullYear() !== yy || date.getMonth() !== mm - 1 || date.getDate() !== dd) return null
  return date
}

/** Doğrulama sonucu: geçerliyse null, değilse kullanıcıya gösterilecek neden */
export type ValidationResult = string | null

export function validateRaporTarihi(s?: string): ValidationResult {
  const d = parseTrDate(s)
  if (!d) return 'Geçersiz tarih biçimi'
  const now = new Date()
  const tomorrow = new Date(now.getFullYear(), now.getMonth(), now.getDate() + 1)
  if (d > tomorrow) return 'Tarih gelecekte görünüyor'
  const limit = new Date(now.getFullYear() - 3, now.getMonth(), now.getDate())
  if (d < limit) return 'Tarih 3 yıldan eski — kontrol edin'
  return null
}

export function validateDogumTarihi(s?: string): ValidationResult {
  const d = parseTrDate(s)
  if (!d) return 'Geçersiz tarih biçimi'
  const ageYears = (Date.now() - d.getTime()) / (365.25 * 24 * 3600 * 1000)
  if (ageYears < 10 || ageYears > 100) return `Yaş mantıksız görünüyor (~${Math.floor(ageYears)})`
  return null
}

export function validateTC(s?: string): ValidationResult {
  if (!s) return 'Boş'
  if (!/^\d{11}$/.test(s)) return '11 haneli olmalı'
  if (!isValidTC(s)) return 'T.C. Kimlik algoritması tutmadı (yanlış okunmuş olabilir)'
  return null
}

export function validateUrl(s?: string): ValidationResult {
  if (!s) return 'Boş'
  try {
    const u = new URL(s)
    if (!/^https?:$/.test(u.protocol)) return 'http(s) adresi değil'
    if (!u.hostname.includes('.')) return 'Alan adı geçersiz'
    return null
  } catch {
    return 'Geçerli bir URL değil'
  }
}

export function validateRaporNo(s?: string): ValidationResult {
  if (!s) return 'Boş'
  if (s.length < 5 || !/\d/.test(s)) return 'Rapor no biçimi beklenmedik'
  return null
}

export function validateAdSoyad(s?: string): ValidationResult {
  if (!s) return 'Boş'
  if (/\d/.test(s)) return 'Rakam içeriyor'
  if (s.trim().split(/\s+/).length < 2) return 'Ad ve soyad birlikte bulunamadı'
  if (s.length > 60) return 'Çok uzun — fazladan metin alınmış olabilir'
  return null
}

export function validateAdres(s?: string): ValidationResult {
  if (!s) return 'Boş'
  if (s.trim().length < 5) return 'Adres çok kısa'
  return null
}

export function validateKullanici(s?: string): ValidationResult {
  if (!s) return 'Boş'
  if (s.length > 80) return 'Çok uzun — fazladan metin alınmış olabilir'
  return null
}
