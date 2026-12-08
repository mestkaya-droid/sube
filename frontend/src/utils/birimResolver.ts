import { ONL_SENT_UNITS } from '../constants'

/** Türkçe karakterleri sadeleştirip küçük harfe çevirir (OCR/yazım farkları için) */
function fold(s: string): string {
  return s
    .toLocaleLowerCase('tr-TR')
    .replace(/ç/g, 'c').replace(/ğ/g, 'g').replace(/ı/g, 'i')
    .replace(/ö/g, 'o').replace(/ş/g, 's').replace(/ü/g, 'u')
    .replace(/\s+/g, ' ')
    .trim()
}

const ILCE_RE = / İlçe Emniyet (Müdürlüğü|Amirliği)$/
const ILCE_UNITS = ONL_SENT_UNITS.filter(u => ILCE_RE.test(u))
const SSM_UNITS = ONL_SENT_UNITS.filter(u => u.endsWith(' SSM'))

function resolveSingleSegment(segment: string): string {
  const addr = segment.trim()
  const slash = addr.lastIndexOf('/')
  if (slash < 0) return ''

  const ilText = fold(addr.slice(slash + 1).replace(/[^A-Za-zÇĞİÖŞÜçğıöşü\s]/g, ' '))
  const ilceText = fold(addr.slice(0, slash).replace(/^.*[:(]\s*/, ''))
  if (!ilText) return ''

  const ssm = SSM_UNITS.find(u => fold(u.replace(/ SSM$/, '')) === ilText)
  if (!ssm) return ''

  if (ilText === 'tokat') {
    const ilce = ILCE_UNITS.find(u => {
      const name = fold(u.replace(ILCE_RE, ''))
      return ilceText === name || ilceText.endsWith(' ' + name)
    })
    if (ilce) return ilce
  }
  return ssm
}

/**
 * Mernis / İkamet / Nüfus adresinden "Gönderilen Birim" belirler.
 *  - "... Niksar/ TOKAT"        → Niksar İlçe Emniyet Müdürlüğü (Tokat ilçeleri; küçük ilçeler "Amirliği")
 *  - "... Tepebaşı/ ESKİŞEHİR"  → Eskişehir SSM (diğer iller)
 *  - "Girne/KIBRIS (Nüfus: Kurucaşile/BARTIN)" → İkamet yurt dışı olduğu için nüfus ili olan Bartın SSM
 *  - Tokat'ta ilçe listede yoksa → Tokat SSM
 * Eşleşme bulunamazsa boş string döner.
 */
export function resolveGonderilenBirim(adres?: string): string {
  if (!adres) return ''

  // Birden fazla adres segmenti varsa (örn. "Girne/KIBRIS (Nüfus: Kurucaşile/BARTIN)" veya "|") sırayla dene
  const segments = adres.split(/[|;()]|,/).map(s => s.trim()).filter(Boolean)
  for (const seg of segments) {
    const resolved = resolveSingleSegment(seg)
    if (resolved) return resolved
  }

  // Metin içindeki tüm "İlçe / İL" kalıplarını tara
  const slashMatches = [...adres.matchAll(/([A-Za-zÇĞİÖŞÜçğıöşü]+(?:\s+[A-Za-zÇĞİÖŞÜçğıöşü]+)?)\s*\/\s*([A-Za-zÇĞİÖŞÜçğıöşü]+)/g)]
  for (const m of slashMatches) {
    const resolved = resolveSingleSegment(`${m[1]} / ${m[2]}`)
    if (resolved) return resolved
  }

  return resolveSingleSegment(adres.split('|')[0])
}
