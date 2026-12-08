const txt = `T.C.
TOKAT VALİLİĞİ
İL EMNİYET MÜDÜRLÜĞÜ
SİBER SUÇLARLA MÜCADELE ŞUBE MÜDÜRLÜĞÜ
ARAŞTIRMA RAPORU
TARİH: 30/09/2026
KONU:
• Sabri Topçu @sabri.topcu.1293 (id:100008119959794) isim/rumuzlu Facebook Kullanıcı Hesabı
RAPOR NO: RAPOR-2026-6000236-1790792849
AÇIKLAMA:
Gerekçe: Resen
Karar Makamı: Tespit
Kim Hakkında:
• Sabri TOPÇU - (TCKN:47002238680)
İl Tespiti: Muhtemel İl Tespiti Yapılmıştır.
Kişi Tespiti: Muhtemel Kişi Tespiti Yapılmıştır.
POLNET EKİP BİLGİLERİ
Vatandaşlık No 47002238680
Adı Soyadı Sabri TOPÇU
Doğum Tarihi 16/01/1975
Doğum Yeri Yıldızeli
Anne Adı Döne
Baba Adı Nail
Mernis Adresi Yeni Mah. Halis Cinlioğlu Cad. A1A2 No: 5 İç Kapı No: 8 Merkez / TOKAT`;

const lines = txt.split('\n').map(l => l.trim()).filter(Boolean);

function levenshtein(a, b) {
  if (a.length === 0) return b.length;
  if (b.length === 0) return a.length;
  const matrix = Array.from({ length: a.length + 1 }, (_, i) => [i]);
  for (let j = 1; j <= b.length; j++) matrix[0][j] = j;
  for (let i = 1; i <= a.length; i++) {
    for (let j = 1; j <= b.length; j++) {
      const cost = a[i - 1] === b[j - 1] ? 0 : 1;
      matrix[i][j] = Math.min(matrix[i - 1][j] + 1, matrix[i][j - 1] + 1, matrix[i - 1][j - 1] + cost);
    }
  }
  return matrix[a.length][b.length];
}

function findFuzzyIndex(lines, target, maxDistance) {
  const t = target.toLowerCase();
  for (let i = 0; i < lines.length; i++) {
    const words = lines[i].toLowerCase().split(/[\s:;|\-]+/);
    for (const w of words) {
      if (Math.abs(w.length - t.length) > maxDistance) continue;
      if (levenshtein(w, t) <= maxDistance) return i;
    }
    if (t.includes(' ')) {
      const lineStr = lines[i].toLowerCase().replace(/\s+/g, '');
      const targetStr = t.replace(/\s+/g, '');
      if (lineStr.includes(targetStr)) return i;
      for (let j = 0; j <= lineStr.length - targetStr.length; j++) {
        const sub = lineStr.substring(j, j + targetStr.length);
        if (levenshtein(sub, targetStr) <= maxDistance) return i;
      }
    }
  }
  return -1;
}

console.log('tarih idx:', findFuzzyIndex(lines, 'tarih', 1));
console.log('vatandaslik idx:', findFuzzyIndex(lines, 'vatandaslik', 3));
console.log('tckn idx:', findFuzzyIndex(lines, 'tckn', 1));
console.log('mernis adresi idx:', findFuzzyIndex(lines, 'mernis adresi', 3));
console.log('ikametgah idx:', findFuzzyIndex(lines, 'ikametgah', 2));
console.log('adi soyadi idx:', findFuzzyIndex(lines, 'adi soyadi', 2));
