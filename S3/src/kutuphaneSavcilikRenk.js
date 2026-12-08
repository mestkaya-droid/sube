/**
 * Kütüphane kayıtları — savcılık numarasına (ör. 2026/3688) göre zıt renk paleti.
 * Aynı numara → aynı renk; farklı numaralar → farklı renkler.
 */

export const KUTUPHANE_SAVCILIK_PALET = [
  { bg: "#fecaca", color: "#7f1d1d" },
  { bg: "#bfdbfe", color: "#1e3a8a" },
  { bg: "#fde68a", color: "#713f12" },
  { bg: "#bbf7d0", color: "#14532d" },
  { bg: "#e9d5ff", color: "#581c87" },
  { bg: "#fed7aa", color: "#7c2d12" },
  { bg: "#99f6e4", color: "#115e59" },
  { bg: "#fbcfe8", color: "#831843" },
  { bg: "#c7d2fe", color: "#312e81" },
  { bg: "#d9f99d", color: "#365314" },
  { bg: "#fca5a5", color: "#450a0a" },
  { bg: "#7dd3fc", color: "#0c4a6e" }
];

const BELIRSIZ_ANAHTAR = "__savcilik_belirsiz__";

/** Kayıttan savcılık / soruşturma numarası anahtarı (2026/3688). */
export function kutuphaneSavcilikNoAnahtari(kayit) {
  const adaylar = [
    kayit?.dosyaNo,
    kayit?.savcilikHazirlikNo,
    kayit?.sucNo,
    kayit?.sorusturmaNo,
    kayit?.istatistikSatir?.sorusturmaNo
  ];
  for (const ham of adaylar) {
    const s = String(ham ?? "").trim();
    if (!s) continue;
    const slash = s.match(/(\d{4})\s*\/\s*(\d+)/);
    if (slash) return `${slash[1]}/${slash[2]}`;
    const tire = s.match(/(\d{4})\s*-\s*(\d+)/);
    if (tire) return `${tire[1]}/${tire[2]}`;
  }
  return BELIRSIZ_ANAHTAR;
}

/** Liste içinde her savcılık numarasına sabit renk indeksi. */
export function kutuphaneSavcilikRenkHaritasiOlustur(kayitlar) {
  const map = new Map();
  let sira = 0;
  (kayitlar || []).forEach((k) => {
    const anahtar = kutuphaneSavcilikNoAnahtari(k);
    if (!map.has(anahtar)) {
      map.set(anahtar, sira);
      sira += 1;
    }
  });
  return map;
}

export function kutuphaneSavcilikRenkIndeksi(anahtar, harita) {
  if (!harita || !(harita instanceof Map)) return 0;
  const idx = harita.get(anahtar);
  return idx === undefined ? 0 : idx;
}

/** option / select satırı için stil + sınıf. */
export function kutuphaneSavcilikRenkStili(kayit, harita) {
  const anahtar = kutuphaneSavcilikNoAnahtari(kayit);
  const idx = kutuphaneSavcilikRenkIndeksi(anahtar, harita);
  const palet = KUTUPHANE_SAVCILIK_PALET[idx % KUTUPHANE_SAVCILIK_PALET.length];
  return {
    backgroundColor: palet.bg,
    color: palet.color,
    className: `opKutuphaneSavcilikOpt-${idx % KUTUPHANE_SAVCILIK_PALET.length}`,
    savcilikNo: anahtar === BELIRSIZ_ANAHTAR ? "" : anahtar
  };
}

export function kutuphaneSavcilikSatirKutuStili(kayit, harita) {
  const stil = kutuphaneSavcilikRenkStili(kayit, harita);
  return {
    backgroundColor: stil.backgroundColor,
    color: stil.color,
    borderLeft: `4px solid ${stil.color}`,
    className: stil.className
  };
}
