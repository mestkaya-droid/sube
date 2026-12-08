/**
 * Kütüphane listesi ile aynı görünen indirme dosya adları:
 * [OPERASYON] Tokat- 2026/3688 - 21.05.2026 09.39.54
 * (Windows için `:` → `.`, `/` → korunur dosya adında `-` ile)
 */

/** GG.AA.YYYY SS:DD:SS */
export function tarihSaatSaniyeGoster(deger) {
  if (deger == null || deger === "") return "";
  const tarih = deger instanceof Date ? deger : new Date(deger);
  if (Number.isNaN(tarih.getTime())) return String(deger).trim();
  return new Intl.DateTimeFormat("tr-TR", {
    day: "2-digit",
    month: "2-digit",
    year: "numeric",
    hour: "2-digit",
    minute: "2-digit",
    second: "2-digit",
    hour12: false
  }).format(tarih);
}

/** Örn. "TURHAL-2025/1462" → "Turhal- 2025/1462" (kütüphane görünümü). */
export function savcilikDosyaNoMetni(ham) {
  const s = String(ham ?? "").trim();
  if (!s) return "Dosyasız";
  const idx = s.indexOf("-");
  if (idx === -1) return s;
  const yer = s.slice(0, idx).trim();
  const dosya = s.slice(idx + 1).trim();
  if (yer && dosya) return `${yer}- ${dosya}`;
  return s;
}

export function kutuphaneKayitGorunenAd(baglam) {
  const etiket = String(baglam?.kayitEtiketi || baglam?.kaynak || "OPERASYON").trim() || "OPERASYON";
  const dosyaNoHam = String(baglam?.dosyaNo ?? "").trim() || "Dosyasız";
  const kaydeden = String(baglam?.kaydeden ?? "").trim();
  const dosyaNo = kaydeden ? `${dosyaNoHam} (${kaydeden})` : dosyaNoHam;
  const tarihHam = baglam?.kayitTarihi ?? baglam?.tarih;
  const tarih =
    tarihHam != null && tarihHam !== ""
      ? tarihSaatSaniyeGoster(tarihHam)
      : tarihSaatSaniyeGoster(new Date());
  return `[${etiket}] ${dosyaNo} - ${tarih}`;
}

/** İndirme dosya adı — güvenli karakterler, isteğe bağlı uzantı. */
export function indirmeDosyaAdiGuvenli(gorunenAd, uzanti = "") {
  let temel = String(gorunenAd ?? "").trim();
  temel = temel.replace(/:/g, ".");
  temel = temel.replace(/\//g, "-");
  temel = temel.replace(/[\\:*?"<>|]/g, "_");
  const ext = uzanti ? (String(uzanti).startsWith(".") ? uzanti : `.${uzanti}`) : "";
  if (ext && temel.toLowerCase().endsWith(ext.toLowerCase())) return temel;
  return temel + ext;
}

/**
 * @param {object} baglam — kayitEtiketi, kaynak, dosyaNo, kayitTarihi
 * @param {{ ek?: string, uzanti?: string }} secenek
 */
export function indirmeDosyaAdiOlustur(baglam, secenek = {}) {
  const { ek = "", uzanti = "" } = secenek;
  const temel = kutuphaneKayitGorunenAd(baglam);
  const ekParca = ek ? ` - ${String(ek).trim()}` : "";
  return indirmeDosyaAdiGuvenli(temel + ekParca, uzanti);
}

/** .docx indirmeleri için (ekGozalti vb.). */
export function docxIndirmeDosyaAdi(dosyaAdi, varsayilanOlustur) {
  const ham = String(dosyaAdi ?? "").trim();
  if (!ham) return varsayilanOlustur();
  if (/\.docx$/i.test(ham)) {
    return indirmeDosyaAdiGuvenli(ham.replace(/\.docx$/i, ""), ".docx");
  }
  return indirmeDosyaAdiGuvenli(ham, ".docx");
}
