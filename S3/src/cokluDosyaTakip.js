/** Çoklu savcılık dosyası — tek sayfada eş zamanlı takip. */
export const COKLU_DOSYA_TUMU = "__TUMU__";

/** Aynı id (örn. excel-1) çakışmasını önler — çoklu dosyada satır güncellemesi için. */
export function cokluDosyaOturumSatirlariniHazirla(satirlar, oturumId) {
  const kullanilan = new Set();
  return (Array.isArray(satirlar) ? satirlar : []).map((s, i) => {
    let id = String(s?.id ?? "").trim();
    if (!id || kullanilan.has(id)) {
      id = `satir-${oturumId}-${i + 1}-${Math.random().toString(36).slice(2, 7)}`;
    }
    kullanilan.add(id);
    return { ...s, id };
  });
}

/** Birden fazla dosya oturumunda satır id çakışmasını giderir (örn. excel-1). */
export function cokluDosyaOturumlarSatirIdleriniHazirla(oturumlar) {
  const globalKullanilan = new Set();
  return (Array.isArray(oturumlar) ? oturumlar : []).map((o) => ({
    ...o,
    satirlar: (Array.isArray(o.satirlar) ? o.satirlar : []).map((s, i) => {
      let id = String(s?.id ?? "").trim();
      if (!id || globalKullanilan.has(id)) {
        id = `satir-${o.id}-${i + 1}-${Math.random().toString(36).slice(2, 7)}`;
      }
      globalKullanilan.add(id);
      return { ...s, id };
    })
  }));
}

export function yeniCokluDosyaOturumu({
  dosyaNo = "",
  ssmNo = "",
  sucNo = "",
  operasyonTarihi = "",
  excelFileName = "",
  satirlar = []
}) {
  const id = `oturum-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`;
  return {
    id,
    dosyaNo: String(dosyaNo ?? "").trim() || "Dosyasız",
    ssmNo: String(ssmNo ?? "").trim(),
    sucNo: String(sucNo ?? "").trim(),
    operasyonTarihi: String(operasyonTarihi ?? "").trim(),
    excelFileName: String(excelFileName ?? "").trim(),
    satirlar: cokluDosyaOturumSatirlariniHazirla(satirlar, id)
  };
}

export function takipOzetIstatistik(satirlar, { mahkemeSayfasi = false } = {}) {
  const liste = Array.isArray(satirlar) ? satirlar : [];
  const toplam = liste.length;
  if (mahkemeSayfasi) {
    const durum = {};
    liste.forEach((s) => {
      const d = String(s.yakalamaDurumu ?? "").toLocaleUpperCase("tr-TR").trim();
      if (!d) return;
      durum[d] = (durum[d] || 0) + 1;
    });
    return { toplam, durum, materyal: null };
  }
  const durum = { sahisElde: 0, firar: 0, asker: 0, yurtdisi: 0, cezaevinde: 0 };
  liste.forEach((s) => {
    const d = String(s.yakalamaDurumu ?? "").toLocaleUpperCase("tr-TR");
    if (d === "ŞAHIS ELDE") durum.sahisElde += 1;
    else if (d === "FİRAR") durum.firar += 1;
    else if (d === "ASKER" || d === "ASKERDE") durum.asker += 1;
    else if (d === "YURTDIŞI") durum.yurtdisi += 1;
    else if (d === "CEZAEVİNDE") durum.cezaevinde += 1;
  });
  return { toplam, durum, materyal: null };
}

export function cokluDosyaOturumMetaGuncelle(oturum, meta = {}) {
  if (!oturum) return oturum;
  return {
    ...oturum,
    dosyaNo: String(meta.dosyaNo ?? oturum.dosyaNo ?? "").trim() || "Dosyasız",
    ssmNo: String(meta.ssmNo ?? oturum.ssmNo ?? "").trim(),
    sucNo: String(meta.sucNo ?? oturum.sucNo ?? "").trim(),
    operasyonTarihi: String(meta.operasyonTarihi ?? oturum.operasyonTarihi ?? "").trim(),
    excelFileName: String(meta.excelFileName ?? oturum.excelFileName ?? "").trim(),
    satirlar: Array.isArray(meta.satirlar) ? meta.satirlar : oturum.satirlar
  };
}

/** 11 haneli TCKN; geçersizse boş (Excel sayı / baştaki sıfır kaybı toleranslı). */
export function tcknTemizle(tckn) {
  if (tckn == null || tckn === "") return "";
  if (typeof tckn === "number" && Number.isFinite(tckn)) {
    const tam = String(Math.trunc(Math.abs(tckn)));
    if (tam.length === 11) return tam;
    if (tam.length > 0 && tam.length < 11) return tam.padStart(11, "0");
    return "";
  }
  const rakamlar = String(tckn).replace(/\D/g, "");
  if (rakamlar.length === 11) return rakamlar;
  if (rakamlar.length > 11) return rakamlar.slice(0, 11);
  if (rakamlar.length > 0 && rakamlar.length < 11) return rakamlar.padStart(11, "0");
  return "";
}

export function cokluDosyaHamSatirSayisi(oturumlar) {
  const oturumListe = Array.isArray(oturumlar) ? oturumlar : [];
  return oturumListe.reduce((n, o) => n + (Array.isArray(o?.satirlar) ? o.satirlar.length : 0), 0);
}

/** Tümü: tablodaki satır − tekrarlayan ortak kayıt = benzersiz şüpheli (örn. 24 − 1 = 23). */
export function cokluDosyaTumuToplamSupheli(oturumlar, ortakHarita) {
  const ham = cokluDosyaHamSatirSayisi(oturumlar);
  const ortak = ortakHarita?.ortakTekrarSayisi ?? 0;
  return Math.max(0, ham - ortak);
}

/** Ortak şüpheli etiketinde gösterilecek dosya no (örn. 2026/3688). */
export function cokluDosyaOturumDosyaEtiketi(oturum) {
  const dosyaNo = String(oturum?.dosyaNo ?? "").trim();
  const yilNo = dosyaNo.match(/(\d{4})\s*\/\s*(\d+)/);
  if (yilNo) return `${yilNo[1]}/${yilNo[2]}`;
  const sucNo = String(oturum?.sucNo ?? "").trim();
  const sucYilNo = sucNo.match(/(\d{4})\s*\/\s*(\d+)/);
  if (sucYilNo) return `${sucYilNo[1]}/${sucYilNo[2]}`;
  if (sucNo) return sucNo;
  return dosyaNo || "";
}

/**
 * Çoklu dosya oturumlarında TCKN bazlı ortak şüpheli indeksi.
 * @returns {{ tcknOturumlar: Map<string, Array<{oturumId:string,etiket:string}>>, ortakTekrarSayisi: number }}
 */
export function cokluDosyaOrtakSupheliHaritasi(oturumlar) {
  const oturumListe = Array.isArray(oturumlar) ? oturumlar.filter(Boolean) : [];
  const bos = { tcknOturumlar: new Map(), ortakTekrarSayisi: 0 };
  if (oturumListe.length < 2) return bos;

  const tcknOturumlar = new Map();
  oturumListe.forEach((o) => {
    const etiket = cokluDosyaOturumDosyaEtiketi(o);
    (o.satirlar || []).forEach((s) => {
      const t = tcknTemizle(s?.tckn);
      if (!t) return;
      if (!tcknOturumlar.has(t)) tcknOturumlar.set(t, []);
      const kayitlar = tcknOturumlar.get(t);
      if (!kayitlar.some((k) => k.oturumId === o.id)) {
        kayitlar.push({ oturumId: o.id, etiket });
      }
    });
  });

  let ortakTekrarSayisi = 0;
  tcknOturumlar.forEach((kayitlar) => {
    if (kayitlar.length > 1) ortakTekrarSayisi += kayitlar.length - 1;
  });

  return { tcknOturumlar, ortakTekrarSayisi };
}

/** TCKN birden fazla dosyada geçiyorsa true. */
export function cokluDosyaOrtakSupheliMi(tckn, harita) {
  const t = tcknTemizle(tckn);
  if (!t || !harita?.tcknOturumlar) return false;
  return (harita.tcknOturumlar.get(t)?.length ?? 0) > 1;
}

/** Bu satır için diğer dosyalardaki ortak şüpheli etiketleri (örn. ["2026/3688"]). */
export function cokluDosyaOrtakSupheliDigerEtiketler(tckn, mevcutOturumId, harita) {
  const t = tcknTemizle(tckn);
  if (!t || !harita?.tcknOturumlar) return [];
  const kayitlar = harita.tcknOturumlar.get(t) || [];
  if (kayitlar.length < 2) return [];
  return kayitlar
    .filter((k) => k.oturumId !== mevcutOturumId)
    .map((k) => k.etiket)
    .filter(Boolean);
}

/** Tümü görünümünde TCKN başına tek satır (ilk dosyadaki kayıt geçerli). */
export function cokluDosyaBenzersizSatirlar(oturumlar) {
  const oturumListe = Array.isArray(oturumlar) ? oturumlar : [];
  const seen = new Set();
  const cikti = [];
  oturumListe.forEach((o) => {
    (o.satirlar || []).forEach((s) => {
      const t = tcknTemizle(s?.tckn);
      if (t) {
        if (seen.has(t)) return;
        seen.add(t);
      }
      cikti.push(s);
    });
  });
  return cikti;
}
