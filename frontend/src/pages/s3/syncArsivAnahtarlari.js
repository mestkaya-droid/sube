/** Ağ senkronunda paylaşılan localStorage anahtarları */
export const SYNC_ANAHTAR_OPERASYON = "operasyon_materyal_kutuphanesi_v1";
export const SYNC_ANAHTAR_MAHKEME = "mahkeme_durumu_kutuphanesi_v1";
export const SYNC_ANAHTAR_S_FORMU = "sformu_kutuphanesi_v1";
export const SYNC_ANAHTAR_S_FORMU_PDF = "s_formu_pdf_arsivi_v1";
export const SYNC_ANAHTAR_S_FORMU_ESLEME = "s_formu_alan_eslemeleri_v1";
export const SYNC_ANAHTAR_GENEL_AKTARIM = "genel_istatistik_kayitli_aktarim_v1";
export const SYNC_ANAHTAR_GENEL_EXCEL = "genel_istatistik_excel_satirlari_v1";
export const SYNC_ANAHTAR_GENEL_DUZENLEME = "genel_istatistik_tablo_duzenlemeleri_v1";

export const SYNC_ANAHTAR_OZEL_KULLANICILAR = "tokat_ozel_kullanicilar";
export const SYNC_ANAHTAR_YETKI_AYARLARI = "tokat_yetki_ayarlari";

/** Gerçek zamanlı canlı düzenleme durumunu paylaşan anahtarlar */
export const SYNC_ANAHTAR_AKTIF_OPERASYON_EDIT = "aktif_operasyon_edit_state_v1";
export const SYNC_ANAHTAR_AKTIF_SFORMU_EDIT = "aktif_sformu_edit_state_v1";

export const SYNC_ANAHTAR_CUSTOM_SUC = "custom_suc_maddeleri";
export const SYNC_ANAHTAR_DELETED_SUC = "deleted_suc_ids";

/** NCMEC analiz arşivi (çapraz sorgu hafızası) */
export const SYNC_ANAHTAR_NCMEC_ARSIV = "ncmec_analiz_arsivi_v1";

/** NCMEC klasör arşiv indeksi (yıllar/klasörler arası çapraz eşleşme hafızası) */
export const SYNC_ANAHTAR_NCMEC_KLASOR_INDEKS = "ncmec_klasor_arsiv_indeks_v1";

/** NCMEC IP Talep Türkiye operatör veritabanı */
export const SYNC_ANAHTAR_IP_TALEP_OPERATORLER = "ncmec_ip_talep_operatorler_v1";

/** NCMEC Rapor Analizi çoklu format ve matbu şablon veritabanı */
export const SYNC_ANAHTAR_NCMEC_MATBU_SABLONLAR = "ncmec_matbu_sablonlar_v1";

export const SYNC_ANAHTARLARI = new Set([
  SYNC_ANAHTAR_OPERASYON,
  SYNC_ANAHTAR_MAHKEME,
  SYNC_ANAHTAR_S_FORMU,
  SYNC_ANAHTAR_S_FORMU_PDF,
  SYNC_ANAHTAR_S_FORMU_ESLEME,
  SYNC_ANAHTAR_GENEL_AKTARIM,
  SYNC_ANAHTAR_GENEL_EXCEL,
  SYNC_ANAHTAR_GENEL_DUZENLEME,
  SYNC_ANAHTAR_OZEL_KULLANICILAR,
  SYNC_ANAHTAR_YETKI_AYARLARI,
  SYNC_ANAHTAR_AKTIF_OPERASYON_EDIT,
  SYNC_ANAHTAR_AKTIF_SFORMU_EDIT,
  SYNC_ANAHTAR_CUSTOM_SUC,
  SYNC_ANAHTAR_DELETED_SUC,
  SYNC_ANAHTAR_NCMEC_ARSIV,
  SYNC_ANAHTAR_NCMEC_KLASOR_INDEKS,
  SYNC_ANAHTAR_IP_TALEP_OPERATORLER,
  SYNC_ANAHTAR_NCMEC_MATBU_SABLONLAR
]);

export const SYNC_KUTUPHANE_ANAHTARLARI = new Set([
  SYNC_ANAHTAR_OPERASYON,
  SYNC_ANAHTAR_MAHKEME,
  SYNC_ANAHTAR_S_FORMU,
  SYNC_ANAHTAR_NCMEC_ARSIV
]);

/** Genel istatistik senkronizasyon anahtarları */
export const SYNC_GENEL_ISTATISTIK_ANAHTARLARI = new Set([
  SYNC_ANAHTAR_GENEL_AKTARIM,
  SYNC_ANAHTAR_GENEL_EXCEL,
  SYNC_ANAHTAR_GENEL_DUZENLEME
]);

/**
 * Genel istatistik kayıtlı aktarım için kütüphane birleştirme yapılan anahtar.
 * Bu anahtarda sunucu tarafında da ID-bazlı merge yapılır;
 * tüm PC'lerin kayıtları birleştirilir ve arsivKoku: true ile işaretlenir.
 */
export const SYNC_GENEL_ISTATISTIK_BIRLESIM_ANAHTARLARI = new Set([
  SYNC_ANAHTAR_GENEL_AKTARIM
]);

/** Verilen anahtar, kayıt-bazında birleştirilmesi gereken bir kütüphane anahtarı mı? */
export function kutuphaneBirlestirmeAnahtariMi(anahtar) {
  return SYNC_KUTUPHANE_ANAHTARLARI.has(anahtar);
}

/** Verilen anahtar, Genel İstatistik anahtarı mı? */
export function genelIstatistikAnahtariMi(anahtar) {
  return SYNC_GENEL_ISTATISTIK_ANAHTARLARI.has(anahtar);
}

/**
 * Verilen anahtar, genel istatistik kayıtlı aktarım gibi
 * kütüphane birleştirmesi (ID bazlı merge) yapılan bir anahtar mı?
 */
export function genelIstatistikBirlestirmeAnahtariMi(anahtar) {
  return SYNC_GENEL_ISTATISTIK_BIRLESIM_ANAHTARLARI.has(anahtar);
}

/** Ağ senkronunda «Veri Çakışması» diyaloğu gösterilmez — sunucu sessizce kabul eder. */
export function syncCakismaSessizAnahtarMi(anahtar) {
  if (kutuphaneBirlestirmeAnahtariMi(anahtar)) return true;
  if (genelIstatistikAnahtariMi(anahtar)) return true;
  return (
    anahtar === SYNC_ANAHTAR_AKTIF_OPERASYON_EDIT ||
    anahtar === SYNC_ANAHTAR_AKTIF_SFORMU_EDIT ||
    anahtar === SYNC_ANAHTAR_S_FORMU_PDF ||
    anahtar === SYNC_ANAHTAR_S_FORMU_ESLEME ||
    anahtar === SYNC_ANAHTAR_OZEL_KULLANICILAR ||
    anahtar === SYNC_ANAHTAR_YETKI_AYARLARI ||
    anahtar === SYNC_ANAHTAR_IP_TALEP_OPERATORLER ||
    anahtar === SYNC_ANAHTAR_NCMEC_MATBU_SABLONLAR
  );
}

/** Kütüphane payload'ını `{ version, records, silinenIdler }` biçiminde ayıklar (geriye uyumlu). */
function kutuphanePayloadAyikla(ham) {
  if (!ham) return { version: 0, records: [], silinenIdler: [] };
  try {
    const p = typeof ham === "string" ? JSON.parse(ham) : ham;
    if (Array.isArray(p)) return { version: 0, records: p, silinenIdler: [] };
    if (p && typeof p === "object") {
      const records = Array.isArray(p.records)
        ? p.records
        : Array.isArray(p.kayitlar)
          ? p.kayitlar
          : [];
      const silinenIdler = Array.isArray(p.silinenIdler)
        ? p.silinenIdler.map((x) => String(x)).filter(Boolean)
        : [];
      const version = Number(p.version);
      return {
        version: Number.isFinite(version) ? version : 0,
        records,
        silinenIdler
      };
    }
  } catch {
    /* bozuk içerik — boş kabul et */
  }
  return { version: 0, records: [], silinenIdler: [] };
}

function kutuphaneKayitZamani(kayit) {
  if (!kayit || typeof kayit !== "object") return 0;
  return (
    Date.parse(kayit.guncellemeTarihi) ||
    Date.parse(kayit.kayitTarihi) ||
    Date.parse(kayit.olusturmaTarihi) ||
    0
  );
}

/**
 * İki kütüphane payload'ını kayıt (id) bazında birleştirir.
 *  - Kayıtlar id'ye göre birleşir; aynı id için daha yeni tarihli kayıt korunur.
 *  - silinenIdler (mezar taşları) birleşir ve sonuçtaki kayıtlardan çıkarılır.
 * Böylece hiçbir kullanıcının kaydı kaybolmaz; tüm kullanıcılar tüm kayıtları görür,
 * silme işlemleri de tüm bilgisayarlara yayılır.
 */
export function kutuphanePayloadBirlestir(hamA, hamB) {
  const a = kutuphanePayloadAyikla(hamA);
  const b = kutuphanePayloadAyikla(hamB);

  const silinen = new Set([...a.silinenIdler, ...b.silinenIdler]);

  const map = new Map();
  for (const r of a.records) {
    if (r && r.id) map.set(String(r.id), r);
  }
  for (const r of b.records) {
    if (!r || !r.id) continue;
    const id = String(r.id);
    const mevcut = map.get(id);
    if (!mevcut || kutuphaneKayitZamani(r) >= kutuphaneKayitZamani(mevcut)) {
      map.set(id, r);
    }
  }
  for (const id of silinen) map.delete(id);

  const records = [...map.values()].sort(
    (x, y) => kutuphaneKayitZamani(y) - kutuphaneKayitZamani(x)
  );
  const version = Math.max(a.version, b.version) + 1;
  return JSON.stringify({ version, records, silinenIdler: [...silinen] });
}

/**
 * Genel istatistik kayıtlı aktarım payload'larını birleştirir.
 * kutuphanePayloadBirlestir ile aynı mantığı kullanır — ID'ye göre merge,
 * mezar taşları korunur — ama ek olarak tüm kayıtlara arsivKoku: true ekler.
 * Bu sayede tüm PC'lerden gelen kayıtlar "kök kayıt" olarak görünür;
 * herhangi bir PC'de eklenen kayıt diğer tüm PC'lere yayılır.
 */
export function genelIstatistikAktarimBirlestir(hamA, hamB) {
  const a = kutuphanePayloadAyikla(hamA);
  const b = kutuphanePayloadAyikla(hamB);

  const silinen = new Set([...a.silinenIdler, ...b.silinenIdler]);

  const map = new Map();
  for (const r of a.records) {
    if (r && r.id) map.set(String(r.id), { ...r, arsivKoku: true, arsivKalici: true });
  }
  for (const r of b.records) {
    if (!r || !r.id) continue;
    const id = String(r.id);
    const mevcut = map.get(id);
    if (!mevcut || kutuphaneKayitZamani(r) >= kutuphaneKayitZamani(mevcut)) {
      map.set(id, { ...r, arsivKoku: true, arsivKalici: true });
    }
  }
  for (const id of silinen) map.delete(id);

  const records = [...map.values()].sort(
    (x, y) => kutuphaneKayitZamani(y) - kutuphaneKayitZamani(x)
  );
  const version = Math.max(a.version, b.version) + 1;
  return JSON.stringify({ version, records, silinenIdler: [...silinen] });
}

/**
 * Genel istatistik payload'ından kayıtları ayıklar;
 * tüm kayıtlara arsivKoku: true ve arsivKalici: true ekler.
 * Sunucudan gelen veriyi doğrudan uygularken kullanılır.
 */
export function genelIstatistikAktarimPayloadKokuIsaretle(ham) {
  const ayikli = kutuphanePayloadAyikla(ham);
  const records = ayikli.records.map(r => ({ ...r, arsivKoku: true, arsivKalici: true }));
  return JSON.stringify({ version: ayikli.version, records, silinenIdler: ayikli.silinenIdler });
}
