/**
 * Genel İstatistik kalıcı arşiv tohumu (kullanıcı Excel dosyasından yüklendi).
 */
const GENEL_ISTATISTIK_ARSIV_BASLANGIC_SATIRLARI_HAM = []; // Şube Yönetim entegrasyonu: temiz veritabanı (örnek/tohum kayıt yok)

export const GENEL_ISTATISTIK_ARSIV_BASLANGIC_SATIRLARI =
  GENEL_ISTATISTIK_ARSIV_BASLANGIC_SATIRLARI_HAM.map((satir) => ({
    ...satir,
    arsivKoku: true,
    arsivKalici: true
  }));

/** Kalıcı arşiv tohum satırları (15 kayıt). */
export function genelIstatistikArsivTohumuKopyala() {
  return GENEL_ISTATISTIK_ARSIV_BASLANGIC_SATIRLARI.map((satir) => ({ ...satir }));
}

/** Gömülü kök arşiv satırı (silinemez). */
export function genelIstatistikKokuArsivSatiriMi(satir) {
  if (satir?.arsivKoku === true) return true;
  return String(satir?.id ?? "").startsWith("arsiv-kalici-istat-");
}

/** Kalıcı arşiv: kök tohum veya arsivKalici ile işaretli kayıt (tablodan silinemez). */
export function genelIstatistikKorumaliArsivSatiriMi(satir) {
  if (genelIstatistikKokuArsivSatiriMi(satir)) return true;
  return satir?.arsivKalici === true;
}

export function genelIstatistikSatirArsiveIsaretle(satir) {
  if (!satir || typeof satir !== "object") return satir;
  if (genelIstatistikKorumaliArsivSatiriMi(satir)) return satir;
  return { ...satir, arsivKalici: true };
}

/** Eski (yanlış yedek) satır kimlikleri — tohum verisiyle değiştirilir. */
export function genelIstatistikEskiKaliciArsivSatiriMi(satir) {
  return String(satir?.id ?? "").startsWith("kalici-istat-");
}
