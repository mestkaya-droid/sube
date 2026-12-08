import { s3Storage } from "./s3Storage.js";
/**
 * Tokat TEKOP Operasyon Hazırlık ve Takip - Yetki ve Rol Yönetim Sistemi
 */

const VARSAYILAN_YETKILER = {
  kullanici: {
    excelYukle: true,
    kutuphaneKaydet: true,
    kutuphaneSil: true,
    kutuphaneIceAktar: true,
    sFormuKaydet: true,
    genelIstatistikDuzenle: false,
    surumGuncelle: true,
    kullaniciEkle: false
  },
  admin: {
    excelYukle: true,
    kutuphaneKaydet: true,
    kutuphaneSil: true,
    kutuphaneIceAktar: true,
    sFormuKaydet: true,
    genelIstatistikDuzenle: true,
    surumGuncelle: true,
    kullaniciEkle: true
  }
};

function pinNorm(pin) {
  return String(pin ?? "").trim();
}

export function kullaniciAdiNorm(ad) {
  return String(ad ?? "").trim().toLocaleLowerCase("tr-TR");
}

/** Silinemez sistem admin hesapları */
export const SABIT_ADMIN_KULLANICI_ADLARI = ["servet", "admin"];

const VARSAYILAN_ADMIN_PIN = "123456";

function varsayilanAdminYetkileri() {
  return {
    excelYukle: true,
    kutuphaneKaydet: true,
    kutuphaneSil: true,
    kutuphaneIceAktar: true,
    sFormuKaydet: true,
    genelIstatistikDuzenle: true,
    surumGuncelle: true,
    kullaniciEkle: true
  };
}

function varsayilanSabitAdminKaydi(username) {
  return {
    username,
    pin: VARSAYILAN_ADMIN_PIN,
    rol: "admin",
    sicil: "",
    adSoyad: "",
    sabit: true,
    yetkiler: varsayilanAdminYetkileri()
  };
}

export function sabitKullaniciMi(kullaniciAdi) {
  const ad = kullaniciAdiNorm(kullaniciAdi);
  return SABIT_ADMIN_KULLANICI_ADLARI.some((s) => kullaniciAdiNorm(s) === ad);
}

/** localStorage listesine servet ve admin kayıtlarını her zaman ekler / korur */
export function ozelKullanicilariBirlestir(hamListe) {
  const liste = Array.isArray(hamListe) ? [...hamListe] : [];

  for (const username of SABIT_ADMIN_KULLANICI_ADLARI) {
    const norm = kullaniciAdiNorm(username);
    const idx = liste.findIndex((u) => kullaniciAdiNorm(u?.username) === norm);
    const sablon = varsayilanSabitAdminKaydi(username);

    if (idx >= 0) {
      const mevcut = liste[idx];
      liste[idx] = {
        ...sablon,
        ...mevcut,
        username: mevcut.username || username,
        rol: "admin",
        sabit: true,
        yetkiler: { ...sablon.yetkiler, ...(mevcut.yetkiler || {}) }
      };
    } else {
      liste.unshift({ ...sablon });
    }
  }

  return liste;
}

/** İlk açılışta sabit admin kayıtlarını localStorage'a yazar */
export function ozelKullanicilariHazirla() {
  try {
    const ham = s3Storage.getItem("tokat_ozel_kullanicilar");
    const parsed = ham ? JSON.parse(ham) : [];
    const kaynak = Array.isArray(parsed) ? parsed : [];
    const birlesik = ozelKullanicilariBirlestir(kaynak);
    const yeniHam = JSON.stringify(birlesik);
    if (!ham || yeniHam !== ham) {
      s3Storage.setItem("tokat_ozel_kullanicilar", yeniHam);
    }
    return birlesik;
  } catch {
    const birlesik = ozelKullanicilariBirlestir([]);
    s3Storage.setItem("tokat_ozel_kullanicilar", JSON.stringify(birlesik));
    return birlesik;
  }
}

/** localStorage'daki güncel özel kullanıcı listesi (sabit adminler dahil) */
export function ozelKullanicilariOku() {
  try {
    const ham = s3Storage.getItem("tokat_ozel_kullanicilar");
    if (!ham) return ozelKullanicilariBirlestir([]);
    const parsed = JSON.parse(ham);
    return ozelKullanicilariBirlestir(Array.isArray(parsed) ? parsed : []);
  } catch {
    return ozelKullanicilariBirlestir([]);
  }
}

export function ozelKullaniciBul(kullaniciAdi, liste) {
  const ad = kullaniciAdiNorm(kullaniciAdi);
  if (!ad) return null;
  const kaynak = Array.isArray(liste) ? liste : ozelKullanicilariOku();
  return (
    kaynak.find((u) => kullaniciAdiNorm(u?.username) === ad) || null
  );
}

export function getYetkiAyarlari() {
  const ham = s3Storage.getItem("tokat_yetki_ayarlari");
  if (!ham) {
    return JSON.parse(JSON.stringify(VARSAYILAN_YETKILER));
  }
  try {
    return JSON.parse(ham);
  } catch {
    return JSON.parse(JSON.stringify(VARSAYILAN_YETKILER));
  }
}

export function setYetkiAyarlari(yeniYetkiler) {
  if (yeniYetkiler && typeof yeniYetkiler === "object") {
    s3Storage.setItem("tokat_yetki_ayarlari", JSON.stringify(yeniYetkiler));
  }
}

export function yetkiKontrolEt(yetkiAdi) {
  const adminMi = isAdmin();
  const rol = adminMi ? "admin" : "kullanici";
  const yetkiler = getYetkiAyarlari();

  if (yetkiler[rol]?.[yetkiAdi] === undefined) {
    return adminMi;
  }

  return !!yetkiler[rol][yetkiAdi];
}

function adminOturumKaydet(adminMi) {
  s3Storage.setItem("tokat_admin_mi", adminMi ? "true" : "false");
}

export function adminCikisYap() {
  adminOturumKaydet(false);
}

/** Yalnızca oturum bayrağı — kullanıcı adına göre rol her girişte yeniden hesaplanır */
export function isAdmin() {
  return s3Storage.getItem("tokat_admin_mi") === "true";
}

/**
 * Giriş ekranı: yalnızca kayıtlı kullanıcılar (PIN zorunlu).
 * @returns {{ basarili: boolean, admin: boolean, hata: string, kayitli: boolean }}
 */
export function oturumRolunuHesapla(kullaniciAdi, girilenPin, liste) {
  const ad = String(kullaniciAdi ?? "").trim();
  if (!ad) {
    return { basarili: false, admin: false, hata: "Lütfen adınızı girin.", kayitli: false };
  }
  if (ad.length < 2) {
    return { basarili: false, admin: false, hata: "Ad en az 2 karakter olmalıdır.", kayitli: false };
  }

  const kaynakListe = ozelKullanicilariBirlestir(Array.isArray(liste) ? liste : ozelKullanicilariOku());
  const eslesen = ozelKullaniciBul(ad, kaynakListe);
  if (eslesen) {
    const pin = pinNorm(girilenPin);
    if (!pin) {
      return {
        basarili: false,
        admin: false,
        hata: "Bu kullanıcı için yönetici tarafından belirlenen PIN zorunludur.",
        kayitli: true
      };
    }
    if (pin !== pinNorm(eslesen.pin)) {
      return {
        basarili: false,
        admin: false,
        hata: "Kullanıcı PIN kodu hatalı.",
        kayitli: true
      };
    }
    const admin = eslesen.rol === "admin";
    adminOturumKaydet(admin);
    return { basarili: true, admin, hata: "", kayitli: true };
  }

  return {
    basarili: false,
    admin: false,
    hata:
      "Bu isim kayıtlı kullanıcı listesinde yok. Ad yazımını kontrol edin; liste henüz senkron olmamış olabilir — ana bilgisayara bağlı olduğunuzdan emin olun. Yöneticinizden hesap oluşturmasını isteyin.",
    kayitli: false
  };
}

/**
 * Sayfa yenileme / ağdan kullanıcı listesi gelince oturumu kullanıcı listesine göre düzeltir.
 */
export function oturumDurumunuYenile(kullaniciAdi, liste) {
  const ad = String(kullaniciAdi ?? "").trim();
  if (!ad) {
    adminCikisYap();
    return false;
  }

  const kaynakListe = ozelKullanicilariBirlestir(Array.isArray(liste) ? liste : ozelKullanicilariOku());
  const eslesen = ozelKullaniciBul(ad, kaynakListe);
  if (eslesen) {
    const admin = eslesen.rol === "admin";
    adminOturumKaydet(admin);
    return admin;
  }

  adminOturumKaydet(false);
  return false;
}
