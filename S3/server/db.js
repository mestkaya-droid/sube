import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const PROJE_KOK = path.resolve(__dirname, "..");
const DATA_DIZINI = path.join(PROJE_KOK, "data");
const YEDEKLER_DIZINI = path.join(DATA_DIZINI, "yedekler");
const VERITABANI_DOSYASI = path.join(DATA_DIZINI, "veritabani.json");
const GENEL_ISTATISTIK_DOSYASI = path.join(DATA_DIZINI, "genel_istatistik.json");
const EXCEL_YEDEK_DOSYASI = path.join(DATA_DIZINI, "Genel_Istatistik_Otomatik_Yedek.xlsx");

// Bellek ici onbellek
let dbBellek = {
  versiyon: 1,
  olusturmaTarihi: new Date().toISOString(),
  sonGuncellemeTarihi: new Date().toISOString(),
  anahtarlar: {}
};

// Dizinleri hazirla
function dizinleriHazirla() {
  if (!fs.existsSync(DATA_DIZINI)) {
    fs.mkdirSync(DATA_DIZINI, { recursive: true });
  }
  if (!fs.existsSync(YEDEKLER_DIZINI)) {
    fs.mkdirSync(YEDEKLER_DIZINI, { recursive: true });
  }
}

// Atomik dosya yazma (veri bozulmasini engeller)
function atomikYaz(dosyaYolu, veri) {
  dizinleriHazirla();
  const tmpYol = `${dosyaYolu}.tmp.${Date.now()}`;
  fs.writeFileSync(tmpYol, veri);
  fs.renameSync(tmpYol, dosyaYolu);
}

// Diskten veritabanini yukle
export function veritabaniniBaslat() {
  dizinleriHazirla();
  if (fs.existsSync(VERITABANI_DOSYASI)) {
    try {
      const ham = fs.readFileSync(VERITABANI_DOSYASI, "utf8");
      const parsed = JSON.parse(ham);
      if (parsed && typeof parsed === "object" && parsed.anahtarlar) {
        dbBellek = parsed;
        console.log(`[DiskDB] Veritabanı diskten yüklendi (${Object.keys(dbBellek.anahtarlar).length} anahtar).`);
        // Baslangicta bir otomatik yedek al
        otomatikYedekOlustur("baslangic");
        return;
      }
    } catch (err) {
      console.error("[DiskDB] Veritabanı okuma hatası, yedek kontrol ediliyor:", err.message);
    }
  }

  // Ilk defa olusturuluyor
  dbBellek = {
    versiyon: 1,
    olusturmaTarihi: new Date().toISOString(),
    sonGuncellemeTarihi: new Date().toISOString(),
    anahtarlar: {}
  };
  veritabaniniDiskeKaydet();
  console.log("[DiskDB] Yeni veritabanı dosyası oluşturuldu:", VERITABANI_DOSYASI);
}

// Veritabanini diske yaz
export function veritabaniniDiskeKaydet() {
  try {
    dbBellek.sonGuncellemeTarihi = new Date().toISOString();
    atomikYaz(VERITABANI_DOSYASI, JSON.stringify(dbBellek, null, 2));
  } catch (err) {
    console.error("[DiskDB] Veritabanı diske yazılamadı:", err.message);
  }
}

// Tum anahtarlarin guncel durumunu dondur
export function tumAnahtarlariAl() {
  return dbBellek.anahtarlar || {};
}

// Tek anahtar al
export function anahtarAl(anahtar) {
  return dbBellek.anahtarlar?.[anahtar] || null;
}

// Anahtar kaydet
export function anahtarKaydet(anahtar, deger, kullaniciAdi = "Sistem", zorlaYaz = false, istemciVersiyon = null) {
  if (!dbBellek.anahtarlar) dbBellek.anahtarlar = {};

  const mevcut = dbBellek.anahtarlar[anahtar];
  const mevcutVersiyon = mevcut?.versiyon || 0;

  // Cakisma kontrolu (zorla yazilmiyorsa ve versiyonlar tutarsizsa)
  if (!zorlaYaz && istemciVersiyon !== null && istemciVersiyon !== undefined && istemciVersiyon < mevcutVersiyon) {
    return {
      cakisma: true,
      mevcutKayit: mevcut,
      versiyon: mevcutVersiyon
    };
  }

  const yeniVersiyon = mevcutVersiyon + 1;
  const kayit = {
    anahtar,
    deger: typeof deger === "string" ? deger : JSON.stringify(deger),
    versiyon: yeniVersiyon,
    guncelleyen: kullaniciAdi,
    zaman: new Date().toISOString()
  };

  dbBellek.anahtarlar[anahtar] = kayit;
  veritabaniniDiskeKaydet();

  return {
    cakisma: false,
    kayit,
    versiyon: yeniVersiyon
  };
}

// Anahtar sil
export function anahtarSil(anahtar, kullaniciAdi = "Sistem") {
  if (dbBellek.anahtarlar && dbBellek.anahtarlar[anahtar]) {
    const kayit = {
      anahtar,
      deger: "",
      versiyon: (dbBellek.anahtarlar[anahtar]?.versiyon || 0) + 1,
      guncelleyen: kullaniciAdi,
      zaman: new Date().toISOString()
    };
    delete dbBellek.anahtarlar[anahtar];
    veritabaniniDiskeKaydet();
    return kayit;
  }
  return null;
}

// Genel Istatistik JSON dosyasini oku
export function genelIstatistikAl() {
  dizinleriHazirla();
  if (fs.existsSync(GENEL_ISTATISTIK_DOSYASI)) {
    try {
      const ham = fs.readFileSync(GENEL_ISTATISTIK_DOSYASI, "utf8");
      return JSON.parse(ham);
    } catch (err) {
      console.warn("[DiskDB] Genel istatistik dosyası okunamadı:", err.message);
    }
  }

  // Eger dosya yoksa, veritabanindaki genel_istatistik_excel_satirlari_v1'e bak
  const kayit = anahtarAl("genel_istatistik_excel_satirlari_v1");
  if (kayit?.deger) {
    try {
      return JSON.parse(kayit.deger);
    } catch {}
  }

  return [];
}

// Genel Istatistik JSON dosyasina yaz
export function genelIstatistikKaydet(satirlar, kullaniciAdi = "Sistem") {
  dizinleriHazirla();
  const liste = Array.isArray(satirlar) ? satirlar : [];
  atomikYaz(GENEL_ISTATISTIK_DOSYASI, JSON.stringify(liste, null, 2));

  // Ana veritabanini da guncelle
  anahtarKaydet("genel_istatistik_excel_satirlari_v1", JSON.stringify(liste), kullaniciAdi, true);

  return liste;
}

// Genel Istatistik Excel yedek dosyasini kaydet
export function genelIstatistikExcelKaydet(buffer) {
  dizinleriHazirla();
  atomikYaz(EXCEL_YEDEK_DOSYASI, buffer);
  console.log(`[DiskDB] Genel İstatistik Excel dosyası kaydedildi: ${EXCEL_YEDEK_DOSYASI} (${buffer.length} byte)`);
}

// Otomatik donusen yedek alma
export function otomatikYedekOlustur(etiket = "otomatik") {
  try {
    dizinleriHazirla();
    const simdi = new Date();
    const pad = (n) => String(n).padStart(2, "0");
    const zamanStr = `${simdi.getFullYear()}-${pad(simdi.getMonth() + 1)}-${pad(simdi.getDate())}_${pad(simdi.getHours())}-${pad(simdi.getMinutes())}-${pad(simdi.getSeconds())}`;
    const dosyaAdi = `veritabani_yedek_${zamanStr}_${etiket}.json`;
    const hedefYol = path.join(YEDEKLER_DIZINI, dosyaAdi);

    fs.writeFileSync(hedefYol, JSON.stringify(dbBellek, null, 2));

    // Eski yedekleri temizle (en yeni 20 tanesini tut)
    const dosyalar = fs.readdirSync(YEDEKLER_DIZINI)
      .filter((d) => d.startsWith("veritabani_yedek_") && d.endsWith(".json"))
      .map((d) => ({
        ad: d,
        tamYol: path.join(YEDEKLER_DIZINI, d),
        zaman: fs.statSync(path.join(YEDEKLER_DIZINI, d)).mtimeMs
      }))
      .sort((a, b) => b.zaman - a.zaman);

    if (dosyalar.length > 20) {
      dosyalar.slice(20).forEach((d) => {
        try { fs.unlinkSync(d.tamYol); } catch {}
      });
    }

    return dosyaAdi;
  } catch (err) {
    console.error("[DiskDB] Yedek oluşturma hatası:", err.message);
    return null;
  }
}

// Sistem durumunu raporla
export function durumRaporuAl() {
  dizinleriHazirla();
  let dbBoyutBytes = 0;
  if (fs.existsSync(VERITABANI_DOSYASI)) {
    try { dbBoyutBytes = fs.statSync(VERITABANI_DOSYASI).size; } catch {}
  }

  let excelBoyutBytes = 0;
  if (fs.existsSync(EXCEL_YEDEK_DOSYASI)) {
    try { excelBoyutBytes = fs.statSync(EXCEL_YEDEK_DOSYASI).size; } catch {}
  }

  const yedekler = fs.existsSync(YEDEKLER_DIZINI)
    ? fs.readdirSync(YEDEKLER_DIZINI).filter((d) => d.endsWith(".json"))
    : [];

  const anahtarlar = dbBellek.anahtarlar ? Object.keys(dbBellek.anahtarlar) : [];

  return {
    durum: "aktif",
    dataDizini: DATA_DIZINI,
    veritabaniDosyasi: VERITABANI_DOSYASI,
    veritabaniBoyutKb: Math.round(dbBoyutBytes / 1024),
    excelBoyutKb: Math.round(excelBoyutBytes / 1024),
    anahtarSayisi: anahtarlar.length,
    anahtarListesi: anahtarlar,
    yedekSayisi: yedekler.length,
    sonYedekler: yedekler.slice(-5),
    sonGuncelleme: dbBellek.sonGuncellemeTarihi
  };
}

// Yedekten geri yukle
export function yedektenGeriYukle(jsonString) {
  const parsed = typeof jsonString === "string" ? JSON.parse(jsonString) : jsonString;
  if (!parsed || typeof parsed !== "object" || !parsed.anahtarlar) {
    throw new Error("Geçersiz yedek dosyası formatı!");
  }

  // Once mevcut halin anlik yedeğini al
  otomatikYedekOlustur("restore_oncesi");

  dbBellek = parsed;
  dbBellek.sonGuncellemeTarihi = new Date().toISOString();
  veritabaniniDiskeKaydet();

  // Eger genel istatistik kaydi varsa dosyasini da guncelle
  if (dbBellek.anahtarlar["genel_istatistik_excel_satirlari_v1"]?.deger) {
    try {
      const satirlar = JSON.parse(dbBellek.anahtarlar["genel_istatistik_excel_satirlari_v1"].deger);
      if (Array.isArray(satirlar)) {
        atomikYaz(GENEL_ISTATISTIK_DOSYASI, JSON.stringify(satirlar, null, 2));
      }
    } catch {}
  }

  return durumRaporuAl();
}
