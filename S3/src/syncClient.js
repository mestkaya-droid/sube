/**
 * Tokat Siber Operasyon — İstemci Taraflı Senkronizasyon Modülü
 */

import {
  SYNC_ANAHTARLARI,
  SYNC_KUTUPHANE_ANAHTARLARI,
  kutuphanePayloadBirlestir,
  genelIstatistikAnahtariMi,
  genelIstatistikBirlestirmeAnahtariMi,
  genelIstatistikAktarimBirlestir
} from "./syncArsivAnahtarlari.js";

/**
 * Tarayıcının bağlandığı sunucu IP'sine göre Ana PC tespiti.
 * Sunucu IP'si 120.60.1.226 ise; bu IP'den veya localhost'tan
 * bağlanan tarayıcı "Ana PC" sayılır. Admin rolünün etkisi yoktur.
 */
export function anaPcMi() {
  try {
    const myHost = window.location.hostname;
    return myHost === "localhost" || myHost === "127.0.0.1";
  } catch {
    return false;
  }
}

// ──────────────────────────────────────────────
// Dahili durum
// ──────────────────────────────────────────────
let ws = null;
let kullaniciAdi = "";
let bagliMi = false;
let yerelVersiyonlar = {};
let cakismaCallback = null;
let kullaniciListesiCallback = null;
let baglantıDurumCallback = null;
let tamYenileCallback = null;
let surumBilgisiCallback = null;
let guncellemePaketiCallback = null;
let orijinalSetItem = null;
let orijinalGetItem = null;
let orijinalRemoveItem = null;
let yamaliMi = false;
let sunucudanGuncelliyoruz = false;

// ── Bellek ve IndexedDB destekli sınırsız depolama katmanı ─────────────────
// localStorage 5MB kotasını aştığında veya tarayıcı verisi silindiğinde korur
const depoHafiza = new Map();
let idbVeritabani = null;

function idbBaslat() {
  return new Promise((resolve) => {
    if (typeof indexedDB === "undefined") return resolve(null);
    try {
      const istek = indexedDB.open("tokat_sinirsiz_depo_v1", 1);
      istek.onupgradeneeded = (e) => {
        const db = e.target.result;
        if (!db.objectStoreNames.contains("kv_depo")) {
          db.createObjectStore("kv_depo", { keyPath: "anahtar" });
        }
      };
      istek.onsuccess = (e) => {
        idbVeritabani = e.target.result;
        idbTumunuHafizayaYukle().then(() => resolve(idbVeritabani));
      };
      istek.onerror = () => resolve(null);
    } catch {
      resolve(null);
    }
  });
}

function idbYaz(anahtar, deger) {
  if (!idbVeritabani) return;
  try {
    const tx = idbVeritabani.transaction("kv_depo", "readwrite");
    const store = tx.objectStore("kv_depo");
    store.put({ anahtar, deger, guncelleme: Date.now() });
  } catch (err) {
    console.warn("[IndexedDB] Yazma hatası:", err.message);
  }
}

function idbSil(anahtar) {
  if (!idbVeritabani) return;
  try {
    const tx = idbVeritabani.transaction("kv_depo", "readwrite");
    const store = tx.objectStore("kv_depo");
    store.delete(anahtar);
  } catch {}
}

async function idbTumunuHafizayaYukle() {
  if (!idbVeritabani) return;
  return new Promise((resolve) => {
    try {
      const tx = idbVeritabani.transaction("kv_depo", "readonly");
      const store = tx.objectStore("kv_depo");
      const istek = store.getAll();
      istek.onsuccess = () => {
        const kayitlar = istek.result || [];
        for (const k of kayitlar) {
          if (k?.anahtar && k.deger !== undefined) {
            depoHafiza.set(k.anahtar, k.deger);
          }
        }
        resolve();
      };
      istek.onerror = () => resolve();
    } catch {
      resolve();
    }
  });
}

function storageOlayiTetikle(anahtar, yeniDeger, eskiDeger) {
  window.dispatchEvent(
    new StorageEvent("storage", {
      key: anahtar,
      newValue: yeniDeger,
      oldValue: eskiDeger,
      storageArea: localStorage
    })
  );
}

function anahtarUygula(anahtar, deger, versiyon) {
  const metinDeger = String(deger);
  const eskiDeger = localStorage.getItem(anahtar);
  sunucudanGuncelliyoruz = true;
  try {
    depoHafiza.set(anahtar, metinDeger);
    idbYaz(anahtar, metinDeger);
    try {
      orijinalSetItem(anahtar, metinDeger);
    } catch (quotaErr) {
      console.warn(`[Sync] localStorage kotası (5MB) aşıldı (${anahtar}). Veri güvenli bellek/IndexedDB ve disk sunucusunda korunuyor.`);
    }
    if (versiyon !== undefined) yerelVersiyonlar[anahtar] = versiyon;
  } finally {
    sunucudanGuncelliyoruz = false;
  }
  storageOlayiTetikle(anahtar, metinDeger, eskiDeger);
  if (tamYenileCallback) tamYenileCallback(anahtar);
}

function tamYenileBildir(anahtar = "tumu") {
  if (tamYenileCallback) tamYenileCallback(anahtar);
  window.dispatchEvent(new CustomEvent("tokat-sync-tam-yenile", { detail: { anahtar } }));
}

// ──────────────────────────────────────────────
// localStorage Yama (5MB Kotasını Kaldıran Sınırsız Adaptör)
// ──────────────────────────────────────────────
function localStoragePatchUygula() {
  if (yamaliMi) return;
  yamaliMi = true;
  orijinalSetItem = localStorage.setItem.bind(localStorage);
  orijinalGetItem = localStorage.getItem.bind(localStorage);
  orijinalRemoveItem = localStorage.removeItem.bind(localStorage);

  localStorage.getItem = function (anahtar) {
    if (depoHafiza.has(anahtar)) {
      return depoHafiza.get(anahtar);
    }
    return orijinalGetItem(anahtar);
  };

  localStorage.setItem = function (anahtar, deger) {
    const metinDeger = String(deger);
    depoHafiza.set(anahtar, metinDeger);
    idbYaz(anahtar, metinDeger);

    try {
      orijinalSetItem(anahtar, metinDeger);
    } catch (err) {
      console.warn(
        `[Depolama] localStorage kotası (5MB) aşıldı (${anahtar}). Veri güvenli hafıza/IndexedDB katmanında ve disk sunucusunda korunuyor.`
      );
    }

    if (sunucudanGuncelliyoruz) return;
    if (!SYNC_ANAHTARLARI.has(anahtar)) return;

    sunucuyaGuncellemeGonder(anahtar, metinDeger);
  };

  localStorage.removeItem = function (anahtar) {
    depoHafiza.delete(anahtar);
    idbSil(anahtar);
    try {
      orijinalRemoveItem(anahtar);
    } catch {}

    if (sunucudanGuncelliyoruz) return;
    if (!SYNC_ANAHTARLARI.has(anahtar)) return;

    sunucuyaGuncellemeGonder(anahtar, "");
  };
}

function localStoragePatchKaldir() {
  if (!yamaliMi) return;
  if (orijinalSetItem) localStorage.setItem = orijinalSetItem;
  if (orijinalGetItem) localStorage.getItem = orijinalGetItem;
  if (orijinalRemoveItem) localStorage.removeItem = orijinalRemoveItem;
  yamaliMi = false;
}

// ──────────────────────────────────────────────
// Sunucuya Gönderme
// ──────────────────────────────────────────────
function sunucuyaGuncellemeGonder(anahtar, deger, zorlaYaz = false) {
  if (!ws || ws.readyState !== WebSocket.OPEN) return;

  // Sunucu sync versiyonu — yerelVersiyonlar'dan al.
  // NOT: Payload içindeki `version` alanı (genel istatistik / kütüphane formatı)
  // farklı bir şey; onunla sunucu versiyonunu karıştırma.
  const istemciVersiyon = yerelVersiyonlar[anahtar] ?? null;

  ws.send(
    JSON.stringify({
      tur: zorlaYaz ? "zorla_yaz" : "guncelle",
      anahtar,
      deger,
      kullaniciAdi,
      zaman: new Date().toISOString(),
      istemciVersiyon
    })
  );
}

/** Genel İstatistik tablo düzenlemeleri — guncellenenler sayısına göre özet */
function genelIstatistikTabloDuzenlemeOzet(p) {
  if (!p || typeof p !== "object" || Array.isArray(p)) return null;
  const govde =
    p.guncellenenler && typeof p.guncellenenler === "object" && !Array.isArray(p.guncellenenler)
      ? p
      : p.records &&
          typeof p.records === "object" &&
          !Array.isArray(p.records) &&
          p.records.guncellenenler &&
          typeof p.records.guncellenenler === "object"
        ? p.records
        : null;
  if (!govde) return null;
  const silinen = Array.isArray(govde.silinenAnahtarlar) ? govde.silinenAnahtarlar.length : 0;
  const guncellenen = Object.keys(govde.guncellenenler || {}).length;
  return {
    version: Number(p.version) || 0,
    sayim: silinen * 100000 + guncellenen
  };
}

function kutuphaneOzet(ham) {
  if (!ham) return { version: 0, sayim: 0 };
  try {
    const p = JSON.parse(ham);
    if (p && typeof p === "object") {
      const duzenlemeOzet = genelIstatistikTabloDuzenlemeOzet(p);
      if (duzenlemeOzet) return duzenlemeOzet;
      if (Array.isArray(p.records)) {
        return { version: Number(p.version) || 0, sayim: p.records.length };
      }
      if (Array.isArray(p.kayitlar)) {
        return { version: Number(p.version) || 0, sayim: p.kayitlar.length };
      }
      if (Array.isArray(p)) {
        return { version: 0, sayim: p.length };
      }
      return { version: Number(p.version) || 0, sayim: Object.keys(p).length };
    }
    return { version: 0, sayim: String(ham).length };
  } catch {
    return { version: 0, sayim: String(ham).length };
  }
}

function baslangicAnahtariniBirlestir(anahtar, sunucuKayit) {
  const yerelHam = localStorage.getItem(anahtar);
  const sunucuHam = sunucuKayit?.deger;

  // Genel istatistik kayıtlı aktarım: Sunucu tek yetkili kaynak olmak yerine,
  // tüm PC'lerin verileri birleştirilir (kütüphane gibi).
  // Her PC'nin kayıtları arsivKoku: true olarak işaretlenir.
  // Sonucu herkes görür; hiçbir kayıt kaybolmaz.
  if (genelIstatistikBirlestirmeAnahtariMi(anahtar)) {
    if (sunucuHam && yerelHam) {
      // Her ikisi de var → birleştir
      const birlesik = genelIstatistikAktarimBirlestir(sunucuHam, yerelHam);
      anahtarUygula(anahtar, birlesik, sunucuKayit.versiyon);
      // Birleşik veriyi sunucuya gönder (sunucu hem kendi verisiyle birleştirecek)
      sunucuyaGuncellemeGonder(anahtar, yerelHam, true);
    } else if (sunucuHam) {
      // Sadece sunucuda var → sunucu verisini uygula
      anahtarUygula(anahtar, sunucuHam, sunucuKayit.versiyon);
    } else if (yerelHam) {
      // Sadece yerelde var → sunucuya gönder (bootstrap)
      sunucuyaGuncellemeGonder(anahtar, yerelHam, true);
    }
    return;
  }

  // Genel istatistik diğer anahtarları (excel, düzenleme): Sunucu tek yetkili kaynak.
  // Bağlanma anında sunucuda veri varsa o uygulanır; yoksa yerel veri sunucuya gönderilir.
  if (genelIstatistikAnahtariMi(anahtar)) {
    if (sunucuHam) {
      // Sunucuda veri var → herkes (Ana PC dahil) sunucu verisini uygular
      anahtarUygula(anahtar, sunucuHam, sunucuKayit.versiyon);
      return;
    }
    // Sunucuda veri yok (ilk kurulum veya sunucu sıfırlandı):
    // Yerel veri varsa sunucuya gönder (bootstrap)
    if (yerelHam) {
      sunucuyaGuncellemeGonder(anahtar, yerelHam, true);
    }
    return;
  }

  // ── Kullanıcı listesi ve yetki ayarları: Her zaman sunucu verisini uygula ──
  // Bu anahtarlarda yerel önbellek hiçbir zaman sunucuya geri itilmez.
  // Admin'in yaptığı şifre/yetki değişikliği bağlanma anında anlık yansır.
  if (
    anahtar === "tokat_ozel_kullanicilar" ||
    anahtar === "tokat_yetki_ayarlari"
  ) {
    if (sunucuHam) {
      anahtarUygula(anahtar, sunucuHam, sunucuKayit.versiyon);
    } else if (yerelHam) {
      // Sunucuda veri yoksa (ilk kurulum), yerel veriyi sunucuya gönder
      sunucuyaGuncellemeGonder(anahtar, yerelHam, true);
    }
    return;
  }

  // Kütüphane anahtarları: kayıt-bazında birleştir (hiçbir kayıt kaybolmaz).

  if (!sunucuHam && yerelHam) {
    sunucuyaGuncellemeGonder(anahtar, yerelHam, true);
    return;
  }
  if (sunucuHam && !yerelHam) {
    anahtarUygula(anahtar, sunucuHam, sunucuKayit.versiyon);
    return;
  }
  if (!sunucuHam && !yerelHam) return;

  const yerelOzet = kutuphaneOzet(yerelHam);
  const sunucuOzet = kutuphaneOzet(sunucuHam);
  const sunucuDahaYeni =
    sunucuOzet.version > yerelOzet.version ||
    (sunucuOzet.version === yerelOzet.version && sunucuOzet.sayim >= yerelOzet.sayim);

  if (sunucuDahaYeni) {
    anahtarUygula(anahtar, sunucuHam, sunucuKayit.versiyon);
  } else if (yerelOzet.version > sunucuOzet.version || yerelOzet.sayim > sunucuOzet.sayim) {
    sunucuyaGuncellemeGonder(anahtar, yerelHam, true);
  } else {
    anahtarUygula(anahtar, sunucuHam, sunucuKayit.versiyon);
  }
}


// ──────────────────────────────────────────────
// Sunucudan Gelen Mesajları İşle
// ──────────────────────────────────────────────
async function mesajiIsle(mesaj) {
  switch (mesaj.tur) {
    case "baslangic": {
      if (mesaj.state && typeof mesaj.state === "object") {
        sunucudanGuncelliyoruz = true;
        try {
          for (const anahtar of SYNC_ANAHTARLARI) {
            baslangicAnahtariniBirlestir(anahtar, mesaj.state?.[anahtar]);
          }
        } finally {
          sunucudanGuncelliyoruz = false;
        }
      }

      if (kullaniciListesiCallback && mesaj.bagliKullanicilar) {
        kullaniciListesiCallback(mesaj.bagliKullanicilar);
      }
      tamYenileBildir("tumu");
      break;
    }

    case "guncelleme": {
      const { anahtar, kayit } = mesaj;
      if (!anahtar || !SYNC_ANAHTARLARI.has(anahtar) || kayit?.deger === undefined) break;

      if (kayit.deger === "") {
        const eskiDeger = localStorage.getItem(anahtar);
        sunucudanGuncelliyoruz = true;
        try {
          orijinalRemoveItem(anahtar);
          delete yerelVersiyonlar[anahtar];
        } finally {
          sunucudanGuncelliyoruz = false;
        }
        storageOlayiTetikle(anahtar, null, eskiDeger);
      } else {
        anahtarUygula(anahtar, kayit.deger, kayit.versiyon);
      }

      console.log(
        `[Sync] "${anahtar}" güncellendi — ${kayit.guncelleyen} tarafından (v${kayit.versiyon})`
      );
      break;
    }

    case "cakisma": {
      // Ağ çakışmasında asla diyalog yok — sunucu verisini sessizce uygula.
      // «Veri Çakışması» yalnızca kullanıcı Kaydet'e bastığında (App.jsx) gösterilir.
      if (mesaj.sunucuKayit?.deger !== undefined) {
        anahtarUygula(mesaj.anahtar, mesaj.sunucuKayit.deger, mesaj.sunucuKayit.versiyon);
      }
      break;
    }

    case "onay": {
      yerelVersiyonlar[mesaj.anahtar] = mesaj.versiyon;
      break;
    }

    case "kullanici_listesi": {
      if (kullaniciListesiCallback) {
        kullaniciListesiCallback(mesaj.bagliKullanicilar || []);
      }
      break;
    }

    case "surum_bilgisi": {
      if (surumBilgisiCallback && mesaj.surum) {
        surumBilgisiCallback(mesaj.surum);
      }
      break;
    }

    case "guncelleme_paketi_response": {
      if (guncellemePaketiCallback) {
        guncellemePaketiCallback(mesaj.zipData, mesaj.surum);
      }
      break;
    }

    case "genel_istatistik_guncellendi": {
      window.dispatchEvent(new CustomEvent("tokat-sync-genel-istatistik-guncellendi"));
      break;
    }

    default:
      break;
  }
}

// ──────────────────────────────────────────────
// Bağlantı Yönetimi
// ──────────────────────────────────────────────
let yenidenbaglanmaSayaci = 0;
let yenidenbaglanmaTimer = null;
let yenidenBaglanmaDurduruldu = false;
let baglantiUyariVerildi = false;
const MAX_YENIDEN_BAGLANMA = 8;

function baglan(sunucuUrl) {
  if (ws && (ws.readyState === WebSocket.CONNECTING || ws.readyState === WebSocket.OPEN)) {
    return;
  }

  try {
    ws = new WebSocket(sunucuUrl);
  } catch (err) {
    console.warn("[Sync] WebSocket oluşturulamadı:", err.message);
    return;
  }

  ws.addEventListener("open", () => {
    bagliMi = true;
    yenidenbaglanmaSayaci = 0;
    yenidenBaglanmaDurduruldu = false;
    baglantiUyariVerildi = false;
    console.log("[Sync] Sunucuya bağlandı:", sunucuUrl);

    if (baglantıDurumCallback) baglantıDurumCallback(true);

    if (kullaniciAdi) {
      ws.send(JSON.stringify({ tur: "kullanici_giris", kullaniciAdi }));
    }

    // Sürüm bilgisini sorgula
    ws.send(JSON.stringify({ tur: "surum_sorgula" }));
  });

  ws.addEventListener("message", (olay) => {
    try {
      const mesaj = JSON.parse(olay.data);
      mesajiIsle(mesaj);
    } catch (err) {
      console.warn("[Sync] Mesaj işlenemedi:", err.message);
    }
  });

  ws.addEventListener("close", () => {
    bagliMi = false;
    if (baglantıDurumCallback) baglantıDurumCallback(false);
    otomatikYenidenBaglan(sunucuUrl);
  });

  ws.addEventListener("error", () => {
    /* close'da ele alınır */
  });
}

function otomatikYenidenBaglan(sunucuUrl) {
  if (yenidenBaglanmaDurduruldu) return;
  if (yenidenbaglanmaTimer) return;
  const gecikme = Math.min(1000 * 1.5 ** Math.min(yenidenbaglanmaSayaci, 6), 10000);
  yenidenbaglanmaSayaci += 1;
  yenidenbaglanmaTimer = setTimeout(() => {
    yenidenbaglanmaTimer = null;
    baglan(sunucuUrl);
  }, gecikme);
}

export function syncBaslat(sunucuUrl, ad) {
  kullaniciAdi = ad || "İsimsiz";
  localStoragePatchUygula();
  idbBaslat().then(() => {
    baglan(sunucuUrl);
  });
}

export function syncKullaniciAdiGuncelle(ad) {
  kullaniciAdi = ad || "İsimsiz";
  if (ws && ws.readyState === WebSocket.OPEN) {
    ws.send(JSON.stringify({ tur: "kullanici_giris", kullaniciAdi }));
  }
}

export function syncCakismaCallbackAyarla(fn) {
  cakismaCallback = fn;
}

export function syncKullaniciListesiCallbackAyarla(fn) {
  kullaniciListesiCallback = fn;
}

export function syncBaglantıDurumCallbackAyarla(fn) {
  baglantıDurumCallback = fn;
}

export function syncTamYenileCallbackAyarla(fn) {
  tamYenileCallback = fn;
}

export function syncSurumBilgisiCallbackAyarla(fn) {
  surumBilgisiCallback = fn;
}

export function syncGuncellemePaketiCallbackAyarla(fn) {
  guncellemePaketiCallback = fn;
}

/** Sunucuya güncelleme paketi talebi gönderir */
export function syncGuncellemePaketiTalebi() {
  if (ws && ws.readyState === WebSocket.OPEN) {
    ws.send(JSON.stringify({ tur: "guncelleme_paketi_talebi" }));
    return true;
  }
  return false;
}

/** Sunucuya manuel sürüm sorgusu gönderir */
export function syncSurumSorgula() {
  if (ws && ws.readyState === WebSocket.OPEN) {
    ws.send(JSON.stringify({ tur: "surum_sorgula" }));
    return true;
  }
  return false;
}

export function syncBagliMi() {
  return bagliMi;
}

export function syncKullaniciAdi() {
  return kullaniciAdi;
}

export function syncGenelIstatistikTetikle() {
  if (ws && ws.readyState === 1 /* OPEN */) {
    ws.send(JSON.stringify({ tur: "genel_istatistik_tetikle" }));
  }
}

export function syncDurdur() {
  localStoragePatchKaldir();
  if (ws) {
    ws.close();
    ws = null;
  }
  if (yenidenbaglanmaTimer) {
    clearTimeout(yenidenbaglanmaTimer);
    yenidenbaglanmaTimer = null;
  }
  yenidenbaglanmaSayaci = 0;
  yenidenBaglanmaDurduruldu = false;
  baglantiUyariVerildi = false;
  bagliMi = false;
}
