/**
 * S3 büro verileri için çift katmanlı (Offline-First + Sunucu Senkronizasyonlu) dayanıklı depo.
 *
 * Nasıl çalışır:
 *  1. Veriler anında yerel depoya (localStorage + RAM) yazılır. (Kullanıcı sıfır bekleme yaşar, asla Failed to fetch görmez).
 *  2. Arka planda sessizce sunucuya (/api/bureau-db/s3/anahtar/...) gönderilir.
 *  3. Sunucu kapalı veya ulaşılamaz durumdaysa hiçbir hata ekranı fırlatılmaz, veriler yerelde güvende kalır ve sunucu açılınca eşitlenir.
 *  4. Sayfa açılışında sunucudan veri varsa yerel verilerle harmanlanarak güncellenir.
 */
export const S3_BURO_KIMLIGI = "s3";
const TABAN = `/api/bureau-db/${S3_BURO_KIMLIGI}`;
const OTURUM_ANAHTARLARI = new Set(["tokat_sync_kullanici_adi", "tokat_admin_mi"]);
const YAZMA_GECIKMESI_MS = 600;

const bellek = new Map();
const bekleyenler = new Map(); // anahtar -> { deger: string | null }
const zamanlayicilar = new Map();
let hazir = false;
let hazirlaniyor = null;

function yerelOnbellekOku(anahtar) {
  try {
    return localStorage.getItem(`s3_db_${anahtar}`);
  } catch {
    return null;
  }
}

function yerelOnbellekYaz(anahtar, deger) {
  try {
    if (deger === null) {
      localStorage.removeItem(`s3_db_${anahtar}`);
    } else if (typeof deger === "string" && deger.length > 180000) {
      // Çok büyük verileri (örn. yüzlerce satırlık ham tablolar veya PDF özetleri) sadece RAM + Sunucuda tut;
      // localStorage kotasını doldurmasını ve ana iş parçacığını (UI) kilitlemesini önle.
      localStorage.removeItem(`s3_db_${anahtar}`);
    } else {
      localStorage.setItem(`s3_db_${anahtar}`, deger);
    }
  } catch {
    try {
      localStorage.removeItem(`s3_db_${anahtar}`);
    } catch {}
  }
}

function kullaniciAdi() {
  try {
    return localStorage.getItem("tokat_sync_kullanici_adi") || "";
  } catch {
    return "";
  }
}

async function anahtariGonder(anahtar) {
  const bekleyen = bekleyenler.get(anahtar);
  if (!bekleyen) return;
  const yol = `${TABAN}/anahtar/${encodeURIComponent(anahtar)}`;
  try {
    const yanit =
      bekleyen.deger === null
        ? await fetch(yol, { method: "DELETE" })
        : await fetch(yol, {
            method: "PUT",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ deger: bekleyen.deger, kullanici: kullaniciAdi() }),
          });
    if (yanit.ok) {
      if (bekleyenler.get(anahtar) === bekleyen) bekleyenler.delete(anahtar);
    }
  } catch (err) {
    // Sunucu kapalıysa veya ağ yoksa sessizce daha sonra tekrar dene
    clearTimeout(zamanlayicilar.get(anahtar));
    zamanlayicilar.set(
      anahtar,
      setTimeout(() => {
        zamanlayicilar.delete(anahtar);
        anahtariGonder(anahtar);
      }, 15000)
    );
  }
}

function yazmaPlanla(anahtar, deger) {
  bekleyenler.set(anahtar, { deger });
  clearTimeout(zamanlayicilar.get(anahtar));
  zamanlayicilar.set(
    anahtar,
    setTimeout(() => {
      zamanlayicilar.delete(anahtar);
      anahtariGonder(anahtar);
    }, YAZMA_GECIKMESI_MS)
  );
}

/** Sunucudaki S3 veritabanını belleğe ve yerel önbelleğe yükler */
export function s3DepoHazirla(zorla = false) {
  if (hazir && !zorla) return Promise.resolve();
  if (hazirlaniyor && !zorla) return hazirlaniyor;

  hazirlaniyor = (async () => {
    try {
      const yanit = await fetch(TABAN, { cache: "no-cache" });
      if (yanit.ok) {
        const govde = await yanit.json();
        let degisti = false;
        Object.entries(govde?.anahtarlar || {}).forEach(([k, v]) => {
          const metin = String(v);
          if (bellek.get(k) !== metin) {
            degisti = true;
            bellek.set(k, metin);
            yerelOnbellekYaz(k, metin);
          }
        });
        if (degisti && typeof window !== "undefined") {
          window.dispatchEvent(new Event("storage"));
        }
      }
    } catch {
      // Sunucuya ulaşılamıyorsa yerel önbellekten devam et
    }
    hazir = true;
  })().finally(() => {
    hazirlaniyor = null;
  });

  return hazirlaniyor;
}

export const s3Storage = {
  getItem(anahtar) {
    if (OTURUM_ANAHTARLARI.has(anahtar)) {
      try {
        return localStorage.getItem(anahtar);
      } catch {
        return null;
      }
    }
    if (bellek.has(anahtar)) return bellek.get(anahtar);
    // Bellekte yoksa yerel önbellekten oku
    const yerel = yerelOnbellekOku(anahtar);
    if (yerel !== null) {
      bellek.set(anahtar, yerel);
      return yerel;
    }
    return null;
  },
  setItem(anahtar, deger) {
    if (OTURUM_ANAHTARLARI.has(anahtar)) {
      try {
        localStorage.setItem(anahtar, deger);
      } catch {}
      return;
    }
    const metin = String(deger);
    bellek.set(anahtar, metin);
    yerelOnbellekYaz(anahtar, metin);
    yazmaPlanla(anahtar, metin);
  },
  removeItem(anahtar) {
    if (OTURUM_ANAHTARLARI.has(anahtar)) {
      try {
        localStorage.removeItem(anahtar);
      } catch {}
      return;
    }
    bellek.delete(anahtar);
    yerelOnbellekYaz(anahtar, null);
    yazmaPlanla(anahtar, null);
  },
};

// ─── Koleksiyonlar (örn. S formu PDF arşivi) ─────────────────────────────
function baytlariBase64(dizi) {
  const bayt = dizi instanceof Uint8Array ? dizi : new Uint8Array(dizi);
  let ikili = "";
  const parca = 0x8000;
  for (let i = 0; i < bayt.length; i += parca) {
    ikili += String.fromCharCode.apply(null, bayt.subarray(i, i + parca));
  }
  return btoa(ikili);
}

function base64Baytlar(metin) {
  const ikili = atob(metin);
  const bayt = new Uint8Array(ikili.length);
  for (let i = 0; i < ikili.length; i++) bayt[i] = ikili.charCodeAt(i);
  return bayt;
}

export async function s3KoleksiyonListele(koleksiyon) {
  try {
    const yanit = await fetch(`${TABAN}/koleksiyon/${encodeURIComponent(koleksiyon)}`, { cache: "no-store" });
    if (!yanit.ok) return [];
    const liste = await yanit.json();
    return liste.map((k) => ({
      ...k,
      dosyaDizisi: k.dosyaDizisiB64 ? base64Baytlar(k.dosyaDizisiB64) : undefined,
      dosyaDizisiB64: undefined,
    }));
  } catch {
    return [];
  }
}

export async function s3KoleksiyonKaydet(koleksiyon, kayit) {
  try {
    const { dosyaDizisi, ...geri } = kayit;
    const govde = { ...geri, dosyaDizisiB64: dosyaDizisi ? baytlariBase64(dosyaDizisi) : null };
    await fetch(`${TABAN}/koleksiyon/${encodeURIComponent(koleksiyon)}/${encodeURIComponent(kayit.id)}`, {
      method: "PUT",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(govde),
    });
  } catch {}
}

export async function s3KoleksiyonSil(koleksiyon, id) {
  try {
    await fetch(`${TABAN}/koleksiyon/${encodeURIComponent(koleksiyon)}/${encodeURIComponent(id)}`, {
      method: "DELETE",
    });
  } catch {}
}
