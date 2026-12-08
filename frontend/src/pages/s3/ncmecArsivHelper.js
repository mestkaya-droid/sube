import { pdfjsLib } from "./pdfHelper.js";
import { s3Storage } from "./s3Storage.js";
import { SYNC_ANAHTAR_NCMEC_KLASOR_INDEKS } from "./syncArsivAnahtarlari.js";

const TOPLU_PDF_STORAGE_KEY = "ncmec_toplu_raporlar_v1";

// Türkçe büyük harf (i → İ, ı → I) ile adres normalizasyonu
export const adresBuyuk = (s) => String(s || "").replace(/\s+/g, " ").trim().toLocaleUpperCase("tr-TR");

// Windows klasör adı için güvenli metin (sunucu da aynı temizliği yapar)
export const klasorAdiTemizle = (ad) =>
  String(ad || "")
    .replace(/[\\/:*?"<>|\u0000-\u001f]/g, " ")
    .replace(/\s+/g, " ")
    .trim()
    .replace(/[. ]+$/g, "")
    .slice(0, 180)
    .trim();

export const raporNoCikar = (v) => {
  const m = String(v ?? "").match(/(\d{7,12})/);
  return m ? m[1] : "";
};

// Aynı bilgi eşleştirme alanları (onaylanan ek sırası: telefon, isim, kullanıcı adı, e-posta, id, url)
export const ESLESME_ALANLARI = [
  { key: "telefon", etiket: "Telefon", ek: "(aynı telefon)", kisa: "Aynı Tel", ikon: "📞", renk: "volcano" },
  { key: "isim", etiket: "İsim", ek: "(aynı isim)", kisa: "Aynı İsim", ikon: "👤", renk: "magenta" },
  { key: "kullaniciAdi", etiket: "Kullanıcı Adı", ek: "(aynı kullanıcı adı)", kisa: "Aynı K.Adı", ikon: "🏷️", renk: "purple" },
  { key: "eposta", etiket: "E-Posta", ek: "(aynı e-posta)", kisa: "Aynı E-Posta", ikon: "📧", renk: "geekblue" },
  { key: "espId", etiket: "ID", ek: "(aynı id)", kisa: "Aynı ID", ikon: "🆔", renk: "cyan" },
  { key: "url", etiket: "URL", ek: "(aynı url)", kisa: "Aynı URL", ikon: "🔗", renk: "gold" }
];

// Yıllar arası çapraz eşleşmede isteğe bağlı ek adli izler
export const EK_ADLI_ALANLAR = [
  { key: "ip", etiket: "Şüpheli IP", ek: "(aynı ip)", kisa: "Aynı IP", ikon: "🌐", renk: "blue" },
  { key: "md5", etiket: "Dosya MD5", ek: "(aynı md5)", kisa: "Aynı MD5", ikon: "🧩", renk: "red" },
  { key: "grupId", etiket: "Grup/Sohbet ID", ek: "(aynı grup)", kisa: "Aynı Grup", ikon: "💬", renk: "lime" }
];

export const TUM_ESLESME_ALANLARI = [...ESLESME_ALANLARI, ...EK_ADLI_ALANLAR];

export const GECERSIZ_DEGER_RE = /^(?:none|unknown|n\/a|tr|bilinmiyor|yok|null|undefined|-+|—+|\(none\))$/i;

export function telefonlariCikar(ham) {
  const gorunen = [];
  const anahtarlar = [];
  const parcalar = String(ham || "")
    .replace(/\(Verified[^\)]*\)/gi, "")
    .replace(/\(Doğrulanmış[^\)]*\)/gi, "")
    .split(/[,;/|\n]+/);
  for (const p of parcalar) {
    const rakam = p.replace(/[^0-9]/g, "").trim();
    if (rakam.length < 7) continue;
    const anahtar = rakam.length >= 10 ? rakam.slice(-10) : rakam;
    if (!gorunen.includes(rakam)) gorunen.push(rakam);
    if (!anahtarlar.includes(anahtar)) anahtarlar.push(anahtar);
  }
  return { gorunen, anahtarlar };
}

export function isimleriCikar(ham) {
  const gorunen = [];
  const anahtarlar = [];
  const parcalar = String(ham || "").split(/[;\n|]+/);
  for (const p of parcalar) {
    const temiz = p.replace(/\s+/g, " ").trim();
    if (!temiz || temiz.includes("http") || GECERSIZ_DEGER_RE.test(temiz)) continue;
    if (!/\p{L}/u.test(temiz)) continue;
    const anahtar = temiz.toLocaleLowerCase("tr-TR").replace(/[^\p{L}\p{N}]+/gu, " ").trim();
    if (anahtar.length < 2) continue;
    if (!gorunen.includes(temiz)) gorunen.push(temiz);
    if (!anahtarlar.includes(anahtar)) anahtarlar.push(anahtar);
  }
  return { gorunen, anahtarlar };
}

export function kullaniciAdlariCikar(ham) {
  const gorunen = [];
  const anahtarlar = [];
  const parcalar = String(ham || "").split(/[,;\n|]+/);
  for (const p of parcalar) {
    const temiz = p.replace(/^@+/, "").replace(/\s+/g, " ").trim();
    if (!temiz || GECERSIZ_DEGER_RE.test(temiz)) continue;
    if (!/[\p{L}\p{N}]/u.test(temiz)) continue;
    const anahtar = temiz.toLocaleLowerCase("tr-TR");
    if (!gorunen.includes(temiz)) gorunen.push(temiz);
    if (!anahtarlar.includes(anahtar)) anahtarlar.push(anahtar);
  }
  return { gorunen, anahtarlar };
}

export function epostalariCikar(ham) {
  const gorunen = [];
  const anahtarlar = [];
  const parcalar = String(ham || "")
    .replace(/\(Verified[^\)]*\)/gi, "")
    .replace(/\(Doğrulanmış[^\)]*\)/gi, "")
    .split(/[,;\s\n|]+/);
  for (const p of parcalar) {
    const temiz = p.trim();
    if (!temiz || !temiz.includes("@") || GECERSIZ_DEGER_RE.test(temiz)) continue;
    const anahtar = temiz.toLowerCase();
    if (!gorunen.includes(temiz)) gorunen.push(temiz);
    if (!anahtarlar.includes(anahtar)) anahtarlar.push(anahtar);
  }
  return { gorunen, anahtarlar };
}

export function espIdleriCikar(ham) {
  const gorunen = [];
  const anahtarlar = [];
  const parcalar = String(ham || "").split(/[,;\n|]+/);
  for (const p of parcalar) {
    const temiz = p.replace(/\s+/g, "").trim();
    if (!temiz || GECERSIZ_DEGER_RE.test(temiz)) continue;
    const rakam = temiz.replace(/[^0-9]/g, "");
    const anahtar = rakam.length >= 3 ? rakam : temiz.toLowerCase();
    if (anahtar.length < 3) continue;
    if (!gorunen.includes(temiz)) gorunen.push(temiz);
    if (!anahtarlar.includes(anahtar)) anahtarlar.push(anahtar);
  }
  return { gorunen, anahtarlar };
}

export function urlleriCikar(ham) {
  const gorunen = [];
  const anahtarlar = [];
  const parcalar = String(ham || "").split(/[,;\s\n|]+/);
  for (const p of parcalar) {
    const temiz = p.trim();
    if (!temiz || GECERSIZ_DEGER_RE.test(temiz)) continue;
    if (!/(?:https?:\/\/|www\.|\.[a-z]{2,}\/)/i.test(temiz)) continue;
    const anahtar = temiz
      .toLowerCase()
      .replace(/^https?:\/\//, "")
      .replace(/^www\./, "")
      .replace(/\/+$/, "");
    if (anahtar.length < 4) continue;
    if (!gorunen.includes(temiz)) gorunen.push(temiz);
    if (!anahtarlar.includes(anahtar)) anahtarlar.push(anahtar);
  }
  return { gorunen, anahtarlar };
}

export function ipleriCikar(ham) {
  const gorunen = [];
  const anahtarlar = [];
  const s = String(ham || "");
  for (const m of s.matchAll(/\b((?:\d{1,3}\.){3}\d{1,3}|(?:[0-9a-f]{1,4}:){3,7}[0-9a-f]{1,4})\b/gi)) {
    const ip = m[1].trim();
    if (!ip || ip === "0.0.0.0" || ip === "127.0.0.1") continue;
    const anahtar = ip.toLowerCase();
    if (!gorunen.includes(ip)) gorunen.push(ip);
    if (!anahtarlar.includes(anahtar)) anahtarlar.push(anahtar);
  }
  return { gorunen, anahtarlar };
}

export function md5leriCikar(ham) {
  const gorunen = [];
  const anahtarlar = [];
  for (const m of String(ham || "").matchAll(/\b([a-f0-9]{32})\b/gi)) {
    const h = m[1].toLowerCase();
    if (!gorunen.includes(h)) gorunen.push(h);
    if (!anahtarlar.includes(h)) anahtarlar.push(h);
  }
  return { gorunen, anahtarlar };
}

export function grupIdleriCikar(ham) {
  const gorunen = [];
  const anahtarlar = [];
  for (const p of String(ham || "").split(/[,;\s\n|]+/)) {
    const temiz = p.replace(/[^0-9a-zA-Z_-]/g, "").trim();
    if (temiz.length < 6 || GECERSIZ_DEGER_RE.test(temiz)) continue;
    const anahtar = temiz.toLowerCase();
    if (!gorunen.includes(temiz)) gorunen.push(temiz);
    if (!anahtarlar.includes(anahtar)) anahtarlar.push(anahtar);
  }
  return { gorunen, anahtarlar };
}

export function alanAnahtarCikar(alanKey, ham) {
  if (alanKey === "telefon") return telefonlariCikar(ham);
  if (alanKey === "isim") return isimleriCikar(ham);
  if (alanKey === "kullaniciAdi") return kullaniciAdlariCikar(ham);
  if (alanKey === "eposta") return epostalariCikar(ham);
  if (alanKey === "espId") return espIdleriCikar(ham);
  if (alanKey === "url") return urlleriCikar(ham);
  if (alanKey === "ip") return ipleriCikar(ham);
  if (alanKey === "md5") return md5leriCikar(ham);
  if (alanKey === "grupId") return grupIdleriCikar(ham);
  return { gorunen: [], anahtarlar: [] };
}

// Section B -> Further Information on Uploaded Files -> Number of uploaded files in each categorization category:
export function contentRankingCikar(metin) {
  const bulunan = [];
  const ekle = (kod) => {
    const k = String(kod || "").trim().toUpperCase();
    if (k && !bulunan.includes(k)) bulunan.push(k);
  };

  const furtherIdx = metin.search(/Further\s+Information\s+on\s+Uploaded\s+Files|Yüklenen\s+Dosyalar\s+Hakkında\s+Ek\s+Bilgiler/i);
  const aramaAlani = furtherIdx >= 0 ? metin.slice(furtherIdx) : metin;
  const catBas = aramaAlani.match(/Number\s+of\s+uploaded\s+files\s+in\s+each\s+categorization\s+category\s*:?|Her\s+kategorizasyon\s+kategorisindeki\s+yüklenen\s+dosya\s+sayısı\s*:?/i);

  if (catBas) {
    const basSonrasi = aramaAlani.slice(catBas.index + catBas[0].length);
    const bitisM = basSonrasi.match(/The\s+following\s+categorization\s+system|Aşağıdaki\s+sınıflandırma\s+sistemi|Content\s+Ranking|İçerik\s+Derecelendirmesi|IP\s+Geo-Lookup|Auto\s+Refer|Deconfliction|This\s+concludes\s+Section\s+B/i);
    const blok = bitisM ? basSonrasi.slice(0, bitisM.index) : basSonrasi.slice(0, 500);
    for (const m of blok.matchAll(/\b([A-Z]\d)\s*:?\s*(\d+)\b/gi)) {
      if (Number(m[2]) > 0) ekle(m[1]);
    }
  }

  if (bulunan.length === 0) {
    const ozetM = metin.match(/ESP\s+Reporter\s+Industry\s+Classification([\s\S]{0,300}?)(?:Not\s+all\s+files|Incident\s+Type|CyberTipline\s+Report)/i);
    if (ozetM) {
      for (const m of ozetM[1].matchAll(/\b([A-Z]\d)\s*:?\s*(\d+)\b/gi)) {
        if (Number(m[2]) > 0) ekle(m[1]);
      }
    }
  }
  if (bulunan.length === 0) {
    for (const m of metin.matchAll(/Image\s+Categorization\s+by\s+ESP\s*:\s*([A-Z]\d)\b/gi)) {
      ekle(m[1]);
    }
  }

  return bulunan.sort((a, b) => a.localeCompare(b, "en", { numeric: true }));
}

function ncmecUtcToTsiKisa(mm, dd, yyyy, hh, min) {
  const d = new Date(Date.UTC(Number(yyyy), Number(mm) - 1, Number(dd), Number(hh) + 3, Number(min) || 0));
  if (isNaN(d.getTime())) return `${dd}.${mm}.${yyyy} ${hh}:${min}`;
  const p = (n) => String(n).padStart(2, "0");
  return `${p(d.getUTCDate())}.${p(d.getUTCMonth() + 1)}.${d.getUTCFullYear()} ${p(d.getUTCHours())}:${p(d.getUTCMinutes())}`;
}

export function klasordenYilBul(yolMetni = "", olayZamani = "") {
  const yol = String(yolMetni || "");
  // Klasör yolunda tek başına duran yıl (örn. \2025\, /2026/, 08.10.2026 NCMEC)
  const yilEslesmeler = [...yol.matchAll(/(?:^|[\\/\s._-])(20[1-3]\d)(?=$|[\\/\s._-])/g)].map(m => m[1]);
  if (yilEslesmeler.length > 0) return yilEslesmeler[yilEslesmeler.length - 1];
  const olayM = String(olayZamani || "").match(/\b(20[1-3]\d)\b/);
  if (olayM) return olayM[1];
  return String(new Date().getFullYear());
}

// PDF metninden tam NCMEC bilgisi ayrıştırma (test edilebilir saf fonksiyon)
export function ncmecMetindenTamBilgiCikar(metin) {
  const m =
    metin.match(/CyberTipline\s+Report\s*#?\s*(\d{6,12})/i) ||
    metin.match(/(?:CYBERTIPLINE|SİBER\s+İHBAR\s+HATTI)\s+RAPORU\s*#?\s*(\d{6,12})/i) ||
    metin.match(/(?:Report\s+ID|Rapor\s+No|Rapor\s+Numarası)\s*[:#]?\s*(\d{6,12})/i);
  const raporNo = m ? m[1] : "";

  // Platform
  let platform = "";
  const mEsp = metin.match(/Reporting\s+Electronic\s+Service\s+Provider\s*\(ESP\)[\s\S]*?Submitter:\s*(?:Point\s+of\s+Contact[^\n]*\n)?([^\n]+)/i);
  if (mEsp) {
    platform = mEsp[1].replace(/Point\s+of\s+Contact.*/i, "").split(/\s{2,}|https?:/i)[0].trim();
  }
  if (!platform) {
    const mSub = metin.match(/(?:Submitter|Gönderen(?:\s*\(Submitter\))?):\s*([^\n]+)/i);
    if (mSub) platform = mSub[1].split(/\s{2,}|https?:/i)[0].trim();
  }
  platform = platform.replace(/Email:.*$/i, "").replace(/Facebook Reporting.*/i, "").trim();
  if (/instagram/i.test(platform)) platform = "Instagram, Inc.";
  else if (/whatsapp/i.test(platform)) platform = "WhatsApp Inc.";
  else if (/tiktok/i.test(platform)) platform = "TikTok Inc.";
  else if (/google/i.test(platform)) platform = "Google";
  else if (/snapchat|\bsnap\b/i.test(platform)) platform = "Snapchat";
  else if (/x corp|twitter/i.test(platform)) platform = "X Corp";

  // Olay zamanı (TSİ)
  let olayZamani = "";
  const mInc = metin.match(/Incident\s+Time:\s*([0-9]{2})-([0-9]{2})-([0-9]{4})\s+([0-9]{2}):([0-9]{2})(?::[0-9]{2})?(?:\s*(UTC|TSİ))?/i);
  if (mInc) {
    olayZamani = mInc[6] && /TSİ/i.test(mInc[6])
      ? `${mInc[2]}.${mInc[1]}.${mInc[3]} ${mInc[4]}:${mInc[5]}`
      : ncmecUtcToTsiKisa(mInc[1], mInc[2], mInc[3], mInc[4], mInc[5]);
  }

  // Section A -> Suspect bloğundan şüpheli bilgileri
  const secAMatches = [...metin.matchAll(/(?:Section\s+A:\s*Reported\s+Information|Bölüm\s+A:\s*Bildirilen\s+Bilgiler)/gi)];
  const lastSecA = secAMatches.length > 0 ? secAMatches[secAMatches.length - 1] : null;
  const secAText = lastSecA ? metin.slice(lastSecA.index) : metin;
  const secBM = secAText.match(/(?:Section\s+B:|Bölüm\s+B:)/i);
  const secAOnly = secBM && secBM.index > 0 ? secAText.slice(0, secBM.index) : secAText;

  const satirlar = secAOnly.split("\n");
  const telefonList = [];
  const isimList = [];
  const kullaniciAdiList = [];
  const epostaList = [];
  const espIdList = [];
  const urlList = [];
  const ipList = [];
  const grupIdList = [];
  let adres = "";

  const benzersizEkle = (hedef, degerler) => {
    for (const v of degerler) {
      if (v && !hedef.includes(v)) hedef.push(v);
    }
  };

  for (let i = 0; i < satirlar.length; i++) {
    const line = satirlar[i].trim();
    if (/^(?:Suspect(?:\s*[:#\d(]|$)|ŞÜPHELİ(?:\s*[—\-:(#\d]|$)|Şüpheli(?:\s*[—\-:(#\d]|$))/i.test(line)) {
      let bitis = satirlar.length;
      for (let j = i + 1; j < satirlar.length; j++) {
        const l2 = satirlar[j].trim();
        if (/^(?:Suspect(?:\s*[:#\d(]|$)|ŞÜPHELİ(?:\s*[—\-:(#\d]|$)|Child\s+Victim|Çocuk\s+Mağdur|Victim|Recipient|Alıcı|Reporter|Bildiren|Additional\s+Information(?:\s+Submitted|\s*:)|Gönderilen\s+Ek\s+Bilgiler|Uploaded\s+File\s+Information|Yüklenen\s+Dosya\s+Bilgileri|This\s+concludes\s+Section\s+A|Bölüm\s+A'nın\s+Sonu)/i.test(l2)) {
          bitis = j;
          break;
        }
      }
      const blok = satirlar.slice(i + 1, bitis);
      for (let k = 0; k < blok.length; k++) {
        const b = blok[k].trim();

        const mPhone = b.match(/^(?:(?:Mobile\s+)?Phone|(?:Cep\s+)?Telefon(?:u|\s+Numarası)?)\s*:\s*(.+)/i);
        if (mPhone) benzersizEkle(telefonList, telefonlariCikar(mPhone[1]).gorunen);

        const mName = b.match(/^(?:Name|Adı\s*Soyadı|Ad\s*Soyad|Adı|İsim)\s*:\s*(.+)/i);
        if (mName) benzersizEkle(isimList, isimleriCikar(mName[1]).gorunen);

        const mUser = b.match(/^(?:Screen\/User\s+Name|Screen\s+Name|User\s+Name|Username|Ekran\s*\/\s*Kullanıcı\s+Adı|Ekran\s+Adı|Kullanıcı\s+Adı)\s*:\s*(.+)/i);
        if (mUser) benzersizEkle(kullaniciAdiList, kullaniciAdlariCikar(mUser[1]).gorunen);

        const mEmail = b.match(/^(?:Email\s+Address|E-?[Pp]osta(?:\s+Adresi)?)\s*:\s*(.+)/i);
        if (mEmail) benzersizEkle(epostaList, epostalariCikar(mEmail[1]).gorunen);

        const mEspId = b.match(/^(?:ESP\s+User\s+ID|ESP\s+Kullanıcı\s+(?:Kimliği|ID))\s*:\s*(.+)/i);
        if (mEspId) benzersizEkle(espIdList, espIdleriCikar(mEspId[1]).gorunen);

        const mUrl = b.match(/^(?:Profile\s+URL|Profil\s+URL|URL)\s*:?\s*(https?:\/\/.+|www\..+)/i);
        if (mUrl) benzersizEkle(urlList, urlleriCikar(mUrl[1]).gorunen);

        const mIp = b.match(/^IP\s+Address\s*:\s*(.+)/i);
        if (mIp) benzersizEkle(ipList, ipleriCikar(mIp[1]).gorunen);

        const mGrp = b.match(/^ESP\s+Group\s+Identifier[\s\S]*?:\s*([0-9a-zA-Z_-]{6,})/i);
        if (mGrp) {
          benzersizEkle(grupIdList, grupIdleriCikar(mGrp[1]).gorunen);
        } else if (/^ESP\s+Group\s+Identifier/i.test(b)) {
          // Bazen değer 1-2 satır altta tek başına gelir
          for (let gStep = 1; gStep <= 3 && k + gStep < blok.length; gStep++) {
            const nxt = blok[k + gStep].trim();
            if (/^\d{8,24}$/.test(nxt)) {
              benzersizEkle(grupIdList, [nxt]);
              break;
            }
          }
        }

        const mAddr = b.match(/^(?:Address|Adres)\s*:\s*(.+)/i);
        if (mAddr && !adres && !GECERSIZ_DEGER_RE.test(mAddr[1].trim())) {
          adres = adresBuyuk(mAddr[1]);
        }
      }
    }
  }

  // Dosya MD5 ve Messenger Thread ID (tüm belgeden)
  const md5List = [];
  for (const mm of metin.matchAll(/\bMD5\s*:?\s*([a-f0-9]{32})\b/gi)) {
    benzersizEkle(md5List, [mm[1].toLowerCase()]);
  }
  for (const mt of metin.matchAll(/Messenger\s+Thread\s+ID\s*:\s*([0-9a-zA-Z_-]{6,})/gi)) {
    benzersizEkle(grupIdList, grupIdleriCikar(mt[1]).gorunen);
  }

  const contentRanking = contentRankingCikar(metin);
  const ncmecMi = /(?:CyberTipline\s+Report|Section\s+A:\s*Reported\s+Information|National\s+Center\s+for\s+Missing|CYBERTIPLINE\s+RAPORU|SİBER\s+İHBAR\s+HATTI\s+RAPORU)/i.test(metin);

  return {
    raporNo,
    ncmecMi,
    platform,
    olayZamani,
    adres,
    telefon: telefonList.join(", "),
    isim: isimList.join(", "),
    kullaniciAdi: kullaniciAdiList.join(", "),
    eposta: epostaList.join(", "),
    espId: espIdList.join(", "),
    url: urlList.join(", "),
    ip: ipList.join(", "),
    md5: md5List.join(", "),
    grupId: grupIdList.join(", "),
    contentRanking
  };
}

export async function pdfdenTamBilgiOku(arrayBuffer) {
  const doc = await pdfjsLib.getDocument({
    data: new Uint8Array(arrayBuffer),
    useWorkerFetch: false,
    isEvalSupported: false,
    useSystemFonts: true
  }).promise;

  let metin = "";
  try {
    const sayfaSayisi = doc.numPages || 1;
    for (let p = 1; p <= sayfaSayisi; p++) {
      const page = await doc.getPage(p);
      const tc = await page.getTextContent();
      const lines = {};
      for (const it of tc.items) {
        if (!it.str || !it.str.trim()) continue;
        const y = Math.round(it.transform[5]);
        let key = Object.keys(lines).find(k => Math.abs(k - y) <= 3);
        if (!key) { key = y; lines[key] = []; }
        lines[key].push({ x: Math.round(it.transform[4]), str: it.str.trim() });
      }
      const sortedY = Object.keys(lines).map(Number).sort((a, b) => b - a);
      for (const y of sortedY) {
        metin += lines[y].sort((a, b) => a.x - b.x).map(i => i.str).join(" ") + "\n";
      }
      try { page.cleanup(); } catch { /* sessiz */ }
    }
  } finally {
    try { await doc.destroy(); } catch { /* sessiz */ }
  }

  return ncmecMetindenTamBilgiCikar(metin);
}

// ── s3Storage Merkezi Arşiv İndeksi Okuma / Yazma ────────────────────────────
export function ncmecIndeksOku() {
  try {
    const ham = s3Storage.getItem(SYNC_ANAHTAR_NCMEC_KLASOR_INDEKS);
    if (ham) {
      const parsed = JSON.parse(ham);
      return {
        kaynaklar: Array.isArray(parsed?.kaynaklar) ? parsed.kaynaklar : [],
        kayitlar: parsed?.kayitlar && typeof parsed.kayitlar === "object" ? parsed.kayitlar : {}
      };
    }
  } catch { /* sessiz */ }
  return { kaynaklar: [], kayitlar: {} };
}

export function ncmecIndeksKaydet(indeks) {
  const temiz = {
    kaynaklar: Array.isArray(indeks?.kaynaklar) ? indeks.kaynaklar : [],
    kayitlar: indeks?.kayitlar && typeof indeks.kayitlar === "object" ? indeks.kayitlar : {}
  };
  try {
    s3Storage.setItem(SYNC_ANAHTAR_NCMEC_KLASOR_INDEKS, JSON.stringify(temiz));
    if (typeof window !== "undefined") {
      window.dispatchEvent(new CustomEvent("ncmec-indeks-guncellendi"));
    }
  } catch (err) {
    console.error("NCMEC arşiv indeksi kaydedilemedi:", err);
  }
  return temiz;
}

// Toplu PDF Okuma (NCMEC) kayıtlarını Rapor No -> Kayıt haritasına çevir (EBYS No & Akıbet bağlantısı)
export function topluPdfHaritasiOku() {
  const map = {};
  try {
    const ham = s3Storage.getItem(TOPLU_PDF_STORAGE_KEY);
    if (!ham) return map;
    const liste = JSON.parse(ham);
    if (!Array.isArray(liste)) return map;
    for (const k of liste) {
      const no = raporNoCikar(k?.raporNo);
      if (!no) continue;
      map[no] = {
        raporNo: no,
        adiSoyadi: k.adiSoyadi || "",
        eposta: k.eposta || "",
        telefon: k.telefon || "",
        kullaniciAdi: k.kullaniciAdi || "",
        platform: k.platform || "",
        olayZamani: k.olayZamani || "",
        adres: k.adres ? adresBuyuk(k.adres) : "",
        ebysNo: k.ebysNo || "",
        aciklama: k.aciklama || "",
        akibet: k.akibet || ""
      };
    }
  } catch { /* sessiz */ }
  return map;
}

/**
 * Yeni taranan klasördeki satırları mevcut merkezi arşiv indeksiyle (farklı klasör/yıllar)
 * karşılaştırır ve her satır için geçmiş eşleşmelerini (EBYS & Akıbet dahil) döner.
 */
export function gecmisEslesmeleriBul(satirlar, indeks, aktifKlasorKoku = "", topluMap = {}, kontrolAlanlari = ESLESME_ALANLARI) {
  const sonucMap = new Map(); // raporNo -> [{ raporNo, yil, kaynakEtiket, klasorYolu, klasorAdi, adres, ebysNo, akibet, alanlar: [{...alan, degerler}] }]
  const kayitlar = Object.values(indeks?.kayitlar || {});
  if (kayitlar.length === 0) return sonucMap;

  const aktifKokAlt = String(aktifKlasorKoku || "").trim().toLowerCase().replace(/[\\/]+$/, "");
  const aktifRaporSet = new Set(satirlar.map(s => String(s.raporNo || "").trim()).filter(Boolean));

  // Hızlı arama için ters indeks: `${alanKey}::${anahtar}` -> [arsivKaydi, ...]
  const tersIndeks = new Map();
  for (const rec of kayitlar) {
    const recNo = String(rec.raporNo || "").trim();
    if (!recNo) continue;
    // Aynı aktif klasörün kendi içindeki kaydı geçmiş sayma
    const recKlasorAlt = String(rec.klasorYolu || "").trim().toLowerCase();
    const ayniKlasordeMi = aktifKokAlt && recKlasorAlt.startsWith(aktifKokAlt);
    if (ayniKlasordeMi && aktifRaporSet.has(recNo)) continue;

    for (const alan of kontrolAlanlari) {
      const anahtarlar = rec.alanAnahtar?.[alan.key] || [];
      for (const a of anahtarlar) {
        const key = `${alan.key}::${a}`;
        if (!tersIndeks.has(key)) tersIndeks.set(key, []);
        tersIndeks.get(key).push(rec);
      }
    }
  }

  for (const s of satirlar) {
    const sNo = String(s.raporNo || "").trim();
    if (!sNo) continue;
    const eslesenKayitMap = new Map(); // eskiRaporNo -> { rec, alanMap: Map<alanKey, Set<deger>> }

    for (const alan of kontrolAlanlari) {
      const benimAnahtarlar = s.alanAnahtar?.[alan.key] || [];
      for (const a of benimAnahtarlar) {
        const adaylar = tersIndeks.get(`${alan.key}::${a}`);
        if (!adaylar) continue;
        for (const rec of adaylar) {
          if (String(rec.raporNo) === sNo) continue;
          if (!eslesenKayitMap.has(rec.raporNo)) {
            eslesenKayitMap.set(rec.raporNo, { rec, alanMap: new Map() });
          }
          const giris = eslesenKayitMap.get(rec.raporNo);
          if (!giris.alanMap.has(alan.key)) giris.alanMap.set(alan.key, new Set());
          giris.alanMap.get(alan.key).add(a);
        }
      }
    }

    if (eslesenKayitMap.size > 0) {
      const eslesmeler = Array.from(eslesenKayitMap.values()).map(({ rec, alanMap }) => {
        const toplu = topluMap[rec.raporNo] || null;
        const alanlar = kontrolAlanlari
          .filter(a => alanMap.has(a.key))
          .map(a => ({ ...a, degerler: Array.from(alanMap.get(a.key)) }));
        return {
          raporNo: rec.raporNo,
          yil: rec.yil || "",
          kaynakEtiket: rec.kaynakEtiket || "",
          klasorYolu: rec.klasorYolu || "",
          klasorAdi: rec.klasorAdi || "",
          adres: rec.adres || toplu?.adres || "",
          ebysNo: toplu?.ebysNo || "",
          akibet: toplu?.akibet || "",
          alanlar
        };
      });
      eslesmeler.sort((a, b) => String(a.yil).localeCompare(String(b.yil)) || (Number(a.raporNo) || 0) - (Number(b.raporNo) || 0));
      sonucMap.set(sNo, eslesmeler);
    }
  }

  return sonucMap;
}

/**
 * Merkezi arşivdeki tüm kayıtlar üzerinde seçilen alanlara göre Union-Find
 * çapraz eşleşme kümeleri oluşturur.
 */
export function arsivKumeleriniOlustur(kayitlarListesi, seciliAlanKeyler = ["telefon", "isim", "kullaniciAdi", "eposta", "espId", "url"], topluMap = {}) {
  const aktifAlanlar = TUM_ESLESME_ALANLARI.filter(a => seciliAlanKeyler.includes(a.key));
  const liste = kayitlarListesi.map(r => {
    const toplu = topluMap[r.raporNo] || null;
    return {
      ...r,
      adres: r.adres || toplu?.adres || "",
      ebysNo: toplu?.ebysNo || "",
      akibet: toplu?.akibet || "",
      aciklama: toplu?.aciklama || ""
    };
  });

  const parent = liste.map((_, i) => i);
  const find = (x) => {
    while (parent[x] !== x) {
      parent[x] = parent[parent[x]];
      x = parent[x];
    }
    return x;
  };
  const union = (a, b) => {
    const ra = find(a);
    const rb = find(b);
    if (ra !== rb) {
      if (ra < rb) parent[rb] = ra;
      else parent[ra] = rb;
    }
  };

  for (const alan of aktifAlanlar) {
    const ilkIndeks = new Map();
    liste.forEach((rec, idx) => {
      for (const anahtar of (rec.alanAnahtar?.[alan.key] || [])) {
        if (ilkIndeks.has(anahtar)) {
          union(ilkIndeks.get(anahtar), idx);
        } else {
          ilkIndeks.set(anahtar, idx);
        }
      }
    });
  }

  const map = new Map();
  liste.forEach((rec, idx) => {
    const kok = find(idx);
    if (!map.has(kok)) map.set(kok, []);
    map.get(kok).push(rec);
  });

  const kumeler = [];
  for (const grup of map.values()) {
    if (grup.length < 2) continue;

    grup.sort((a, b) => {
      const y = String(a.yil || "").localeCompare(String(b.yil || ""));
      if (y !== 0) return y;
      return (Number(a.raporNo) || 0) - (Number(b.raporNo) || 0);
    });

    const ortakAlanlar = [];
    for (const alan of aktifAlanlar) {
      const sayac = new Map();
      const ornek = new Map();
      for (const item of grup) {
        const keys = item.alanAnahtar?.[alan.key] || [];
        const rawVals = String(item.alanGorunen?.[alan.key] || "").split(",").map(v => v.trim()).filter(Boolean);
        for (const k of keys) {
          sayac.set(k, (sayac.get(k) || 0) + 1);
          if (!ornek.has(k)) {
            const es = rawVals.find(rv => alanAnahtarCikar(alan.key, rv).anahtarlar.includes(k));
            ornek.set(k, es || k);
          }
        }
      }
      const ortaklar = Array.from(sayac.entries()).filter(([, cnt]) => cnt > 1).map(([k]) => ornek.get(k) || k);
      if (ortaklar.length > 0) {
        ortakAlanlar.push({ ...alan, degerler: ortaklar });
      }
    }

    const yillar = Array.from(new Set(grup.map(g => g.yil).filter(Boolean))).sort();
    const kaynaklar = Array.from(new Set(grup.map(g => g.kaynakEtiket || g.kaynakId || "").filter(Boolean)));
    const adresler = Array.from(new Set(grup.map(g => g.adres).filter(Boolean)));

    kumeler.push({
      id: grup.map(g => g.raporNo).join("_"),
      kayitlar: grup,
      toplamRapor: grup.length,
      yillar,
      kaynaklar,
      adresler,
      yillarArasiMi: yillar.length > 1,
      farkliKaynakMi: kaynaklar.length > 1,
      ortakAlanlar
    });
  }

  // Önce yıllar arası eşleşenler, sonra en kalabalık gruplar
  kumeler.sort((a, b) => {
    if (a.yillarArasiMi !== b.yillarArasiMi) return a.yillarArasiMi ? -1 : 1;
    if (a.farkliKaynakMi !== b.farkliKaynakMi) return a.farkliKaynakMi ? -1 : 1;
    if (a.toplamRapor !== b.toplamRapor) return b.toplamRapor - a.toplamRapor;
    return (Number(a.kayitlar[0]?.raporNo) || 0) - (Number(b.kayitlar[0]?.raporNo) || 0);
  });

  return kumeler.map((k, idx) => ({ ...k, grupNo: idx + 1 }));
}
