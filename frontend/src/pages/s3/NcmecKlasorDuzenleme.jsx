import React, { useState, useMemo, useRef, useEffect, useCallback } from "react";
import { Button, Input, Tag, Modal, Alert, Progress, Tooltip, Typography, Tabs, Checkbox, message } from "antd";
import {
  FolderOpenOutlined, FileExcelOutlined, ThunderboltOutlined, CheckCircleOutlined,
  UndoOutlined, SafetyCertificateOutlined, SyncOutlined, FormOutlined, ArrowUpOutlined,
  CloseOutlined, ClearOutlined, DatabaseOutlined, LinkOutlined, FileWordOutlined
} from "@ant-design/icons";
import * as XLSX from "xlsx";
import { pdfjsLib } from "./pdfHelper.js";
import NcmecCaprazEslesme from "./NcmecCaprazEslesme.jsx";
import NcmecPaketRaporlama from "./NcmecPaketRaporlama.jsx";
import {
  TUM_ESLESME_ALANLARI,
  pdfdenTamBilgiOku,
  ncmecIndeksOku,
  ncmecIndeksKaydet,
  topluPdfHaritasiOku,
  gecmisEslesmeleriBul,
  klasordenYilBul
} from "./ncmecArsivHelper.js";

const { Text } = Typography;

const KLASOR_ANAHTARI = "ncmec_duzenleme_klasor_yolu";

// Türkçe büyük harf (i → İ, ı → I) ile adres normalizasyonu
const adresBuyuk = (s) => String(s || "").replace(/\s+/g, " ").trim().toLocaleUpperCase("tr-TR");

// Windows klasör adı için güvenli metin (sunucu da aynı temizliği yapar)
const klasorAdiTemizle = (ad) =>
  String(ad || "")
    .replace(/[\\/:*?"<>|\u0000-\u001f]/g, " ")
    .replace(/\s+/g, " ")
    .trim()
    .replace(/[. ]+$/g, "")
    .slice(0, 180)
    .trim();

const raporNoCikar = (v) => {
  const m = String(v ?? "").match(/(\d{7,12})/);
  return m ? m[1] : "";
};

// Aynı bilgi eşleştirme alanları (onaylanan ek sırası: telefon, isim, kullanıcı adı, e-posta, id, url)
const ESLESME_ALANLARI = [
  { key: "telefon", etiket: "Telefon", ek: "(aynı telefon)", kisa: "Aynı Tel", ikon: "📞", renk: "volcano" },
  { key: "isim", etiket: "İsim", ek: "(aynı isim)", kisa: "Aynı İsim", ikon: "👤", renk: "magenta" },
  { key: "kullaniciAdi", etiket: "Kullanıcı Adı", ek: "(aynı kullanıcı adı)", kisa: "Aynı K.Adı", ikon: "🏷️", renk: "purple" },
  { key: "eposta", etiket: "E-Posta", ek: "(aynı e-posta)", kisa: "Aynı E-Posta", ikon: "📧", renk: "geekblue" },
  { key: "espId", etiket: "ID", ek: "(aynı id)", kisa: "Aynı ID", ikon: "🆔", renk: "cyan" },
  { key: "url", etiket: "URL", ek: "(aynı url)", kisa: "Aynı URL", ikon: "🔗", renk: "gold" }
];

const GECERSIZ_DEGER_RE = /^(?:none|unknown|n\/a|tr|bilinmiyor|yok|null|undefined|-+|—+|\(none\))$/i;

// Telefon metninden rakamları ayıklar ve karşılaştırma anahtarı (son 10 hane) üretir
function telefonlariCikar(ham) {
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

function isimleriCikar(ham) {
  const gorunen = [];
  const anahtarlar = [];
  const parcalar = String(ham || "").split(/[;\n|]+/);
  for (const p of parcalar) {
    const temiz = p.replace(/\s+/g, " ").trim();
    if (!temiz || temiz.includes("http") || GECERSIZ_DEGER_RE.test(temiz)) continue;
    // Yalnızca yıldız/emoji/noktalama olan adları (ör. "★") eşleştirmeye sokma
    if (!/\p{L}/u.test(temiz)) continue;
    const anahtar = temiz.toLocaleLowerCase("tr-TR").replace(/[^\p{L}\p{N}]+/gu, " ").trim();
    if (anahtar.length < 2) continue;
    if (!gorunen.includes(temiz)) gorunen.push(temiz);
    if (!anahtarlar.includes(anahtar)) anahtarlar.push(anahtar);
  }
  return { gorunen, anahtarlar };
}

function kullaniciAdlariCikar(ham) {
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

function epostalariCikar(ham) {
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

function espIdleriCikar(ham) {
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

function urlleriCikar(ham) {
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

function alanAnahtarCikar(alanKey, ham) {
  if (alanKey === "telefon") return telefonlariCikar(ham);
  if (alanKey === "isim") return isimleriCikar(ham);
  if (alanKey === "kullaniciAdi") return kullaniciAdlariCikar(ham);
  if (alanKey === "eposta") return epostalariCikar(ham);
  if (alanKey === "espId") return espIdleriCikar(ham);
  if (alanKey === "url") return urlleriCikar(ham);
  return { gorunen: [], anahtarlar: [] };
}

// Section B -> Further Information on Uploaded Files -> Number of uploaded files in each categorization category:
function contentRankingCikar(metin) {
  const bulunan = [];
  const ekle = (kod) => {
    const k = String(kod || "").trim().toUpperCase();
    if (k && !bulunan.includes(k)) bulunan.push(k);
  };

  // 1. Öncelik: Further Information on Uploaded Files -> Number of uploaded files in each categorization category:
  const furtherIdx = metin.search(/Further\s+Information\s+on\s+Uploaded\s+Files|Yüklenen\s+Dosyalar\s+Hakkında\s+Ek\s+Bilgiler/i);
  const aramaAlani = furtherIdx >= 0 ? metin.slice(furtherIdx) : metin;
  const catBas = aramaAlani.match(/Number\s+of\s+uploaded\s+files\s+in\s+each\s+categorization\s+category\s*:?|Her\s+kategorizasyon\s+kategorisindeki\s+yüklenen\s+dosya\s+sayısı\s*:?/i);

  if (catBas) {
    const basSonrasi = aramaAlani.slice(catBas.index + catBas[0].length);
    const bitisM = basSonrasi.match(/The\s+following\s+categorization\s+system|Aşağıdaki\s+sınıflandırma\s+sistemi|Content\s+Ranking|İçerik\s+Derecelendirmesi|IP\s+Geo-Lookup|Auto\s+Refer|Deconfliction|This\s+concludes\s+Section\s+B/i);
    const blok = bitisM ? basSonrasi.slice(0, bitisM.index) : basSonrasi.slice(0, 500);

    // "B1: 1", "A1: 2", "A2: 1", "B2: 3" veya "B1 1" biçimleri (sayısı > 0 olanlar)
    for (const m of blok.matchAll(/\b([A-Z]\d)\s*:?\s*(\d+)\b/gi)) {
      if (Number(m[2]) > 0) ekle(m[1]);
    }
  }

  // 2. Yedek: Blok raporda yoksa özet tablodaki ESP Reporter Industry Classification veya dosya kartları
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

// PDF içeriğinden rapor no, Suspect (Şüpheli) 6 alanı, adres ve Content Ranking bilgilerini okur
async function pdfdenBilgiOku(arrayBuffer) {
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

  const m =
    metin.match(/CyberTipline\s+Report\s*#?\s*(\d{6,12})/i) ||
    metin.match(/(?:CYBERTIPLINE|SİBER\s+İHBAR\s+HATTI)\s+RAPORU\s*#?\s*(\d{6,12})/i) ||
    metin.match(/(?:Report\s+ID|Rapor\s+No|Rapor\s+Numarası)\s*[:#]?\s*(\d{6,12})/i);
  const raporNo = m ? m[1] : "";

  // Section A -> Suspect bloğundan tüm şüpheli bilgileri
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
      for (const hamSatir of blok) {
        const b = hamSatir.trim();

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

        // Örnek PDF'te "Profile URL https://..." iki nokta olmadan da gelebiliyor
        const mUrl = b.match(/^(?:Profile\s+URL|Profil\s+URL|URL)\s*:?\s*(https?:\/\/.+|www\..+)/i);
        if (mUrl) benzersizEkle(urlList, urlleriCikar(mUrl[1]).gorunen);

        const mAddr = b.match(/^(?:Address|Adres)\s*:\s*(.+)/i);
        if (mAddr && !adres && !GECERSIZ_DEGER_RE.test(mAddr[1].trim())) {
          adres = adresBuyuk(mAddr[1]);
        }
      }
    }
  }

  const contentRanking = contentRankingCikar(metin);
  const ncmecMi = /(?:CyberTipline\s+Report|Section\s+A:\s*Reported\s+Information|National\s+Center\s+for\s+Missing|CYBERTIPLINE\s+RAPORU|SİBER\s+İHBAR\s+HATTI\s+RAPORU)/i.test(metin);

  return {
    raporNo,
    ncmecMi,
    adres,
    telefon: telefonList.join(", "),
    isim: isimList.join(", "),
    kullaniciAdi: kullaniciAdiList.join(", "),
    eposta: epostaList.join(", "),
    espId: espIdList.join(", "),
    url: urlList.join(", "),
    contentRanking
  };
}

// ── Tarayıcı Yerel Klasör (showDirectoryPicker) Yardımcıları ─────────────────
function raporNoAdaylariYerel(metin) {
  const adaylar = [];
  const re = /(?:^|[^0-9])(\d{7,12})(?=[^0-9]|$)/g;
  let m;
  while ((m = re.exec(String(metin || ""))) !== null) {
    if (!adaylar.includes(m[1])) adaylar.push(m[1]);
  }
  return adaylar;
}

async function yerelYazmaIzniAl(dirHandle) {
  if (!dirHandle) return false;
  try {
    if (typeof dirHandle.queryPermission === "function") {
      const durum = await dirHandle.queryPermission({ mode: "readwrite" });
      if (durum === "granted") return true;
    }
    if (typeof dirHandle.requestPermission === "function") {
      const sonuc = await dirHandle.requestPermission({ mode: "readwrite" });
      return sonuc === "granted";
    }
    return true;
  } catch {
    return false;
  }
}

async function yerelKlasorTara(rootHandle) {
  const pdfler = [];
  const yuru = async (dirHandle, parentRel = "", parentName = rootHandle.name) => {
    for await (const entry of dirHandle.values()) {
      const rel = parentRel ? `${parentRel}/${entry.name}` : entry.name;
      if (entry.kind === "directory") {
        await yuru(entry, rel, entry.name);
      } else if (entry.kind === "file" && entry.name.toLowerCase().endsWith(".pdf") && !entry.name.startsWith("~$")) {
        const kokteMi = !parentRel;
        pdfler.push({
          name: entry.name,
          relativePath: rel,
          parentRel: kokteMi ? "" : parentRel,
          parentName,
          kokteMi,
          raporAdaylari: [
            ...raporNoAdaylariYerel(entry.name),
            ...raporNoAdaylariYerel(parentName)
          ].filter((v, i, a) => a.indexOf(v) === i),
          fileHandle: entry
        });
      }
    }
  };
  await yuru(rootHandle, "", rootHandle.name);
  return { root: rootHandle.name, count: pdfler.length, pdfs: pdfler };
}

async function yerelKlasorHandleBul(rootHandle, relPath) {
  const parcalar = String(relPath || "").split("/").filter(Boolean);
  let cur = rootHandle;
  for (const seg of parcalar) {
    cur = await cur.getDirectoryHandle(seg);
  }
  return cur;
}

async function yerelKlasorVarMi(parentHandle, ad) {
  try {
    await parentHandle.getDirectoryHandle(ad);
    return true;
  } catch {
    return false;
  }
}

async function yerelKlasorIcerigiTasi(kaynakDir, hedefDir) {
  const ogeler = [];
  for await (const entry of kaynakDir.values()) {
    ogeler.push(entry);
  }
  for (const entry of ogeler) {
    if (entry.kind === "file") {
      let tasindi = false;
      if (typeof entry.move === "function") {
        try {
          await entry.move(hedefDir, entry.name);
          tasindi = true;
        } catch { /* fallback kopya */ }
      }
      if (!tasindi) {
        const srcFile = await entry.getFile();
        const dstHandle = await hedefDir.getFileHandle(entry.name, { create: true });
        const writable = await dstHandle.createWritable();
        await srcFile.stream().pipeTo(writable);
        const dstFile = await dstHandle.getFile();
        if (dstFile.size !== srcFile.size) {
          throw new Error(`Dosya aktarım doğrulaması başarısız: ${entry.name}`);
        }
      }
    } else if (entry.kind === "directory") {
      const altHedef = await hedefDir.getDirectoryHandle(entry.name, { create: true });
      await yerelKlasorIcerigiTasi(entry, altHedef);
    }
  }
}

async function yerelKlasorYenidenAdlandir(parentHandle, eskiAd, yeniAd) {
  if (eskiAd === yeniAd) return;
  const eskiDir = await parentHandle.getDirectoryHandle(eskiAd);
  if (typeof eskiDir.move === "function") {
    try {
      await eskiDir.move(parentHandle, yeniAd);
      return;
    } catch { /* fallback: içerik taşı + eski klasörü kaldır */ }
  }
  const hedefDir = await parentHandle.getDirectoryHandle(yeniAd, { create: true });
  await yerelKlasorIcerigiTasi(eskiDir, hedefDir);
  await parentHandle.removeEntry(eskiAd, { recursive: true });
}

function relUstVeAd(rel) {
  const parcalar = String(rel || "").split("/").filter(Boolean);
  const ad = parcalar.pop() || "";
  return { ustRel: parcalar.join("/"), ad };
}

async function yerelTopluYenidenAdlandir(rootHandle, islemler) {
  const damga = Date.now().toString(36);
  const durumlar = islemler.map((it, i) => {
    const eskiRel = String(it.eskiRel || "").replace(/^\/+|\/+$/g, "");
    const { ustRel, ad } = relUstVeAd(eskiRel);
    const yeniAd = klasorAdiTemizle(it.yeniAd);
    return {
      i,
      eskiRel,
      ustRel,
      asilAd: ad,
      toName: yeniAd,
      curRel: eskiRel,
      durum: !eskiRel || !ad ? "hata" : !yeniAd ? "hata" : ad === yeniAd ? "degismedi" : "bekliyor",
      hata: !eskiRel || !ad ? "Geçersiz klasör yolu." : !yeniAd ? "Yeni klasör adı boş." : "",
      yeniRel: eskiRel,
      gecici: false
    };
  });

  // Aynı üst klasörde aynı yeni ad çakışmasını engelle
  const gorulen = new Set();
  for (const s of durumlar) {
    if (s.durum !== "bekliyor") continue;
    const anahtar = `${s.ustRel.toLowerCase()}/${s.toName.toLowerCase()}`;
    if (gorulen.has(anahtar)) {
      s.durum = "hata";
      s.hata = "Aynı adda başka bir klasör de oluşturulacaktı.";
    }
    gorulen.add(anahtar);
  }

  // Plan dışı kardeş klasör çakışma kontrolü
  const planKaynakSet = new Set(durumlar.filter(s => s.durum === "bekliyor").map(s => s.eskiRel.toLowerCase()));
  for (const s of durumlar) {
    if (s.durum !== "bekliyor") continue;
    const hedefRel = s.ustRel ? `${s.ustRel}/${s.toName}` : s.toName;
    if (hedefRel.toLowerCase() !== s.eskiRel.toLowerCase() && !planKaynakSet.has(hedefRel.toLowerCase())) {
      try {
        const parentH = await yerelKlasorHandleBul(rootHandle, s.ustRel);
        if (await yerelKlasorVarMi(parentH, s.toName)) {
          s.durum = "hata";
          s.hata = `"${s.toName}" adında bir klasör zaten mevcut.`;
        }
      } catch (err) {
        s.durum = "hata";
        s.hata = "Üst klasöre erişilemedi: " + err.message;
      }
    }
  }

  const derinlik = (r) => String(r || "").split("/").filter(Boolean).length;
  const onEkiYenile = (eski, yeni) => {
    const eskiAlt = eski.toLowerCase() + "/";
    for (const d of durumlar) {
      if (d.curRel.toLowerCase().startsWith(eskiAlt)) {
        d.curRel = yeni + d.curRel.slice(eski.length);
      }
    }
  };

  // 1. Aşama: En derindeki klasörden başlayarak geçici ada al
  const asama1 = durumlar.filter(s => s.durum === "bekliyor").sort((a, b) => derinlik(b.curRel) - derinlik(a.curRel));
  for (const s of asama1) {
    const { ustRel, ad } = relUstVeAd(s.curRel);
    const geciciAd = `__ncmec_gecici_${damga}_${s.i}`;
    try {
      const parentH = await yerelKlasorHandleBul(rootHandle, ustRel);
      await yerelKlasorYenidenAdlandir(parentH, ad, geciciAd);
      const eskiCur = s.curRel;
      const yeniCur = ustRel ? `${ustRel}/${geciciAd}` : geciciAd;
      s.curRel = yeniCur;
      s.gecici = true;
      onEkiYenile(eskiCur, yeniCur);
    } catch (err) {
      s.durum = "hata";
      s.hata = "Geçici ada alınamadı: " + err.message;
    }
  }

  // 2. Aşama: Geçici adlardan nihai adlara al
  const asama2 = durumlar.filter(s => s.gecici && s.durum === "bekliyor").sort((a, b) => derinlik(b.curRel) - derinlik(a.curRel));
  for (const s of asama2) {
    const { ustRel, ad } = relUstVeAd(s.curRel);
    try {
      const parentH = await yerelKlasorHandleBul(rootHandle, ustRel);
      await yerelKlasorYenidenAdlandir(parentH, ad, s.toName);
      const eskiCur = s.curRel;
      const yeniCur = ustRel ? `${ustRel}/${s.toName}` : s.toName;
      s.curRel = yeniCur;
      s.yeniRel = yeniCur;
      s.durum = "tamam";
      onEkiYenile(eskiCur, yeniCur);
    } catch (err) {
      // Başarısızsa geçici adı eski adına döndürmeyi dene
      try {
        const parentH = await yerelKlasorHandleBul(rootHandle, ustRel);
        await yerelKlasorYenidenAdlandir(parentH, ad, s.asilAd);
        const eskiCur = s.curRel;
        const geriCur = ustRel ? `${ustRel}/${s.asilAd}` : s.asilAd;
        s.curRel = geriCur;
        onEkiYenile(eskiCur, geriCur);
      } catch { /* sessiz */ }
      s.durum = "hata";
      s.hata = "Yeniden adlandırılamadı: " + err.message;
    }
  }

  const sonuclar = durumlar.map(s => ({
    eskiRel: s.eskiRel,
    yeniRel: s.yeniRel,
    eskiAd: s.asilAd,
    yeniAd: s.toName,
    durum: s.durum,
    hata: s.hata
  }));

  return {
    success: true,
    basarili: sonuclar.filter(s => s.durum === "tamam").length,
    degismeyen: sonuclar.filter(s => s.durum === "degismedi").length,
    hatali: sonuclar.filter(s => s.durum === "hata").length,
    sonuclar
  };
}

const DURUM_ETIKETLERI = {
  hazir: { renk: "green", metin: "Hazır" },
  zaten: { renk: "blue", metin: "Zaten Doğru" },
  excelde_yok: { renk: "orange", metin: "Excel'de Yok" },
  adres_yok: { renk: "orange", metin: "Adres Boş" },
  rapor_yok: { renk: "red", metin: "Rapor No Bulunamadı" },
  cakisma: { renk: "red", metin: "Birden Fazla Rapor No" },
  kokte: { renk: "default", metin: "Ana Klasörde (Atlandı)" }
};

export default function NcmecKlasorDuzenleme() {
  const [klasorYolu, setKlasorYolu] = useState(() => {
    try { return localStorage.getItem(KLASOR_ANAHTARI) || ""; } catch { return ""; }
  });
  const [yerelDirHandle, setYerelDirHandle] = useState(null);
  const [excelAdi, setExcelAdi] = useState("");
  const [excelHaritasi, setExcelHaritasi] = useState(null); // { raporNo: { adres, telefon, isim, kullaniciAdi, eposta, espId, url } }
  const [excelSatirSayisi, setExcelSatirSayisi] = useState(0);
  const [excelKlasordeYoklar, setExcelKlasordeYoklar] = useState([]);
  const [sonTaramaExcelVar, setSonTaramaExcelVar] = useState(false);
  const [sonTaramaModu, setSonTaramaModu] = useState("klasor"); // "klasor" | "excel" | "temizle"
  const [plan, setPlan] = useState([]);
  const [taranan, setTaranan] = useState({ root: "", pdfSayisi: 0, yerelMi: false });
  const [mesgul, setMesgul] = useState(false);
  const [durumMetni, setDurumMetni] = useState("");
  const [ilerleme, setIlerleme] = useState({ mevcut: 0, toplam: 0 });
  const [uygulaniyor, setUygulaniyor] = useState(false);
  const [sonuc, setSonuc] = useState(null);
  const [gunlukler, setGunlukler] = useState([]);
  const [yerelGunlukler, setYerelGunlukler] = useState([]);
  const [klasorYolAraniyor, setKlasorYolAraniyor] = useState(false);
  const [secilenInputKlasor, setSecilenInputKlasor] = useState(null); // { ad, pdfs } (webkitdirectory yedeği)
  const [aktifSekme, setAktifSekme] = useState("duzenleme");
  const [gecmisEkiYaz, setGecmisEkiYaz] = useState(false);
  const [arsivRaporSayisi, setArsivRaporSayisi] = useState(() => Object.keys(ncmecIndeksOku().kayitlar || {}).length);
  const excelInputRef = useRef(null);
  const folderInputRef = useRef(null);

  useEffect(() => {
    const guncelle = () => setArsivRaporSayisi(Object.keys(ncmecIndeksOku().kayitlar || {}).length);
    window.addEventListener("ncmec-indeks-guncellendi", guncelle);
    window.addEventListener("storage", guncelle);
    return () => {
      window.removeEventListener("ncmec-indeks-guncellendi", guncelle);
      window.removeEventListener("storage", guncelle);
    };
  }, []);

  const ipucuYollariOku = () => {
    try {
      const ham = JSON.parse(localStorage.getItem("ncmec_duzenleme_ipucu_yollar") || "[]");
      return Array.isArray(ham) ? ham : [];
    } catch { return []; }
  };

  const ipucuYolKaydet = (yol) => {
    const temiz = String(yol || "").trim();
    if (!temiz) return;
    try {
      const mevcut = ipucuYollariOku().filter(x => x.toLowerCase() !== temiz.toLowerCase());
      localStorage.setItem("ncmec_duzenleme_ipucu_yollar", JSON.stringify([temiz, ...mevcut].slice(0, 20)));
    } catch { /* sessiz */ }
  };

  // ── Klasör Seç penceresi (sunucu klasör gezgini — yedek / ağ yolu için) ────
  const [klasorModalAcik, setKlasorModalAcik] = useState(false);
  const [gezinti, setGezinti] = useState({ path: "", parent: null, klasorler: [], hizliErisim: [], pdfSayisi: 0, kokMu: false });
  const [gezintiYukleniyor, setGezintiYukleniyor] = useState(false);
  const [gezintiHata, setGezintiHata] = useState("");
  const [gezintiYolMetni, setGezintiYolMetni] = useState("");

  const klasorGezintiYukle = useCallback(async (yol) => {
    setGezintiYukleniyor(true);
    setGezintiHata("");
    try {
      const res = await fetch(`/api/s3/ncmec-duzenleme/klasorler?path=${encodeURIComponent(yol || "")}`);
      const data = await res.json();
      if (!res.ok || !data.success) throw new Error(data.error || "Klasör listelenemedi.");
      setGezinti({
        path: data.path || "",
        parent: data.parent ?? null,
        klasorler: data.klasorler || [],
        hizliErisim: data.hizliErisim || [],
        pdfSayisi: data.pdfSayisi || 0,
        kokMu: !!data.kokMu
      });
      setGezintiYolMetni(data.path || "");
    } catch (err) {
      setGezintiHata(err.message);
    } finally {
      setGezintiYukleniyor(false);
    }
  }, []);

  // Excel Seç gibi doğrudan Windows açılır klasör penceresi (<input webkitdirectory>)
  const handleKlasorSecAc = () => {
    if (folderInputRef.current) {
      folderInputRef.current.value = "";
      folderInputRef.current.click();
      return;
    }
    setKlasorModalAcik(true);
    klasorGezintiYukle(yerelDirHandle ? "" : (klasorYolu || ""));
  };

  // Windows klasör penceresinden seçim yapıldığında PDF'leri al ve sunucudaki gerçek disk yolunu otomatik çöz
  const handleKlasorInputSecildi = async (e) => {
    const tumDosyalar = Array.from(e.target.files || []);
    if (e.target) e.target.value = "";
    if (tumDosyalar.length === 0) return;

    const ilkRel = String(tumDosyalar[0].webkitRelativePath || tumDosyalar[0].name || "").replace(/\\/g, "/");
    const anaKlasorAdi = ilkRel.includes("/") ? ilkRel.split("/")[0] : ilkRel;
    const prefix = anaKlasorAdi + "/";

    const pdfs = [];
    const ornekRelYollar = [];
    for (const f of tumDosyalar) {
      const relHam = String(f.webkitRelativePath || f.name || "").replace(/\\/g, "/");
      const rel = relHam.startsWith(prefix) ? relHam.slice(prefix.length) : relHam;
      if (ornekRelYollar.length < 5 && rel) ornekRelYollar.push(rel);
      const adAlt = (f.name || "").toLowerCase();
      if (adAlt.endsWith(".pdf") && !adAlt.startsWith("~$")) {
        const parcalar = rel.split("/").filter(Boolean);
        parcalar.pop();
        const parentRel = parcalar.join("/");
        const parentName = parcalar.length > 0 ? parcalar[parcalar.length - 1] : anaKlasorAdi;
        const kokteMi = !parentRel;
        pdfs.push({
          name: f.name,
          relativePath: rel,
          parentRel: kokteMi ? "" : parentRel,
          parentName,
          kokteMi,
          raporAdaylari: [
            ...raporNoAdaylariYerel(f.name),
            ...raporNoAdaylariYerel(parentName)
          ].filter((v, i, a) => a.indexOf(v) === i),
          rawFile: f
        });
      }
    }

    setYerelDirHandle(null);
    setPlan([]);
    setSonuc(null);
    setExcelKlasordeYoklar([]);
    setSecilenInputKlasor({ ad: anaKlasorAdi, pdfs });
    setKlasorYolAraniyor(true);

    try {
      const ipuclar = [...new Set([klasorYolu, ...ipucuYollariOku()].filter(Boolean))];
      const res = await fetch("/api/s3/ncmec-duzenleme/klasor-bul", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ klasorAdi: anaKlasorAdi, ornekRelYollar, ipucuYollar: ipuclar })
      });
      const data = await res.json();
      if (res.ok && data?.success && data.path) {
        setKlasorYolu(data.path);
        setSecilenInputKlasor(null);
        try { localStorage.setItem(KLASOR_ANAHTARI, data.path); } catch { /* sessiz */ }
        ipucuYolKaydet(data.path);
        message.success(`Klasör seçildi: ${data.path}`);
      } else {
        setKlasorYolu("");
        message.warning(`"${anaKlasorAdi}" klasöründeki ${pdfs.length} PDF okundu. Diskte yeniden adlandırmak için yol bulunamadıysa sağdaki "Sunucu Yolu..." ile bir kez seçebilirsiniz.`);
      }
    } catch {
      setKlasorYolu("");
      message.warning(`"${anaKlasorAdi}" klasöründeki ${pdfs.length} PDF seçildi. Diskte yeniden adlandırma için sunucunun yeniden başlatılmış olması veya "Sunucu Yolu..." seçimi gerekir.`);
    } finally {
      setKlasorYolAraniyor(false);
    }
  };

  const handleSunucuKlasorSecAc = () => {
    setKlasorModalAcik(true);
    klasorGezintiYukle(yerelDirHandle ? "" : (klasorYolu || ""));
  };

  const handleKlasorOnayla = () => {
    if (!gezinti.path || gezinti.kokMu) return;
    setYerelDirHandle(null);
    setSecilenInputKlasor(null);
    setKlasorYolu(gezinti.path);
    try { localStorage.setItem(KLASOR_ANAHTARI, gezinti.path); } catch { /* sessiz */ }
    ipucuYolKaydet(gezinti.path);
    setPlan([]);
    setSonuc(null);
    setExcelKlasordeYoklar([]);
    setKlasorModalAcik(false);
  };

  const gunlukleriYukle = useCallback(async () => {
    try {
      const res = await fetch("/api/s3/ncmec-duzenleme/gunlukler");
      const data = await res.json();
      if (data?.success) setGunlukler(data.gunlukler || []);
    } catch { /* sessiz */ }
  }, []);

  useEffect(() => { gunlukleriYukle(); }, [gunlukleriYukle]);

  // ── Excel okuma (isteğe bağlı) ─────────────────────────────────────────────
  const handleExcelTemizle = () => {
    setExcelHaritasi(null);
    setExcelAdi("");
    setExcelSatirSayisi(0);
    setExcelKlasordeYoklar([]);
    setPlan([]);
    setSonuc(null);
    if (excelInputRef.current) excelInputRef.current.value = "";
  };

  const handleExcelSecildi = (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const wb = XLSX.read(new Uint8Array(evt.target.result), { type: "array" });
        const sheet = wb.Sheets[wb.SheetNames[0]];
        const satirlar = XLSX.utils.sheet_to_json(sheet, { raw: false, defval: "" });
        if (!satirlar.length) {
          message.warning("Excel dosyasında veri bulunamadı.");
          return;
        }
        const bul = (row, ...anahtarlar) => {
          for (const k of anahtarlar) {
            const f = Object.keys(row).find(x => x.toLowerCase().trim() === k.toLowerCase().trim());
            if (f !== undefined && String(row[f]).trim() !== "") return String(row[f]).trim();
          }
          return "";
        };
        const harita = {}; // { raporNo: { adres, telefon, isim, kullaniciAdi, eposta, espId, url } }
        let okunan = 0;
        for (const row of satirlar) {
          const no = raporNoCikar(bul(row, "Rapor No", "RaporNo", "NCMEC No", "NCMEC Numarası", "Report ID", "Report No"));
          if (!no) continue;
          const adres = adresBuyuk(bul(row, "Adres", "Address", "Konum", "İl/İlçe", "Il/Ilce"));
          const telefon = bul(row, "Telefon", "Phone", "Phone Number", "Mobile Phone", "GSM", "Tel");
          const isim = bul(row, "Adı Soyadı", "Adi Soyadi", "Ad Soyad", "İsim", "Isim", "Name", "Suspect Name");
          const kullaniciAdi = bul(row, "Kullanıcı Adı", "Kullanici Adi", "Screen Name", "Screen/User Name", "Username", "User Name");
          const eposta = bul(row, "E-Posta", "Eposta", "Email", "Email Address", "Mail");
          const espId = bul(row, "ESP User ID", "ESP ID", "ID", "User ID", "Kullanıcı ID", "Hesap ID");
          const url = bul(row, "URL", "Profil URL", "Profile URL", "Profil Linki", "Link");
          okunan++;
          const onceki = harita[no] || { adres: "", telefon: "", isim: "", kullaniciAdi: "", eposta: "", espId: "", url: "" };
          harita[no] = {
            adres: adres || onceki.adres,
            telefon: telefon || onceki.telefon,
            isim: isim || onceki.isim,
            kullaniciAdi: kullaniciAdi || onceki.kullaniciAdi,
            eposta: eposta || onceki.eposta,
            espId: espId || onceki.espId,
            url: url || onceki.url
          };
        }
        if (okunan === 0) {
          message.error("Excel'de geçerli bir 'Rapor No' sütunu bulunamadı.");
          return;
        }
        setExcelHaritasi(harita);
        setExcelAdi(file.name);
        setExcelSatirSayisi(okunan);
        setExcelKlasordeYoklar([]);
        setPlan([]);
        setSonuc(null);
        message.success(`${okunan} satır okundu (${Object.keys(harita).length} benzersiz rapor).`);
      } catch (err) {
        message.error("Excel dosyası okunamadı: " + err.message);
      } finally {
        if (excelInputRef.current) excelInputRef.current.value = "";
      }
    };
    reader.readAsArrayBuffer(file);
  };

  // ── Tarama + Eşleştirme (önizleme — Excel zorunlu değil) ───────────────────
  const handleEslestir = async () => {
    const yol = klasorYolu.trim();
    if (!yerelDirHandle && !yol && !secilenInputKlasor) { message.warning("Lütfen önce ana klasörü seçin."); return; }

    const excelVar = Boolean(excelHaritasi && Object.keys(excelHaritasi).length > 0);
    const yerelMi = Boolean(yerelDirHandle);
    const inputModu = !yerelMi && !yol && Boolean(secilenInputKlasor);

    setMesgul(true);
    setSonuc(null);
    setPlan([]);
    setExcelKlasordeYoklar([]);
    setSonTaramaExcelVar(excelVar);
    setSonTaramaModu(excelVar ? "excel" : "klasor");
    setIlerleme({ mevcut: 0, toplam: 0 });
    setDurumMetni("Klasör taranıyor...");
    try {
      let data;
      if (yerelMi) {
        data = await yerelKlasorTara(yerelDirHandle);
        setTaranan({ root: data.root, pdfSayisi: data.count, yerelMi: true, yalnizOnizleme: false });
      } else if (inputModu) {
        data = { root: secilenInputKlasor.ad, count: secilenInputKlasor.pdfs.length, pdfs: secilenInputKlasor.pdfs };
        setTaranan({ root: data.root, pdfSayisi: data.count, yerelMi: false, yalnizOnizleme: true });
      } else {
        try { localStorage.setItem(KLASOR_ANAHTARI, yol); } catch { /* sessiz */ }
        ipucuYolKaydet(yol);
        const res = await fetch("/api/s3/ncmec-duzenleme/tara", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ folderPath: yol })
        });
        data = await res.json();
        if (!res.ok || !data.success) throw new Error(data.error || "Klasör taranamadı.");
        setTaranan({ root: data.root, pdfSayisi: data.count, yerelMi: false, yalnizOnizleme: false });
      }

      if (data.count === 0) {
        Modal.info({ title: "PDF Bulunamadı", content: "Belirtilen klasörde ve alt klasörlerinde PDF dosyası bulunamadı.", okText: "Tamam" });
        return;
      }

      // PDF'leri bir üst klasöre göre grupla (ana klasörde duranlar atlanır)
      const gruplar = new Map(); // parentRel -> { parentRel, parentName, pdfler: [] }
      const kokteki = [];
      for (const p of data.pdfs) {
        if (p.kokteMi) { kokteki.push(p); continue; }
        if (!gruplar.has(p.parentRel)) gruplar.set(p.parentRel, { parentRel: p.parentRel, parentName: p.parentName, pdfler: [] });
        gruplar.get(p.parentRel).pdfler.push(p);
      }

      // Her PDF içeriğini oku (Rapor No, 6 şüpheli alanı, adres ve Content Ranking)
      const toplamOkuma = data.pdfs.filter(p => !p.kokteMi).length;
      let islenen = 0;
      const satirlar = [];
      const bulunanTumRaporNolar = new Set();

      const diziEkle = (hedef, degerler) => {
        for (const v of degerler) {
          if (v && !hedef.includes(v)) hedef.push(v);
        }
      };

      for (const g of gruplar.values()) {
        const ncmecNolar = new Set();
        const sayisalPdfNolar = new Set();
        const genelNolar = new Set();
        const pdfAlan = {
          telefon: [],
          isim: [],
          kullaniciAdi: [],
          eposta: [],
          espId: [],
          url: [],
          ip: [],
          md5: [],
          grupId: []
        };
        const pdfRankings = [];
        let pdfAdres = "";
        let pdfPlatform = "";
        let pdfOlayZamani = "";
        let ilkAday = "";

        const sayisalPdfNoAl = (pdfAdi) => {
          const temiz = String(pdfAdi || "").replace(/\.pdf$/i, "").trim();
          const m = temiz.match(/^(?:ncmec[_\s-]*)?(?:rapor[_\s-]*)?(?:report[_\s-]*)?(\d{7,12})(?:\s*[\(\[\-_]\d+[\)\]]?)?$/i);
          if (!m) return "";
          const aday = m[1];
          // YYYYMMDD tarih formatındaki 8 haneli dosya adlarını rapor no sanma
          if (/^(?:19|20)\d{2}(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01])$/.test(aday)) return "";
          return aday;
        };

        for (const p of g.pdfler) {
          islenen++;
          setDurumMetni(`PDF okunuyor (${islenen} / ${toplamOkuma}): ${p.relativePath}`);
          setIlerleme({ mevcut: islenen, toplam: toplamOkuma });

          const sayisalNo = sayisalPdfNoAl(p.name);
          if (!ilkAday && (sayisalNo || p.raporAdaylari[0])) ilkAday = sayisalNo || p.raporAdaylari[0];
          let icerikRaporNo = "";
          let icerikNcmecMi = false;

          try {
            let buf = null;
            if (yerelMi && p.fileHandle) {
              const f = await p.fileHandle.getFile();
              buf = await f.arrayBuffer();
            } else if (inputModu && p.rawFile) {
              buf = await p.rawFile.arrayBuffer();
            } else {
              const r = await fetch(`/api/s3/ncmec-duzenleme/pdf?root=${encodeURIComponent(data.root)}&rel=${encodeURIComponent(p.relativePath)}`);
              if (r.ok) buf = await r.arrayBuffer();
            }
            if (buf) {
              const icerik = await pdfdenTamBilgiOku(buf);
              icerikNcmecMi = Boolean(icerik.ncmecMi);
              if (icerik.raporNo) {
                icerikRaporNo = icerik.raporNo;
                if (!ilkAday) ilkAday = icerik.raporNo;
              }
              if (icerik.adres && !pdfAdres) pdfAdres = icerik.adres;
              if (icerik.platform && !pdfPlatform) pdfPlatform = icerik.platform;
              if (icerik.olayZamani && !pdfOlayZamani) pdfOlayZamani = icerik.olayZamani;
              for (const alan of TUM_ESLESME_ALANLARI) {
                if (icerik[alan.key]) {
                  diziEkle(pdfAlan[alan.key], alanAnahtarCikar(alan.key, icerik[alan.key]).gorunen);
                }
              }
              if (Array.isArray(icerik.contentRanking)) {
                diziEkle(pdfRankings, icerik.contentRanking);
              }
            }
          } catch { /* sessiz: dosya adı yedeğine düşer */ }

          // Öncelik sırası: 1) Gerçek NCMEC PDF içeriği, 2) Sayısal isimli PDF (ör. 221717297.pdf), 3) Diğer adaylar
          if (icerikNcmecMi && (icerikRaporNo || sayisalNo)) {
            ncmecNolar.add(icerikRaporNo || sayisalNo);
          } else if (sayisalNo) {
            sayisalPdfNolar.add(sayisalNo);
          } else {
            const yedekNo = icerikRaporNo || (
              excelVar
                ? (p.raporAdaylari.find(a => a in excelHaritasi) || p.raporAdaylari[0] || "")
                : (p.raporAdaylari[0] || "")
            );
            if (yedekNo) genelNolar.add(yedekNo);
          }
        }

        const seciliNoSet = ncmecNolar.size > 0
          ? ncmecNolar
          : sayisalPdfNolar.size > 0
            ? sayisalPdfNolar
            : genelNolar;
        for (const no of seciliNoSet) bulunanTumRaporNolar.add(no);

        pdfRankings.sort((a, b) => a.localeCompare(b, "en", { numeric: true }));
        const pdfAdlari = g.pdfler.map(p => p.name).join(", ");
        const alanlariHazirla = (excelKayit = null) => {
          const gorunenler = {};
          const anahtarlar = {};
          const excelFarklari = [];
          for (const alan of TUM_ESLESME_ALANLARI) {
            const k = alan.key;
            const pdfObj = alanAnahtarCikar(k, (pdfAlan[k] || []).join(", "));
            const xlsHam = excelKayit?.[k] || "";
            const xlsObj = alanAnahtarCikar(k, xlsHam);
            const birlesik = alanAnahtarCikar(k, [(pdfAlan[k] || []).join(", "), xlsHam].filter(Boolean).join(", "));
            gorunenler[k] = birlesik.gorunen.join(", ");
            anahtarlar[k] = birlesik.anahtarlar;
            // Excel karşılaştırması: her ikisi de doluysa ve hiç ortak anahtar yoksa fark olarak işaretle
            if (excelKayit && pdfObj.anahtarlar.length > 0 && xlsObj.anahtarlar.length > 0) {
              const kesisim = pdfObj.anahtarlar.some(a => xlsObj.anahtarlar.includes(a));
              if (!kesisim) {
                excelFarklari.push(`${alan.etiket}: PDF (${pdfObj.gorunen.join(", ")}) ≠ Excel (${xlsObj.gorunen.join(", ")})`);
              }
            }
          }
          return { gorunenler, anahtarlar, excelFarklari };
        };

        const dosyaImza = g.pdfler
          .map(p => `${String(data.root || "").toLowerCase()}\\${String(g.parentRel || "").toLowerCase()}|${p.name.toLowerCase()}|${p.size || 0}|${p.mtimeMs || 0}`)
          .sort()
          .join(";;");

        const taban = {
          parentRel: g.parentRel,
          mevcutAd: g.parentName,
          pdfAdlari,
          dosyaImza,
          platform: pdfPlatform,
          olayZamani: pdfOlayZamani,
          raporNo: "",
          adres: "",
          telefonVar: false,
          contentRanking: pdfRankings,
          alanGorunen: {},
          alanAnahtar: {},
          excelFarklari: [],
          excelBilgi: "",
          eslesenAlanlar: [],
          gecmisEslesmeler: [],
          yeniAd: "",
          durum: ""
        };
        const nolar = [...seciliNoSet];

        if (nolar.length === 0) {
          const { gorunenler, anahtarlar } = alanlariHazirla(null);
          satirlar.push({
            ...taban,
            raporNo: ilkAday,
            adres: pdfAdres,
            telefonVar: (anahtarlar.telefon || []).length > 0,
            alanGorunen: gorunenler,
            alanAnahtar: anahtarlar,
            durum: "rapor_yok"
          });
        } else if (nolar.length > 1) {
          const { gorunenler, anahtarlar } = alanlariHazirla(null);
          satirlar.push({
            ...taban,
            raporNo: nolar.join(" / "),
            adres: pdfAdres,
            telefonVar: (anahtarlar.telefon || []).length > 0,
            alanGorunen: gorunenler,
            alanAnahtar: anahtarlar,
            durum: "cakisma"
          });
        } else {
          const no = nolar[0];
          const kayit = excelVar ? (excelHaritasi[no] || null) : null;
          const { gorunenler, anahtarlar, excelFarklari } = alanlariHazirla(kayit);
          const telefonVar = (anahtarlar.telefon || []).length > 0;
          const nihaiAdres = (kayit?.adres || pdfAdres || "");
          let excelBilgi = "";

          if (excelVar) {
            if (!(no in excelHaritasi)) {
              excelBilgi = "excelde_yok";
            } else {
              if (kayit?.adres && pdfAdres && kayit.adres !== pdfAdres) {
                excelFarklari.push(`Adres: PDF (${pdfAdres}) ≠ Excel (${kayit.adres})`);
              }
              if (!nihaiAdres) {
                excelBilgi = "adres_yok";
              }
            }
          }

          // Excel'de olmasa veya adresi boş olsa bile tüm geçerli NCMEC klasörleri sıralanır (atlanmaz)
          satirlar.push({
            ...taban,
            raporNo: no,
            adres: nihaiAdres,
            telefonVar,
            alanGorunen: gorunenler,
            alanAnahtar: anahtarlar,
            excelFarklari,
            excelBilgi,
            durum: "hazir"
          });
        }
      }

      // Excel'de olup klasörde hiç bulunmayan raporlar
      if (excelVar) {
        const eksik = Object.entries(excelHaritasi)
          .filter(([no]) => !bulunanTumRaporNolar.has(no))
          .map(([no, rec]) => ({ raporNo: no, adres: rec.adres || "" }))
          .sort((a, b) => (Number(a.raporNo) || 0) - (Number(b.raporNo) || 0));
        setExcelKlasordeYoklar(eksik);
      }

      // Sıralama: 1) Adresi olanlar Türkçe alfabetik (adressizler sonra), 2) Telefon var olanlar önce, 3) Rapor No sayısal
      const siraKarsilastir = (a, b) => {
        if (a.adres && !b.adres) return -1;
        if (!a.adres && b.adres) return 1;
        if (a.adres && b.adres) {
          const c = a.adres.localeCompare(b.adres, "tr-TR");
          if (c !== 0) return c;
        }
        if (a.telefonVar !== b.telefonVar) return a.telefonVar ? -1 : 1;
        return (Number(a.raporNo) || 0) - (Number(b.raporNo) || 0);
      };

      const hazirHam = satirlar.filter(s => s.durum === "hazir");
      hazirHam.sort(siraKarsilastir);

      // 6 alanın (telefon, isim, kullanıcı adı, e-posta, id, url) herhangi birinde eşleşen kayıtları birleştir (Union-Find)
      const parent = hazirHam.map((_, i) => i);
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

      for (const alan of ESLESME_ALANLARI) {
        const ilkIndeks = new Map();
        hazirHam.forEach((s, idx) => {
          for (const anahtar of (s.alanAnahtar?.[alan.key] || [])) {
            if (ilkIndeks.has(anahtar)) {
              union(ilkIndeks.get(anahtar), idx);
            } else {
              ilkIndeks.set(anahtar, idx);
            }
          }
        });
      }

      const gruplanmisMap = new Map();
      hazirHam.forEach((s, idx) => {
        const kok = find(idx);
        if (!gruplanmisMap.has(kok)) gruplanmisMap.set(kok, []);
        gruplanmisMap.get(kok).push(s);
      });

      // Her grup içi ve gruplar arası sıralama (adres → telefon var önce → rapor no)
      const siralanmisGruplar = Array.from(gruplanmisMap.values())
        .map(g => [...g].sort(siraKarsilastir))
        .sort((ga, gb) => siraKarsilastir(ga[0], gb[0]));

      // Her gruba tek sıra numarası ver (atlamadan 1, 2, 3...); (telefon var)/(telefon yok) etiketlerden hemen önce yazılır
      const hazirlar = [];
      siralanmisGruplar.forEach((grup, gIdx) => {
        const sira = gIdx + 1;
        const ortakGrup = grup.length > 1;
        const doluAdresler = new Set(grup.map(x => x.adres).filter(Boolean));
        const farkliAdres = ortakGrup && doluAdresler.size > 1;

        // Her alan için bu grupta 2+ kayıtta ortak olan anahtarları bul
        const grupOrtakAnahtarlar = {};
        const grupOrtakGorunen = {};
        if (ortakGrup) {
          for (const alan of ESLESME_ALANLARI) {
            const sayac = new Map();
            const gorunenOrnek = new Map();
            for (const item of grup) {
              const keys = item.alanAnahtar?.[alan.key] || [];
              const rawVals = String(item.alanGorunen?.[alan.key] || "").split(",").map(v => v.trim()).filter(Boolean);
              for (const anahtar of keys) {
                sayac.set(anahtar, (sayac.get(anahtar) || 0) + 1);
                if (!gorunenOrnek.has(anahtar)) {
                  const eslesenHam = rawVals.find(rv => alanAnahtarCikar(alan.key, rv).anahtarlar.includes(anahtar));
                  gorunenOrnek.set(anahtar, eslesenHam || anahtar);
                }
              }
            }
            const ortaklar = Array.from(sayac.entries()).filter(([, cnt]) => cnt > 1).map(([k]) => k);
            if (ortaklar.length > 0) {
              grupOrtakAnahtarlar[alan.key] = ortaklar;
              grupOrtakGorunen[alan.key] = ortaklar.map(k => gorunenOrnek.get(k) || k);
            }
          }
        }

        for (const s of grup) {
          s.sira = sira;
          s.ortakGrup = ortakGrup;
          s.ortakSayisi = grup.length;
          s.farkliAdres = farkliAdres;
          s.grupOrtakGorunen = grupOrtakGorunen;

          // Bu satırın gruptaki başka kayıtlarla fiilen ortak olduğu alanlar (onaylanan sırayla)
          const satirEslesenler = [];
          if (ortakGrup) {
            for (const alan of ESLESME_ALANLARI) {
              const ortakKeys = grupOrtakAnahtarlar[alan.key] || [];
              if (ortakKeys.length === 0) continue;
              const benimKeys = s.alanAnahtar?.[alan.key] || [];
              const eslesenDegerler = benimKeys
                .filter(k => ortakKeys.includes(k))
                .map(k => {
                  const idx = ortakKeys.indexOf(k);
                  return (grupOrtakGorunen[alan.key] || [])[idx] || k;
                });
              if (eslesenDegerler.length > 0) {
                satirEslesenler.push({ ...alan, degerler: eslesenDegerler });
              }
            }
          }
          s.eslesenAlanlar = satirEslesenler;
          hazirlar.push(s);
        }
      });

      // Merkezi Arşiv İndeksi (2025 / 2026 / diğer klasörler) ile otomatik geçmiş eşleşme kontrolü
      const mevcutIndeks = ncmecIndeksOku();
      const topluMap = topluPdfHaritasiOku();
      const gecmisMap = gecmisEslesmeleriBul(hazirlar, mevcutIndeks, data.root, topluMap, TUM_ESLESME_ALANLARI);

      const yeniAdHesapla = (s, gecmisYaz) => {
        const rankingEk = (s.contentRanking || []).length > 0 ? `-${s.contentRanking.join("-")}` : "";
        const adresEk = s.adres ? ` ${s.adres}` : "";
        const eslesenTelefonAlan = (s.eslesenAlanlar || []).find(a => a.key === "telefon" && (a.degerler || []).length > 0);
        const telefonDurumEk = eslesenTelefonAlan
          ? ""
          : (s.telefonVar ? "(telefon var)" : "(telefon yok)");
        const eslesmeEk = (s.eslesenAlanlar || [])
          .map(a => {
            if (a.key === "telefon" && (a.degerler || []).length > 0) {
              const tekilNolar = Array.from(new Set(a.degerler.map(v => String(v || "").trim()).filter(Boolean)));
              return tekilNolar.length > 0 ? `(${tekilNolar.join(", ")})` : a.ek;
            }
            return a.ek;
          })
          .join(" ");
        const gecmisler = s.gecmisEslesmeler || [];
        let gecmisEk = "";
        if (gecmisYaz && gecmisler.length > 0) {
          const ozet = gecmisler
            .slice(0, 2)
            .map(g => (g.yil ? `${g.yil}-${g.raporNo}` : g.raporNo))
            .join(", ");
          gecmisEk = `(geçmiş: ${ozet}${gecmisler.length > 2 ? " +" + (gecmisler.length - 2) : ""})`;
        }
        return klasorAdiTemizle(
          `${s.sira}-${s.raporNo}${rankingEk}${adresEk}${telefonDurumEk ? " " + telefonDurumEk : ""}${eslesmeEk ? " " + eslesmeEk : ""}${gecmisEk ? " " + gecmisEk : ""}`
        );
      };

      for (const s of hazirlar) {
        s.gecmisEslesmeler = gecmisMap.get(s.raporNo) || [];
        s.yeniAd = yeniAdHesapla(s, gecmisEkiYaz);
        if (s.yeniAd === s.mevcutAd) s.durum = "zaten";
      }

      const digerleri = satirlar.filter(s => s.durum !== "hazir" && s.durum !== "zaten");
      const nihai = [
        ...hazirlar,
        ...digerleri,
        ...kokteki.map(p => ({
          parentRel: "", mevcutAd: "(Ana klasör)", pdfAdlari: p.name, raporNo: p.raporAdaylari[0] || "",
          adres: "", contentRanking: [], alanGorunen: {}, alanAnahtar: {}, excelFarklari: [], eslesenAlanlar: [],
          gecmisEslesmeler: [], yeniAd: "", durum: "kokte"
        }))
      ];
      setPlan(nihai);
    } catch (err) {
      Modal.error({ title: "Eşleştirme Hatası", content: err.message, okText: "Tamam" });
    } finally {
      setMesgul(false);
      setDurumMetni("");
    }
  };

  // Geçmiş eşleşme eki seçeneği değiştirildiğinde mevcut önizlemedeki yeni klasör adlarını anlık güncelle
  const handleGecmisEkiDegistir = (checked) => {
    setGecmisEkiYaz(checked);
    if (sonTaramaModu === "temizle") return;
    setPlan(prev => prev.map(s => {
      if (s.durum !== "hazir" && s.durum !== "zaten") return s;
      const rankingEk = (s.contentRanking || []).length > 0 ? `-${s.contentRanking.join("-")}` : "";
      const adresEk = s.adres ? ` ${s.adres}` : "";
      const eslesenTelefonAlan = (s.eslesenAlanlar || []).find(a => a.key === "telefon" && (a.degerler || []).length > 0);
      const telefonDurumEk = eslesenTelefonAlan
        ? ""
        : (s.telefonVar ? "(telefon var)" : "(telefon yok)");
      const eslesmeEk = (s.eslesenAlanlar || [])
        .map(a => {
          if (a.key === "telefon" && (a.degerler || []).length > 0) {
            const tekilNolar = Array.from(new Set(a.degerler.map(v => String(v || "").trim()).filter(Boolean)));
            return tekilNolar.length > 0 ? `(${tekilNolar.join(", ")})` : a.ek;
          }
          return a.ek;
        })
        .join(" ");
      const gecmisler = s.gecmisEslesmeler || [];
      let gecmisEk = "";
      if (checked && gecmisler.length > 0) {
        const ozet = gecmisler
          .slice(0, 2)
          .map(g => (g.yil ? `${g.yil}-${g.raporNo}` : g.raporNo))
          .join(", ");
        gecmisEk = `(geçmiş: ${ozet}${gecmisler.length > 2 ? " +" + (gecmisler.length - 2) : ""})`;
      }
      const yeniAd = klasorAdiTemizle(
        `${s.sira}-${s.raporNo}${rankingEk}${adresEk}${telefonDurumEk ? " " + telefonDurumEk : ""}${eslesmeEk ? " " + eslesmeEk : ""}${gecmisEk ? " " + gecmisEk : ""}`
      );
      return { ...s, yeniAd, durum: yeniAd === s.mevcutAd ? "zaten" : "hazir" };
    }));
  };

  // Mevcut taramadaki tüm geçerli raporları tek tıkla ortak Arşiv İndeksine (s3.sqlite) kaydet
  const handlePlaniArsiveKaydet = () => {
    const gecerli = plan.filter(p => (p.durum === "hazir" || p.durum === "zaten") && p.raporNo);
    if (gecerli.length === 0) {
      message.warning("Arşiv indeksine kaydedilecek taranmış rapor bulunmuyor.");
      return;
    }
    const kokYol = klasorYolu.trim() || taranan.root || "NCMEC Klasörü";
    const parcalar = kokYol.replace(/[\\/]+$/, "").split(/[\\/]/);
    const etiket = parcalar[parcalar.length - 1] || kokYol;
    const yil = klasordenYilBul(kokYol, gecerli[0]?.olayZamani || "");
    const cur = ncmecIndeksOku();
    const mevcutKaynak = cur.kaynaklar.find(k => k.yol && k.yol.toLowerCase() === kokYol.toLowerCase());
    const kaynakId = mevcutKaynak?.id || `kaynak_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`;
    const yeniKayitlar = { ...(cur.kayitlar || {}) };

    for (const s of gecerli) {
      const tamKlasor = s.parentRel
        ? `${kokYol.replace(/[\\/]+$/, "")}\\${s.parentRel.replace(/\//g, "\\")}`
        : kokYol;
      yeniKayitlar[s.raporNo] = {
        raporNo: s.raporNo,
        yil: klasordenYilBul(tamKlasor, s.olayZamani) || yil,
        kaynakId,
        kaynakEtiket: mevcutKaynak?.etiket || etiket,
        klasorYolu: tamKlasor,
        klasorAdi: s.mevcutAd,
        pdfAdi: s.pdfAdlari,
        dosyaImza: s.dosyaImza || "",
        platform: s.platform || "",
        olayZamani: s.olayZamani || "",
        adres: s.adres || "",
        contentRanking: s.contentRanking || [],
        telefonVar: Boolean(s.telefonVar),
        alanGorunen: s.alanGorunen || {},
        alanAnahtar: s.alanAnahtar || {},
        guncellemeTarihi: new Date().toISOString()
      };
    }

    const yeniKaynaklar = mevcutKaynak
      ? cur.kaynaklar.map(k => k.id === kaynakId ? { ...k, sonTarama: new Date().toISOString(), raporSayisi: gecerli.length } : k)
      : [...cur.kaynaklar, { id: kaynakId, etiket, yol: kokYol, yil, sunucuYoluMu: Boolean(klasorYolu.trim()), sonTarama: new Date().toISOString(), raporSayisi: gecerli.length }];

    ncmecIndeksKaydet({ kaynaklar: yeniKaynaklar, kayitlar: yeniKayitlar });
    setArsivRaporSayisi(Object.keys(yeniKayitlar).length);
    message.success(`${gecerli.length} rapor "${etiket}" (${yil}) kaynağıyla merkezi arşiv indeksine kaydedildi.`);
  };

  // ── Ek Bilgileri Sil (Yalnızca Rapor No kalsın, ör: "214491468") ───────────
  const handleEkBilgileriSil = async () => {
    const yol = klasorYolu.trim();
    if (!yerelDirHandle && !yol && !secilenInputKlasor) { message.warning("Lütfen önce ana klasörü seçin."); return; }

    const yerelMi = Boolean(yerelDirHandle);
    const inputModu = !yerelMi && !yol && Boolean(secilenInputKlasor);

    setMesgul(true);
    setSonuc(null);
    setPlan([]);
    setExcelKlasordeYoklar([]);
    setSonTaramaExcelVar(false);
    setSonTaramaModu("temizle");
    setIlerleme({ mevcut: 0, toplam: 0 });
    setDurumMetni("Klasörler ek bilgi temizliği için taranıyor...");

    try {
      let data;
      if (yerelMi) {
        data = await yerelKlasorTara(yerelDirHandle);
        setTaranan({ root: data.root, pdfSayisi: data.count, yerelMi: true, yalnizOnizleme: false });
      } else if (inputModu) {
        data = { root: secilenInputKlasor.ad, count: secilenInputKlasor.pdfs.length, pdfs: secilenInputKlasor.pdfs };
        setTaranan({ root: data.root, pdfSayisi: data.count, yerelMi: false, yalnizOnizleme: true });
      } else {
        try { localStorage.setItem(KLASOR_ANAHTARI, yol); } catch { /* sessiz */ }
        ipucuYolKaydet(yol);
        const res = await fetch("/api/s3/ncmec-duzenleme/tara", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ folderPath: yol })
        });
        data = await res.json();
        if (!res.ok || !data.success) throw new Error(data.error || "Klasör taranamadı.");
        setTaranan({ root: data.root, pdfSayisi: data.count, yerelMi: false, yalnizOnizleme: false });
      }

      if (data.count === 0) {
        Modal.info({ title: "PDF Bulunamadı", content: "Belirtilen klasörde ve alt klasörlerinde PDF dosyası bulunamadı.", okText: "Tamam" });
        return;
      }

      const gruplar = new Map();
      const kokteki = [];
      for (const p of data.pdfs) {
        if (p.kokteMi) { kokteki.push(p); continue; }
        if (!gruplar.has(p.parentRel)) gruplar.set(p.parentRel, { parentRel: p.parentRel, parentName: p.parentName, pdfler: [] });
        gruplar.get(p.parentRel).pdfler.push(p);
      }

      const grupListesi = Array.from(gruplar.values());
      const satirlar = [];

      for (let idx = 0; idx < grupListesi.length; idx++) {
        const g = grupListesi[idx];
        setDurumMetni(`Rapor No tespit ediliyor (${idx + 1} / ${grupListesi.length}): ${g.parentName}`);
        setIlerleme({ mevcut: idx + 1, toplam: grupListesi.length });

        const bulunanNolar = new Set();
        // 1. Öncelik: Klasör adının başındaki "<sıra>-<RaporNo>" veya "<RaporNo>" kalıbı (örn. "1-214491468-A1-B1 ERBAA (aynı telefon)")
        const klasorM = g.parentName.match(/^(?:\d+\s*[-_.\s]\s*)?(\d{7,12})(?=$|[^0-9])/);
        if (klasorM) {
          bulunanNolar.add(klasorM[1]);
        } else {
          // 2. Öncelik: PDF dosya adlarındaki 7-12 haneli rapor numarası adayları
          for (const p of g.pdfler) {
            const pdfAdM = p.name.match(/(?:^|[^0-9])(\d{7,12})(?=$|[^0-9])/);
            if (pdfAdM) bulunanNolar.add(pdfAdM[1]);
          }
          // 3. Yedek: Bulunamadıysa PDF içeriğinden oku
          if (bulunanNolar.size === 0) {
            for (const p of g.pdfler) {
              try {
                let buf = null;
                if (yerelMi && p.fileHandle) {
                  const f = await p.fileHandle.getFile();
                  buf = await f.arrayBuffer();
                } else if (inputModu && p.rawFile) {
                  buf = await p.rawFile.arrayBuffer();
                } else {
                  const r = await fetch(`/api/s3/ncmec-duzenleme/pdf?root=${encodeURIComponent(data.root)}&rel=${encodeURIComponent(p.relativePath)}`);
                  if (r.ok) buf = await r.arrayBuffer();
                }
                if (buf) {
                  const icerik = await pdfdenBilgiOku(buf);
                  if (icerik.raporNo) bulunanNolar.add(icerik.raporNo);
                }
              } catch { /* sessiz */ }
            }
          }
        }

        const pdfAdlari = g.pdfler.map(p => p.name).join(", ");
        const taban = {
          parentRel: g.parentRel,
          mevcutAd: g.parentName,
          pdfAdlari,
          raporNo: "",
          adres: "",
          contentRanking: [],
          alanGorunen: {},
          alanAnahtar: {},
          excelFarklari: [],
          eslesenAlanlar: [],
          yeniAd: "",
          durum: ""
        };
        const nolar = [...bulunanNolar];
        if (nolar.length === 0) {
          satirlar.push({ ...taban, durum: "rapor_yok" });
        } else if (nolar.length > 1) {
          satirlar.push({ ...taban, raporNo: nolar.join(" / "), durum: "cakisma" });
        } else {
          const no = nolar[0];
          const yeniAd = klasorAdiTemizle(no);
          satirlar.push({
            ...taban,
            raporNo: no,
            yeniAd,
            durum: yeniAd === g.parentName ? "zaten" : "hazir"
          });
        }
      }

      // Aynı üst dizin içinde iki farklı klasör aynı Rapor No adına dönüşüyorsa çakışma işaretle
      const hedefSayac = new Map();
      const ustDizinAl = (rel) => {
        const idx = String(rel || "").lastIndexOf("/");
        return idx >= 0 ? rel.slice(0, idx).toLowerCase() : "";
      };
      for (const s of satirlar) {
        if (s.durum !== "hazir" && s.durum !== "zaten") continue;
        const anahtar = `${ustDizinAl(s.parentRel)}/${s.yeniAd.toLowerCase()}`;
        hedefSayac.set(anahtar, (hedefSayac.get(anahtar) || 0) + 1);
      }
      for (const s of satirlar) {
        if (s.durum !== "hazir") continue;
        const anahtar = `${ustDizinAl(s.parentRel)}/${s.yeniAd.toLowerCase()}`;
        if ((hedefSayac.get(anahtar) || 0) > 1) {
          s.durum = "cakisma";
          s.hataMetni = `Aynı dizinde "${s.yeniAd}" adına dönüşecek birden fazla klasör var.`;
        }
      }

      satirlar.sort((a, b) => (Number(a.raporNo) || 0) - (Number(b.raporNo) || 0));
      let siraSayac = 0;
      for (const s of satirlar) {
        if (s.durum === "hazir" || s.durum === "zaten") {
          siraSayac++;
          s.sira = siraSayac;
        }
      }

      const nihai = [
        ...satirlar,
        ...kokteki.map(p => ({
          parentRel: "", mevcutAd: "(Ana klasör)", pdfAdlari: p.name, raporNo: p.raporAdaylari[0] || "",
          adres: "", contentRanking: [], alanGorunen: {}, alanAnahtar: {}, excelFarklari: [], eslesenAlanlar: [],
          yeniAd: "", durum: "kokte"
        }))
      ];
      setPlan(nihai);
      const hazirAdet = satirlar.filter(s => s.durum === "hazir").length;
      if (hazirAdet > 0) {
        message.info(`${hazirAdet} klasör yalnızca Rapor No kalacak şekilde önizlemeye hazırlandı. Uygulamak için "Yeniden Adlandırmayı Uygula" butonuna basın.`);
      } else {
        message.success("Tüm klasör adları zaten yalnızca Rapor No biçiminde.");
      }
    } catch (err) {
      Modal.error({ title: "Ek Bilgileri Silme Hatası", content: err.message, okText: "Tamam" });
    } finally {
      setMesgul(false);
      setDurumMetni("");
    }
  };

  const ozet = useMemo(() => {
    const sayi = (d) => plan.filter(p => p.durum === d).length;
    const islenenler = plan.filter(p => p.durum === "hazir" || p.durum === "zaten");
    return {
      hazir: sayi("hazir"),
      zaten: sayi("zaten"),
      telefonVar: islenenler.filter(p => p.telefonVar).length,
      telefonYok: islenenler.filter(p => !p.telefonVar).length,
      excelde_yok: plan.filter(p => p.durum === "excelde_yok" || p.excelBilgi === "excelde_yok").length,
      adres_yok: plan.filter(p => p.durum === "adres_yok" || p.excelBilgi === "adres_yok").length,
      rapor_yok: sayi("rapor_yok"),
      cakisma: sayi("cakisma"),
      kokte: sayi("kokte"),
      excelFarkli: plan.filter(p => (p.excelFarklari || []).length > 0).length
    };
  }, [plan]);

  const ortakGruplar = useMemo(() => {
    const map = new Map();
    for (const p of plan) {
      if (!p.ortakGrup || !p.sira) continue;
      if (!map.has(p.sira)) {
        map.set(p.sira, {
          sira: p.sira,
          ortakAlanlar: p.grupOrtakGorunen || {},
          raporNolar: [],
          adresler: [],
          farkliAdres: !!p.farkliAdres
        });
      }
      const g = map.get(p.sira);
      if (p.raporNo && !g.raporNolar.includes(p.raporNo)) g.raporNolar.push(p.raporNo);
      if (p.adres && !g.adresler.includes(p.adres)) g.adresler.push(p.adres);
    }
    return Array.from(map.values()).sort((a, b) => a.sira - b.sira);
  }, [plan]);

  const gecmisEslesenSatirlar = useMemo(
    () => plan.filter(p => (p.gecmisEslesmeler || []).length > 0),
    [plan]
  );

  // ── Uygula ─────────────────────────────────────────────────────────────────
  const handleUygula = () => {
    const islemler = plan.filter(p => p.durum === "hazir").map(p => ({ eskiRel: p.parentRel, yeniAd: p.yeniAd }));
    if (islemler.length === 0) {
      message.warning("Yeniden adlandırılacak hazır klasör bulunmuyor.");
      return;
    }
    if (taranan.yalnizOnizleme && !klasorYolu.trim()) {
      Modal.warning({
        title: "Klasör Tam Disk Yolu Gerekli",
        content: (
          <div style={{ fontSize: 13, lineHeight: 1.6 }}>
            Tarayıcı güvenlik kısıtlaması nedeniyle <b>"{taranan.root}"</b> klasörünün tam disk yolu otomatik bulunamadı.
            Diskte yeniden adlandırma yapabilmek için <b>"Sunucu Yolu..."</b> ile bu klasörü (veya ağ paylaşım yolunu) bir kez seçin — sistem bu yolu hatırlayacak ve sonraki seçimlerde otomatik bulacaktır.
          </div>
        ),
        okText: "Sunucu Yolunu Aç",
        onOk: handleSunucuKlasorSecAc
      });
      return;
    }
    Modal.confirm({
      title: "Klasörler Yeniden Adlandırılsın mı?",
      icon: <ExclamationIcon />,
      content: (
        <div style={{ fontSize: 13, lineHeight: 1.6 }}>
          <b>{islemler.length}</b> klasör diskte yeniden adlandırılacak
          {ozet.rapor_yok + ozet.cakisma > 0 &&
            <> (diğer <b>{ozet.rapor_yok + ozet.cakisma}</b> klasöre dokunulmaz)</>}.
          {ortakGruplar.length > 0 && (
            <div style={{ marginTop: 6, color: "#d97706", fontWeight: 600 }}>
              🔗 Ortak şüpheli bilgisine sahip {ortakGruplar.length} grup için ortak sıra numarası uygulanacaktır.
            </div>
          )}
          <div style={{ marginTop: 4 }}>
            İşlem sonrası <b>Geri Al</b> ile tüm adlar eski haline döndürülebilir.
          </div>
        </div>
      ),
      okText: "Evet, Yeniden Adlandır",
      cancelText: "Vazgeç",
      onOk: async () => {
        setUygulaniyor(true);
        try {
          let data;
          if (taranan.yerelMi && yerelDirHandle) {
            const izin = await yerelYazmaIzniAl(yerelDirHandle);
            if (!izin) {
              throw new Error("Klasörde değişiklik yapma izni verilmedi. Lütfen tarayıcı izin penceresinde 'Dosyaları düzenle' seçeneğini onaylayın.");
            }
            data = await yerelTopluYenidenAdlandir(yerelDirHandle, islemler);
            const tamamlananlar = data.sonuclar.filter(s => s.durum === "tamam");
            if (tamamlananlar.length > 0) {
              setYerelGunlukler(prev => [
                {
                  id: `yerel_${Date.now()}`,
                  tarih: new Date().toISOString(),
                  root: yerelDirHandle.name,
                  adet: tamamlananlar.length,
                  geriAlindi: false,
                  yerelMi: true,
                  rootHandle: yerelDirHandle,
                  islemler: tamamlananlar.map(s => ({
                    eskiRel: s.eskiRel,
                    yeniRel: s.yeniRel,
                    eskiAd: s.eskiAd,
                    yeniAd: s.yeniAd
                  }))
                },
                ...prev
              ]);
            }
          } else {
            const res = await fetch("/api/s3/ncmec-duzenleme/uygula", {
              method: "POST",
              headers: { "Content-Type": "application/json" },
              body: JSON.stringify({ root: taranan.root, islemler })
            });
            data = await res.json();
            if (!res.ok || !data.success) throw new Error(data.error || "İşlem uygulanamadı.");
            gunlukleriYukle();
          }

          setSonuc(data);
          // Başarılı satırların mevcut adını güncelle
          const hataMap = new Map(data.sonuclar.map(s => [s.eskiRel, s]));
          setPlan(prev => prev.map(p => {
            const s = p.durum === "hazir" ? hataMap.get(p.parentRel) : null;
            if (!s) return p;
            if (s.durum === "tamam") return { ...p, mevcutAd: p.yeniAd, parentRel: s.yeniRel, durum: "zaten" };
            return { ...p, durum: "hata", hataMetni: s.hata };
          }));
          message.success(`${data.basarili} klasör yeniden adlandırıldı.`);
        } catch (err) {
          Modal.error({ title: "Yeniden Adlandırma Hatası", content: err.message, okText: "Tamam" });
        } finally {
          setUygulaniyor(false);
        }
      }
    });
  };

  const handleGeriAl = (gunluk) => {
    Modal.confirm({
      title: "İşlem Geri Alınsın mı?",
      content: `${gunluk.adet} klasör eski adlarına döndürülecek.`,
      okText: "Evet, Geri Al",
      cancelText: "Vazgeç",
      onOk: async () => {
        try {
          if (gunluk.yerelMi && gunluk.rootHandle) {
            const izin = await yerelYazmaIzniAl(gunluk.rootHandle);
            if (!izin) throw new Error("Klasörde değişiklik yapma izni verilmedi.");
            const tersIslemler = (gunluk.islemler || []).map(it => ({
              eskiRel: it.yeniRel,
              yeniAd: it.eskiAd
            }));
            const sonucGeri = await yerelTopluYenidenAdlandir(gunluk.rootHandle, tersIslemler);
            const hatalar = sonucGeri.sonuclar.filter(s => s.durum === "hata").map(s => `${s.eskiRel}: ${s.hata}`);
            if (hatalar.length === 0) {
              setYerelGunlukler(prev => prev.map(g => g.id === gunluk.id ? { ...g, geriAlindi: true } : g));
              message.success(`${sonucGeri.basarili} klasör eski adına döndürüldü.`);
              setPlan([]);
              setSonuc(null);
            } else {
              Modal.warning({
                title: "Geri Alma Kısmen Tamamlandı",
                content: <div style={{ fontSize: 12 }}>{hatalar.map((h, i) => <div key={i}>• {h}</div>)}</div>,
                okText: "Tamam"
              });
            }
            return;
          }

          const res = await fetch("/api/s3/ncmec-duzenleme/geri-al", {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ logId: gunluk.id })
          });
          const data = await res.json();
          if (!res.ok) throw new Error(data.error || "Geri alınamadı.");
          if (data.success) {
            message.success(`${data.geriAlinan} klasör eski adına döndürüldü.`);
            setPlan([]);
            setSonuc(null);
          } else {
            Modal.warning({
              title: "Geri Alma Kısmen Tamamlandı",
              content: <div style={{ fontSize: 12 }}>{(data.hatalar || []).map((h, i) => <div key={i}>• {h}</div>)}</div>,
              okText: "Tamam"
            });
          }
          gunlukleriYukle();
        } catch (err) {
          Modal.error({ title: "Geri Alma Hatası", content: err.message, okText: "Tamam" });
        }
      }
    });
  };

  const kartStil = {
    background: "var(--bg-surface)",
    border: "1px solid var(--border-color)",
    borderRadius: 12,
    padding: "16px 20px",
    boxShadow: "var(--shadow-sm)"
  };

  return (
    <div
      style={{
        padding: "16px 20px",
        display: "flex",
        flexDirection: "column",
        gap: 16,
        background: "var(--bg-base)",
        color: "var(--text-primary)",
        minHeight: "calc(100vh - 140px)"
      }}
    >
      {/* Başlık */}
      <div style={{ ...kartStil, borderTop: "3px solid #ea580c", display: "flex", alignItems: "center", gap: 14, flexWrap: "wrap" }}>
        <div
          style={{
            width: 44, height: 44, borderRadius: 10, display: "flex", alignItems: "center", justifyContent: "center",
            background: "linear-gradient(135deg, rgba(234, 88, 12, 0.15), rgba(194, 65, 12, 0.25))",
            border: "1px solid rgba(234, 88, 12, 0.3)", color: "#ea580c", fontSize: 22, flexShrink: 0
          }}
        >
          <FormOutlined />
        </div>
        <div style={{ flex: 1, minWidth: 260 }}>
          <div style={{ display: "flex", alignItems: "center", gap: 10, flexWrap: "wrap" }}>
            <h1 style={{ margin: 0, fontSize: 20, fontWeight: 700, color: "var(--text-primary)" }}>NCMEC Düzenleme</h1>
            <span
              style={{
                fontSize: 11.5, fontWeight: 600, padding: "2px 10px", borderRadius: 20,
                background: "rgba(234, 88, 12, 0.12)", color: "#ea580c", border: "1px solid rgba(234, 88, 12, 0.25)"
              }}
            >
              S3 Büro Amirliği
            </span>
          </div>
          <p style={{ margin: "4px 0 0 0", fontSize: 13, color: "var(--text-secondary)" }}>
            Klasördeki NCMEC PDF'lerini okuyup yeniden adlandırır, geçmiş yıl (2025/2026) arşiv indeksiyle çapraz şüpheli eşleşmelerini tespit eder.
          </p>
        </div>
      </div>

      {/* Ana Sekmeler */}
      <div style={{ ...kartStil, padding: "6px 16px 0 16px" }}>
        <Tabs
          activeKey={aktifSekme}
          onChange={setAktifSekme}
          style={{ marginBottom: 0 }}
          items={[
            {
              key: "duzenleme",
              label: (
                <span style={{ fontWeight: 600 }}>
                  <FolderOpenOutlined style={{ marginRight: 6, color: "#ea580c" }} />
                  Klasör Düzenleme
                </span>
              )
            },
            {
              key: "arsiv",
              label: (
                <span style={{ fontWeight: 600 }}>
                  <LinkOutlined style={{ marginRight: 6, color: "#2563eb" }} />
                  Yıllar Arası Arşiv &amp; Çapraz Eşleşme
                  <Tag color={arsivRaporSayisi > 0 ? "blue" : "default"} style={{ marginLeft: 8, marginRight: 0, fontSize: 11 }}>
                    {arsivRaporSayisi} Rapor
                  </Tag>
                </span>
              )
            },
            {
              key: "paket",
              label: (
                <span style={{ fontWeight: 600 }}>
                  <FileWordOutlined style={{ marginRight: 6, color: "#1d4ed8" }} />
                  Paket Raporlama (.docx)
                </span>
              )
            }
          ]}
        />
      </div>

      {aktifSekme === "arsiv" ? (
        <NcmecCaprazEslesme onIndeksDegisti={(ind) => setArsivRaporSayisi(Object.keys(ind?.kayitlar || {}).length)} />
      ) : aktifSekme === "paket" ? (
        <NcmecPaketRaporlama onIndeksDegisti={(ind) => setArsivRaporSayisi(Object.keys(ind?.kayitlar || {}).length)} />
      ) : (
        <>
      {/* Giriş alanı */}
      <div style={{ ...kartStil, display: "flex", flexDirection: "column", gap: 12 }}>
        <div style={{ display: "flex", alignItems: "center", gap: 10, flexWrap: "wrap" }}>
          <span style={{ fontSize: 12.5, fontWeight: 600, minWidth: 155 }}>
            <FolderOpenOutlined style={{ color: "#ea580c", marginRight: 6 }} />Ana Klasör:
          </span>
          <input
            ref={folderInputRef}
            type="file"
            webkitdirectory="true"
            directory="true"
            multiple
            style={{ display: "none" }}
            onChange={handleKlasorInputSecildi}
          />
          <Button icon={<FolderOpenOutlined style={{ color: "#ea580c" }} />} onClick={handleKlasorSecAc} disabled={mesgul} loading={klasorYolAraniyor}>
            Klasör Seç
          </Button>
          <Tooltip title="Sunucudaki klasör gezgini veya ağ paylaşım yolu (\\sunucu\...) ile seç">
            <Button size="small" type="text" onClick={handleSunucuKlasorSecAc} disabled={mesgul} style={{ fontSize: 12, color: "var(--text-secondary)" }}>
              Sunucu Yolu...
            </Button>
          </Tooltip>
          {klasorYolAraniyor ? (
            <Tag color="blue" style={{ margin: 0 }}><SyncOutlined spin /> Klasör yolu doğrulanıyor...</Tag>
          ) : yerelDirHandle ? (
            <Tag color="orange" style={{ margin: 0, maxWidth: "100%", whiteSpace: "normal", overflowWrap: "anywhere" }} title={`Bilgisayar klasörü: ${yerelDirHandle.name}`}>
              📁 {yerelDirHandle.name} (PC Klasörü)
            </Tag>
          ) : klasorYolu ? (
            <Tag color="orange" style={{ margin: 0, maxWidth: "100%", whiteSpace: "normal", overflowWrap: "anywhere" }} title={klasorYolu}>
              📁 {klasorYolu}
            </Tag>
          ) : secilenInputKlasor ? (
            <Tag color="gold" style={{ margin: 0, maxWidth: "100%", whiteSpace: "normal", overflowWrap: "anywhere" }}>
              📁 {secilenInputKlasor.ad} ({secilenInputKlasor.pdfs.length} PDF — Önizleme hazır)
            </Tag>
          ) : (
            <Text type="secondary" style={{ fontSize: 12 }}>PDF'lerin bulunduğu ana klasörü seçin (alt klasörler otomatik taranır; Excel zorunlu değildir).</Text>
          )}
        </div>

        <div style={{ display: "flex", alignItems: "center", gap: 10, flexWrap: "wrap" }}>
          <span style={{ fontSize: 12.5, fontWeight: 600, minWidth: 155 }}>
            <FileExcelOutlined style={{ color: "#16a34a", marginRight: 6 }} />Excel (İsteğe Bağlı):
          </span>
          <input ref={excelInputRef} type="file" accept=".xlsx,.xls" style={{ display: "none" }} onChange={handleExcelSecildi} />
          <Button icon={<FileExcelOutlined style={{ color: "#16a34a" }} />} onClick={() => excelInputRef.current?.click()} disabled={mesgul}>
            Excel Seç
          </Button>
          {excelAdi ? (
            <>
              <Tag color="green" style={{ margin: 0 }}>{excelAdi} — {excelSatirSayisi} satır</Tag>
              <Button size="small" icon={<CloseOutlined />} onClick={handleExcelTemizle} disabled={mesgul}>
                Excel'i Kaldır
              </Button>
            </>
          ) : (
            <Text type="secondary" style={{ fontSize: 12 }}>İsteğe bağlı: Excel eklerseniz Rapor No / Adres ve şüpheli bilgileri karşılaştırılır; eklemezseniz yalnızca klasördeki PDF'ler okunur.</Text>
          )}
        </div>

        <div style={{ display: "flex", alignItems: "center", gap: 10, flexWrap: "wrap" }}>
          <Button
            type="primary"
            icon={<ThunderboltOutlined />}
            onClick={handleEslestir}
            loading={mesgul}
            style={{ background: "linear-gradient(135deg, #ea580c, #c2410c)", borderColor: "#c2410c", fontWeight: 600, height: 38 }}
          >
            {excelHaritasi ? "Klasörü Tara ve Excel ile Karşılaştır" : "Klasörü Tara ve Önizle"}
          </Button>
          <Tooltip title="Seçilen klasördeki alt klasör adlarından sıra, sınıf, adres ve (aynı ...) eklerini kaldırıp yalnızca Rapor No (ör. 214491468) bırakacak önizlemeyi hazırlar">
            <Button
              danger
              icon={<ClearOutlined />}
              onClick={handleEkBilgileriSil}
              disabled={(!yerelDirHandle && !klasorYolu.trim() && !secilenInputKlasor) || mesgul}
              loading={mesgul && sonTaramaModu === "temizle"}
              style={{ fontWeight: 600, height: 38 }}
            >
              Ek Bilgileri Sil
            </Button>
          </Tooltip>
          <Button
            type="primary"
            icon={<CheckCircleOutlined />}
            onClick={handleUygula}
            loading={uygulaniyor}
            disabled={ozet.hazir === 0 || mesgul}
            style={{ background: ozet.hazir > 0 ? "#10b981" : undefined, borderColor: ozet.hazir > 0 ? "#10b981" : undefined, fontWeight: 600, height: 38 }}
          >
            Yeniden Adlandırmayı Uygula ({ozet.hazir})
          </Button>
          {plan.some(p => p.durum === "hazir" || p.durum === "zaten") && sonTaramaModu !== "temizle" && (
            <Tooltip title="Bu taramadaki tüm raporları merkezi 2025/2026 arşiv indeksine (s3.sqlite) kaydeder; diğer klasörlerle çapraz eşleştirmede kullanılır">
              <Button
                icon={<DatabaseOutlined style={{ color: "#2563eb" }} />}
                onClick={handlePlaniArsiveKaydet}
                disabled={mesgul}
                style={{ fontWeight: 600, height: 38, borderColor: "#93c5fd" }}
              >
                Bu Klasörü Arşive Kaydet
              </Button>
            </Tooltip>
          )}
          <Checkbox
            checked={gecmisEkiYaz}
            onChange={e => handleGecmisEkiDegistir(e.target.checked)}
            style={{ marginLeft: "auto", fontSize: 12 }}
          >
            Geçmiş yıl eşleşmesini klasör adına yaz <span style={{ color: "var(--text-secondary)" }}>(geçmiş: 2025-...)</span>
          </Checkbox>
        </div>

        {mesgul && (
          <div style={{ padding: "10px 14px", background: "rgba(37, 99, 235, 0.06)", borderRadius: 8, border: "1px solid rgba(37, 99, 235, 0.2)" }}>
            <div style={{ display: "flex", justifyContent: "space-between", fontSize: 12.5, fontWeight: 600, color: "#2563eb", marginBottom: 6 }}>
              <span><SyncOutlined spin style={{ marginRight: 6 }} />{durumMetni}</span>
              <span>{ilerleme.toplam > 0 ? `%${Math.round((ilerleme.mevcut / ilerleme.toplam) * 100)}` : ""}</span>
            </div>
            <Progress
              percent={ilerleme.toplam > 0 ? Math.round((ilerleme.mevcut / ilerleme.toplam) * 100) : 0}
              status="active" showInfo={false} strokeColor={{ "0%": "#ea580c", "100%": "#2563eb" }}
            />
          </div>
        )}
      </div>

      {/* Özet */}
      {plan.length > 0 && (
        <div style={{ display: "flex", gap: 8, flexWrap: "wrap", alignItems: "center" }}>
          <Tag color={sonTaramaModu === "temizle" ? "red" : sonTaramaExcelVar ? "green" : "geekblue"} style={{ fontSize: 12 }}>
            Mod: <b>{sonTaramaModu === "temizle" ? "Ek Bilgileri Sil (Sadece Rapor No)" : sonTaramaExcelVar ? "Klasör + Excel Karşılaştırma" : "Yalnızca Klasör"}</b>
          </Tag>
          <Tag color="blue" style={{ fontSize: 12 }}>Taranan PDF: <b>{taranan.pdfSayisi}</b></Tag>
          <Tag color="green" style={{ fontSize: 12 }}>Hazır: <b>{ozet.hazir}</b></Tag>
          {sonTaramaModu !== "temizle" && (
            <>
              <Tag color="lime" style={{ fontSize: 12 }}>📞 Telefon Var: <b>{ozet.telefonVar}</b></Tag>
              <Tag color="default" style={{ fontSize: 12 }}>📵 Telefon Yok: <b>{ozet.telefonYok}</b></Tag>
            </>
          )}
          {ortakGruplar.length > 0 && (
            <Tag color="volcano" style={{ fontSize: 12 }}>🔗 Ortak Bilgili Grup: <b>{ortakGruplar.length}</b></Tag>
          )}
          {gecmisEslesenSatirlar.length > 0 && (
            <Tag color="red" style={{ fontSize: 12 }}>🕰️ Geçmiş Arşiv Eşleşmesi: <b>{gecmisEslesenSatirlar.length}</b></Tag>
          )}
          {ozet.zaten > 0 && <Tag color="cyan" style={{ fontSize: 12 }}>Zaten Doğru: <b>{ozet.zaten}</b></Tag>}
          {ozet.excelde_yok > 0 && <Tag color="orange" style={{ fontSize: 12 }}>Excel'de Yok (Sıralandı): <b>{ozet.excelde_yok}</b></Tag>}
          {ozet.adres_yok > 0 && <Tag color="orange" style={{ fontSize: 12 }}>Adres Boş (Sıralandı): <b>{ozet.adres_yok}</b></Tag>}
          {ozet.excelFarkli > 0 && <Tag color="purple" style={{ fontSize: 12 }}>Excel Farkı: <b>{ozet.excelFarkli}</b></Tag>}
          {excelKlasordeYoklar.length > 0 && <Tag color="warning" style={{ fontSize: 12 }}>Excel'de Var / Klasörde Yok: <b>{excelKlasordeYoklar.length}</b></Tag>}
          {ozet.rapor_yok > 0 && <Tag color="red" style={{ fontSize: 12 }}>Rapor No Bulunamadı: <b>{ozet.rapor_yok}</b></Tag>}
          {ozet.cakisma > 0 && <Tag color="red" style={{ fontSize: 12 }}>Çakışma: <b>{ozet.cakisma}</b></Tag>}
          {ozet.kokte > 0 && <Tag style={{ fontSize: 12 }}>Ana Klasördeki PDF: <b>{ozet.kokte}</b></Tag>}
        </div>
      )}

      {/* Ortak şüpheli bilgisi uyarısı (6 alan) */}
      {ortakGruplar.length > 0 && (
        <Alert
          type="warning"
          showIcon
          message={
            <span style={{ fontWeight: 700 }}>
              Ortak şüpheli bilgisine sahip {ortakGruplar.length} grup ({ortakGruplar.reduce((t, g) => t + g.raporNolar.length, 0)} rapor) tespit edildi — ortak sıra numarası verildi.
            </span>
          }
          description={
            <div style={{ fontSize: 12, display: "flex", flexDirection: "column", gap: 6, marginTop: 4 }}>
              {ortakGruplar.map(g => (
                <div key={g.sira} style={{ display: "flex", alignItems: "center", gap: 6, flexWrap: "wrap" }}>
                  <Tag color="volcano" style={{ margin: 0, fontWeight: 700 }}>Sıra #{g.sira}</Tag>
                  {ESLESME_ALANLARI.map(alan => {
                    const vals = g.ortakAlanlar?.[alan.key];
                    if (!vals || vals.length === 0) return null;
                    return (
                      <Tag key={alan.key} color={alan.renk} style={{ margin: 0, fontWeight: 600 }}>
                        {alan.ikon} {alan.etiket}: {vals.join(", ")}
                      </Tag>
                    );
                  })}
                  <span>→ Raporlar: <b>{g.raporNolar.join(", ")}</b></span>
                  {g.adresler.length > 0 && <span>({g.adresler.join(" / ")})</span>}
                  {g.farkliAdres && (
                    <Tag color="red" style={{ margin: 0, fontSize: 11, fontWeight: 600 }}>Farklı Adres</Tag>
                  )}
                </div>
              ))}
            </div>
          }
        />
      )}

      {/* Geçmiş yıl / farklı klasör arşiv eşleşme uyarısı */}
      {gecmisEslesenSatirlar.length > 0 && (
        <Alert
          type="error"
          showIcon
          message={
            <span style={{ fontWeight: 700 }}>
              🕰️ Geçmiş Arşiv Eşleşmesi: Bu klasördeki {gecmisEslesenSatirlar.length} rapor, önceki yıllardaki / farklı klasörlerdeki NCMEC kayıtlarıyla eşleşti!
            </span>
          }
          description={
            <div style={{ fontSize: 12, display: "flex", flexDirection: "column", gap: 6, marginTop: 4 }}>
              {gecmisEslesenSatirlar.slice(0, 20).map(s => (
                <div key={s.raporNo} style={{ display: "flex", alignItems: "center", gap: 6, flexWrap: "wrap" }}>
                  <Tag color="red" style={{ margin: 0, fontWeight: 700, fontFamily: "monospace" }}>#{s.raporNo}</Tag>
                  <span>→</span>
                  {(s.gecmisEslesmeler || []).map(g => (
                    <Tooltip
                      key={g.raporNo}
                      title={`Klasör: ${g.klasorYolu || g.kaynakEtiket}${g.ebysNo ? ` | EBYS: ${g.ebysNo}` : ""}${g.akibet ? ` | Akıbet: ${g.akibet}` : ""}`}
                    >
                      <Tag color="volcano" style={{ margin: 0, fontWeight: 600 }}>
                        {g.yil ? `${g.yil} / ` : ""}{g.raporNo} ({g.alanlar.map(a => a.etiket).join(", ")})
                        {g.akibet ? ` — ${g.akibet}` : ""}
                      </Tag>
                    </Tooltip>
                  ))}
                </div>
              ))}
              {gecmisEslesenSatirlar.length > 20 && (
                <Text type="secondary" style={{ fontSize: 11.5 }}>+{gecmisEslesenSatirlar.length - 20} eşleşme daha (tümünü "Yıllar Arası Arşiv & Çapraz Eşleşme" sekmesinde görebilirsiniz).</Text>
              )}
            </div>
          }
        />
      )}

      {/* Excel'de olup klasörde bulunmayan raporlar */}
      {sonTaramaExcelVar && excelKlasordeYoklar.length > 0 && (
        <Alert
          type="info"
          showIcon
          message={
            <span style={{ fontWeight: 700 }}>
              Excel karşılaştırması: {excelKlasordeYoklar.length} rapor Excel'de mevcut ancak seçilen klasörde PDF dosyası bulunamadı.
            </span>
          }
          description={
            <div style={{ fontSize: 12, marginTop: 4, display: "flex", flexWrap: "wrap", gap: 6 }}>
              {excelKlasordeYoklar.slice(0, 40).map(item => (
                <Tag key={item.raporNo} style={{ margin: 0, fontFamily: "monospace" }}>
                  {item.raporNo}{item.adres ? ` (${item.adres})` : ""}
                </Tag>
              ))}
              {excelKlasordeYoklar.length > 40 && (
                <Text type="secondary" style={{ fontSize: 12 }}>+{excelKlasordeYoklar.length - 40} rapor daha...</Text>
              )}
            </div>
          }
        />
      )}

      {sonuc && (
        <Alert
          type={sonuc.hatali > 0 ? "warning" : "success"}
          showIcon
          message={`${sonuc.basarili} klasör yeniden adlandırıldı${sonuc.degismeyen ? `, ${sonuc.degismeyen} klasör zaten doğruydu` : ""}${sonuc.hatali ? `, ${sonuc.hatali} klasörde hata oluştu` : ""}.`}
          description={sonuc.hatali > 0 ? (
            <div style={{ fontSize: 12 }}>
              {sonuc.sonuclar.filter(s => s.durum === "hata").map((s, i) => <div key={i}>• {s.eskiRel}: {s.hata}</div>)}
            </div>
          ) : undefined}
        />
      )}

      {/* Önizleme tablosu */}
      <div style={{ background: "var(--bg-surface)", border: "1px solid var(--border-color)", borderRadius: 10, overflow: "hidden" }}>
        <div style={{ width: "100%", overflowX: "auto" }}>
          <table style={{ width: "100%", minWidth: 1080, borderCollapse: "collapse", fontSize: 12, textAlign: "left" }}>
            <thead>
              <tr style={{ background: "var(--bg-elevated)", borderBottom: "2px solid var(--border-color)", fontSize: 11.5 }}>
                <th style={{ padding: "9px 8px", width: 48, textAlign: "center" }}>Sıra</th>
                <th style={{ padding: "9px 8px" }}>Mevcut Klasör</th>
                <th style={{ padding: "9px 8px" }}>PDF Dosyası</th>
                <th style={{ padding: "9px 8px", width: 105 }}>Rapor No</th>
                <th style={{ padding: "9px 8px", width: 85 }}>Sınıf</th>
                <th style={{ padding: "9px 8px", minWidth: 190 }}>Şüpheli Bilgileri</th>
                <th style={{ padding: "9px 8px", width: 115 }}>{sonTaramaExcelVar ? "Adres (Excel)" : "Adres"}</th>
                <th style={{ padding: "9px 8px", minWidth: 220 }}>Yeni Klasör Adı</th>
                <th style={{ padding: "9px 8px", width: 195 }}>Durum & Eşleşmeler</th>
              </tr>
            </thead>
            <tbody>
              {plan.length === 0 ? (
                <tr>
                  <td colSpan={9} style={{ padding: "46px 20px", textAlign: "center", color: "var(--text-secondary)" }}>
                    <div style={{ fontSize: 30, marginBottom: 8 }}>🗂️</div>
                    <div style={{ fontSize: 13.5, fontWeight: 600, color: "var(--text-primary)", marginBottom: 4 }}>Henüz tarama yapılmadı</div>
                    <div style={{ fontSize: 12 }}>Ana klasörü seçin (isterseniz karşılaştırma için Excel de ekleyin), ardından <b>"Klasörü Tara ve Önizle"</b> butonuna basın. Önizlemede hiçbir klasör değiştirilmez.</div>
                  </td>
                </tr>
              ) : plan.map((p, idx) => {
                const et = p.durum === "hata" ? { renk: "red", metin: "Hata" } : (DURUM_ETIKETLERI[p.durum] || { renk: "default", metin: p.durum });
                const degisecek = p.durum === "hazir";
                const eslesenKeySet = new Set((p.eslesenAlanlar || []).map(a => a.key));
                const satirZemin = p.ortakGrup
                  ? "rgba(245, 158, 11, 0.11)"
                  : degisecek
                    ? "rgba(16, 185, 129, 0.05)"
                    : "transparent";
                const doluAlanlar = ESLESME_ALANLARI.filter(a => p.alanGorunen?.[a.key]);
                return (
                  <tr key={idx} style={{ borderBottom: "1px solid var(--border-color)", background: satirZemin }}>
                    <td style={{ padding: "7px 8px", textAlign: "center", fontWeight: 700, color: p.ortakGrup ? "#f59e0b" : "#ea580c" }}>{p.sira || "—"}</td>
                    <td style={{ padding: "7px 8px", overflowWrap: "anywhere" }} title={p.parentRel}>📁 {p.mevcutAd}</td>
                    <td style={{ padding: "7px 8px", overflowWrap: "anywhere", color: "var(--text-secondary)", fontSize: 11.5 }}>{p.pdfAdlari}</td>
                    <td style={{ padding: "7px 8px", fontFamily: "monospace", fontWeight: 600 }}>{p.raporNo || "—"}</td>
                    <td style={{ padding: "7px 8px" }}>
                      {(p.contentRanking || []).length > 0 ? (
                        <div style={{ display: "flex", flexWrap: "wrap", gap: 3 }}>
                          {p.contentRanking.map(r => (
                            <Tag key={r} color={r.startsWith("A") ? "red" : "orange"} style={{ margin: 0, fontWeight: 700, fontSize: 11 }}>
                              {r}
                            </Tag>
                          ))}
                        </div>
                      ) : <span style={{ color: "var(--text-secondary)", opacity: 0.5 }}>—</span>}
                    </td>
                    <td style={{ padding: "7px 8px", fontSize: 11, lineHeight: 1.45, overflowWrap: "anywhere" }}>
                      {doluAlanlar.length > 0 ? (
                        <div style={{ display: "flex", flexDirection: "column", gap: 2 }}>
                          {doluAlanlar.map(a => {
                            const vurgulu = eslesenKeySet.has(a.key);
                            return (
                              <div key={a.key} style={{ fontWeight: vurgulu ? 700 : 400, color: vurgulu ? "#d97706" : "var(--text-primary)" }}>
                                <span style={{ marginRight: 4 }}>{a.ikon}</span>
                                <span>{p.alanGorunen[a.key]}</span>
                              </div>
                            );
                          })}
                        </div>
                      ) : <span style={{ color: "var(--text-secondary)", opacity: 0.5 }}>—</span>}
                    </td>
                    <td style={{ padding: "7px 8px", fontWeight: 600 }}>{p.adres || "—"}</td>
                    <td style={{ padding: "7px 8px", overflowWrap: "anywhere", fontWeight: 700, color: degisecek ? "#10b981" : "var(--text-primary)" }}>{p.yeniAd || "—"}</td>
                    <td style={{ padding: "7px 8px" }}>
                      <div style={{ display: "flex", flexWrap: "wrap", gap: 4 }}>
                        <Tooltip title={p.hataMetni}>
                          <Tag color={et.renk} style={{ margin: 0, fontWeight: 600 }}>{et.metin}</Tag>
                        </Tooltip>
                        {sonTaramaModu !== "temizle" && (p.durum === "hazir" || p.durum === "zaten") && (
                          <Tag color={p.telefonVar ? "green" : "default"} style={{ margin: 0, fontSize: 11, fontWeight: 600 }}>
                            {p.telefonVar ? "📞 Telefon Var" : "📵 Telefon Yok"}
                          </Tag>
                        )}
                        {p.excelBilgi === "excelde_yok" && (
                          <Tag color="orange" style={{ margin: 0, fontSize: 11 }}>Excel'de Yok</Tag>
                        )}
                        {p.excelBilgi === "adres_yok" && (
                          <Tag color="orange" style={{ margin: 0, fontSize: 11 }}>Adres Boş</Tag>
                        )}
                        {(p.eslesenAlanlar || []).map(a => (
                          <Tooltip key={a.key} title={`Ortak ${a.etiket}: ${(a.degerler || []).join(", ")}`}>
                            <Tag color={a.renk} style={{ margin: 0, fontSize: 11, fontWeight: 600 }}>
                              {a.ikon} {a.kisa} (#{p.sira})
                            </Tag>
                          </Tooltip>
                        ))}
                        {p.farkliAdres && (
                          <Tag color="red" style={{ margin: 0, fontSize: 11, fontWeight: 600 }}>
                            Farklı Adres
                          </Tag>
                        )}
                        {(p.gecmisEslesmeler || []).map(g => (
                          <Tooltip
                            key={g.raporNo}
                            title={`Geçmiş Eşleşme (${g.yil || "Arşiv"}): #${g.raporNo} — ${g.alanlar.map(a => `${a.etiket}: ${a.degerler.join(", ")}`).join(" | ")} | Klasör: ${g.klasorYolu || g.kaynakEtiket}${g.ebysNo ? ` | EBYS: ${g.ebysNo}` : ""}${g.akibet ? ` | Akıbet: ${g.akibet}` : ""}`}
                          >
                            <Tag color="red" style={{ margin: 0, fontSize: 11, fontWeight: 700 }}>
                              🕰️ {g.yil ? `${g.yil}-` : ""}{g.raporNo}
                            </Tag>
                          </Tooltip>
                        ))}
                        {(p.excelFarklari || []).length > 0 && (
                          <Tooltip title={(p.excelFarklari || []).join(" | ")}>
                            <Tag color="purple" style={{ margin: 0, fontSize: 11, fontWeight: 600 }}>
                              Excel Farkı ({p.excelFarklari.length})
                            </Tag>
                          </Tooltip>
                        )}
                      </div>
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      </div>

      {/* Klasör Seç penceresi */}
      <Modal
        open={klasorModalAcik}
        onCancel={() => setKlasorModalAcik(false)}
        width={640}
        zIndex={1250}
        title={<span><FolderOpenOutlined style={{ color: "#ea580c", marginRight: 8 }} />Ana Klasörü Seçin</span>}
        footer={[
          <Button key="iptal" onClick={() => setKlasorModalAcik(false)}>Vazgeç</Button>,
          <Button
            key="sec"
            type="primary"
            icon={<CheckCircleOutlined />}
            disabled={!gezinti.path || gezinti.kokMu}
            onClick={handleKlasorOnayla}
            style={{ background: "#10b981", borderColor: "#10b981", fontWeight: 600 }}
          >
            Bu Klasörü Seç
          </Button>
        ]}
      >
        <div style={{ display: "flex", flexDirection: "column", gap: 10 }}>
          <div style={{ display: "flex", gap: 8 }}>
            <Button
              icon={<ArrowUpOutlined />}
              disabled={gezinti.parent === null || gezintiYukleniyor}
              onClick={() => klasorGezintiYukle(gezinti.parent || "")}
              title="Üst klasöre çık"
            >
              Üst
            </Button>
            <Input
              value={gezintiYolMetni}
              onChange={e => setGezintiYolMetni(e.target.value)}
              onPressEnter={() => klasorGezintiYukle(gezintiYolMetni)}
              placeholder="Yol yazıp Enter'a basın (ör. \\sunucu\paylasim\ncmec)"
            />
            <Button onClick={() => klasorGezintiYukle(gezintiYolMetni)} loading={gezintiYukleniyor}>Git</Button>
          </div>

          {gezinti.hizliErisim.length > 0 && (
            <div style={{ display: "flex", gap: 6, flexWrap: "wrap", alignItems: "center" }}>
              <span style={{ fontSize: 11.5, color: "var(--text-secondary)" }}>Hızlı Erişim:</span>
              {gezinti.hizliErisim.map(h => (
                <Tag key={h.path} color="blue" style={{ cursor: "pointer", margin: 0 }} onClick={() => klasorGezintiYukle(h.path)}>
                  {h.name}
                </Tag>
              ))}
            </div>
          )}

          {gezintiHata && <Alert type="error" showIcon message={gezintiHata} />}

          <div style={{ fontSize: 12, fontWeight: 600 }}>
            {gezinti.path ? <>📂 {gezinti.path}{gezinti.pdfSayisi > 0 && <Tag color="orange" style={{ marginLeft: 8 }}>{gezinti.pdfSayisi} PDF</Tag>}</> : "💽 Sürücüler"}
          </div>

          <div style={{ maxHeight: 320, overflowY: "auto", border: "1px solid var(--border-color)", borderRadius: 6, background: "var(--bg-elevated)" }}>
            {gezintiYukleniyor ? (
              <div style={{ padding: 24, textAlign: "center", color: "var(--text-secondary)" }}><SyncOutlined spin /> Yükleniyor...</div>
            ) : gezinti.klasorler.length === 0 ? (
              <div style={{ padding: 24, textAlign: "center", color: "var(--text-secondary)", fontSize: 12 }}>Bu klasörde alt klasör yok.</div>
            ) : gezinti.klasorler.map(k => (
              <div
                key={k.path}
                onClick={() => klasorGezintiYukle(k.path)}
                style={{ padding: "8px 12px", cursor: "pointer", borderBottom: "1px solid var(--border-color)", fontSize: 13, display: "flex", alignItems: "center", gap: 8 }}
                onMouseEnter={e => { e.currentTarget.style.background = "rgba(234, 88, 12, 0.08)"; }}
                onMouseLeave={e => { e.currentTarget.style.background = "transparent"; }}
              >
                <span>{gezinti.path ? "📁" : "💽"}</span>
                <span style={{ overflowWrap: "anywhere" }}>{k.name}</span>
              </div>
            ))}
          </div>
          <Text type="secondary" style={{ fontSize: 11.5 }}>
            Bir klasöre tıklayarak içine girin; PDF'lerin bulunduğu ana klasördeyken <b>"Bu Klasörü Seç"</b> butonuna basın. Klasör listesi, uygulamanın çalıştığı bilgisayardaki (sunucudaki) dizinlerdir.
          </Text>
        </div>
      </Modal>

      {/* Son işlemler / Geri Al */}
      {(yerelGunlukler.length > 0 || gunlukler.length > 0) && (
        <div style={kartStil}>
          <div style={{ fontSize: 13, fontWeight: 700, marginBottom: 8 }}>
            <SafetyCertificateOutlined style={{ color: "#2563eb", marginRight: 6 }} />Son İşlemler (Geri Alınabilir)
          </div>
          <div style={{ display: "flex", flexDirection: "column", gap: 6 }}>
            {[...yerelGunlukler, ...gunlukler].map(g => (
              <div key={g.id} style={{ display: "flex", alignItems: "center", gap: 10, flexWrap: "wrap", fontSize: 12 }}>
                <span style={{ color: "var(--text-secondary)", minWidth: 130 }}>{new Date(g.tarih).toLocaleString("tr-TR")}</span>
                <Tag style={{ margin: 0 }}>{g.adet} klasör</Tag>
                {g.yerelMi && <Tag color="orange" style={{ margin: 0 }}>PC Klasörü</Tag>}
                <span style={{ flex: 1, minWidth: 200, overflowWrap: "anywhere" }} title={g.root}>{g.root}</span>
                {g.geriAlindi ? (
                  <Tag color="default" style={{ margin: 0 }}>Geri Alındı</Tag>
                ) : (
                  <Button size="small" icon={<UndoOutlined />} onClick={() => handleGeriAl(g)}>Geri Al</Button>
                )}
              </div>
            ))}
          </div>
        </div>
      )}
        </>
      )}
    </div>
  );
}

function ExclamationIcon() {
  return <span style={{ color: "#faad14", fontSize: 22, lineHeight: 1 }}>⚠️</span>;
}
