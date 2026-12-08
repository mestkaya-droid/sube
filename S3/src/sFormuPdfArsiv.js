import { getDocument, GlobalWorkerOptions } from "pdfjs-dist";
import pdfWorker from "pdfjs-dist/build/pdf.worker.min.mjs?url";
import { tesseractOfflineCevreAyarlar, sFormuPdfOcrAktifMi } from "./tesseractOffline.js";

GlobalWorkerOptions.workerSrc = pdfWorker;

import { SYNC_ANAHTAR_S_FORMU_PDF } from "./syncArsivAnahtarlari.js";

const DB_ADI = "tokat_s_formu_pdf_arsivi_v1";
const DB_SURUM = 1;
const KAYIT_STORE = "kayitlar";

const S_FORMU_PDF_TCK_ADAYLARI = [
  "TCK 158/1-f",
  "TCK 245",
  "5464 SKM 38",
  "5464 SKM 39",
  "TCK 228/3",
  "7258 5/a",
  "7258 5/b",
  "7258 5/c",
  "7258 5/ç",
  "TCK 105/2-d",
  "TCK 226/1",
  "TCK 226/3",
  "TCK 226/5",
  "TCK 282",
  "TCK 142/2-e",
  "TCK 124",
  "TCK 239",
  "TCK 243",
  "TCK 244",
  "TCK 245/A",
  "5070 SKM 16",
  "5070 SKM 17",
  "TCK 220"
];

function metin(deger) {
  return String(deger ?? "").trim();
}

function pdfIslemVerisi(dosyaDizisi) {
  const kaynak = dosyaDizisi instanceof Uint8Array ? dosyaDizisi : new Uint8Array(dosyaDizisi);
  return new Uint8Array(kaynak);
}

function pdfMetniBirlestir(metinHam) {
  return String(metinHam ?? "")
    .replace(/\r/g, "\n")
    .replace(/[|¦]/g, "I")
    .replace(/[–—]/g, "-")
    .replace(/[ \t]+/g, " ")
    .replace(/\n{3,}/g, "\n\n")
    .trim();
}

function pdfOcrMetniNormalize(metinHam) {
  return String(metinHam ?? "")
    .replace(/\r/g, "\n")
    .replace(/[|¦]/g, "I")
    .replace(/[–—]/g, "-")
    .replace(/[ \t]+/g, " ")
    .trim();
}

function formAlanBirlestir(temel, ek) {
  if (!ek) return temel;
  const sonuc = { ...temel };
  for (const [anahtar, deger] of Object.entries(ek)) {
    if (deger == null) continue;
    if (anahtar === "sucMaddeleri") {
      const mevcut = Array.isArray(sonuc.sucMaddeleri) ? sonuc.sucMaddeleri : [];
      const gelen = Array.isArray(deger) ? deger : [];
      const birlesik = [...new Set([...mevcut, ...gelen].map((x) => metin(x)).filter(Boolean))];
      if (birlesik.length) sonuc.sucMaddeleri = birlesik;
      continue;
    }
    if (anahtar === "operasyonYapanBuroKisaltmalari") {
      const mevcut = Array.isArray(sonuc.operasyonYapanBuroKisaltmalari)
        ? sonuc.operasyonYapanBuroKisaltmalari
        : [];
      const gelen = Array.isArray(deger) ? deger : [];
      const birlesik = [...new Set([...mevcut, ...gelen].map((x) => metin(x).toUpperCase()).filter(Boolean))];
      if (birlesik.length) sonuc.operasyonYapanBuroKisaltmalari = birlesik;
      continue;
    }
    if (anahtar === "cmkTedbirleri" && typeof deger === "object") {
      sonuc.cmkTedbirleri = { ...(sonuc.cmkTedbirleri || {}), ...deger };
      continue;
    }
    const mevcutMetin = metin(sonuc[anahtar]);
    const gelenMetin = metin(deger);
    if (!mevcutMetin && gelenMetin) sonuc[anahtar] = deger;
  }
  return sonuc;
}

function etiketSonrasiDeger(metinHam, etiketler) {
  const birlestir = etiketler
    .map((e) => e.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"))
    .join("|");
  const satirRe = new RegExp(`(?:${birlestir})\\s*[:\\-–—]?\\s*([^\\n\\r]{1,160})`, "iu");
  const satirEslesme = String(metinHam ?? "").match(satirRe);
  if (satirEslesme) return metin(satirEslesme[1].replace(/\s{2,}/g, " "));

  const yakinRe = new RegExp(
    `(?:${birlestir})[\\s\\S]{0,140}?(\\d{1,2}[./]\\d{1,2}[./]\\d{4}|\\d{4}\\s*/\\s*\\d{2,6}|S[Iİ][B8]ER[\\s\\-–—.]*\\d{2,4}[\\s\\-–—.]*\\d{1,3}[\\s\\-–—.]*\\d{1,3}|[A-ZÇĞİÖŞÜ0-9][A-ZÇĞİÖŞÜ0-9\\s./\\-–—]{1,80})`,
    "iu"
  );
  const yakinEslesme = String(metinHam ?? "").match(yakinRe);
  return yakinEslesme ? metin(yakinEslesme[1].replace(/\s{2,}/g, " ")) : "";
}

function tarihYakala(metinHam) {
  const s = String(metinHam ?? "");
  const dmy = s.match(/\b(\d{1,2})[./](\d{1,2})[./](\d{4})\b/);
  if (!dmy) return "";
  return `${dmy[1].padStart(2, "0")}/${dmy[2].padStart(2, "0")}/${dmy[3]}`;
}

function sayiAlaniYakala(metinHam, etiketler) {
  const ham = etiketSonrasiDeger(metinHam, etiketler);
  if (!ham) return "";
  const m = ham.match(/\d+/);
  return m ? m[0] : ham === "-" ? "-" : "";
}

function pdfKutucukIsaretli(metinHam, etiket) {
  const esc = etiket.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  const re1 = new RegExp(`${esc}[^\\n\\r]{0,48}(?:☒|✓|✔|☑|\\[\\s*[xX]\\s*\\])`, "iu");
  const re2 = new RegExp(`(?:☒|✓|✔|☑|\\[\\s*[xX]\\s*\\])[^\\n\\r]{0,48}${esc}`, "iu");
  const re3 = new RegExp(`${esc}[^\\n\\r]{0,12}[xX]`, "iu");
  return re1.test(metinHam) || re2.test(metinHam) || re3.test(metinHam);
}

function pdfTckMaddeleriniBul(metinHam) {
  const bulunan = [];
  for (const kod of S_FORMU_PDF_TCK_ADAYLARI) {
    const esc = kod.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    if (pdfKutucukIsaretli(metinHam, esc)) {
      bulunan.push(kod);
      continue;
    }
    const re = new RegExp(`${esc}(?:\\s*(?:☒|✓|✔|\\[xX\\]))?`, "iu");
    if (re.test(metinHam) && !bulunan.includes(kod)) bulunan.push(kod);
  }
  return bulunan;
}

function pdfBuroKisaltmalariBul(metinHam) {
  const metinBirlesik = String(metinHam ?? "");
  const found = metinBirlesik.match(/\bS[1-5]\b/gi);
  if (!found?.length) return [];
  return [...new Set(found.map((x) => String(x).toUpperCase()))];
}

function pdfOperasyonKoduYakala(metinHam) {
  const s = pdfOcrMetniNormalize(metinHam).toLocaleUpperCase("tr-TR");
  const m = s.match(
    /S[Iİ1L][B8][E3]R\s*[-–—./]*\s*(\d{2,4})\s*[-–—./]\s*(\d{1,3})\s*[-–—./]\s*(\d{1,3})/
  );
  if (!m) return "";
  return `SİBER-${m[1]}-${m[2]}-${m[3]}`;
}

function pdfDosyaNumaralariYakala(metinHam) {
  const s = pdfOcrMetniNormalize(metinHam);
  const eslesmeler = [...s.matchAll(/(20\d{2})\s*[/\-–—]\s*(\d{2,6})/g)];
  const sonuc = [];
  const gorulen = new Set();
  for (const m of eslesmeler) {
    const tam = `${m[1]}/${m[2]}`;
    if (gorulen.has(tam)) continue;
    gorulen.add(tam);
    sonuc.push({ tam, index: m.index ?? 0 });
  }
  return sonuc;
}

function pdfTarihBaglamdanYakala(metinHam, baglamDesenleri) {
  const s = String(metinHam ?? "");
  const eslesmeler = [...s.matchAll(/\b(\d{1,2})[./](\d{1,2})[./](\d{4})\b/g)];
  for (const m of eslesmeler) {
    const bolge = s
      .slice(Math.max(0, m.index - 90), Math.min(s.length, m.index + 20))
      .toLocaleLowerCase("tr-TR");
    if (baglamDesenleri.some((desen) => desen.test(bolge))) {
      return `${m[1].padStart(2, "0")}/${m[2].padStart(2, "0")}/${m[3]}`;
    }
  }
  return "";
}

function sFormuPdfHeuristikFormUret(metinHam) {
  const ham = String(metinHam ?? "");
  const metinBirlesik = pdfMetniBirlestir(ham);
  const ocrMetin = pdfOcrMetniNormalize(ham);
  if (!metinBirlesik && !ocrMetin) return null;

  const operasyonSekli = /PLANLI/i.test(`${metinBirlesik} ${ocrMetin}`)
    ? "Planlı"
    : /AN[Iİ]\s*GEL[İI][ŞS]EN/i.test(`${metinBirlesik} ${ocrMetin}`)
      ? "Ani Gelişen"
      : "";

  const numaralar = pdfDosyaNumaralariYakala(ocrMetin || metinBirlesik);
  let savcilikHazirlikNo = "";
  let olayNumarasi = "";
  const kaynak = ocrMetin || metinBirlesik;
  for (const n of numaralar) {
    const bolge = kaynak
      .slice(Math.max(0, n.index - 120), Math.min(kaynak.length, n.index + 80))
      .toLocaleLowerCase("tr-TR");
    if (!olayNumarasi && /olay/.test(bolge)) olayNumarasi = n.tam;
    if (!savcilikHazirlikNo && /savc|haz[ıi]rl[ıi]k|soru[şs]turma/.test(bolge)) {
      savcilikHazirlikNo = n.tam;
    }
  }
  if (!savcilikHazirlikNo && numaralar[0]) savcilikHazirlikNo = numaralar[0].tam;
  if (!olayNumarasi) {
    olayNumarasi = numaralar.find((n) => n.tam !== savcilikHazirlikNo)?.tam || "";
  }

  const tarihler = [...kaynak.matchAll(/(\d{1,2})[./](\d{1,2})[./](\d{4})/g)].map((m) => ({
    tam: `${m[1].padStart(2, "0")}/${m[2].padStart(2, "0")}/${m[3]}`,
    index: m.index ?? 0
  }));
  let duzenlemeTarihi = pdfTarihBaglamdanYakala(kaynak, [/d[üu]zenlenme/, /formun/]);
  let operasyonTarihi = pdfTarihBaglamdanYakala(kaynak, [/operasyon\s*tarih/]);
  if (!duzenlemeTarihi && tarihler[0]) duzenlemeTarihi = tarihler[0].tam;
  if (!operasyonTarihi && tarihler[1]) operasyonTarihi = tarihler[1].tam;
  if (!operasyonTarihi && tarihler[0] && tarihler[0].tam !== duzenlemeTarihi) {
    operasyonTarihi = tarihler[0].tam;
  }

  return {
    ilBirimi: /\bTOKAT\b/i.test(kaynak) ? "TOKAT" : "",
    duzenlemeTarihi,
    operasyonSekli,
    operasyonYapanBuroAmirligi: "",
    operasyonYapanBuroKisaltmalari: pdfBuroKisaltmalariBul(kaynak),
    savcilikHazirlikNo,
    operasyonAdiKodu: pdfOperasyonKoduYakala(kaynak),
    olayNumarasi,
    operasyonTarihi,
    sucMaddeleri: pdfTckMaddeleriniBul(kaynak),
    supheliSayisi: sayiAlaniYakala(kaynak, ["ŞÜPHELİ SAYISI", "ŞÜPHELI SAYISI", "ŞÜPHELİ"]),
    yakalanan: sayiAlaniYakala(kaynak, ["YAKALANAN"]),
    firar: sayiAlaniYakala(kaynak, ["FİRAR", "FIRAR"]),
    tutuklu: sayiAlaniYakala(kaynak, ["TUTUKLU"]),
    adliKontrol: sayiAlaniYakala(kaynak, ["ADLİ KONTROL", "ADLI KONTROL"]),
    serbest: sayiAlaniYakala(kaynak, ["SERBEST"]),
    halenGozalti: sayiAlaniYakala(kaynak, ["HALEN GÖZALTI", "HALEN GOZALTI"]),
    cmkTedbirleri: {
      "CMK 135": {
        uygulandi: pdfKutucukIsaretli(kaynak, "CMK 135"),
        supheliSayisi: sayiAlaniYakala(kaynak, ["CMK 135", "CMK135"]),
        kararTarihi: "",
        sonlandirmaTarihi: ""
      }
    }
  };
}

async function sFormuPdfKonumluMetindenFormUret(dosyaDizisi) {
  const pdf = await getDocument({ data: pdfIslemVerisi(dosyaDizisi) }).promise;
  const satirlar = [];
  for (let sayfaNo = 1; sayfaNo <= pdf.numPages; sayfaNo += 1) {
    const sayfa = await pdf.getPage(sayfaNo);
    const icerik = await sayfa.getTextContent();
    const gruplar = new Map();
    for (const oge of icerik.items) {
      if (!("str" in oge) || !metin(oge.str)) continue;
      const [, , , , x, y] = oge.transform;
      const anahtar = `${sayfaNo}:${Math.round(y / 3)}`;
      if (!gruplar.has(anahtar)) gruplar.set(anahtar, []);
      gruplar.get(anahtar).push({ x, str: oge.str });
    }
    for (const parcalar of gruplar.values()) {
      parcalar.sort((a, b) => a.x - b.x);
      const xs = parcalar.map((p) => p.x);
      const orta = (Math.min(...xs) + Math.max(...xs)) / 2;
      const sol = parcalar
        .filter((p) => p.x <= orta)
        .map((p) => p.str)
        .join(" ");
      const sag = parcalar
        .filter((p) => p.x > orta)
        .map((p) => p.str)
        .join(" ");
      satirlar.push({ sol: metin(sol), sag: metin(sag) });
    }
  }

  const alanlar = {};
  const etiketEsle = [
    { anahtar: "ilBirimi", desenler: [/^İl Birimi$/iu, /^Il Birimi$/iu] },
    { anahtar: "duzenlemeTarihi", desenler: [/Düzenlenme Tarihi/iu, /Duzenlenme Tarihi/iu] },
    { anahtar: "savcilikHazirlikNo", desenler: [/Savcılık Hazırlık/iu, /Savcilik Hazirlik/iu] },
    { anahtar: "operasyonAdiKodu", desenler: [/Operasyon Adı.?Kodu/iu, /Operasyon Adi.?Kodu/iu] },
    { anahtar: "olayNumarasi", desenler: [/Olay Numarası/iu, /Olay Numarasi/iu] },
    { anahtar: "operasyonTarihi", desenler: [/Operasyon Tarihi/iu] }
  ];

  for (const satir of satirlar) {
    for (const esleme of etiketEsle) {
      if (alanlar[esleme.anahtar]) continue;
      if (!esleme.desenler.some((desen) => desen.test(satir.sol))) continue;
      const deger = satir.sag || satir.sol.replace(esleme.desenler[0], "").trim();
      if (!deger) continue;
      if (esleme.anahtar.includes("Tarihi")) {
        alanlar[esleme.anahtar] = tarihYakala(deger);
      } else if (esleme.anahtar === "operasyonAdiKodu") {
        alanlar[esleme.anahtar] = pdfOperasyonKoduYakala(deger) || deger;
      } else {
        alanlar[esleme.anahtar] = deger;
      }
    }
  }

  if (!Object.values(alanlar).some((v) => metin(v))) return null;
  return {
    ...alanlar,
    operasyonYapanBuroKisaltmalari: pdfBuroKisaltmalariBul(satirlar.map((s) => `${s.sol} ${s.sag}`).join(" ")),
    sucMaddeleri: pdfTckMaddeleriniBul(satirlar.map((s) => `${s.sol} ${s.sag}`).join(" "))
  };
}

export function sFormuPdfFormuYeterliMi(form) {
  return Boolean(metin(form?.savcilikHazirlikNo) || metin(form?.operasyonAdiKodu) || metin(form?.olayNumarasi));
}

export function sFormuPdfMetindenFormUret(metinHam) {
  const metinBirlesik = pdfMetniBirlestir(metinHam);
  if (!metinBirlesik) return null;

  const operasyonSekli = pdfKutucukIsaretli(metinBirlesik, "ANİ GELİŞEN")
    ? "Ani Gelişen"
    : pdfKutucukIsaretli(metinBirlesik, "PLANLI")
      ? "Planlı"
      : "";

  const buroKisaltmalari = pdfBuroKisaltmalariBul(metinBirlesik);
  const sucMaddeleri = pdfTckMaddeleriniBul(metinBirlesik);

  const cmk135Sayi = sayiAlaniYakala(metinBirlesik, ["CMK 135", "CMK135"]);
  const cmk135Uygulandi = pdfKutucukIsaretli(metinBirlesik, "CMK 135") || Boolean(cmk135Sayi);

  const anaForm = {
    ilBirimi: etiketSonrasiDeger(metinBirlesik, ["İl Birimi", "Il Birimi"]),
    duzenlemeTarihi: tarihYakala(
      etiketSonrasiDeger(metinBirlesik, ["Formun Düzenlenme Tarihi", "Düzenlenme Tarihi"])
    ),
    operasyonSekli,
    operasyonYapanBuroAmirligi: etiketSonrasiDeger(metinBirlesik, [
      "Operasyon Yapan Büro Amirliği",
      "Operasyon Yapan Buro Amirligi"
    ]),
    operasyonYapanBuroKisaltmalari: buroKisaltmalari,
    savcilikHazirlikNo: etiketSonrasiDeger(metinBirlesik, [
      "Savcılık Hazırlık Numarası",
      "Savcilik Hazirlik Numarasi",
      "Savcılık Hazırlık No"
    ]),
    operasyonAdiKodu: etiketSonrasiDeger(metinBirlesik, [
      "Operasyon Adı-Kodu",
      "Operasyon Adı Kodu",
      "Operasyon Adi-Kodu",
      "Operasyon Adi Kodu"
    ]),
    olayNumarasi: etiketSonrasiDeger(metinBirlesik, ["Olay Numarası", "Olay Numarasi"]),
    operasyonTarihi: tarihYakala(etiketSonrasiDeger(metinBirlesik, ["Operasyon Tarihi"])),
    sucMaddeleri,
    supheliSayisi: sayiAlaniYakala(metinBirlesik, ["ŞÜPHELİ SAYISI", "ŞÜPHELI SAYISI"]),
    yakalanan: sayiAlaniYakala(metinBirlesik, ["YAKALANAN"]),
    firar: sayiAlaniYakala(metinBirlesik, ["FİRAR", "FIRAR"]),
    tutuklu: sayiAlaniYakala(metinBirlesik, ["TUTUKLU"]),
    adliKontrol: sayiAlaniYakala(metinBirlesik, ["ADLİ KONTROL", "ADLI KONTROL"]),
    serbest: sayiAlaniYakala(metinBirlesik, ["SERBEST"]),
    halenGozalti: sayiAlaniYakala(metinBirlesik, ["HALEN GÖZALTI", "HALEN GOZALTI"]),
    cmkTedbirleri: {
      "CMK 135": {
        uygulandi: cmk135Uygulandi,
        supheliSayisi: cmk135Sayi,
        kararTarihi: "",
        sonlandirmaTarihi: ""
      }
    }
  };

  return formAlanBirlestir(anaForm, sFormuPdfHeuristikFormUret(metinHam));
}

export async function sFormuPdfDosyasindanFormCikar(dosyaDizisi, ilerlemeCb) {
  const metinParcalari = [];
  const pdfMetni = await sFormuPdfMetniniCikar(dosyaDizisi);
  if (metin(pdfMetni)) metinParcalari.push(pdfMetni);

  const konumlu = await sFormuPdfKonumluMetindenFormUret(dosyaDizisi);
  let ocrMetni = "";
  if (sFormuPdfOcrAktifMi()) {
    ocrMetni = await sFormuPdfOcrMetniniCikar(dosyaDizisi, ilerlemeCb);
  }
  if (metin(ocrMetni)) metinParcalari.push(ocrMetni);

  let form = null;
  for (const parca of metinParcalari) {
    form = formAlanBirlestir(form, sFormuPdfMetindenFormUret(parca));
  }
  const birlesikMetin = metinParcalari.join("\n\n");
  if (metin(birlesikMetin)) {
    form = formAlanBirlestir(form, sFormuPdfMetindenFormUret(birlesikMetin));
  }
  form = formAlanBirlestir(form, konumlu);
  return form;
}

function ocrIcinCanvasHazirla(canvas, ctx) {
  const imageData = ctx.getImageData(0, 0, canvas.width, canvas.height);
  const data = imageData.data;
  for (let i = 0; i < data.length; i += 4) {
    const avg = (data[i] + data[i + 1] + data[i + 2]) / 3;
    const temiz = avg > 175 ? 255 : avg < 110 ? 0 : avg > 140 ? 255 : 0;
    data[i] = temiz;
    data[i + 1] = temiz;
    data[i + 2] = temiz;
  }
  ctx.putImageData(imageData, 0, 0);
}

export async function sFormuPdfMetniniCikar(dosyaDizisi) {
  const pdf = await getDocument({ data: pdfIslemVerisi(dosyaDizisi) }).promise;
  const parcalar = [];
  for (let sayfaNo = 1; sayfaNo <= pdf.numPages; sayfaNo += 1) {
    const sayfa = await pdf.getPage(sayfaNo);
    const icerik = await sayfa.getTextContent();
    const satir = icerik.items
      .map((o) => ("str" in o ? o.str : ""))
      .join(" ");
    parcalar.push(satir);
  }
  return parcalar.join("\n");
}

export async function sFormuPdfOcrMetniniCikar(dosyaDizisi, ilerlemeCb) {
  if (!sFormuPdfOcrAktifMi()) return "";
  const { createWorker } = await import("tesseract.js");
  const pdf = await getDocument({ data: pdfIslemVerisi(dosyaDizisi) }).promise;
  const worker = await createWorker(
    "tur",
    1,
    tesseractOfflineCevreAyarlar({
      logger: (m) => {
        if (m.status === "recognizing text" && typeof ilerlemeCb === "function") {
          ilerlemeCb({ asama: "ocr", yuzde: Math.round((m.progress || 0) * 100) });
        }
      }
    })
  );
  await worker.setParameters({
    tessedit_pageseg_mode: "3",
    preserve_interword_spaces: "1"
  });
  const parcalar = [];
  try {
    for (let sayfaNo = 1; sayfaNo <= pdf.numPages; sayfaNo += 1) {
      if (typeof ilerlemeCb === "function") {
        ilerlemeCb({ asama: "sayfa", sayfaNo, toplamSayfa: pdf.numPages });
      }
      const sayfa = await pdf.getPage(sayfaNo);
      const viewport = sayfa.getViewport({ scale: 4 });
      const canvas = document.createElement("canvas");
      const ctx = canvas.getContext("2d", { willReadFrequently: true });
      if (!ctx) throw new Error("PDF sayfası görüntüye dönüştürülemedi.");
      canvas.width = Math.ceil(viewport.width);
      canvas.height = Math.ceil(viewport.height);
      await sayfa.render({ canvasContext: ctx, canvas, viewport }).promise;
      ocrIcinCanvasHazirla(canvas, ctx);
      const { data } = await worker.recognize(canvas);
      parcalar.push(String(data?.text ?? ""));
    }
  } finally {
    await worker.terminate();
  }
  return parcalar.join("\n\n");
}

function dbAc() {
  return new Promise((resolve, reject) => {
    const istek = indexedDB.open(DB_ADI, DB_SURUM);
    istek.onerror = () => reject(istek.error || new Error("PDF arşivi açılamadı."));
    istek.onupgradeneeded = () => {
      const db = istek.result;
      if (!db.objectStoreNames.contains(KAYIT_STORE)) {
        db.createObjectStore(KAYIT_STORE, { keyPath: "id" });
      }
    };
    istek.onsuccess = () => resolve(istek.result);
  });
}

function dbIslem(db, mod, storeAdi, islem) {
  return new Promise((resolve, reject) => {
    const tx = db.transaction(storeAdi, mod);
    const store = tx.objectStore(storeAdi);
    const sonuc = islem(store);
    tx.oncomplete = () => resolve(sonuc);
    tx.onerror = () => reject(tx.error || new Error("PDF arşivi işlemi başarısız."));
  });
}

function kayitDosyaDizisiniSerilestir(kayit) {
  if (!kayit?.dosyaDizisi) return { ...kayit, dosyaDizisi: null };
  const dizi =
    kayit.dosyaDizisi instanceof Uint8Array
      ? kayit.dosyaDizisi
      : new Uint8Array(kayit.dosyaDizisi);
  return { ...kayit, dosyaDizisi: Array.from(dizi) };
}

function kayitDosyaDizisiniGeriYukle(kayit) {
  if (!kayit) return kayit;
  return {
    ...kayit,
    dosyaDizisi: kayit.dosyaDizisi ? new Uint8Array(kayit.dosyaDizisi) : undefined
  };
}

/** Tüm PDF arşivini ağ senkronu için JSON metne çevirir */
export async function sFormuPdfArsivSenkronDegeriOlustur() {
  const kayitlar = await tumSFormuPdfArsivKayitlari();
  return JSON.stringify({
    version: Date.now(),
    kayitlar: kayitlar.map(kayitDosyaDizisiniSerilestir)
  });
}

/** Sunucudan gelen JSON ile yerel IndexedDB arşivini günceller */
export async function sFormuPdfArsivSenkronDegerindenYukle(ham) {
  const db = await dbAc();
  try {
    await dbIslem(db, "readwrite", KAYIT_STORE, (store) => store.clear());
    if (!ham) return [];
    let parsed;
    try {
      parsed = JSON.parse(ham);
    } catch {
      return [];
    }
    const liste = Array.isArray(parsed.kayitlar) ? parsed.kayitlar : [];
    for (const hamKayit of liste) {
      const kayit = kayitDosyaDizisiniGeriYukle(hamKayit);
      if (kayit?.id) {
        await dbIslem(db, "readwrite", KAYIT_STORE, (store) => store.put(kayit));
      }
    }
    return await tumSFormuPdfArsivKayitlari();
  } finally {
    db.close();
  }
}

async function sFormuPdfArsivSenkronYayinla() {
  try {
    const deger = await sFormuPdfArsivSenkronDegeriOlustur();
    localStorage.setItem(SYNC_ANAHTAR_S_FORMU_PDF, deger);
  } catch (err) {
    console.warn("[Sync] S formu PDF arşivi paylaşılamadı:", err.message);
  }
}

export async function tumSFormuPdfArsivKayitlari() {
  const db = await dbAc();
  try {
    return await dbIslem(db, "readonly", KAYIT_STORE, (store) => {
      const istek = store.getAll();
      return new Promise((resolve, reject) => {
        istek.onsuccess = () => {
          const liste = Array.isArray(istek.result) ? istek.result : [];
          liste.sort(
            (a, b) =>
              new Date(b.yuklemeTarihi || 0).getTime() - new Date(a.yuklemeTarihi || 0).getTime()
          );
          resolve(liste);
        };
        istek.onerror = () => reject(istek.error);
      });
    });
  } finally {
    db.close();
  }
}

export async function sFormuPdfArsiveEkle({
  dosyaAdi,
  dosyaDizisi,
  cikarilanForm,
  istatistikSatir,
  belgeTuru = "pdf",
  mimeType = ""
}) {
  const db = await dbAc();
  const varsayilanAd = belgeTuru === "gorsel" ? "s-formu-gorsel.png" : "s-formu.pdf";
  const kayit = {
    id: `sform-belge-${Date.now()}-${Math.random().toString(36).slice(2, 8)}`,
    belgeTuru,
    mimeType: metin(mimeType) || (belgeTuru === "gorsel" ? "image/png" : "application/pdf"),
    dosyaAdi: metin(dosyaAdi) || varsayilanAd,
    yuklemeTarihi: new Date().toISOString(),
    dosyaDizisi,
    cikarilanForm: cikarilanForm || null,
    istatistikSatir: istatistikSatir || null
  };
  try {
    await dbIslem(db, "readwrite", KAYIT_STORE, (store) => store.put(kayit));
    await sFormuPdfArsivSenkronYayinla();
    return kayit;
  } finally {
    db.close();
  }
}

export async function sFormuPdfArsivKaydiniGuncelle(kayit) {
  if (!kayit?.id) throw new Error("Arşiv kaydı güncellenemedi.");
  const db = await dbAc();
  try {
    await dbIslem(db, "readwrite", KAYIT_STORE, (store) => store.put(kayit));
    await sFormuPdfArsivSenkronYayinla();
    return kayit;
  } finally {
    db.close();
  }
}

export async function sFormuPdfArsivdenSil(id) {
  const db = await dbAc();
  try {
    await dbIslem(db, "readwrite", KAYIT_STORE, (store) => store.delete(id));
    await sFormuPdfArsivSenkronYayinla();
  } finally {
    db.close();
  }
}

export function sFormuPdfArsivBlobuOlustur(kayit) {
  if (!kayit?.dosyaDizisi) return null;
  const tur =
    kayit.mimeType ||
    (kayit.belgeTuru === "gorsel" ? "image/png" : "application/pdf");
  return new Blob([kayit.dosyaDizisi], { type: tur });
}

export async function sFormuGorselMetniniCikar(dosyaBlobu, ilerlemeCb) {
  if (!sFormuPdfOcrAktifMi()) return "";
  const { createWorker } = await import("tesseract.js");
  const worker = await createWorker("tur", 1, tesseractOfflineCevreAyarlar({
    logger: (m) => {
      if (m.status === "recognizing text" && typeof ilerlemeCb === "function") {
        ilerlemeCb(Math.round((m.progress || 0) * 100));
      }
    }
  }));
  try {
    const { data } = await worker.recognize(dosyaBlobu);
    return String(data?.text ?? "");
  } finally {
    await worker.terminate();
  }
}
