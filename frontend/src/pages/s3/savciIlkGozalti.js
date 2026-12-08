import {
  Document,
  Packer,
  Paragraph,
  TextRun,
  AlignmentType,
  Table,
  TableRow,
  TableCell,
  WidthType,
  BorderStyle,
  UnderlineType
} from "docx";
import { indirmeDosyaAdiOlustur } from "./kutuphaneDosyaAdi.js";

/* ── Sayfa sabitleri ───────────────────────────────────────────────── */
const DOCX_FONT          = "Times New Roman";
const DOCX_SIZE          = 24;       /* 12 pt */
const DOCX_BLACK         = "000000";
const DOCX_PAGE_W        = 11906;
const DOCX_MARGIN_LEFT   = 851;
const DOCX_MARGIN_RIGHT  = 567;

const KENAR_UST  = "15mm";
const KENAR_ALT  = "15mm";
const KENAR_SOL  = "15mm";
const KENAR_SAG  = "10mm";
const SATIR_ARALIK = 1.15;
const GIRINTI    = "1cm";

/* ── İmza varsayılanları ───────────────────────────────────────────── */
export const SIG_IMZA_VARSAYILAN = {
  duzenleyenAdSoyad : "Özkan SAKARYA",
  duzenleyenUnvan   : "Siber Suçlarla Mücadele Şube Müd. V.",
  duzenleyenRutbe   : "Başkomiser",
  savciSatir        : "Salih SAMSA-196404",
  savciUnvan        : "Cumhuriyet Savcısı",
  buroMemuru        : "Müslüm BURUKÇU",
  evrakSayiPrefiks  : "E-13281368-62395",
  aramaSaatBaslangic: "06.00",
  aramaSaatBitis    : "12.00"
};

/* ── Yardımcı fonksiyonlar ─────────────────────────────────────────── */
function esc(v) {
  return String(v ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;");
}
function temiz(v) { return String(v ?? "").trim(); }

function adSoyadDuzenle(ad) {
  const p = temiz(ad).split(/\s+/).filter(Boolean);
  if (!p.length) return "";
  if (p.length === 1) return p[0].toLocaleUpperCase("tr-TR");
  const isimler = p.slice(0, -1).map((k) => {
    const l = k.toLocaleLowerCase("tr-TR");
    return l.charAt(0).toLocaleUpperCase("tr-TR") + l.slice(1);
  });
  return [...isimler, p[p.length - 1].toLocaleUpperCase("tr-TR")].join(" ");
}

function isimDuzenle(ad) {
  return temiz(ad).split(/\s+/).filter(Boolean).map((k) => {
    const l = k.toLocaleLowerCase("tr-TR");
    return l.charAt(0).toLocaleUpperCase("tr-TR") + l.slice(1);
  }).join(" ");
}

function cinsiyetEki(cinsiyet) {
  const c = temiz(cinsiyet).toLocaleLowerCase("tr-TR");
  if (c === "e" || c === "erkek" || c === "bay" || c === "m" || c === "male") return "oğlu";
  if (c === "k" || c === "kadin" || c === "kadın" || c === "bayan" || c === "f" || c === "female" || c === "kız" || c === "kiz") return "kızı";
  return "oğlu/kızı";
}

function turkceGenitifEki(isim) {
  const temizIsim = String(isim ?? "").trim();
  if (!temizIsim) return "";
  const aI  = ["a","ı","A","I","ı","I"];
  const eI  = ["e","i","E","İ","i","İ"];
  const oU  = ["o","u","O","U"];
  const oU2 = ["ö","ü","Ö","Ü"];
  let lastVowel = "";
  for (let i = temizIsim.length - 1; i >= 0; i--) {
    const c = temizIsim[i];
    if (aI.includes(c))  { lastVowel = "ı"; break; }
    if (eI.includes(c))  { lastVowel = "i"; break; }
    if (oU.includes(c))  { lastVowel = "u"; break; }
    if (oU2.includes(c)) { lastVowel = "ü"; break; }
  }
  if (!lastVowel) lastVowel = "ı";
  const sonHarf = temizIsim[temizIsim.length - 1];
  const sonHarfSesliMi = ["a","e","ı","i","o","u","ö","ü","A","E","I","İ","O","U","Ö","Ü"].includes(sonHarf);
  const n = sonHarfSesliMi ? "n" : "";
  return `'${n}${lastVowel}n`;
}

function tarihNokta(d) {
  const gg   = String(d.getDate()).padStart(2, "0");
  const aa   = String(d.getMonth() + 1).padStart(2, "0");
  const yyyy = d.getFullYear();
  return `${gg}.${aa}.${yyyy}`;
}

function matbuTarihKisa(tarih) {
  const d    = tarih instanceof Date && !Number.isNaN(tarih.getTime()) ? tarih : new Date();
  const aa   = String(d.getMonth() + 1).padStart(2, "0");
  const yyyy = d.getFullYear();
  return `.../${aa}/${yyyy}`;
}

function tarihParse(ham) {
  const s = temiz(ham);
  if (!s) return null;
  const m = s.match(/^(\d{1,2})[./-](\d{1,2})[./-](\d{2,4})/);
  if (!m) return null;
  const yil = Number(m[3].length === 2 ? `20${m[3]}` : m[3]);
  const t = new Date(yil, Number(m[2]) - 1, Number(m[1]));
  return Number.isNaN(t.getTime()) ? null : t;
}

function kararTalebiDosyaNoCoz(ham) {
  const dosyaNoTam = temiz(ham) || "—";
  const idx = dosyaNoTam.indexOf("-");
  const tokatMerkez = (sayi) => ({
    dosyaNoTam,
    savcilikYer    : "Tokat",
    sayi,
    ilgiSavcilik   : "Turhal C.Başsavcılığının",
    aliciProse     : "Tokat Cumhuriyet Başsavcılığının"
  });
  if (idx === -1) return tokatMerkez(dosyaNoTam);
  const yerHam  = dosyaNoTam.slice(0, idx).trim();
  const sayi    = dosyaNoTam.slice(idx + 1).trim() || dosyaNoTam;
  const yerNorm = yerHam.toLocaleLowerCase("tr-TR");
  if (yerNorm === "tokat") return tokatMerkez(sayi);
  const l = yerHam.toLocaleLowerCase("tr-TR");
  const yerProse = l.charAt(0).toLocaleUpperCase("tr-TR") + l.slice(1);
  return {
    dosyaNoTam,
    savcilikYer  : yerProse,
    sayi,
    ilgiSavcilik : `${yerProse} C.Başsavcılığının`,
    aliciProse   : `${yerProse} Cumhuriyet Başsavcılığının`
  };
}

/* ── Veri modeli ───────────────────────────────────────────────────── */
export function sigVeriOlustur(kaynak) {
  const imza       = { ...SIG_IMZA_VARSAYILAN, ...(kaynak?.imza || {}) };
  const dosyaCoz   = kararTalebiDosyaNoCoz(kaynak?.dosyaNo);
  const belgeTarih = tarihParse(kaynak?.belgeTarihi) || new Date();

  const okunanSatirlar = (Array.isArray(kaynak?.satirlar) ? kaynak.satirlar : [])
    .map((s) => ({
      adSoyad    : adSoyadDuzenle(s?.adSoyad    || s?.ad_soyad  || ""),
      tckn       : temiz(s?.tckn       || s?.tc_no     || ""),
      anneAdi    : temiz(s?.anneAdi    || s?.anne_adi  || ""),
      babaAdi    : temiz(s?.babaAdi    || s?.baba_adi  || ""),
      dogumTarihi: temiz(s?.dogumTarihi || s?.dogum_tarihi || ""),
      dogumYeri  : temiz(s?.dogumYeri  || s?.dogum_yeri   || ""),
      cinsiyet   : temiz(s?.cinsiyet   || ""),
      adres      : temiz(s?.adres      || ""),
      arac       : temiz(s?.arac       || ""),
      il         : temiz(s?.il         || ""),
      ilce       : temiz(s?.ilce       || "")
    }))
    .filter((s) => s.adSoyad || s.tckn);

  const tcknMap = new Map();
  okunanSatirlar.forEach((s) => {
    const key = s.tckn || s.adSoyad;
    if (!tcknMap.has(key)) {
      tcknMap.set(key, s);
    }
  });

  const satirlarHam = Array.from(tcknMap.values());

  const yil = belgeTarih.getFullYear();
  const belgeSayiNo = kaynak?.evrakSayiNo
    ? temiz(kaynak.evrakSayiNo)
    : `${imza.evrakSayiPrefiks}-${yil}/…`;

  return {
    dosyaNo          : dosyaCoz.dosyaNoTam,
    savcilikYer      : dosyaCoz.savcilikYer,
    sorusturmaNo     : temiz(kaynak?.sorusturmaNo || dosyaCoz.sayi || ""),
    belgeSayiNo,
    belgeTarihiMetin : tarihNokta(belgeTarih),
    belgeTarihiKisa  : matbuTarihKisa(belgeTarih),
    sucMaddesi       : temiz(kaynak?.sucMaddesi   || ""),
    satirlar         : satirlarHam,
    sahisSayisi      : satirlarHam.length,
    imza
  };
}

/* ── HTML şablonu ──────────────────────────────────────────────────── */
export const sigYazdirCss = `
  @page {
    size: A4 portrait;
    margin: ${KENAR_UST} ${KENAR_SAG} ${KENAR_ALT} ${KENAR_SOL};
  }
  html, body {
    width: 210mm;
    min-height: 297mm;
    margin: 0; padding: 0;
    background: #d1d5db;
  }
  body {
    display: flex; flex-direction: column; align-items: center;
    padding: 10px 0 16px; box-sizing: border-box;
  }
  .sigSayfa {
    width: 210mm; min-height: 297mm; box-sizing: border-box;
    margin: 0;
    padding: ${KENAR_UST} ${KENAR_SAG} ${KENAR_ALT} ${KENAR_SOL};
    background: #fff;
    box-shadow: 0 2px 14px rgba(15,23,42,0.18);
    font-family: "Times New Roman", Times, serif;
    font-size: 12pt; font-weight: 400; color: #000;
    line-height: ${SATIR_ARALIK};
  }
  .sigSayfa p, .sigSayfa td, .sigSayfa strong { font-family: "Times New Roman", Times, serif; font-size: 12pt; color: #000; }
  
  table.sigAnaTablo {
    width: 100%; border-collapse: collapse; margin-top: 5mm;
    border: 1px solid #000;
  }
  table.sigAnaTablo td {
    border-bottom: 1px solid #000;
    padding: 1mm;
    vertical-align: top;
  }
  table.sigAnaTablo tr:last-child td {
    border-bottom: none;
  }
  .sigHucreSig1 {
    width: 40%;
    border-right: 1px solid #000;
  }
  .sigHucreSig2 {
    width: 35%;
    border-right: 1px solid #000;
    text-align: center;
  }
  .sigHucreSig3 {
    width: 25%;
  }

  .sigBaslik2 { text-align: center; font-weight: 700; margin: 0; line-height: 1.3; }
  .sigHucreHeader { text-align: center; }
  .sigHucreBody1, .sigHucreBody2 { padding-top: 5mm; padding-bottom: 5mm; }
  
  .sigGiris    { margin: 0 0 1.5mm; text-align: justify; text-justify: inter-word; text-indent: ${GIRINTI}; }
  .sigSahis    { margin: 0 0 1.5mm; text-align: justify; text-justify: inter-word; }
  .sigKonu     { margin: 3mm 0 1mm; text-align: justify; text-justify: inter-word; text-indent: ${GIRINTI}; }
  .sigEmir     { margin: 0 0 2mm 0; font-weight: 700; }
  .sigMadde    { margin: 0 0 1.5mm 0; text-align: justify; text-justify: inter-word; }
  .sigMadde::before { content: "- "; }
  
  .sigImzaSol  { margin: 0; line-height: 1.3; font-size: 11pt; }
  .sigImzaSag  { margin: 0; text-align: center; line-height: 1.3; font-size: 11pt; }
  
  .sigOnay     { margin: 8mm 0 0; text-align: center; font-weight: 700; font-size: 13pt; letter-spacing: 5px; }
  .sigOnayMetin { margin: 3mm 0 0; text-align: justify; text-justify: inter-word; text-indent: ${GIRINTI}; }
  .sigSavciImza { margin: 8mm 0 0; margin-left: 75%; width: 25%; text-align: center; }
  .sigSavciImza p { margin: 0; }
  .sigUyari    { color: #b45309; font-weight: 600; }
`;

export function sigHtmlUret(veri) {
  const v    = veri || sigVeriOlustur({});
  const imza = v.imza || SIG_IMZA_VARSAYILAN;
  const supheliKelimesi = v.satirlar.length > 1 ? "şüpheliler;" : "şüpheli;";
  let sonEk = ";";
  if (v.sucMaddesi) {
    const lowerSuc = v.sucMaddesi.toLocaleLowerCase("tr-TR");
    let ekKelime = "";
    if (!lowerSuc.includes("suçu") && !lowerSuc.includes("suçları")) {
      const isPlural = lowerSuc.includes(",") || lowerSuc.includes(" ve ");
      ekKelime = isPlural ? " suçlarını" : " suçunu";
    }
    sonEk = ` ${esc(v.sucMaddesi)}${ekKelime} işlediği değerlendirilen ${supheliKelimesi}`;
  }

  const sahisListesi = v.satirlar.length === 0
    ? `<p class="sigUyari">Şahıs listesi boş.</p>`
    : v.satirlar.map((s, i) => {
        const son  = i === v.satirlar.length - 1;
        const anne = s.anneAdi ? isimDuzenle(s.anneAdi) : "";
        const baba = s.babaAdi ? isimDuzenle(s.babaAdi) : "";
        let ebeveyn = "";
        if (anne && baba)   ebeveyn = `${anne} ve ${baba}`;
        else if (anne)      ebeveyn = anne;
        else if (baba)      ebeveyn = baba;
        else                ebeveyn = "—";
        const dogum    = [s.dogumTarihi, isimDuzenle(s.dogumYeri)].filter(Boolean).join("-");
        const oglumKizim = cinsiyetEki(s.cinsiyet);
        const ek       = turkceGenitifEki(s.adSoyad);
        const nokta    = son ? "." : ",";
        return `<p class="sigSahis"><strong>${i + 1}- ${esc(s.adSoyad)}${esc(ek)} (TCKN:${esc(s.tckn)})</strong> ${esc(ebeveyn)} ${oglumKizim} ${esc(dogum)} doğumlu olduğu${nokta}</p>`;
      }).join("\n");

  return `
<div class="sigBelge">
  <table class="sigAnaTablo" cellspacing="0" cellpadding="0" role="presentation">
    <tr>
      <td colspan="3" class="sigHucreHeader">
        <p class="sigBaslik2">CUMHURİYET SAVCISI İLE YAPILAN GÖRÜŞME, ALINAN EMİRLER VE BU EMİRLERİN<br/>YAZILI HALE DÖNÜŞTÜRÜLMESİNE İLİŞKİN TUTANAK</p>
      </td>
    </tr>
    <tr>
      <td colspan="3" class="sigHucreBody1">
        <p class="sigGiris">
          Siber Suçlarla Mücadele Şube Müdürlüğünce, ${esc(v.savcilikYer)} Cumhuriyet Başsavcılığı koordinesinde yürütülmekte olan ${esc(v.sorusturmaNo)} sayılı soruşturma kapsamında${sonEk}
        </p>
        ${sahisListesi}
        <p class="sigKonu">
          Konu ile ilgili olarak yapılan tüm çalışmalar neticesinde; dosya Savcısı ${esc(imza.savciSatir)} ile yapılan görüşmede aşağıdaki talimatlar alınmıştır.
        </p>
      </td>
    </tr>
    <tr>
      <td colspan="3" class="sigHucreBody2">
        <p class="sigEmir"><u>Alınan emir ve talimatlar:</u></p>
        <p class="sigMadde">İlimizde bulunan, tespiti yapılan şüpheli şahıs/şahısların yakalanması yapılarak <strong><u>GÖZALTINA</u></strong> alınması,</p>
        <p class="sigMadde">Şüpheli şahıs/şahısların ikametinde, eklentilerinde, tespiti yapılan araçlarında arama, elkoyma ve inceleme talebinde bulunulması,</p>
        <p class="sigMadde">İl dışında tespiti yapılan şüpheli veya şüphelilerin gözaltına alınarak SEGBİS ifadesi için bulunduğu adli birimlerde hazır edilmesi, şüphelilerin el konulan dijital materyallerinin muhafaza altına alınması ve Tokat Siber Suçlarla Mücadele Şube Müdürlüğüne gönderilmesi,</p>
        <p class="sigMadde">Şüpheli şahısların evlerinde, araçlarında ve müştemilatlarında yapılan arama işlemlerinde soruşturmamız kapsamı haricinde başkaca suç unsurlarının bulunması durumunda delillerin muhafaza altına alınarak şüphelilerin bulundukları illerdeki ilgili birimlere teslim edilmesi,</p>
        <p class="sigMadde">Gözaltına alınan tüm şüphelilerin adli mercilere intikal ettirilinceye kadar il merkezinde veya gerek olması halinde ilçelerde bulunan nezarethanelerde gözaltında tutulması,</p>
        <p class="sigMadde">Varsa bilgi sahibi şahısların ifadelerinin alınması,</p>
        <p class="sigMadde">Gerekmesi durumunda yeniden talimat alınması.</p>
      </td>
    </tr>
    <tr>
      <td class="sigHucreSig1">
        <p class="sigImzaSol">
          Görüşmeyi yapan ve formu dolduran<br/>
          görevlinin adı ve soyadı, tarih-saat,<br/>
          imzası
        </p>
      </td>
      <td class="sigHucreSig2">
        <p class="sigImzaSag">${esc(imza.buroMemuru)}</p>
        <p class="sigImzaSag">Polis Memuru</p>
        <p class="sigImzaSag">${esc(v.belgeTarihiKisa)}</p>
      </td>
      <td class="sigHucreSig3"></td>
    </tr>
  </table>

  <p class="sigOnay">O N A Y</p>
  <p class="sigOnayMetin">
    Cumhuriyet Savcısı tarafından CMK 161/3 maddesi gereğince verilen sözlü emirler yazılı emre dönüştürülmüştür. ${esc(v.belgeTarihiKisa)}
  </p>
  <div class="sigSavciImza">
    <p><strong>${esc(imza.savciSatir)}</strong></p>
    <p><strong>${esc(imza.savciUnvan)}</strong></p>
  </div>
</div>`;
}

/* ── HTML önizleme ─────────────────────────────────────────────────── */
export function sigOnizlemeHtml(veri) {
  const v = veri || sigVeriOlustur({});
  return `<!DOCTYPE html>
<html lang="tr">
<head>
  <meta charset="UTF-8" />
  <title>Savcı İlk Gözaltı İşlemleri</title>
  <style>${sigYazdirCss}</style>
</head>
<body>
  <div class="sigSayfa">${sigHtmlUret(v)}</div>
</body>
</html>`;
}

/* ── Word (.docx) üretimi ──────────────────────────────────────────── */
const DOCX_BORDER_NONE = {
  top    : { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
  bottom : { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
  left   : { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
  right  : { style: BorderStyle.NONE, size: 0, color: "FFFFFF" }
};

function run(text, opts = {}) {
  return new TextRun({
    text    : text == null ? "" : String(text),
    font    : DOCX_FONT,
    size    : DOCX_SIZE,
    bold    : !!opts.bold,
    color   : opts.color || DOCX_BLACK,
    underline: opts.underline ? { type: UnderlineType.SINGLE } : undefined
  });
}

function parag(children, opts = {}) {
  const runs = Array.isArray(children)
    ? children
    : [run(children, { bold: opts.bold, underline: opts.underline })];
  return new Paragraph({
    alignment : opts.align || AlignmentType.LEFT,
    spacing   : { before: opts.before ?? 0, after: opts.after ?? 0, line: opts.line ?? 276 },
    indent    : opts.indent,
    children  : runs
  });
}

export async function sigWordIndir(veri, dosyaAdi) {
  const v    = veri || sigVeriOlustur({});
  const imza = v.imza || SIG_IMZA_VARSAYILAN;
  const p    = [];

  /* Body 1 Paragraphs */
  const body1 = [];
  
  if (v.sucMaddesi) {
    body1.push(new Paragraph({
      alignment: AlignmentType.JUSTIFIED,
      spacing  : { before: 0, after: 80, line: 276 },
      indent   : { firstLine: 567 },
      children : (() => {
        const lowerSuc = v.sucMaddesi.toLocaleLowerCase("tr-TR");
        let ekKelime = "";
        if (!lowerSuc.includes("suçu") && !lowerSuc.includes("suçları")) {
          const isPlural = lowerSuc.includes(",") || lowerSuc.includes(" ve ");
          ekKelime = isPlural ? " suçlarını" : " suçunu";
        }
        const supheliKelimesi = v.satirlar.length > 1 ? "şüpheliler;" : "şüpheli;";
        return [
          run(`Siber Suçlarla Mücadele Şube Müdürlüğünce, ${v.savcilikYer} Cumhuriyet Başsavcılığı koordinesinde yürütülmekte olan ${v.sorusturmaNo} sayılı soruşturma kapsamında `),
          run(v.sucMaddesi),
          run(`${ekKelime} işlediği değerlendirilen ${supheliKelimesi}`)
        ];
      })()
    }));
  } else {
    body1.push(parag(
      `Siber Suçlarla Mücadele Şube Müdürlüğünce, ${v.savcilikYer} Cumhuriyet Başsavcılığı koordinesinde yürütülmekte olan ${v.sorusturmaNo} sayılı soruşturma kapsamında;`,
      { align: AlignmentType.JUSTIFIED, indent: { firstLine: 567 }, after: 80 }
    ));
  }

  if (!v.satirlar.length) {
    body1.push(parag("(Şahıs listesi boş.)"));
  } else {
    v.satirlar.forEach((s, i) => {
      const son  = i === v.satirlar.length - 1;
      const anne = s.anneAdi ? isimDuzenle(s.anneAdi) : "";
      const baba = s.babaAdi ? isimDuzenle(s.babaAdi) : "";
      let ebeveyn = "";
      if (anne && baba)   ebeveyn = `${anne} ve ${baba}`;
      else if (anne)      ebeveyn = anne;
      else if (baba)      ebeveyn = baba;
      else                ebeveyn = "—";
      const dogum    = [s.dogumTarihi, isimDuzenle(s.dogumYeri)].filter(Boolean).join("-");
      const oglumKizim = cinsiyetEki(s.cinsiyet);
      const ek       = turkceGenitifEki(s.adSoyad);
      const nokta    = son ? "." : ",";
      body1.push(new Paragraph({
        alignment: AlignmentType.JUSTIFIED,
        spacing  : { before: 30, after: 0, line: 276 },
        children : [
          run(`${i + 1}- `, { bold: true }),
          run(`${s.adSoyad}${ek} (TCKN:${s.tckn})`, { bold: true }),
          run(` ${ebeveyn} ${oglumKizim} ${dogum} doğumlu olduğu${nokta}`)
        ]
      }));
    });
  }

  body1.push(parag(
    `Konu ile ilgili olarak yapılan tüm çalışmalar neticesinde; dosya Savcısı ${imza.savciSatir} ile yapılan görüşmede aşağıdaki talimatlar alınmıştır.`,
    { align: AlignmentType.JUSTIFIED, indent: { firstLine: 567 }, before: 100, after: 60 }
  ));

  /* Body 2 Paragraphs */
  const body2 = [];
  body2.push(parag("Alınan emir ve talimatlar:", { bold: true, underline: true, after: 40 }));

  const emir1 = new Paragraph({
    alignment: AlignmentType.JUSTIFIED, spacing: { before: 20, after: 20, line: 276 },
    children: [
      run("- İlimizde bulunan, tespiti yapılan şüpheli şahıs/şahısların yakalanması yapılarak "),
      run("GÖZALTINA", { bold: true, underline: true }),
      run(" alınması,")
    ]
  });
  const emir2 = new Paragraph({
    alignment: AlignmentType.JUSTIFIED, spacing: { before: 20, after: 20, line: 276 },
    children: [run("- Şüpheli şahıs/şahısların ikametinde, eklentilerinde, tespiti yapılan araçlarında arama, elkoyma ve inceleme talebinde bulunulması,")]
  });
  const emir3 = new Paragraph({
    alignment: AlignmentType.JUSTIFIED, spacing: { before: 20, after: 20, line: 276 },
    children: [
      run("- İl dışında tespiti yapılan şüpheli veya şüphelilerin gözaltına alınarak SEGBİS ifadesi için bulunduğu adli birimlerde hazır edilmesi, şüphelilerin el konulan dijital materyallerinin muhafaza altına alınması ve Tokat Siber Suçlarla Mücadele Şube Müdürlüğüne gönderilmesi,")
    ]
  });
  const emir4 = new Paragraph({
    alignment: AlignmentType.JUSTIFIED, spacing: { before: 20, after: 20, line: 276 },
    children: [
      run("- Şüpheli şahısların evlerinde, araçlarında ve müştemilatlarında yapılan arama işlemlerinde soruşturmamız kapsamı haricinde başkaca suç unsurlarının bulunması durumunda delillerin muhafaza altına alınarak şüphelilerin bulundukları illerdeki ilgili birimlere teslim edilmesi,")
    ]
  });
  const emir5 = new Paragraph({
    alignment: AlignmentType.JUSTIFIED, spacing: { before: 20, after: 20, line: 276 },
    children: [
      run("- Gözaltına alınan tüm şüphelilerin adli mercilere intikal ettirilinceye kadar il merkezinde veya gerek olması halinde ilçelerde bulunan nezarethanelerde gözaltında tutulması,")
    ]
  });
  const emir6 = new Paragraph({
    alignment: AlignmentType.JUSTIFIED, spacing: { before: 20, after: 20, line: 276 },
    children: [run("- Varsa bilgi sahibi şahısların ifadelerinin alınması,")]
  });
  const emir7 = new Paragraph({
    alignment: AlignmentType.JUSTIFIED, spacing: { before: 20, after: 20, line: 276 },
    children: [run("- Gerekmesi durumunda yeniden talimat alınması.")]
  });

  body2.push(emir1, emir2, emir3, emir4, emir5, emir6, emir7);

  const mainTable = new Table({
    width: { size: 10000, type: WidthType.DXA },
    borders: {
      top: { style: BorderStyle.SINGLE, size: 4, color: "000000" },
      bottom: { style: BorderStyle.SINGLE, size: 4, color: "000000" },
      left: { style: BorderStyle.SINGLE, size: 4, color: "000000" },
      right: { style: BorderStyle.SINGLE, size: 4, color: "000000" },
      insideHorizontal: { style: BorderStyle.SINGLE, size: 4, color: "000000" },
      insideVertical: { style: BorderStyle.SINGLE, size: 4, color: "000000" },
    },
    rows: [
      new TableRow({
        children: [
          new TableCell({
            columnSpan: 3,
            margins: { top: 57, bottom: 57, left: 57, right: 57 },
            children: [
              parag("CUMHURİYET SAVCISI İLE YAPILAN GÖRÜŞME, ALINAN EMİRLER VE BU EMİRLERİN YAZILI HALE DÖNÜŞTÜRÜLMESİNE İLİŞKİN TUTANAK", { align: AlignmentType.CENTER, bold: true })
            ]
          })
        ]
      }),
      new TableRow({
        children: [
          new TableCell({
            columnSpan: 3,
            margins: { top: 57, bottom: 57, left: 57, right: 57 },
            children: body1
          })
        ]
      }),
      new TableRow({
        children: [
          new TableCell({
            columnSpan: 3,
            margins: { top: 57, bottom: 57, left: 57, right: 57 },
            children: body2
          })
        ]
      }),
      new TableRow({
        children: [
          new TableCell({
            width: { size: 4000, type: WidthType.DXA },
            margins: { top: 57, bottom: 57, left: 57, right: 57 },
            children: [
              parag("Görüşmeyi yapan ve formu dolduran", { after: 0 }),
              parag("görevlinin adı ve soyadı, tarih-saat,", { after: 0 }),
              parag("imzası", { after: 0 })
            ]
          }),
          new TableCell({
            width: { size: 3500, type: WidthType.DXA },
            margins: { top: 57, bottom: 57, left: 57, right: 57 },
            children: [
              parag(imza.buroMemuru, { align: AlignmentType.CENTER, after: 0 }),
              parag("Polis Memuru", { align: AlignmentType.CENTER, after: 0 }),
              parag(v.belgeTarihiKisa, { align: AlignmentType.CENTER, after: 0 })
            ]
          }),
          new TableCell({
            width: { size: 2500, type: WidthType.DXA },
            margins: { top: 57, bottom: 57, left: 57, right: 57 },
            children: []
          })
        ]
      })
    ]
  });

  p.push(mainTable);

  /* O N A Y */
  p.push(parag("O N A Y", { align: AlignmentType.CENTER, bold: true, before: 300, after: 100 }));
  p.push(parag(
    `Cumhuriyet Savcısı tarafından CMK 161/3 maddesi gereğince verilen sözlü emirler yazılı emre dönüştürülmüştür. ${v.belgeTarihiKisa}`,
    { align: AlignmentType.JUSTIFIED, indent: { firstLine: 567 }, after: 300 }
  ));

  /* Savcı imzası */
  [imza.savciSatir, imza.savciUnvan].forEach((satir) => {
    p.push(parag(satir, { align: AlignmentType.RIGHT, after: 0, bold: true }));
  });

  const doc = new Document({
    sections: [{
      properties: {
        page: {
          size  : { width: 11906, height: 16838 },
          margin: { top: 850, bottom: 850, left: 851, right: 567 }
        }
      },
      children: p
    }]
  });

  const buffer = await Packer.toBlob(doc);
  const url = URL.createObjectURL(buffer);
  const a   = document.createElement("a");
  a.href    = url;
  a.download = dosyaAdi || indirmeDosyaAdiOlustur(
    { kayitEtiketi: "SAVCI ILK GOZALTI", dosyaNo: v.dosyaNo, kayitTarihi: new Date() },
    { ek: "Tutanak", uzanti: ".docx" }
  );
  document.body.appendChild(a);
  a.click();
  a.remove();
  URL.revokeObjectURL(url);
}
