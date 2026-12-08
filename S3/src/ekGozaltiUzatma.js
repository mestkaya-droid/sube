import {
  Document,
  Packer,
  Paragraph,
  TextRun,
  AlignmentType,
  PageOrientation,
  PageBreak,
  Table,
  TableRow,
  TableCell,
  WidthType,
  BorderStyle,
  UnderlineType,
  VerticalAlign
} from "docx";
import { docxIndirmeDosyaAdi, indirmeDosyaAdiOlustur } from "./kutuphaneDosyaAdi.js";

const DOCX_FONT = "Times New Roman";
const DOCX_SIZE = 24; /* 12 pt */
const DOCX_BLACK = "000000";
const DOCX_PAGE_W = 11906;
const DOCX_PAGE_H = 16838;
const DOCX_MARGIN_TOP = 850;
const DOCX_MARGIN_BOTTOM = 850;
const DOCX_MARGIN_LEFT = 850;
const DOCX_MARGIN_RIGHT = 567;
const DOCX_CONTENT_W = DOCX_PAGE_W - DOCX_MARGIN_LEFT - DOCX_MARGIN_RIGHT;

/** Word .docx ile aynı — önizleme padding (1 twip ≈ 25,4/1440 mm) */
const EK_GOZALTI_KENAR_UST_MM = "15mm"; /* 850 twip ≈ 1,5 cm */
const EK_GOZALTI_KENAR_ALT_MM = "15mm";
const EK_GOZALTI_KENAR_SOL_MM = "15mm";
const EK_GOZALTI_KENAR_SAG_MM = "10mm"; /* 567 twip ≈ 1 cm */
const EK_GOZALTI_SATIR_ARALIK = 1.15; /* docx spacing line 276 */
/** Tam boş satır docx after 200 twip; yarım satır bunun yarısı */
const EK_GOZALTI_YARIM_SATIR_DOCX_AFTER = 100;
const EK_GOZALTI_YARIM_SATIR_ALT_MM = "1.4mm";
const EK_GOZALTI_GIRINTI = "1cm"; /* firstLine 567 twip */
/** İmza bloğu: sağ kolon ~%46 (unvan tek satırda kalsın); Word sol girinti oranı */
const EK_GOZALTI_IMZA_SOL_PAY = 0.54;
const EK_GOZALTI_IMZA_KOL_BOS = "27%";
const EK_GOZALTI_IMZA_KOL_SAG = "46%";

const docxKenarYok = {
  top: { style: BorderStyle.NONE, size: 0, color: "auto" },
  bottom: { style: BorderStyle.NONE, size: 0, color: "auto" },
  left: { style: BorderStyle.NONE, size: 0, color: "auto" },
  right: { style: BorderStyle.NONE, size: 0, color: "auto" },
  insideHorizontal: { style: BorderStyle.NONE, size: 0, color: "auto" },
  insideVertical: { style: BorderStyle.NONE, size: 0, color: "auto" }
};

/** Ek gözaltı uzatma sırası (1–3); tarih aralığı operasyon günü + sıra / + sıra+1 */
export const EK_GOZALTI_UZATMA_SIRALARI = [1, 2, 3];

function ekGozaltiUzatmaSiraDogrula(sira) {
  const n = Number(sira);
  return n >= 1 && n <= 3 ? n : 1;
}

function ekGozaltiUzatmaMeta(sira) {
  const s = ekGozaltiUzatmaSiraDogrula(sira);
  return {
    sira: s,
    baslik: `Ek Gözaltı ${s}. Uzatma`,
    tebligBaslik: `Ek Gözaltı ${s}. Uzatma Tebliğ`,
    kezTalep: `${s}.kez`,
    kezTeblig: `${s}. kez`,
    gunBaslangic: s,
    gunBitis: s + 1
  };
}

export const EK_GOZALTI_IMZA_VARSAYILAN = {
  duzenleyenAdSoyad: "Özkan SAKARYA",
  duzenleyenUnvan: "Siber Suçlarla Mücadele Şube Müd. V.",
  duzenleyenRutbe: "Başkomiser",
  savciSatir: "Salih SAMSA-196404",
  savciUnvan: "Cumhuriyet Savcısı",
  buroMemuru: "M.BURUKÇU"
};

function esc(v) {
  return String(v ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;");
}

function metinTemiz(v) {
  return String(v ?? "").trim();
}

export function tarihParseTr(ham) {
  const s = metinTemiz(ham);
  if (!s) return null;
  const m = s.match(/^(\d{1,2})[./-](\d{1,2})[./-](\d{2,4})/);
  if (!m) return null;
  const yil = Number(m[3].length === 2 ? `20${m[3]}` : m[3]);
  const tarih = new Date(yil, Number(m[2]) - 1, Number(m[1]));
  return Number.isNaN(tarih.getTime()) ? null : tarih;
}

function tarihNokta(d) {
  const gg = String(d.getDate()).padStart(2, "0");
  const aa = String(d.getMonth() + 1).padStart(2, "0");
  const yyyy = d.getFullYear();
  return `${gg}.${aa}.${yyyy}`;
}

function tarihSlash(d) {
  return tarihNokta(d).replace(/\./g, "/");
}

export function matbuTarihKisa(tarih) {
  const d = tarih instanceof Date && !Number.isNaN(tarih.getTime()) ? tarih : new Date();
  const aa = String(d.getMonth() + 1).padStart(2, "0");
  const yyyy = d.getFullYear();
  return `.../${aa}/${yyyy}`;
}

function adSoyadBuyuk(ad) {
  const p = metinTemiz(ad).split(/\s+/).filter(Boolean);
  if (!p.length) return "";
  if (p.length === 1) return p[0].toLocaleUpperCase("tr-TR");
  const isimler = p.slice(0, -1).map((k) => {
    const l = k.toLocaleLowerCase("tr-TR");
    return l.charAt(0).toLocaleUpperCase("tr-TR") + l.slice(1);
  });
  return [...isimler, p[p.length - 1].toLocaleUpperCase("tr-TR")].join(" ");
}

function ilceProseGoster(ham) {
  const l = metinTemiz(ham).toLocaleLowerCase("tr-TR");
  if (!l) return "";
  return l.charAt(0).toLocaleUpperCase("tr-TR") + l.slice(1);
}

/**
 * Dosya no önekinden savcılık yerini çıkarır (Tokat ve ilçe adı birlikte yazılmaz).
 * - Turhal-2026/1374 → sayı 2026/1374; alıcı TURHAL C.B.; İlgi: Turhal C.B.'nın …
 * - Tokat-2026/3688 → sayı 2026/3688; alıcı TOKAT C.B.; İlgi: Tokat C.B.'nın …
 * - 2026/3688 (öneksiz) → varsayılan Tokat merkez
 * @param {string} ham
 */
export function ekGozaltiDosyaNoCoz(ham) {
  const dosyaNoTam = metinTemiz(ham) || "—";
  const idx = dosyaNoTam.indexOf("-");

  const tokatMerkez = (sayi) => ({
    dosyaNoTam,
    ilceHam: "",
    savcilikYer: "Tokat",
    sayi,
    aliciBaslik: "TOKAT CUMHURİYET BAŞSAVCILIĞINA",
    ilgiMetin: `Tokat Cumhuriyet Başsavcılığının ${sayi} Sayılı Soruşturma Dosyası.`
  });

  if (idx === -1) {
    return tokatMerkez(dosyaNoTam);
  }

  const yerHam = dosyaNoTam.slice(0, idx).trim();
  const sayi = dosyaNoTam.slice(idx + 1).trim() || dosyaNoTam;
  const yerNorm = yerHam.toLocaleLowerCase("tr-TR");

  if (yerNorm === "tokat") {
    return tokatMerkez(sayi);
  }

  const yerProse = ilceProseGoster(yerHam);
  const yerBuyuk = yerHam.toLocaleUpperCase("tr-TR");
  return {
    dosyaNoTam,
    ilceHam: yerHam,
    savcilikYer: yerProse,
    sayi,
    aliciBaslik: `${yerBuyuk} CUMHURİYET BAŞSAVCILIĞINA`,
    ilgiMetin: `${yerProse} Cumhuriyet Başsavcılığının ${sayi} Sayılı Soruşturma Dosyası.`
  };
}

/**
 * @param {{ dosyaNo?: string, operasyonTarihi?: string, satirlar?: object[], imza?: object, uzatmaSira?: number }} kaynak
 * @param {number} [sira=1] 1–3. uzatma
 */
export function ekGozaltiVeriOlustur(kaynak, sira = 1) {
  const imza = { ...EK_GOZALTI_IMZA_VARSAYILAN, ...(kaynak?.imza || {}) };
  const meta = ekGozaltiUzatmaMeta(kaynak?.uzatmaSira ?? sira);
  const dosyaCoz = ekGozaltiDosyaNoCoz(kaynak?.dosyaNo);
  const opTarih = tarihParseTr(kaynak?.operasyonTarihi) || new Date();
  const uzBas = new Date(opTarih);
  uzBas.setDate(uzBas.getDate() + meta.gunBaslangic);
  const uzBit = new Date(opTarih);
  uzBit.setDate(uzBit.getDate() + meta.gunBitis);

  const satirlar = (Array.isArray(kaynak?.satirlar) ? kaynak.satirlar : [])
    .map((s) => ({
      adSoyad: adSoyadBuyuk(s?.adSoyad),
      tckn: metinTemiz(s?.tckn)
    }))
    .filter((s) => s.adSoyad || s.tckn);

  return {
    dosyaNo: dosyaCoz.dosyaNoTam,
    sayi: dosyaCoz.sayi,
    aliciBaslik: dosyaCoz.aliciBaslik,
    konu: "Ek Gözaltı Süresi Hk.",
    ilgiMetin: dosyaCoz.ilgiMetin,
    operasyonTarihiMetin: tarihNokta(opTarih),
    uzatmaSira: meta.sira,
    uzatmaBaslik: meta.baslik,
    uzatmaTebligBaslik: meta.tebligBaslik,
    kezTalep: meta.kezTalep,
    kezTeblig: meta.kezTeblig,
    uzatmaAralik: `${tarihSlash(uzBas)} – ${tarihSlash(uzBit)}`,
    belgeTarihiKisa: matbuTarihKisa(uzBas),
    savciTarihKisa: matbuTarihKisa(uzBas),
    buroTarihKisa: matbuTarihKisa(uzBas),
    savcilikYerProse: dosyaCoz.savcilikYer,
    sahislar: satirlar,
    imza
  };
}

function ekGozaltiTebligGovdeHtml(v, sahis) {
  const sav = v.savcilikYerProse || "Tokat";
  const ad = esc(metinTemiz(sahis?.adSoyad) || "…………………………………………");
  const tckn = esc(metinTemiz(sahis?.tckn) || "………………………………");
  const aralik = esc(v.uzatmaAralik);
  const kez = esc(v.kezTeblig || "1. kez");
  return `${sav} Cumhuriyet Başsavcılığının ${esc(v.sayi)} sayılı soruşturma dosyası kapsamında, ${esc(v.operasyonTarihiMetin)} tarihinde yapılan eş zamanlı operasyonda yakalaması yapılan ${ad} (TCKN: ${tckn}) isimli şüphelinin, soruşturmanın derinleştirilerek aydınlatılması, şüpheli sayısının çokluğu, gerekli adli işlemlerin (CMK 134 teknik inceleme, ifade alma vb.) uzun sürmesi, delillerin henüz toplanamamış olması ve tahkikatın tamamlanamamış olması nedeniyle gözaltı süresinin yakalandığı saat itibariyle <strong>${aralik}</strong> günleri arasında <strong>${kez}</strong> 1 gün (24) saat ek gözaltı süresine karar verilmiş olduğu; CMK'nın ilgili hükümleri uyarınca işbu kararın kendisine tebliğ edildiğini ve tebellüğ ettiğini beyan eder.`;
}

function sahisListeGovdeHtml(veri) {
  const liste = veri.sahislar || [];
  if (!liste.length) {
    return `<p class="ekGozaltiUyari">ŞAHIS ELDE durumunda seçili şahıs yok. Listeden en az bir şahıs işaretleyin.</p>`;
  }
  return liste
    .map((s, i) => {
      const son = i === liste.length - 1;
      const govde = `<strong>${i + 1}. ${esc(s.adSoyad)} (TCKN: ${esc(s.tckn)})</strong>`;
      if (son) {
        return `<p class="ekGozaltiSahisSatir">${govde} isimli şahıslar gözaltına alınmışlardır.</p>`;
      }
      return `<p class="ekGozaltiSahisSatir">${govde},</p>`;
    })
    .join("\n");
}

export function ekGozaltiHtmlUret(veri) {
  const v = veri || ekGozaltiVeriOlustur({});
  const imza = v.imza || EK_GOZALTI_IMZA_VARSAYILAN;
  return `
<div class="ekGozaltiBelge">
  <p class="ekGozaltiOrta">T.C.</p>
  <p class="ekGozaltiOrta">TOKAT VALİLİĞİ</p>
  <p class="ekGozaltiOrta ekGozaltiBaslikSon">İl Emniyet Müdürlüğü</p>
  <table class="ekGozaltiSayiTbl" cellspacing="0" cellpadding="0" role="presentation">
    <tr>
      <td class="ekGozaltiSayiSol">Sayı&nbsp;&nbsp;: ${esc(v.sayi)}</td>
      <td class="ekGozaltiSayiSag">${esc(v.belgeTarihiKisa)}</td>
    </tr>
  </table>
  <p class="ekGozaltiKonu">Konu&nbsp;&nbsp;: ${esc(v.konu)}</p>
  <p class="ekGozaltiAliciBosSatir" aria-hidden="true">&nbsp;</p>
  <p class="ekGozaltiAlici">${esc(v.aliciBaslik || "TOKAT CUMHURİYET BAŞSAVCILIĞINA")}</p>
  <p class="ekGozaltiAliciBosSatir" aria-hidden="true">&nbsp;</p>
  <p class="ekGozaltiIlgi">İlgi&#9;: ${esc(v.ilgiMetin)}</p>
  <p class="ekGozaltiAliciBosSatir" aria-hidden="true">&nbsp;</p>
  <p class="ekGozaltiGiris">
    İlgi sayılı soruşturma kapsamında, ${esc(v.operasyonTarihiMetin)} tarihinde yapılan eş zamanlı operasyonda yakalaması yapılan;
  </p>
  ${sahisListeGovdeHtml(v)}
  <p class="ekGozaltiTalep">
    Soruşturmanın derinleştirilerek aydınlatılması, şüpheli sayısının çokluğu, gerekli adli işlemlerin (CMK 134 teknik inceleme, ifade alma vb.) uzun sürmesi, delillerin henüz toplanamamış olması ve tahkikatın tamamlanamamış olmasından dolayı gözaltında bulunan yukarıda T.C. kimlik numaraları yazılı şahısların gözaltı sürelerinin yakalandıkları saat itibariyle <strong>${esc(v.uzatmaAralik)}</strong> günleri arasında <strong>${esc(v.kezTalep || "1.kez")}</strong> 1 gün (24) saat ek gözaltı süresinin verilmesini;
  </p>
  <p class="ekGozaltiArz">Arz ederim.</p>
  <table class="ekGozaltiImzaUcKolon" cellspacing="0" cellpadding="0" role="presentation">
    <colgroup>
      <col style="width:${EK_GOZALTI_IMZA_KOL_BOS}" />
      <col style="width:${EK_GOZALTI_IMZA_KOL_BOS}" />
      <col style="width:${EK_GOZALTI_IMZA_KOL_SAG}" />
    </colgroup>
    <tr>
      <td class="ekGozaltiImzaKolonBos" aria-hidden="true"></td>
      <td class="ekGozaltiImzaKolonBos" aria-hidden="true"></td>
      <td class="ekGozaltiImzaKolonSag">
        <p>${esc(imza.duzenleyenAdSoyad)}</p>
        <p class="ekGozaltiImzaUnvan">${esc(imza.duzenleyenUnvan)}</p>
        <p>${esc(imza.duzenleyenRutbe)}</p>
      </td>
    </tr>
  </table>
  <div class="ekGozaltiSavciBlok">
    <p>${esc(v.savciTarihKisa)}</p>
    <p>${esc(imza.savciSatir)}</p>
    <p>${esc(imza.savciUnvan)}</p>
  </div>
  <p class="ekGozaltiBuro">${esc(v.buroTarihKisa)} Büro Memuru: ${esc(imza.buroMemuru)}</p>
</div>`;
}

export const ekGozaltiYazdirCss = `
  @page {
    size: A4 portrait;
    margin: ${EK_GOZALTI_KENAR_UST_MM} ${EK_GOZALTI_KENAR_SAG_MM} ${EK_GOZALTI_KENAR_ALT_MM} ${EK_GOZALTI_KENAR_SOL_MM};
  }
  html, body {
    width: 210mm;
    min-height: 297mm;
    margin: 0;
    padding: 0;
    background: #d1d5db;
  }
  body {
    display: flex;
    flex-direction: column;
    align-items: center;
    padding: 10px 0 16px;
    box-sizing: border-box;
  }
  .ekGozaltiSayfa {
    width: 210mm;
    min-height: 297mm;
    box-sizing: border-box;
    margin: 0;
    padding: ${EK_GOZALTI_KENAR_UST_MM} ${EK_GOZALTI_KENAR_SAG_MM} ${EK_GOZALTI_KENAR_ALT_MM} ${EK_GOZALTI_KENAR_SOL_MM};
    background: #fff;
    box-shadow: 0 2px 14px rgba(15, 23, 42, 0.18);
    font-family: "Times New Roman", Times, serif;
    font-size: 12pt;
    font-weight: 400;
    color: #000;
    line-height: ${EK_GOZALTI_SATIR_ARALIK};
  }
  .ekGozaltiSayfa p,
  .ekGozaltiSayfa td,
  .ekGozaltiSayfa strong {
    font-family: "Times New Roman", Times, serif;
    font-size: 12pt;
    color: #000;
  }
  .ekGozaltiBelge,
  .ekGozaltiTebligBelge { box-sizing: border-box; width: 100%; }
  .ekGozaltiOrta {
    text-align: center;
    margin: 0;
    padding: 0;
    line-height: ${EK_GOZALTI_SATIR_ARALIK};
  }
  .ekGozaltiBaslikSon { margin: 0 0 3.5mm; }
  table.ekGozaltiSayiTbl,
  table.ekGozaltiImzaUcKolon {
    border: none !important;
    border-collapse: collapse;
  }
  table.ekGozaltiSayiTbl td,
  table.ekGozaltiImzaUcKolon td {
    border: none !important;
    border-width: 0 !important;
  }
  table.ekGozaltiSayiTbl {
    width: 100%;
    margin: 0;
    table-layout: fixed;
  }
  .ekGozaltiSayiSol {
    text-align: left;
    vertical-align: top;
    padding: 0;
  }
  .ekGozaltiSayiSag {
    text-align: right;
    vertical-align: top;
    padding: 0;
    white-space: nowrap;
  }
  .ekGozaltiKonu { margin: 0; text-align: left; }
  .ekGozaltiAlici {
    text-align: center;
    font-weight: 700;
    margin: 0;
  }
  .ekGozaltiAliciBosSatir {
    margin: 0;
    padding: 0;
    text-align: center;
    line-height: ${EK_GOZALTI_SATIR_ARALIK};
    min-height: 1.15em;
  }
  .ekGozaltiSahisSatir strong { font-weight: 700; }
  .ekGozaltiIlgi {
    margin: 0;
    text-align: justify;
    text-justify: inter-word;
  }
  .ekGozaltiGiris {
    margin: 0 0 ${EK_GOZALTI_YARIM_SATIR_ALT_MM};
    text-align: justify;
    text-justify: inter-word;
    text-indent: ${EK_GOZALTI_GIRINTI};
  }
  .ekGozaltiSahisSatir {
    margin: 0;
    padding: 0;
    text-align: justify;
    text-justify: inter-word;
    line-height: ${EK_GOZALTI_SATIR_ARALIK};
  }
  .ekGozaltiTalep {
    margin: 0;
    text-align: justify;
    text-justify: inter-word;
    text-indent: ${EK_GOZALTI_GIRINTI};
  }
  .ekGozaltiArz {
    margin: 0;
    text-align: justify;
    text-justify: inter-word;
    text-indent: ${EK_GOZALTI_GIRINTI};
  }
  table.ekGozaltiImzaUcKolon {
    width: 100%;
    border-collapse: collapse;
    margin: 4.2mm 0 0;
    table-layout: fixed;
  }
  .ekGozaltiImzaKolonBos {
    width: ${EK_GOZALTI_IMZA_KOL_BOS};
    padding: 0;
    border: none;
    vertical-align: top;
  }
  .ekGozaltiImzaKolonSag {
    width: ${EK_GOZALTI_IMZA_KOL_SAG};
    padding: 0;
    border: none;
    vertical-align: top;
    text-align: center;
    line-height: ${EK_GOZALTI_SATIR_ARALIK};
  }
  .ekGozaltiImzaKolonSag p {
    margin: 0;
    padding: 0;
    text-align: center;
  }
  .ekGozaltiImzaUnvan {
    white-space: nowrap;
  }
  .ekGozaltiSavciBlok {
    margin: 18mm 0 0;
    text-align: center;
    line-height: ${EK_GOZALTI_SATIR_ARALIK};
  }
  .ekGozaltiSavciBlok p { margin: 0; padding: 0; text-align: center; }
  .ekGozaltiBuro { margin: 18mm 0 0; text-align: left; }
  .ekGozaltiUyari { color: #b45309; font-weight: 600; }
  .ekGozaltiSayfaAyirici {
    margin-bottom: 14px;
    padding-bottom: 14px;
    border-bottom: 2px dashed #cbd5e1;
  }
  @media print {
    .ekGozaltiSayfaAyirici {
      page-break-after: always;
      border-bottom: none;
      margin-bottom: 0;
      padding-bottom: 0;
    }
  }
  .ekGozaltiTebligBaslik {
    text-align: center;
    font-weight: 700;
    margin: 0 0 6mm;
    text-transform: uppercase;
  }
  .ekGozaltiTebligGovde {
    margin: 0;
    text-align: justify;
    text-justify: inter-word;
    text-indent: ${EK_GOZALTI_GIRINTI};
  }
  .ekGozaltiTebligKapanis {
    margin: 5mm 0 18mm;
    text-align: justify;
    text-justify: inter-word;
    text-indent: ${EK_GOZALTI_GIRINTI};
  }
  table.ekGozaltiTebligImzaTbl {
    width: 100%;
    border-collapse: collapse;
    margin-top: 0;
    table-layout: fixed;
    border: none !important;
  }
  table.ekGozaltiTebligImzaTbl td {
    width: 33.33%;
    vertical-align: top;
    text-align: center;
    padding: 0 4px;
    border: none !important;
  }
  .ekGozaltiTebligImzaBas {
    margin: 0;
    text-decoration: underline;
    font-weight: 400;
  }
  .ekGozaltiTebligTebellugAd {
    margin: 10mm 0 18mm;
    text-align: center;
    font-weight: 400;
  }
  .ekGozaltiTebligImzaBos {
    margin: 0;
    min-height: 28mm;
  }
`;

export function ekGozaltiOnizlemeHtml(veri) {
  const v = veri || ekGozaltiVeriOlustur({});
  return ekGozaltiHtmlKabuk(
    v.uzatmaBaslik || "Ek Gözaltı 1. Uzatma",
    `<div class="ekGozaltiSayfa">${ekGozaltiHtmlUret(v)}</div>`
  );
}

function ekGozaltiHtmlKabuk(baslik, govde) {
  return `<!DOCTYPE html>
<html lang="tr">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <title>${esc(baslik)}</title>
  <style>${ekGozaltiYazdirCss}</style>
</head>
<body>
  ${govde}
</body>
</html>`;
}

export function ekGozaltiTebligIcerikHtml(veri, sahis) {
  const v = veri || ekGozaltiVeriOlustur({});
  const tebellugAd = metinTemiz(sahis?.adSoyad) || "………………………………";
  return `
<div class="ekGozaltiTebligBelge">
  <p class="ekGozaltiTebligBaslik">TEBLİĞ TEBELLÜĞ TUTANAĞI</p>
  <p class="ekGozaltiTebligGovde">${ekGozaltiTebligGovdeHtml(v, sahis)}</p>
  <p class="ekGozaltiTebligKapanis">
    İş bu tebliğ tebellüğ tutanağı tarafımızdan tanzimle altı birlikte imzalanmıştır. ${esc(v.belgeTarihiKisa)} saat: …………
  </p>
  <table class="ekGozaltiTebligImzaTbl" cellspacing="0" cellpadding="0" role="presentation">
    <tr>
      <td><p class="ekGozaltiTebligImzaBas">TEBLİĞ EDEN</p><p class="ekGozaltiTebligImzaBos" aria-hidden="true">&nbsp;</p></td>
      <td><p class="ekGozaltiTebligImzaBas">HAZIR BULUNAN</p><p class="ekGozaltiTebligImzaBos" aria-hidden="true">&nbsp;</p></td>
      <td>
        <p class="ekGozaltiTebligImzaBas">TEBELLÜĞ EDEN</p>
        <p class="ekGozaltiTebligTebellugAd">${esc(tebellugAd)}</p>
      </td>
    </tr>
  </table>
</div>`;
}

export function ekGozaltiTebligOnizlemeHtml(veri) {
  const v = veri || ekGozaltiVeriOlustur({});
  const liste = v.sahislar || [];
  let govde;
  if (!liste.length) {
    govde =
      '<div class="ekGozaltiSayfa"><p class="ekGozaltiUyari">Tebliğ için seçili şahıs yok. Listeden en az bir ŞAHIS ELDE şahıs işaretleyin.</p></div>';
  } else {
    govde = liste
      .map((sahis, i) => {
        const sinif = i < liste.length - 1 ? " ekGozaltiSayfaAyirici" : "";
        return `<div class="ekGozaltiSayfa${sinif}">${ekGozaltiTebligIcerikHtml(v, sahis)}</div>`;
      })
      .join("");
  }
  return ekGozaltiHtmlKabuk(v.uzatmaTebligBaslik || "Ek Gözaltı Uzatma Tebliğ", govde);
}

function docxRun(text, opts = {}) {
  return new TextRun({
    text: text == null ? "" : String(text),
    font: DOCX_FONT,
    size: DOCX_SIZE,
    bold: !!opts.bold,
    color: opts.color || DOCX_BLACK
  });
}

function docxParag(children, opts = {}) {
  const runs = Array.isArray(children) ? children : [docxRun(children, { bold: opts.bold })];
  return new Paragraph({
    alignment: opts.align || AlignmentType.LEFT,
    spacing: { before: opts.before ?? 0, after: opts.after ?? 0, line: opts.line ?? 276 },
    indent: opts.indent,
    tabStops: opts.tabStops,
    children: runs
  });
}

const DOCX_BORDER_NONE = {
  top: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
  bottom: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
  left: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
  right: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" }
};

/** Sayı sol, belge tarihi sağa yapışık (Word). */
function docxSayiTarihTablosu(sayi, tarihKisa) {
  return new Table({
    width: { size: 10000, type: WidthType.DXA },
    rows: [
      new TableRow({
        children: [
          new TableCell({
            width: { size: 5500, type: WidthType.DXA },
            borders: DOCX_BORDER_NONE,
            children: [docxParag(`Sayı : ${sayi}`)]
          }),
          new TableCell({
            width: { size: 4500, type: WidthType.DXA },
            borders: DOCX_BORDER_NONE,
            children: [docxParag(tarihKisa, { align: AlignmentType.RIGHT })]
          })
        ]
      })
    ]
  });
}

function docxUzatmaTalepParagraf(v) {
  const kez = v.kezTalep || "1.kez";
  return new Paragraph({
    alignment: AlignmentType.JUSTIFIED,
    spacing: { before: 0, after: 0, line: 276 },
    indent: { firstLine: 567 },
    children: [
      docxRun(
        "Soruşturmanın derinleştirilerek aydınlatılması, şüpheli sayısının çokluğu, gerekli adli işlemlerin (CMK 134 teknik inceleme, ifade alma vb.) uzun sürmesi, delillerin henüz toplanamamış olması ve tahkikatın tamamlanamamış olmasından dolayı gözaltında bulunan yukarıda T.C. kimlik numaraları yazılı şahısların gözaltı sürelerinin yakalandıkları saat itibariyle "
      ),
      docxRun(v.uzatmaAralik, { bold: true }),
      docxRun(" günleri arasında "),
      docxRun(kez, { bold: true }),
      docxRun(" 1 gün (24) saat ek gözaltı süresinin verilmesini;")
    ]
  });
}

function docxTebligGovdeParagraf(v, sahis) {
  const sav = v.savcilikYerProse || "Tokat";
  const ad = metinTemiz(sahis?.adSoyad) || "…………………………………………";
  const tckn = metinTemiz(sahis?.tckn) || "………………………………";
  const kez = v.kezTeblig || "1. kez";
  return new Paragraph({
    alignment: AlignmentType.JUSTIFIED,
    spacing: { before: 0, after: 160, line: 276 },
    indent: { firstLine: 567 },
    children: [
      docxRun(
        `${sav} Cumhuriyet Başsavcılığının ${v.sayi} sayılı soruşturma dosyası kapsamında, ${v.operasyonTarihiMetin} tarihinde yapılan eş zamanlı operasyonda yakalaması yapılan ${ad} (TCKN: ${tckn}) isimli şüphelinin, soruşturmanın derinleştirilerek aydınlatılması, şüpheli sayısının çokluğu, gerekli adli işlemlerin (CMK 134 teknik inceleme, ifade alma vb.) uzun sürmesi, delillerin henüz toplanamamış olması ve tahkikatın tamamlanamamış olması nedeniyle gözaltı süresinin yakalandığı saat itibariyle `
      ),
      docxRun(v.uzatmaAralik, { bold: true }),
      docxRun(" günleri arasında "),
      docxRun(kez, { bold: true }),
      docxRun(
        " 1 gün (24) saat ek gözaltı süresine karar verilmiş olduğu; CMK'nın ilgili hükümleri uyarınca işbu kararın kendisine tebliğ edildiğini ve tebellüğ ettiğini beyan eder."
      )
    ]
  });
}

/** Word: tablo çerçevesi olmadan sağ 1/3 kolonda ortalı imza (2/3 sol girinti). */
function ekGozaltiDuzenleyenImzaParagraflar(imza) {
  const solGirinti = Math.floor(DOCX_CONTENT_W * EK_GOZALTI_IMZA_SOL_PAY);
  const satirlar = [imza.duzenleyenAdSoyad, imza.duzenleyenUnvan, imza.duzenleyenRutbe];
  return satirlar.map((satir, i) =>
    docxParag(satir, {
      align: AlignmentType.CENTER,
      indent: { left: solGirinti },
      after: i === satirlar.length - 1 ? 400 : 0
    })
  );
}

export async function ekGozaltiWordIndir(veri, dosyaAdi) {
  const v = veri || ekGozaltiVeriOlustur({});
  const imza = v.imza || EK_GOZALTI_IMZA_VARSAYILAN;
  const paragraflar = [];

  paragraflar.push(docxParag("T.C.", { align: AlignmentType.CENTER }));
  paragraflar.push(docxParag("TOKAT VALİLİĞİ", { align: AlignmentType.CENTER }));
  paragraflar.push(docxParag("İl Emniyet Müdürlüğü", { align: AlignmentType.CENTER, after: 200 }));

  paragraflar.push(docxSayiTarihTablosu(v.sayi, v.belgeTarihiKisa));
  paragraflar.push(docxParag(`Konu : ${v.konu}`, { after: 0 }));
  paragraflar.push(docxParag(" ", { align: AlignmentType.CENTER, after: 200 }));
  paragraflar.push(
    docxParag(v.aliciBaslik || "TOKAT CUMHURİYET BAŞSAVCILIĞINA", {
      align: AlignmentType.CENTER,
      bold: true,
      after: 0
    })
  );
  paragraflar.push(docxParag(" ", { align: AlignmentType.CENTER, after: 200 }));
  paragraflar.push(
    docxParag(`İlgi\t: ${v.ilgiMetin}`, { align: AlignmentType.JUSTIFIED, after: 200 })
  );

  paragraflar.push(
    docxParag(
      `İlgi sayılı soruşturma kapsamında, ${v.operasyonTarihiMetin} tarihinde yapılan eş zamanlı operasyonda yakalaması yapılan;`,
      { align: AlignmentType.JUSTIFIED, indent: { firstLine: 567 }, after: EK_GOZALTI_YARIM_SATIR_DOCX_AFTER }
    )
  );

  const liste = v.sahislar || [];
  if (!liste.length) {
    paragraflar.push(docxParag("(Tabloda şahıs satırı bulunamadı.)", { after: 0 }));
  } else {
    liste.forEach((s, i) => {
      const son = i === liste.length - 1;
      const metin = son
        ? `${i + 1}. ${s.adSoyad} (TCKN: ${s.tckn}) isimli şahıslar gözaltına alınmışlardır.`
        : `${i + 1}. ${s.adSoyad} (TCKN: ${s.tckn}),`;
      paragraflar.push(
        new Paragraph({
          alignment: AlignmentType.JUSTIFIED,
          spacing: { before: 0, after: 0, line: 276 },
          children: [docxRun(metin, { bold: true })]
        })
      );
    });
  }

  paragraflar.push(docxUzatmaTalepParagraf(v));
  paragraflar.push(
    docxParag("Arz ederim.", {
      align: AlignmentType.JUSTIFIED,
      indent: { firstLine: 567 },
      after: 0
    })
  );

  paragraflar.push(...ekGozaltiDuzenleyenImzaParagraflar(imza));
  paragraflar.push(docxParag("", { after: 276, line: 276 }));
  paragraflar.push(docxParag("", { after: 276, line: 276 }));
  paragraflar.push(docxParag("", { after: 276, line: 276 }));

  paragraflar.push(
    docxParag(v.savciTarihKisa, { align: AlignmentType.CENTER }),
    docxParag(imza.savciSatir, { align: AlignmentType.CENTER }),
    docxParag(imza.savciUnvan, { align: AlignmentType.CENTER, after: 120 })
  );

  paragraflar.push(docxParag("", { after: 276, line: 276 }));
  paragraflar.push(docxParag("", { after: 276, line: 276 }));
  paragraflar.push(docxParag("", { after: 276, line: 276 }));
  paragraflar.push(docxParag(`${v.buroTarihKisa} Büro Memuru: ${imza.buroMemuru}`));

  const doc = new Document({
    styles: {
      default: {
        document: {
          run: { font: DOCX_FONT, size: DOCX_SIZE, color: DOCX_BLACK }
        }
      }
    },
    sections: [
      {
        properties: {
          page: {
            size: { width: DOCX_PAGE_W, height: DOCX_PAGE_H, orientation: PageOrientation.PORTRAIT },
            margin: {
              top: DOCX_MARGIN_TOP,
              right: DOCX_MARGIN_RIGHT,
              bottom: DOCX_MARGIN_BOTTOM,
              left: DOCX_MARGIN_LEFT
            }
          }
        },
        children: paragraflar
      }
    ]
  });

  const blob = await Packer.toBlob(doc);
  const guvenli = docxIndirmeDosyaAdi(dosyaAdi, () =>
    indirmeDosyaAdiOlustur(
      {
        kayitEtiketi: "OPERASYON",
        dosyaNo: v.dosyaNo || "Dosyasız",
        kayitTarihi: new Date().toISOString()
      },
      { ek: `Ek Gözaltı ${v.uzatmaSira || 1}. Uzatma`, uzanti: ".docx" }
    )
  );
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = guvenli;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

/** Tebliğ imza tablosu: üç başlık aynı satırda; alt satırda yalnızca TEBELLÜĞ EDEN adı. */
function ekGozaltiTebligImzaHucre(baslik, altSatir = "") {
  const alt = metinTemiz(altSatir);
  return new TableCell({
    width: { size: 3333, type: WidthType.DXA },
    borders: DOCX_BORDER_NONE,
    verticalAlign: VerticalAlign.TOP,
    children: [
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: 120 },
        children: [
          new TextRun({
            text: baslik,
            font: DOCX_FONT,
            size: DOCX_SIZE,
            color: DOCX_BLACK,
            underline: { type: UnderlineType.SINGLE }
          })
        ]
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 240, after: 720, line: 276 },
        children: [docxRun(alt || "\u00A0")]
      })
    ]
  });
}

function ekGozaltiTebligImzaTablosu(sahis) {
  const tebellugAd = metinTemiz(sahis?.adSoyad) || "………………………………";
  return new Table({
    width: { size: 10000, type: WidthType.DXA },
    rows: [
      new TableRow({
        cantSplit: true,
        children: [
          ekGozaltiTebligImzaHucre("TEBLİĞ EDEN"),
          ekGozaltiTebligImzaHucre("HAZIR BULUNAN"),
          ekGozaltiTebligImzaHucre("TEBELLÜĞ EDEN", tebellugAd)
        ]
      })
    ]
  });
}

export async function ekGozaltiTebligWordIndir(veri, dosyaAdi) {
  const v = veri || ekGozaltiVeriOlustur({});
  const liste = v.sahislar || [];
  const children = [];

  if (!liste.length) {
    children.push(docxParag("Tebliğ için seçili şahıs yok. Listeden en az bir ŞAHIS ELDE şahıs işaretleyin.", { after: 200 }));
  } else {
    liste.forEach((sahis, i) => {
      if (i > 0) {
        children.push(new Paragraph({ children: [new PageBreak()] }));
      }
      children.push(
        docxParag("TEBLİĞ TEBELLÜĞ TUTANAĞI", { align: AlignmentType.CENTER, bold: true, after: 200 }),
        docxTebligGovdeParagraf(v, sahis),
        docxParag(
          `İş bu tebliğ tebellüğ tutanağı tarafımızdan tanzimle altı birlikte imzalanmıştır. ${v.belgeTarihiKisa} saat: …………`,
          { align: AlignmentType.JUSTIFIED, indent: { firstLine: 567 }, after: 120 }
        ),
        docxParag("", { after: 276, line: 276 }),
        docxParag("", { after: 276, line: 276 }),
        ekGozaltiTebligImzaTablosu(sahis)
      );
    });
  }

  const doc = new Document({
    styles: {
      default: {
        document: {
          run: { font: DOCX_FONT, size: DOCX_SIZE, color: DOCX_BLACK }
        }
      }
    },
    sections: [
      {
        properties: {
          page: {
            size: { width: DOCX_PAGE_W, height: DOCX_PAGE_H, orientation: PageOrientation.PORTRAIT },
            margin: {
              top: DOCX_MARGIN_TOP,
              right: DOCX_MARGIN_RIGHT,
              bottom: DOCX_MARGIN_BOTTOM,
              left: DOCX_MARGIN_LEFT
            }
          }
        },
        children
      }
    ]
  });

  const blob = await Packer.toBlob(doc);
  const guvenli = docxIndirmeDosyaAdi(dosyaAdi, () =>
    indirmeDosyaAdiOlustur(
      {
        kayitEtiketi: "OPERASYON",
        dosyaNo: v.dosyaNo || "Dosyasız",
        kayitTarihi: new Date().toISOString()
      },
      { ek: `Ek Gözaltı ${v.uzatmaSira || 1}. Uzatma Tebliğ`, uzanti: ".docx" }
    )
  );
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = guvenli;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}
