import {
  Document,
  Packer,
  Paragraph,
  TextRun,
  AlignmentType,
  PageOrientation,
  Table,
  TableRow,
  TableCell,
  WidthType,
  BorderStyle,
  UnderlineType
} from "docx";
import { docxIndirmeDosyaAdi, indirmeDosyaAdiOlustur } from "./kutuphaneDosyaAdi.js";

/* ── Sayfa sabitleri ───────────────────────────────────────────────── */
const DOCX_FONT          = "Times New Roman";
const DOCX_SIZE          = 24;       /* 12 pt */
const DOCX_BLACK         = "000000";
const DOCX_PAGE_W        = 11906;
const DOCX_PAGE_H        = 16838;
const DOCX_MARGIN_TOP    = 850;
const DOCX_MARGIN_BOTTOM = 850;
const DOCX_MARGIN_LEFT   = 851;
const DOCX_MARGIN_RIGHT  = 567;

const KENAR_UST  = "15mm";
const KENAR_ALT  = "15mm";
const KENAR_SOL  = "15mm";
const KENAR_SAG  = "10mm";
const SATIR_ARALIK = 1.15;
const GIRINTI    = "1cm";

/* ── İmza varsayılanları ───────────────────────────────────────────── */
export const KARAR_TALEBI_IMZA_VARSAYILAN = {
  duzenleyenAdSoyad : "Özkan SAKARYA",
  duzenleyenUnvan   : "Siber Suçlarla Mücadele Şube Müd. V.",
  duzenleyenRutbe   : "Başkomiser",
  savciSatir        : "Salih SAMSA-196404",
  savciUnvan        : "Cumhuriyet Savcısı",
  buroMemuru        : "M.BURUKÇU",
  /* Belge meta */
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

function adresCoz(adres, excelIl, excelIlce) {
  let il = "";
  let ilce = "";

  if (excelIl && excelIl.trim()) {
    const cleanIl = temiz(excelIl).trim();
    if (cleanIl) {
      il = cleanIl.charAt(0).toLocaleUpperCase("tr-TR") + cleanIl.slice(1).toLocaleLowerCase("tr-TR");
    }
  }
  if (excelIlce && excelIlce.trim()) {
    const cleanIlce = temiz(excelIlce).trim();
    if (cleanIlce) {
      ilce = cleanIlce.charAt(0).toLocaleUpperCase("tr-TR") + cleanIlce.slice(1).toLocaleLowerCase("tr-TR");
    }
  }

  if (il && ilce) {
    return { il, ilce };
  }

  if (adres) {
    const cleanAdres = temiz(adres).trim();
    const cleanAdresUpper = cleanAdres.toLocaleUpperCase("tr-TR");

    const slashMatch = cleanAdresUpper.match(/([A-ZÇĞİÖŞÜ]+)\s*\/\s*([A-ZÇĞİÖŞÜ]+)\s*$/);
    if (slashMatch) {
      const parsedIlce = slashMatch[1];
      const parsedIl = slashMatch[2];

      if (!il) {
        il = parsedIl.charAt(0).toLocaleUpperCase("tr-TR") + parsedIl.slice(1).toLocaleLowerCase("tr-TR");
      }
      if (!ilce) {
        ilce = parsedIlce.charAt(0).toLocaleUpperCase("tr-TR") + parsedIlce.slice(1).toLocaleLowerCase("tr-TR");
      }
    } else {
      const tokatDistricts = [
        "MERKEZ", "TURHAL", "ERBAA", "NİKSAR", "ZİLE", "REŞADİYE", 
        "ALMUS", "PAZAR", "YEŞİLYURT", "SULUSARAY", "ARTOVA", "BAŞÇİFTLİK"
      ];
      
      const isTokat = il === "Tokat" || cleanAdresUpper.includes("TOKAT");
      if (isTokat) {
        if (!il) il = "Tokat";
        for (const dist of tokatDistricts) {
          if (cleanAdresUpper.includes(dist)) {
            ilce = dist.charAt(0).toLocaleUpperCase("tr-TR") + dist.slice(1).toLocaleLowerCase("tr-TR");
            break;
          }
        }
      }
    }
  }

  if (!il) il = excelIl ? excelIl : "Belirsiz";
  if (!ilce) ilce = excelIlce ? excelIlce : "Belirsiz";

  if (ilce.toLocaleUpperCase("tr-TR") === "MERKEZ") {
    ilce = "Merkez";
  }

  return { il, ilce };
}

function sahislariSirala(satirlar) {
  if (!satirlar || satirlar.length === 0) return [];

  const satirlarCozulmus = satirlar.map(s => {
    const { il, ilce } = adresCoz(s.adres, s.il, s.ilce);
    return { ...s, _il: il, _ilce: ilce };
  });

  const ilCounts = {};
  const ilceCounts = {};

  satirlarCozulmus.forEach(s => {
    ilCounts[s._il] = (ilCounts[s._il] || 0) + 1;
    const key = `${s._il}-${s._ilce}`;
    ilceCounts[key] = (ilceCounts[key] || 0) + 1;
  });

  return satirlarCozulmus.sort((a, b) => {
    const aIsTokat = a._il === "Tokat";
    const bIsTokat = b._il === "Tokat";

    if (aIsTokat && !bIsTokat) return -1;
    if (!aIsTokat && bIsTokat) return 1;

    if (aIsTokat && bIsTokat) {
      const aIsMerkez = a._ilce === "Merkez";
      const bIsMerkez = b._ilce === "Merkez";

      if (aIsMerkez && !bIsMerkez) return -1;
      if (!aIsMerkez && bIsMerkez) return 1;

      if (!aIsMerkez && !bIsMerkez) {
        const aCount = ilceCounts[`Tokat-${a._ilce}`] || 0;
        const bCount = ilceCounts[`Tokat-${b._ilce}`] || 0;
        if (bCount !== aCount) return bCount - aCount;

        const distCompare = a._ilce.localeCompare(b._ilce, "tr-TR");
        if (distCompare !== 0) return distCompare;
      }

      return a.adSoyad.localeCompare(b.adSoyad, "tr-TR");
    }

    const aIlCount = ilCounts[a._il] || 0;
    const bIlCount = ilCounts[b._il] || 0;
    if (bIlCount !== aIlCount) return bIlCount - aIlCount;

    const ilCompare = a._il.localeCompare(b._il, "tr-TR");
    if (ilCompare !== 0) return ilCompare;

    const aIlceCount = ilceCounts[`${a._il}-${a._ilce}`] || 0;
    const bIlceCount = ilceCounts[`${b._il}-${b._ilce}`] || 0;
    if (bIlceCount !== aIlceCount) return bIlceCount - aIlceCount;

    const distCompare = a._ilce.localeCompare(b._ilce, "tr-TR");
    if (distCompare !== 0) return distCompare;

    return a.adSoyad.localeCompare(b.adSoyad, "tr-TR");
  });
}

function sehirBul(adres, il) {
  if (il && il.trim()) {
    const cleanIl = temiz(il).trim();
    if (cleanIl) {
      return cleanIl.charAt(0).toLocaleUpperCase("tr-TR") + cleanIl.slice(1).toLocaleLowerCase("tr-TR");
    }
  }

  if (!adres) return "Belirsiz";
  const temizAdres = temiz(adres).toLocaleUpperCase("tr-TR");
  const tokens = temizAdres.split(/[\s,./\\-]/).map(t => t.trim()).filter(Boolean);
  
  const citiesUpper = [
    "ADANA", "ADIYAMAN", "AFYONKARAHİSAR", "AFYON", "AĞRI", "AMASYA", "ANKARA", "ANTALYA", "ARTVİN", "AYDIN",
    "BALIKESİR", "BİLECİK", "BİNGÖL", "BİTLİS", "BOLU", "BURDUR", "BURSA", "ÇANAKKALE", "ÇANKIRI", "ÇORUM",
    "DENİZLİ", "DİYARBAKIR", "EDİRNE", "ELAZIĞ", "ERZİNCAN", "ERZURUM", "ESKİŞEHİR", "GAZİANTEP", "GİRESUN", "GÜMÜŞHANE",
    "HAKKARİ", "HATAY", "ISPARTA", "MERSİN", "İSTANBUL", "İZMİR", "KARS", "KASTAMONU", "KAYSERİ", "KIRKLARELİ",
    "KIRŞEHİR", "KOCAELİ", "KONYA", "KÜTAHYA", "MALATYA", "MANİSA", "KAHRAMANMARAŞ", "MARDİN", "MUĞLA", "MUŞ",
    "NEVŞEHİR", "NİĞDE", "ORDU", "RİZE", "SAKARYA", "SAMSUN", "SİİRT", "SİNOP", "SİVAS", "TEKİRDAĞ",
    "TOKAT", "TRABZON", "TUNCELİ", "ŞANLIURFA", "UŞAK", "VAN", "YOZGAT", "ZONGULDAK", "AKSARAY", "BAYBURT",
    "KARAMAN", "KIRIKKALE", "BATMAN", "ŞIRNAK", "BARTIN", "ARDAHAN", "IĞDIR", "YALOVA", "KARABÜK", "KİLİS",
    "OSMANİYE", "DÜZCE"
  ];

  for (let i = tokens.length - 1; i >= 0; i--) {
    const tok = tokens[i];
    if (citiesUpper.includes(tok)) {
      if (tok === "AFYON") return "Afyonkarahisar";
      return tok.charAt(0).toLocaleUpperCase("tr-TR") + tok.slice(1).toLocaleLowerCase("tr-TR");
    }
  }

  for (const c of citiesUpper) {
    if (temizAdres.includes(c)) {
      if (c === "AFYON") return "Afyonkarahisar";
      return c.charAt(0).toLocaleUpperCase("tr-TR") + c.slice(1).toLocaleLowerCase("tr-TR");
    }
  }

  return "Belirsiz";
}

function sehirOzetUret(satirlar) {
  if (!satirlar || satirlar.length === 0) return "";
  const counts = {};
  satirlar.forEach((s) => {
    const sehir = s._il || sehirBul(s.adres, s.il);
    counts[sehir] = (counts[sehir] || 0) + 1;
  });

  const sorted = Object.entries(counts).sort((a, b) => {
    const aIsTokat = a[0] === "Tokat";
    const bIsTokat = b[0] === "Tokat";
    if (aIsTokat && !bIsTokat) return -1;
    if (!aIsTokat && bIsTokat) return 1;

    if (b[1] !== a[1]) return b[1] - a[1];
    return a[0].localeCompare(b[0], "tr-TR");
  });

  const parts = sorted.map(([sehir, count]) => {
    if (sehir === "Belirsiz") {
      return `adresi belirlenemeyen (${count})`;
    }
    return `${sehir} ili (${count})`;
  });

  return parts.join(", ");
}

export function turkceGenitifEki(isim) {
  const temizIsim = String(isim ?? "").trim();
  if (!temizIsim) return "";

  const aI = ["a", "ı", "A", "I", "ı", "I"];
  const eI = ["e", "i", "E", "İ", "i", "İ"];
  const oU = ["o", "u", "O", "U"];
  const oU2 = ["ö", "ü", "Ö", "Ü"];

  let lastVowel = "";
  for (let i = temizIsim.length - 1; i >= 0; i--) {
    const c = temizIsim[i];
    if (aI.includes(c)) { lastVowel = "ı"; break; }
    if (eI.includes(c)) { lastVowel = "i"; break; }
    if (oU.includes(c)) { lastVowel = "u"; break; }
    if (oU2.includes(c)) { lastVowel = "ü"; break; }
  }
  if (!lastVowel) lastVowel = "ı";

  const sonHarf = temizIsim[temizIsim.length - 1];
  const sonHarfSesliMi = ["a","e","ı","i","o","u","ö","ü","A","E","I","İ","O","U","Ö","Ü"].includes(sonHarf);

  const n = sonHarfSesliMi ? "n" : "";
  return `'${n}${lastVowel}n`;
}

export function kararTalebiDosyaNoCoz(ham) {
  const dosyaNoTam = temiz(ham) || "—";
  const idx = dosyaNoTam.indexOf("-");
  const tokatMerkez = (sayi) => ({
    dosyaNoTam,
    savcilikYer    : "Tokat",
    sayi,
    aliciBaslik    : "TOKAT CUMHURİYET BAŞSAVCILIĞINA",
    ilgiSavcilik   : "Tokat C.Başsavcılığının",
    aliciProse     : "Tokat Cumhuriyet Başsavcılığının"
  });
  if (idx === -1) return tokatMerkez(dosyaNoTam);
  const yerHam  = dosyaNoTam.slice(0, idx).trim();
  const sayi    = dosyaNoTam.slice(idx + 1).trim() || dosyaNoTam;
  const yerNorm = yerHam.toLocaleLowerCase("tr-TR");
  if (yerNorm === "tokat") return tokatMerkez(sayi);
  const l = yerHam.toLocaleLowerCase("tr-TR");
  const yerProse = l.charAt(0).toLocaleUpperCase("tr-TR") + l.slice(1);
  const yerBuyuk = yerHam.toLocaleUpperCase("tr-TR");
  return {
    dosyaNoTam,
    savcilikYer  : yerProse,
    sayi,
    aliciBaslik  : `${yerBuyuk} CUMHURİYET BAŞSAVCILIĞINA`,
    ilgiSavcilik : `${yerProse} C.Başsavcılığının`,
    aliciProse   : `${yerProse} Cumhuriyet Başsavcılığının`
  };
}

function tarihNokta(d) {
  const gg   = String(d.getDate()).padStart(2, "0");
  const aa   = String(d.getMonth() + 1).padStart(2, "0");
  const yyyy = d.getFullYear();
  return `${gg}.${aa}.${yyyy}`;
}

export function matbuTarihKisa(tarih) {
  const d  = tarih instanceof Date && !Number.isNaN(tarih.getTime()) ? tarih : new Date();
  const aa = String(d.getMonth() + 1).padStart(2, "0");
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

/* ── Veri modeli ───────────────────────────────────────────────────── */
/**
 * @param {{
 *   dosyaNo?: string,
 *   sorusturmaNo?: string,
 *   belgeTarihi?: string,
 *   operasyonTarihi?: string,
 *   sucMaddesi?: string,
 *   satirlar?: object[],
 *   imza?: object
 * }} kaynak
 */
export function kararTalebiVeriOlustur(kaynak) {
  const imza        = { ...KARAR_TALEBI_IMZA_VARSAYILAN, ...(kaynak?.imza || {}) };
  const dosyaCoz    = kararTalebiDosyaNoCoz(kaynak?.dosyaNo);
  const opTarih     = tarihParse(kaynak?.operasyonTarihi) || new Date();
  const belgeTarih  = tarihParse(kaynak?.belgeTarihi) || new Date();

  const okunanSatirlar = (Array.isArray(kaynak?.satirlar) ? kaynak.satirlar : [])
    .map((s) => ({
      adSoyad      : adSoyadDuzenle(s?.adSoyad    || s?.ad_soyad  || ""),
      tckn         : temiz(s?.tckn        || s?.tc_no     || ""),
      anneAdi      : temiz(s?.anneAdi     || s?.anne_adi  || ""),
      babaAdi      : temiz(s?.babaAdi     || s?.baba_adi  || ""),
      dogumTarihi  : temiz(s?.dogumTarihi || s?.dogum_tarihi || ""),
      dogumYeri    : temiz(s?.dogumYeri   || s?.dogum_yeri   || ""),
      cinsiyet     : temiz(s?.cinsiyet    || ""),
      adres        : temiz(s?.adres       || ""),
      arac         : temiz(s?.arac        || ""),
      il           : temiz(s?.il          || s?.il_adi    || ""),
      ilce         : temiz(s?.ilce        || s?.ilce_adi  || "")
    }))
    .filter((s) => s.adSoyad || s.tckn);

  const tcknMap = new Map();
  okunanSatirlar.forEach((s) => {
    const key = s.tckn || s.adSoyad;
    if (tcknMap.has(key)) {
      const existing = tcknMap.get(key);
      if (s.adres && !existing.adresler.includes(s.adres)) {
        existing.adresler.push(s.adres);
      }
    } else {
      tcknMap.set(key, { ...s, adresler: s.adres ? [s.adres] : [] });
    }
  });

  const satirlarHam = Array.from(tcknMap.values()).map(s => {
    if (s.adresler.length === 2) {
      s.adres = s.adresler.join(" ve ");
    } else if (s.adresler.length > 2) {
      s.adres = s.adresler.join(", ");
    } else if (s.adresler.length === 1) {
      s.adres = s.adresler[0];
    } else {
      s.adres = "";
    }
    return s;
  });

  const satirlar = sahislariSirala(satirlarHam);

  const yil  = belgeTarih.getFullYear();
  const belgeSayiNo = kaynak?.evrakSayiNo
    ? temiz(kaynak.evrakSayiNo)
    : `${imza.evrakSayiPrefiks}-${yil}/…`;

  return {
    dosyaNo           : dosyaCoz.dosyaNoTam,
    sayi              : dosyaCoz.sayi,
    aliciBaslik       : dosyaCoz.aliciBaslik,
    aliciProse        : dosyaCoz.aliciProse,
    ilgiSavcilik      : dosyaCoz.ilgiSavcilik,
    savcilikYer       : dosyaCoz.savcilikYer,
    sorusturmaNo      : temiz(kaynak?.sorusturmaNo || dosyaCoz.sayi || ""),
    belgeSayiNo,
    belgeTarihiMetin  : tarihNokta(belgeTarih),
    belgeTarihiKisa   : matbuTarihKisa(belgeTarih),
    operasyonTarihMetin: tarihNokta(opTarih),
    sucMaddesi        : temiz(kaynak?.sucMaddesi   || ""),
    aramaSaatBaslangic: temiz(imza.aramaSaatBaslangic || "06.00"),
    aramaSaatBitis    : temiz(imza.aramaSaatBitis   || "12.00"),
    satirlar,
    sahisSayisi       : satirlar.length,
    sehirOzet         : sehirOzetUret(satirlar),
    imza
  };
}

/* ── HTML önizleme ─────────────────────────────────────────────────── */
function sahisMaddeleriHtml(veri) {
  if (!veri.satirlar.length) {
    return `<p class="ktUyari">Şahıs listesi boş. Excel'den şahıs seçin veya veri yükleyin.</p>`;
  }
  return veri.satirlar.map((s, i) => {
    const son      = i === veri.satirlar.length - 1;
    const anne     = s.anneAdi ? isimDuzenle(s.anneAdi) : "";
    const baba     = s.babaAdi ? isimDuzenle(s.babaAdi) : "";
    let ebeveyn = "";
    if (anne && baba) {
      ebeveyn = `${anne} ve ${baba}`;
    } else if (anne) {
      ebeveyn = anne;
    } else if (baba) {
      ebeveyn = baba;
    } else {
      ebeveyn = "—";
    }
    const dogum    = [s.dogumTarihi, isimDuzenle(s.dogumYeri)].filter(Boolean).join(" -");
    const oglumKizim = cinsiyetEki(s.cinsiyet);
    const adresEki = s.adresler && s.adresler.length > 1 ? "adreslerinde" : "adresinde";
    const adresStr = s.adres    ? `tespit edilen <strong>"${esc(s.adres)}"</strong> sayılı ${adresEki}` : `tespit edilen ${adresEki}`;
    const aracStr  = s.arac     ? `, üzerine kayıtlı <strong>${esc(s.arac)}</strong> marka/model aracında` : "";
    const virgul   = son ? "" : ",";
    const ek = turkceGenitifEki(s.adSoyad);
    return `<p class="ktSahisSatir"><strong>${i + 1}- ${esc(s.adSoyad)}${ek} (TCKN:${esc(s.tckn)})</strong> ${esc(ebeveyn)} ${oglumKizim} ${esc(dogum)} doğumlu olduğu, ${adresStr}${aracStr}${virgul}</p>`;
  }).join("\n");
}

export function kararTalebiHtmlUret(veri) {
  const v   = veri || kararTalebiVeriOlustur({});
  const imza = v.imza || KARAR_TALEBI_IMZA_VARSAYILAN;
  const sucEkiHesapla = (sucMaddesi) => {
    if (!sucMaddesi) return "";
    const lower = sucMaddesi.toLocaleLowerCase("tr-TR");
    if (lower.includes("suçu") || lower.includes("suçları")) return "";
    return (lower.includes(",") || lower.includes(" ve ")) ? " suçlarını" : " suçunu";
  };
  const sucEki = sucEkiHesapla(v.sucMaddesi);
  const sucStr = v.sucMaddesi ? `${esc(v.sucMaddesi)}${sucEki}` : "… suçları";
  return `
<div class="ktBelge">
  <p class="ktOrta">T.C.</p>
  <p class="ktOrta">TOKAT VALİLİĞİ</p>
  <p class="ktOrta ktBaslikSon">İl Emniyet Müdürlüğü</p>
  <table class="ktSayiTbl" cellspacing="0" cellpadding="0" role="presentation">
    <tr>
      <td class="ktSayiSol">Sayı&nbsp;&nbsp;: ${esc(v.belgeSayiNo)}</td>
      <td class="ktSayiSag">${esc(v.belgeTarihiMetin)}</td>
    </tr>
  </table>
  <p class="ktKonu">Konu&nbsp;&nbsp;: Arama, El Koyma, İnceleme,</p>
  <p class="ktKonuDevam">&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;Karar Talebi</p>
  <p class="ktAliciAra" aria-hidden="true">&nbsp;</p>
  <p class="ktAlici">${esc(v.aliciBaslik)}</p>
  <p class="ktAliciAra" aria-hidden="true">&nbsp;</p>
  <p class="ktIlgi">İlgi&nbsp;&nbsp;&nbsp;&nbsp;: ${esc(v.ilgiSavcilik)} ${esc(v.sorusturmaNo)} sayılı soruşturması</p>
  <p class="ktAliciAra" aria-hidden="true">&nbsp;</p>
  <p class="ktGiris">
    ${esc(v.savcilikYer)} Cumhuriyet Başsavcılığı koordinesinde, Siber Suçlarla Mücadele Şube Müdürlüğümüzce yürütülmekte olan ${esc(v.sorusturmaNo)} sayılı soruşturma kapsamında${v.sucMaddesi ? ` ${sucStr} işlediği değerlendirilen şüpheliler` : ""};
  </p>
  <p class="ktGiris">
    suça iştirak ettiği değerlendirilen ${esc(v.sehirOzet)} olmak üzere toplam <strong>(${v.sahisSayisi})</strong> şüpheli şahsın tespiti yapılmıştır.
  </p>
  <p class="ktGiris">
    Şube Müdürlüğümüzce yapılan istihbari, sistemsel ve arşiv araştırmaları neticesinde şüphelilerden;
  </p>
  ${sahisMaddeleriHtml(v)}
  <p class="ktAliciAra" aria-hidden="true">&nbsp;</p>
  <p class="ktTalep">
    Suç unsurlarının elde edilmesi amacı ile şüpheli şahısların; üzerlerinde, tespit edilen adreslerinde, eklentilerinde, müştemilatlarda ve tespit edilen araçlarında, adreste bulunan diğer şahısların üzerlerinde 5271 sayılı CMK'nın 116. 117. 118. 119. ve 120. maddeleri gereğince <strong>ARAMA YAPILMASI</strong>, suça ilişkin delil, dijital materyal vb. bulunması halinde CMK'nın 127. maddesi uyarınca <strong>EL KONULMASI</strong>, şüphelilere ait bilgisayar, cep telefonu, tablet, usb bellek, harici disk, hafıza kartı, mikro SD, CD, DVD, fotoğraf makinası ile bilgisayar kütükleri vb. üzerinde inceleme yapılmak üzere CMK Md.134/1 gereğince <strong>İNCELEMESİNE İZİN VERİLMESİ</strong>, şifrelerin çözülememesinden dolayı girilememesi halinde, yerinde imaj alma ve inceleme, makul sürenin üzerinde olacağı veya gizlenmiş bilgilere ulaşılamaması halinde çözümü yapılabilmesi ve gerekli kopyaların alınabilmesi için CMK Md.134/2 maddesi gereğince <strong>EL KONULMASI</strong> için ${esc(v.belgeTarihiKisa)} tarihinde saat:<strong>${esc(v.aramaSaatBaslangic)} – ${esc(v.aramaSaatBitis)}</strong> saatleri arasında gerekli arama, el koyma ve inceleme kararının talep edilmesi hususunu;
  </p>
  <p class="ktArz">Arz ederim.</p>
  <table class="ktImzaTbl" cellspacing="0" cellpadding="0" role="presentation">
    <colgroup>
      <col style="width:54%" />
      <col style="width:46%" />
    </colgroup>
    <tr>
      <td class="ktImzaBos" aria-hidden="true"></td>
      <td class="ktImzaSag">
        <p>${esc(imza.duzenleyenAdSoyad)}</p>
        <p class="ktImzaUnvan">${esc(imza.duzenleyenUnvan)}</p>
        <p>${esc(imza.duzenleyenRutbe)}</p>
      </td>
    </tr>
  </table>
  <div class="ktSavciBlok">
    <p>${esc(v.belgeTarihiKisa)}</p>
    <p>${esc(imza.savciSatir)}</p>
    <p>${esc(imza.savciUnvan)}</p>
  </div>
  <p class="ktBuro">${esc(v.belgeTarihiKisa)} Büro Memuru: ${esc(imza.buroMemuru)}</p>
</div>`;
}

/* ── CSS ───────────────────────────────────────────────────────────── */
export const kararTalebiYazdirCss = `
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
  .ktSayfa {
    width: 210mm; min-height: 297mm; box-sizing: border-box;
    margin: 0;
    padding: ${KENAR_UST} ${KENAR_SAG} ${KENAR_ALT} ${KENAR_SOL};
    background: #fff;
    box-shadow: 0 2px 14px rgba(15,23,42,0.18);
    font-family: "Times New Roman", Times, serif;
    font-size: 12pt; font-weight: 400; color: #000;
    line-height: ${SATIR_ARALIK};
  }
  .ktSayfa p, .ktSayfa td, .ktSayfa strong {
    font-family: "Times New Roman", Times, serif;
    font-size: 12pt; color: #000;
  }
  .ktBelge { box-sizing: border-box; width: 100%; }
  .ktOrta  { text-align: center; margin: 0; padding: 0; line-height: ${SATIR_ARALIK}; }
  .ktBaslikSon { margin: 0 0 3.5mm; }
  table.ktSayiTbl, table.ktImzaTbl {
    border: none !important; border-collapse: collapse;
  }
  table.ktSayiTbl td, table.ktImzaTbl td {
    border: none !important; border-width: 0 !important;
  }
  table.ktSayiTbl {
    width: 100%; margin: 0; table-layout: fixed;
  }
  .ktSayiSol { text-align: left; vertical-align: top; padding: 0; }
  .ktSayiSag { text-align: right; vertical-align: top; padding: 0; white-space: nowrap; }
  .ktKonu    { margin: 0; text-align: left; }
  .ktKonuDevam { margin: 0; text-align: left; }
  .ktAlici   { text-align: center; font-weight: 700; margin: 0; }
  .ktAliciAra { margin: 0; padding: 0; line-height: ${SATIR_ARALIK}; min-height: 1.15em; }
  .ktIlgi    { margin: 0; text-align: justify; text-justify: inter-word; }
  .ktGiris   {
    margin: 0 0 1.4mm;
    text-align: justify; text-justify: inter-word;
    text-indent: ${GIRINTI};
  }
  .ktSahisSatir {
    margin: 0 0 1.5mm 0; padding: 0;
    text-align: justify; text-justify: inter-word;
    text-indent: 0;
    line-height: ${SATIR_ARALIK};
  }
  .ktTalep {
    margin: 0; text-align: justify; text-justify: inter-word;
    text-indent: ${GIRINTI};
  }
  .ktArz {
    margin: 0; text-align: justify; text-justify: inter-word;
    text-indent: ${GIRINTI};
  }
  table.ktImzaTbl {
    width: 100%; border-collapse: collapse;
    margin: 4.2mm 0 0; table-layout: fixed;
  }
  .ktImzaBos { padding: 0; border: none; vertical-align: top; }
  .ktImzaSag {
    padding: 0; border: none; vertical-align: top;
    text-align: center; line-height: ${SATIR_ARALIK};
  }
  .ktImzaSag p { margin: 0; padding: 0; text-align: center; }
  .ktImzaUnvan { white-space: nowrap; }
  .ktSavciBlok { margin: 18mm 0 0; text-align: center; line-height: ${SATIR_ARALIK}; }
  .ktSavciBlok p { margin: 0; padding: 0; text-align: center; }
  .ktBuro { margin: 18mm 0 0; text-align: left; }
  .ktUyari { color: #b45309; font-weight: 600; }
`;

/* ── HTML kabuk ────────────────────────────────────────────────────── */
function htmlKabuk(baslik, govde) {
  return `<!DOCTYPE html>
<html lang="tr">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <title>${esc(baslik)}</title>
  <style>${kararTalebiYazdirCss}</style>
</head>
<body>
  ${govde}
</body>
</html>`;
}

export function kararTalebiOnizlemeHtml(veri) {
  const v = veri || kararTalebiVeriOlustur({});
  return htmlKabuk(
    "Karar Talebi",
    `<div class="ktSayfa">${kararTalebiHtmlUret(v)}</div>`
  );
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
    text   : text == null ? "" : String(text),
    font   : DOCX_FONT,
    size   : DOCX_SIZE,
    bold   : !!opts.bold,
    color  : opts.color || DOCX_BLACK,
    underline: opts.underline ? { type: UnderlineType.SINGLE } : undefined
  });
}

function parag(children, opts = {}) {
  const runs = Array.isArray(children)
    ? children
    : [run(children, { bold: opts.bold })];
  return new Paragraph({
    alignment : opts.align || AlignmentType.LEFT,
    spacing   : { before: opts.before ?? 0, after: opts.after ?? 0, line: opts.line ?? 276 },
    indent    : opts.indent,
    children  : runs
  });
}

function sayiTarihTablosu(sayiNo, tarihMetin) {
  return new Table({
    width: { size: 10000, type: WidthType.DXA },
    rows: [new TableRow({
      children: [
        new TableCell({
          width  : { size: 5500, type: WidthType.DXA },
          borders: DOCX_BORDER_NONE,
          children: [parag(`Sayı  : ${sayiNo}`)]
        }),
        new TableCell({
          width  : { size: 4500, type: WidthType.DXA },
          borders: DOCX_BORDER_NONE,
          children: [parag(tarihMetin, { align: AlignmentType.RIGHT })]
        })
      ]
    })]
  });
}

export async function kararTalebiWordIndir(veri, dosyaAdi) {
  const v    = veri || kararTalebiVeriOlustur({});
  const imza = v.imza || KARAR_TALEBI_IMZA_VARSAYILAN;
  const p    = []; /* paragraf listesi */

  /* Başlık */
  p.push(parag("T.C.",            { align: AlignmentType.CENTER }));
  p.push(parag("TOKAT VALİLİĞİ", { align: AlignmentType.CENTER }));
  p.push(parag("İl Emniyet Müdürlüğü", { align: AlignmentType.CENTER, after: 200 }));

  /* Sayı – Tarih */
  p.push(sayiTarihTablosu(v.belgeSayiNo, v.belgeTarihiMetin));

  /* Konu */
  p.push(parag("Konu  : Arama, El Koyma, İnceleme,"));
  p.push(parag("           Karar Talebi", { after: 0 }));
  p.push(parag(" ", { align: AlignmentType.CENTER, after: 200 }));

  /* Alıcı */
  p.push(parag(v.aliciBaslik, { align: AlignmentType.CENTER, bold: true, after: 0 }));
  p.push(parag(" ", { align: AlignmentType.CENTER, after: 200 }));

  /* İlgi */
  p.push(parag(
    `İlgi\t: ${v.ilgiSavcilik} ${v.sorusturmaNo} sayılı soruşturması`,
    { align: AlignmentType.JUSTIFIED, after: 200 }
  ));

  /* Giriş paragrafı */
  p.push(
    v.sucMaddesi
      ? new Paragraph({
          alignment: AlignmentType.JUSTIFIED,
          spacing  : { before: 0, after: 100, line: 276 },
          indent   : { firstLine: 567 },
          children : [
            run(`${v.savcilikYer} Cumhuriyet Başsavcılığı koordinesinde, Siber Suçlarla Mücadele Şube Müdürlüğümüzce yürütülmekte olan ${v.sorusturmaNo} sayılı soruşturma kapsamında `),
            run(v.sucMaddesi, { bold: false }),
            run((() => {
              const lower = v.sucMaddesi.toLocaleLowerCase("tr-TR");
              const ek = (lower.includes("suçu") || lower.includes("suçları")) ? "" : (lower.includes(",") || lower.includes(" ve ")) ? " suçlarını" : " suçunu";
              return `${ek} işlediği değerlendirilen şüpheliler;`;
            })())
          ]
        })
      : parag(
          `${v.savcilikYer} Cumhuriyet Başsavcılığı koordinesinde, Siber Suçlarla Mücadele Şube Müdürlüğümüzce yürütülmekte olan ${v.sorusturmaNo} sayılı soruşturma kapsamında;`,
          { align: AlignmentType.JUSTIFIED, indent: { firstLine: 567 }, after: 100 }
        )
  );
  p.push(parag(
    `suça iştirak ettiği değerlendirilen ${v.sehirOzet} olmak üzere toplam (${v.sahisSayisi}) şüpheli şahsın tespiti yapılmıştır.`,
    { align: AlignmentType.JUSTIFIED, indent: { firstLine: 567 }, after: 100 }
  ));
  p.push(parag(
    `Şube Müdürlüğümüzce yapılan istihbari, sistemsel ve arşiv araştırmaları neticesinde şüphelilerden;`,
    { align: AlignmentType.JUSTIFIED, indent: { firstLine: 567 }, after: 100 }
  ));

  /* Şahıs maddeleri */
  if (!v.satirlar.length) {
    p.push(parag("(Şahıs listesi boş.)"));
  } else {
    v.satirlar.forEach((s, i) => {
      const son      = i === v.satirlar.length - 1;
      const anne     = s.anneAdi ? isimDuzenle(s.anneAdi) : "";
      const baba     = s.babaAdi ? isimDuzenle(s.babaAdi) : "";
      let ebeveyn = "";
      if (anne && baba) {
        ebeveyn = `${anne} ve ${baba}`;
      } else if (anne) {
        ebeveyn = anne;
      } else if (baba) {
        ebeveyn = baba;
      } else {
        ebeveyn = "—";
      }
      const dogum    = [s.dogumTarihi, isimDuzenle(s.dogumYeri)].filter(Boolean).join(" -");
      const oglumKizim = cinsiyetEki(s.cinsiyet);
      const virgul   = son ? "" : ",";
      const ek = turkceGenitifEki(s.adSoyad);
      const children = [
        run(`${i + 1}- `, { bold: true }),
        run(`${s.adSoyad}${ek} (TCKN:${s.tckn})`, { bold: true }),
        run(` ${ebeveyn} ${oglumKizim} ${dogum} doğumlu olduğu, `)
      ];

      const adresEki = s.adresler && s.adresler.length > 1 ? "adreslerinde" : "adresinde";
      if (s.adres) {
        children.push(run("tespit edilen "));
        children.push(run(`"${s.adres}"`, { bold: true }));
        children.push(run(` sayılı ${adresEki}`));
      } else {
        children.push(run(`tespit edilen ${adresEki}`));
      }

      if (s.arac) {
        children.push(run(", üzerine kayıtlı "));
        children.push(run(`${s.arac}`, { bold: true }));
        children.push(run(" marka/model aracında"));
      }

      if (virgul) {
        children.push(run(virgul));
      }

      p.push(new Paragraph({
        alignment: AlignmentType.JUSTIFIED,
        spacing  : { before: 40, after: 0, line: 276 },
        indent   : { firstLine: 0 },
        children
      }));
    });
  }

  /* Talep paragrafı */
  p.push(new Paragraph({
    alignment: AlignmentType.JUSTIFIED,
    spacing  : { before: 100, after: 0, line: 276 },
    indent   : { firstLine: 567 },
    children : [
      run("Suç unsurlarının elde edilmesi amacı ile şüpheli şahısların; üzerlerinde, tespit edilen adreslerinde, eklentilerinde, müştemilatlarda ve tespit edilen araçlarında, adreste bulunan diğer şahısların üzerlerinde 5271 sayılı CMK'nın 116. 117. 118. 119. ve 120. maddeleri gereğince "),
      run("ARAMA YAPILMASI", { bold: true }),
      run(", suça ilişkin delil, dijital materyal vb. bulunması halinde CMK'nın 127. maddesi uyarınca "),
      run("EL KONULMASI", { bold: true }),
      run(", şüphelilere ait bilgisayar, cep telefonu, tablet, usb bellek, harici disk, hafıza kartı, mikro SD, CD, DVD, fotoğraf makinası ile bilgisayar kütükleri vb. üzerinde inceleme yapılmak üzere CMK Md.134/1 gereğince "),
      run("İNCELEMESİNE İZİN VERİLMESİ", { bold: true }),
      run(", şifrelerin çözülememesinden dolayı girilememesi halinde, yerinde imaj alma ve inceleme, makul sürenin üzerinde olacağı veya gizlenmiş bilgilere ulaşılamaması halinde çözümü yapılabilmesi ve gerekli kopyaların alınabilmesi için CMK Md.134/2 maddesi gereğince "),
      run("EL KONULMASI", { bold: true }),
      run(` için ${v.belgeTarihiKisa} tarihinde saat:`),
      run(`${v.aramaSaatBaslangic} – ${v.aramaSaatBitis}`, { bold: true }),
      run(" saatleri arasında gerekli arama, el koyma ve inceleme kararının talep edilmesi hususunu;")
    ]
  }));

  p.push(parag("Arz ederim.", {
    align : AlignmentType.JUSTIFIED,
    indent: { firstLine: 567 },
    after : 0
  }));

  /* İmza */
  const solGirinti = Math.floor((DOCX_PAGE_W - DOCX_MARGIN_LEFT - DOCX_MARGIN_RIGHT) * 0.54);
  [imza.duzenleyenAdSoyad, imza.duzenleyenUnvan, imza.duzenleyenRutbe].forEach((satir, i, arr) => {
    p.push(parag(satir, {
      align : AlignmentType.CENTER,
      indent: { left: solGirinti },
      after : i === arr.length - 1 ? 400 : 0
    }));
  });

  /* Savcı bloğu */
  p.push(parag(""), p.push(parag("")), p.push(parag("")));
  p.push(parag(v.belgeTarihiKisa, { align: AlignmentType.CENTER }));
  p.push(parag(imza.savciSatir,   { align: AlignmentType.CENTER }));
  p.push(parag(imza.savciUnvan,   { align: AlignmentType.CENTER, after: 120 }));

  p.push(parag(""), p.push(parag("")), p.push(parag("")));
  p.push(parag(`${v.belgeTarihiKisa} Büro Memuru: ${imza.buroMemuru}`));

  const doc = new Document({
    styles: {
      default: {
        document: { run: { font: DOCX_FONT, size: DOCX_SIZE, color: DOCX_BLACK } }
      }
    },
    sections: [{
      properties: {
        page: {
          size: {
            width: DOCX_PAGE_W, height: DOCX_PAGE_H,
            orientation: PageOrientation.PORTRAIT
          },
          margin: {
            top   : DOCX_MARGIN_TOP,    right : DOCX_MARGIN_RIGHT,
            bottom: DOCX_MARGIN_BOTTOM, left  : DOCX_MARGIN_LEFT
          }
        }
      },
      children: p.filter(Boolean)
    }]
  });

  const blob    = await Packer.toBlob(doc);
  const guvenli = docxIndirmeDosyaAdi(dosyaAdi, () =>
    indirmeDosyaAdiOlustur(
      { kayitEtiketi: "KARAR TALEBİ", dosyaNo: v.dosyaNo || "Dosyasız", kayitTarihi: new Date().toISOString() },
      { ek: "Arama El Koyma Karar Talebi", uzanti: ".docx" }
    )
  );
  const url = URL.createObjectURL(blob);
  const a   = document.createElement("a");
  a.href = url;
  a.download = guvenli;
  document.body.appendChild(a);
  a.click();
  a.remove();
  URL.revokeObjectURL(url);
}
