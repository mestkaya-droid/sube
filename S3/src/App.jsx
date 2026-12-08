import { useMemo, useState, useRef, useEffect, useCallback, Fragment, lazy, Suspense } from "react";

import {
  syncBaslat,
  syncKullaniciAdiGuncelle,
  syncKullaniciListesiCallbackAyarla,
  syncBaglantıDurumCallbackAyarla,
  syncTamYenileCallbackAyarla,
  syncSurumBilgisiCallbackAyarla,
  syncSurumSorgula,
  syncBagliMi,
  syncGuncellemePaketiCallbackAyarla,
  syncGuncellemePaketiTalebi,
  syncDurdur,
  syncKullaniciAdi,
  anaPcMi,
  syncGenelIstatistikTetikle
} from "./syncClient.js";
import {
  isAdmin,
  adminCikisYap,
  getYetkiAyarlari,
  setYetkiAyarlari,
  oturumRolunuHesapla,
  oturumDurumunuYenile,
  ozelKullaniciBul,
  ozelKullanicilariOku,
  ozelKullanicilariBirlestir,
  ozelKullanicilariHazirla,
  sabitKullaniciMi,
  kullaniciAdiNorm
} from "./yetkiSistemi.js";
import {
  SYNC_ANAHTAR_OPERASYON,
  SYNC_ANAHTAR_MAHKEME,
  SYNC_ANAHTAR_S_FORMU,
  SYNC_ANAHTAR_S_FORMU_PDF,
  SYNC_ANAHTAR_GENEL_AKTARIM,
  SYNC_ANAHTAR_GENEL_EXCEL,
  SYNC_ANAHTAR_GENEL_DUZENLEME,
  SYNC_ANAHTAR_AKTIF_OPERASYON_EDIT
} from "./syncArsivAnahtarlari.js";
import {
  COKLU_DOSYA_TUMU,
  yeniCokluDosyaOturumu,
  cokluDosyaOturumMetaGuncelle,
  cokluDosyaOrtakSupheliHaritasi,
  cokluDosyaOrtakSupheliDigerEtiketler,
  cokluDosyaBenzersizSatirlar,
  cokluDosyaTumuToplamSupheli,
  cokluDosyaOturumSatirlariniHazirla,
  cokluDosyaOturumlarSatirIdleriniHazirla,
  tcknTemizle
} from "./cokluDosyaTakip.js";
import {
  EK_GOZALTI_IMZA_VARSAYILAN,
  ekGozaltiVeriOlustur,
  ekGozaltiOnizlemeHtml,
  ekGozaltiTebligOnizlemeHtml,
  ekGozaltiWordIndir,
  ekGozaltiTebligWordIndir
} from "./ekGozaltiUzatma.js";
import {
  KARAR_TALEBI_IMZA_VARSAYILAN,
  kararTalebiVeriOlustur,
  kararTalebiOnizlemeHtml,
  kararTalebiWordIndir
} from "./kararTalebi.js";
import {
  SIG_IMZA_VARSAYILAN,
  sigVeriOlustur,
  sigOnizlemeHtml,
  sigWordIndir
} from "./savciIlkGozalti.js";
import {
  tarihSaatSaniyeGoster,
  indirmeDosyaAdiOlustur,
  savcilikDosyaNoMetni
} from "./kutuphaneDosyaAdi.js";
import { KutuphaneSavcilikSelect } from "./KutuphaneSavcilikSelect.jsx";
import {
  kutuphaneSavcilikRenkHaritasiOlustur,
  kutuphaneSavcilikSatirKutuStili
} from "./kutuphaneSavcilikRenk.js";
import * as XLSX from "xlsx";
import html2canvas from "html2canvas";
import { jsPDF } from "jspdf";
import JSZip from "jszip";
import {
  Document as DocxDocument,
  Packer as DocxPacker,
  Paragraph as DocxParagraph,
  TextRun as DocxTextRun,
  AlignmentType as DocxAlignment,
  Header as DocxHeader,
  Table as DocxTable,
  TableRow as DocxTableRow,
  TableCell as DocxTableCell,
  TableLayoutType as DocxTableLayout,
  WidthType as DocxWidthType,
  BorderStyle as DocxBorderStyle,
  VerticalAlign as DocxVerticalAlign,
  PageOrientation as DocxPageOrientation,
  LineRuleType as DocxLineRule
} from "docx";
import {
  sFormuOzetHtmlHazirla,
  sFormuOzetHtmlTemizle,
  sFormuOzetWordHtmldenTemizle,
  sFormuOzetDuzMetindenHtml,
  sFormuOzetHtmlParagrafRunleri,
  sFormuOzetHtmlYazdirGovde,
  sFormuOzetPasteIcerikEkle
} from "./sFormuOzetZenginMetin.js";
import {
  sFormuPdfDosyasindanFormCikar,
  sFormuPdfFormuYeterliMi,
  tumSFormuPdfArsivKayitlari,
  sFormuPdfArsiveEkle,
  sFormuPdfArsivdenSil,
  sFormuPdfArsivKaydiniGuncelle,
  sFormuPdfArsivBlobuOlustur,
  sFormuPdfArsivSenkronDegerindenYukle
} from "./sFormuPdfArsiv.js";
import {
  genelIstatistikArsivTohumuKopyala,
  genelIstatistikEskiKaliciArsivSatiriMi,
  genelIstatistikKokuArsivSatiriMi,
  genelIstatistikKorumaliArsivSatiriMi,
  genelIstatistikSatirArsiveIsaretle
} from "./genelIstatistikArsivBaslangic.js";
import { version as UYGULAMA_SURUMU } from "../package.json";
import { UYGULAMA_SURUM_NOTLARI } from "./uygulamaSurumu.js";
const WordExcelAktarim = lazy(() =>
  import("./WordExcelAktarim.jsx").then((m) => ({ default: m.WordExcelAktarim }))
);
const PdfKisiKartiModal = lazy(() => import("./PdfKisiKartiModal.jsx"));
const NcmecRaporAnaliz = lazy(() => import("./NcmecRaporAnaliz.jsx"));
const OtelBirliktelikAnalizi = lazy(() =>
  import("./OtelBirliktelikAnalizi.jsx").then((m) => ({ default: m.OtelBirliktelikAnalizi }))
);

function ModulYukleniyor({ modulAdi = "Modül" }) {
  return (
    <div style={{
      display: "flex",
      flexDirection: "column",
      alignItems: "center",
      justifyContent: "center",
      minHeight: "45vh",
      gap: 16,
      color: "#475569"
    }}>
      <div style={{
        width: 42,
        height: 42,
        border: "4px solid #cbd5e1",
        borderTopColor: "#3b82f6",
        borderRadius: "50%",
        animation: "spin 0.9s linear infinite"
      }} />
      <div style={{ fontSize: 15, fontWeight: 600 }}>
        {modulAdi} yükleniyor...
      </div>
      <div style={{ fontSize: 12, color: "#94a3b8" }}>
        Lütfen bekleyin, gerekli kütüphaneler belleğe alınıyor.
      </div>
    </div>
  );
}


/**
 * Excel dosyası bazen yeni sütunu "kullanılan aralık" (!ref) dışında bırakır; SheetJS o sütunu okumaz.
 * İlk satırdaki görünen başlıklara göre aralığı genişletir (ör. SAVCILIK-DOSYA NUMARASI kolonu).
 */
function worksheetRefIlkBaslikSatirinaGoreGenislet(ws) {
  if (ws == null || ws["!ref"] == null) return ws;
  const d = XLSX.utils.decode_range(ws["!ref"]);

  // Başlıkların olma ihtimali yüksek olan satırı bul (en çok kolon ismine benzeyen hücre barındıran satır)
  let bestRowIndex = d.s.r;
  let maxMatchedHeaders = 0;

  const headerKeywords = ["SIRA", "NO", "OPERASYON", "SUÇ", "SUC", "MADDES", "BÜRO", "BURO", "SORUŞTURMA", "SORUSTURMA", "ŞÜPHEL", "SUPHEL", "YAKALAN", "TUTUK", "TARİH", "TARIH"];

  for (let r = d.s.r; r <= Math.min(d.e.r, d.s.r + 15); r++) {
    let matchedCount = 0;
    for (let c = d.s.c; c <= d.e.c; c++) {
      const cell = ws[XLSX.utils.encode_cell({ r, c })];
      if (cell && cell.v) {
        const val = String(cell.v).trim().toUpperCase();
        if (headerKeywords.some(k => val.includes(k))) matchedCount++;
      }
    }
    if (matchedCount > maxMatchedHeaders) {
      maxMatchedHeaders = matchedCount;
      bestRowIndex = r;
    }
  }

  // Başlangıç satırını bulduğumuz en iyi satıra kaydır
  d.s.r = bestRowIndex;

  let sonC = d.e.c;
  const maxTara = Math.max(d.e.c + 120, 200);
  for (let c = d.s.c; c <= maxTara; c += 1) {
    const addr = XLSX.utils.encode_cell({ r: bestRowIndex, c });
    const cell = ws[addr];
    if (!cell) continue;
    const yazi =
      cell.w != null && String(cell.w).trim() !== ""
        ? String(cell.w).trim()
        : cell.v != null && String(cell.v).trim() !== ""
          ? String(cell.v).trim()
          : "";
    if (yazi) sonC = Math.max(sonC, c);
  }
  if (sonC > d.e.c) d.e.c = sonC;

  ws["!ref"] = XLSX.utils.encode_range(d);
  return ws;
}

function parseExcelArrayBuffer(buffer) {
  const workbook = XLSX.read(buffer, { type: "array" });
  let worksheet = workbook.Sheets[workbook.SheetNames[0]];
  worksheet = worksheetRefIlkBaslikSatirinaGoreGenislet(worksheet);
  // raw:true → tarih hücreleri string'e çevrilmez, Excel serial sayısı olarak gelir
  const jsonRows = XLSX.utils.sheet_to_json(worksheet, { defval: "", raw: true });
  let kolonlar = [...new Set(jsonRows.flatMap((row) => Object.keys(row)))];
  if (kolonlar.length === 0) {
    const ilkSatir = XLSX.utils.sheet_to_json(worksheet, { header: 1, defval: "" })[0];
    if (ilkSatir && ilkSatir.length > 0) {
      kolonlar = ilkSatir.map((hucre, indeks) =>
        hucre != null && String(hucre).trim() !== "" ? String(hucre).trim() : `__EMPTY_${indeks}`
      );
    }
  }
  return { jsonRows, kolonlar };
}

const MENULER = [
  { id: "ana_sayfa", ad: "Ana Sayfa" },
  { id: "op_matbuu_form", ad: "Op. Matbuu Form" },
  { id: "karar_talebi_savci", ad: "Karar Talebi" },
  { id: "savci_ilk_gozalti", ad: "Savcı İlk Gözaltı İşlemleri" },
  { id: "bankacilik_nakit", ad: "Operasyon ve Materyal Takip" },
  { id: "mahkeme_durumu_takip", ad: "Mahkeme Durumu Takip" },
  { id: "daire_o_ve_s_formlari", ad: "Daire O ve S Formları" },
  { id: "baglanti_analizi", ad: "Genel İstatistik" },
  { id: "ncmec_rapor", ad: "NCMEC Rapor Analizi" },
  { id: "pdf_kisi_karti", ad: "Pdf'den Kişi Kartı Oluştur" },
  { id: "word_excel_aktarim", ad: "Word'den Excel'e" },
  { id: "destek", ad: "Otel Birlikteliği Analizi" }
];

const GENEL_ISTATISTIK_KOLONLARI = [
  "SIRA NO",
  "OPERASYON ADI-KODU",
  "OPERASYON TARİHİ",
  "OPERASYON ŞEKLİ",
  "SUÇ MADDESİ",
  "SUÇ ŞUBE BÜROSU",
  "İSTATİSTİĞE DAHİL EDİLEN BÜROSU",
  "SORUŞTURMA NO",
  "SUÇ NO",
  "ŞÜPHELİ SAYISI",
  "YAKALANAN",
  "TUTUKLU",
  "ADLİ KONTROL EV HAPSİ",
  "ADLİ KONTROL YURTDIŞI İMZA",
  "SERBEST",
  "KONUSU",
  "ÖRGÜTLÜ DURUMU",
  "TCK 135 UYGULANAN ŞAHIS SAYISI",
  "DÜZENLEME TARİHÇESİ"
];

const GENEL_ISTATISTIK_EXCEL_STORAGE_KEY = "genel_istatistik_excel_satirlari_v1";
const GENEL_ISTATISTIK_EXCEL_MUKERRER_TEMIZLIK_KEY = "genel_istatistik_excel_mukerrer_temizlendi_v1";
const GENEL_ISTATISTIK_TOHUM_DUZELTME_KEY = "genel_istatistik_tohum_duzeltme_v6";
const GENEL_ISTATISTIK_ADLI_KONTROL_AYRIM_KEY = "genel_istatistik_adli_kontrol_ayrim_v1";
const GENEL_ISTATISTIK_TABLO_DUZENLEME_STORAGE_KEY = "genel_istatistik_tablo_duzenlemeleri_v1";
const GENEL_ISTATISTIK_TABLO_ISLEM_KOLONU = "__ISLEMLER__";

/** Excel sütun başlığı → App iç alan adı (camelCase) dönüşüm haritası */
const GENEL_ISTATISTIK_EXCEL_ALAN_HARITASI = {
  "SIRA NO": "siraNo",
  "OPERASYON ADI-KODU": "operasyonAdiKodu",
  "OPERASYON TARİHİ": "operasyonTarihi",
  "OPERASYON ŞEKLİ": "operasyonSekli",
  "SUÇ MADDESİ": "sucMaddesi",
  "SUÇ ŞUBE BÜROSU": "sucSubeBurosu",
  "İSTATİSTİĞE DAHİL EDİLEN BÜROSU": "istatistigeDahilEdilenBurosu",
  "SORUŞTURMA NO": "sorusturmaNo",
  "SUÇ NO": "sucNo",
  "ŞÜPHELİ SAYISI": "supheliSayisi",
  "YAKALANAN": "yakalanan",
  "TUTUKLU": "tutuklu",
  "ADLİ KONTROL EV HAPSİ": "adliKontrolEvHapsi",
  "ADLİ KONTROL YURTDIŞI İMZA": "adliKontrolYurtdisiImza",
  "SERBEST": "serbest",
  "KONUSU": "konusu",
  "KONUSU (RUMUZ)": "konusu",
  "ÖRGÜTLÜ DURUMU": "orgutluDurumu",
  "TCK 135 UYGULANAN ŞAHIS SAYISI": "tck135UygulananSahisSayisi",
  "DÜZENLEME TARİHÇESİ": "duzenlemeTarihcesi"
};

/** Sunucudan gelen Excel satırını App'in iç alan adlarına (camelCase) dönüştürür */
function genelIstatistikExcelSatiriCevir(excelSatir) {
  const cikti = {};
  for (const [baslik, deger] of Object.entries(excelSatir)) {
    const alanAdi = GENEL_ISTATISTIK_EXCEL_ALAN_HARITASI[baslik];
    if (alanAdi) {
      cikti[alanAdi] = deger;
    }
  }
  return cikti;
}



const GENEL_ISTATISTIK_KOLON_BASLIKLARI = {
  KONUSU: "KONUSU (RUMUZ)"
};

function genelIstatistikTabloBaslikMetni(kolon) {
  return GENEL_ISTATISTIK_KOLON_BASLIKLARI[kolon] ?? kolon;
}

function genelIstatistikTabloBaslikIcerigi(kolon) {
  if (kolon === "OPERASYON ADI-KODU") {
    return (
      <>
        OPERASYON
        <br />
        ADI-KODU
      </>
    );
  }
  if (kolon === "SUÇ ŞUBE BÜROSU") {
    return (
      <>
        SUÇ ŞUBE
        <br />
        BÜROSU
      </>
    );
  }
  if (kolon === "İSTATİSTİĞE DAHİL EDİLEN BÜROSU") {
    return (
      <>
        İSTATİSTİĞE DAHİL
        <br />
        EDİLEN BÜROSU
      </>
    );
  }
  if (kolon === "ŞÜPHELİ SAYISI") {
    return (
      <>
        ŞÜPHELİ
        <br />
        SAYISI
      </>
    );
  }
  if (kolon === "KONUSU") {
    return (
      <>
        KONUSU
        <br />
        (RUMUZ)
      </>
    );
  }
  if (kolon === "TCK 135 UYGULANAN ŞAHIS SAYISI") {
    return (
      <>
        TCK 135 UYGULANAN
        <br />
        ŞAHIS SAYISI
      </>
    );
  }
  if (kolon === "ADLİ KONTROL EV HAPSİ") {
    return (
      <>
        ADLİ KONTROL
        <br />
        EV HAPSİ
      </>
    );
  }
  if (kolon === "ADLİ KONTROL YURTDIŞI İMZA") {
    return (
      <>
        ADLİ KONTROL
        <br />
        YURTDIŞI İMZA
      </>
    );
  }
  return genelIstatistikTabloBaslikMetni(kolon);
}

function genelIstatistikExcelBaslikleri() {
  return GENEL_ISTATISTIK_KOLONLARI.map((kolon) => genelIstatistikTabloBaslikMetni(kolon));
}

/** Ekran tablosu ile aynı sütun genişlikleri (px) — Excel dışa aktarımda kullanılır. */
const GENEL_ISTATISTIK_TABLO_KOLON_GENISLIK_PX = {
  "SIRA NO": 58,
  "OPERASYON ADI-KODU": 164,
  "OPERASYON TARİHİ": 116,
  "OPERASYON ŞEKLİ": 100,
  "SUÇ MADDESİ": 300,
  "SUÇ ŞUBE BÜROSU": 178,
  "İSTATİSTİĞE DAHİL EDİLEN BÜROSU": 124,
  "SORUŞTURMA NO": 168,
  "SUÇ NO": 108,
  "ŞÜPHELİ SAYISI": 68,
  YAKALANAN: 64,
  TUTUKLU: 64,
  "ADLİ KONTROL EV HAPSİ": 64,
  "ADLİ KONTROL YURTDIŞI İMZA": 64,
  SERBEST: 64,
  KONUSU: 330,
  "ÖRGÜTLÜ DURUMU": 142,
  "TCK 135 UYGULANAN ŞAHIS SAYISI": 96,
  "DÜZENLEME TARİHÇESİ": 250
};

function genelIstatistikExcelBaslikHucreMetni(kolon) {
  const cokSatir = {
    "OPERASYON ADI-KODU": "OPERASYON\nADI-KODU",
    "SUÇ ŞUBE BÜROSU": "SUÇ ŞUBE\nBÜROSU",
    "İSTATİSTİĞE DAHİL EDİLEN BÜROSU": "İSTATİSTİĞE DAHİL\nEDİLEN BÜROSU",
    "ŞÜPHELİ SAYISI": "ŞÜPHELİ\nSAYISI",
    KONUSU: "KONUSU\n(RUMUZ)",
    "TCK 135 UYGULANAN ŞAHIS SAYISI": "TCK 135 UYGULANAN\nŞAHIS SAYISI",
    "ADLİ KONTROL EV HAPSİ": "ADLİ KONTROL\nEV HAPSİ",
    "ADLİ KONTROL YURTDIŞI İMZA": "ADLİ KONTROL\nYURTDIŞI İMZA"
  };
  return cokSatir[kolon] ?? genelIstatistikTabloBaslikMetni(kolon);
}

function excelSutunGenisligiPxden(px) {
  return Math.max(6, Math.round((Number(px) - 5) / 7));
}

async function genelIstatistikTabloExcelIndir(satirlar) {
  const liste = Array.isArray(satirlar) ? satirlar : [];
  if (!liste.length) {
    alert("İndirilecek tablo satırı yok.");
    return;
  }
  try {
    const ExcelJSImport = await import("exceljs");
    const ExcelJS = ExcelJSImport.default ?? ExcelJSImport;
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet("Genel İstatistik", {
      views: [{ state: "frozen", ySplit: 5 }]
    });
    ws.pageSetup = {
      paperSize: 9,
      orientation: "landscape",
      fitToPage: false,
      margins: { left: 0.25, right: 0.25, top: 0.4, bottom: 0.4, header: 0.2, footer: 0.2 }
    };

    const basliklar = GENEL_ISTATISTIK_KOLONLARI.map((kolon) => genelIstatistikExcelBaslikHucreMetni(kolon));
    const sirali = liste.slice().sort(genelIstatistikOperasyonKoduKiyaslama);
    const veriSatirlari = sirali.map((satir, satirIdx) =>
      GENEL_ISTATISTIK_KOLONLARI.map((kolon) => {
        const deger = genelIstatistikTabloHucreDegeri(kolon, satir, satirIdx);
        return deger == null ? "" : String(deger);
      })
    );
    const widths = GENEL_ISTATISTIK_KOLONLARI.map((kolon) =>
      excelSutunGenisligiPxden(GENEL_ISTATISTIK_TABLO_KOLON_GENISLIK_PX[kolon] ?? 100)
    );

    const parseSayi = (ham) => {
      const n = Number(String(ham ?? "").replace(/[^\d]/g, ""));
      return Number.isFinite(n) ? n : 0;
    };
    const toplamAlan = (alan) =>
      liste.reduce((toplam, satir) => toplam + parseSayi(satir?.[alan]), 0);

    const ozet = {
      operasyon: liste.length,
      supheli: toplamAlan("supheliSayisi"),
      yakalanan: toplamAlan("yakalanan"),
      tutuklu: toplamAlan("tutuklu"),
      evHapsi: toplamAlan("adliKontrolEvHapsi"),
      yurtdisi: toplamAlan("adliKontrolYurtdisiImza"),
      serbest: toplamAlan("serbest"),
      tck135: toplamAlan("tck135UygulananSahisSayisi")
    };

    ws.mergeCells("A1:H1");
    const titleCell = ws.getCell("A1");
    titleCell.value = "İSTATİSTİK ÖZETİ";
    titleCell.font = { bold: true, size: 14, color: { argb: "FF1E88E5" } };
    titleCell.alignment = { vertical: "middle", horizontal: "left" };
    ws.getRow(1).height = 25;

    ws.getRow(2).height = 28;
    ws.getRow(3).height = 28;

    const cellsToStyle = [
      { labelCell: "A2", valueCell: "B2", label: "GERÇEKLEŞEN OPERASYON SAYISI", value: ozet.operasyon, bg: "FF1E88E5", fg: "FFFFFFFF" },
      { labelCell: "C2", valueCell: "D2", label: "ŞÜPHELİ SAYISI", value: ozet.supheli, bg: "FFE3F2FD", fg: "FF0D47A1" },
      { labelCell: "E2", valueCell: "F2", label: "YAKALANAN", value: ozet.yakalanan, bg: "FFE8F5E9", fg: "FF1B5E20" },
      { labelCell: "G2", valueCell: "H2", label: "TUTUKLU", value: ozet.tutuklu, bg: "FFFFEBEE", fg: "FFB71C1C" },
      { labelCell: "A3", valueCell: "B3", label: "ADLİ KONTROL EV HAPSİ", value: ozet.evHapsi, bg: "FFFFF3E0", fg: "FFE65100" },
      { labelCell: "C3", valueCell: "D3", label: "ADLİ KONTROL YURTDIŞI İMZA", value: ozet.yurtdisi, bg: "FFFFF8E1", fg: "FFF57F17" },
      { labelCell: "E3", valueCell: "F3", label: "SERBEST", value: ozet.serbest, bg: "FFE8F5E9", fg: "FF1B5E20" },
      { labelCell: "G3", valueCell: "H3", label: "TCK 135 UYGULANAN", value: ozet.tck135, bg: "FFF3E5F5", fg: "FF4A148C" }
    ];

    cellsToStyle.forEach(item => {
      // Label Cell
      const lCell = ws.getCell(item.labelCell);
      lCell.value = item.label;
      lCell.font = { bold: true, size: 11, color: { argb: item.fg } };
      lCell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: item.bg } };
      lCell.alignment = { vertical: "middle", horizontal: "right", wrapText: true };
      lCell.border = {
        top: { style: "thin", color: { argb: "FFCCCCCC" } },
        left: { style: "thin", color: { argb: "FFCCCCCC" } },
        bottom: { style: "thin", color: { argb: "FFCCCCCC" } }
      };

      // Value Cell
      const vCell = ws.getCell(item.valueCell);
      vCell.value = item.value;
      vCell.font = { bold: true, size: 12, color: { argb: item.fg } };
      vCell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: item.bg } };
      vCell.alignment = { vertical: "middle", horizontal: "left" };
      vCell.border = {
        top: { style: "thin", color: { argb: "FFCCCCCC" } },
        right: { style: "thin", color: { argb: "FFCCCCCC" } },
        bottom: { style: "thin", color: { argb: "FFCCCCCC" } }
      };
    });

    ws.getRow(4).height = 10;

    ws.addRow(basliklar);
    const baslikSatiri = ws.getRow(5);
    baslikSatiri.font = { bold: true, color: { argb: "FFF8FBFF" }, name: "Calibri", size: 11 };
    const baslikDolgu = { type: "pattern", pattern: "solid", fgColor: { argb: "FF6AA3DE" } };
    baslikSatiri.height = Math.min(
      52,
      Math.max(
        28,
        basliklar.reduce(
          (m, baslik, idx) => Math.max(m, excelHucreSarmaSatirSayisi(baslik, widths[idx])),
          2
        ) * 14
      )
    );
    baslikSatiri.eachCell({ includeEmpty: true }, (cell, colNumber) => {
      if (colNumber > GENEL_ISTATISTIK_KOLONLARI.length) return;
      cell.fill = baslikDolgu;
      cell.alignment = { vertical: "middle", horizontal: "center", wrapText: true };
      cell.border = {
        bottom: { style: "medium", color: { argb: "FF4A7DB8" } },
        right: { style: "thin", color: { argb: "FF5B8FC9" } }
      };
    });

    veriSatirlari.forEach((satir) => ws.addRow(satir));
    ws.columns = widths.map((w) => ({ width: w }));

    for (let r = 6; r <= veriSatirlari.length + 5; r += 1) {
      const row = ws.getRow(r);
      row.eachCell({ includeEmpty: true }, (cell, colNumber) => {
        if (colNumber > GENEL_ISTATISTIK_KOLONLARI.length) return;
        const kolon = GENEL_ISTATISTIK_KOLONLARI[colNumber - 1];
        const yatay = GENEL_ISTATISTIK_SAYISAL_KOLONLAR.has(kolon)
          ? "center"
          : GENEL_ISTATISTIK_SOLA_KOLONLAR.has(kolon)
            ? "left"
            : "center";
        cell.alignment = { vertical: "top", horizontal: yatay, wrapText: true };
        cell.font = { name: "Calibri", size: 11 };
        cell.border = {
          bottom: { style: "thin", color: { argb: "FFD7E0E9" } },
          right: { style: "thin", color: { argb: "FFD7E0E9" } }
        };
        if (r % 2 === 0) {
          cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFF8FAFC" } };
        }
      });
    }

    const buffer = await wb.xlsx.writeBuffer();
    const blob = new Blob([buffer], {
      type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    const simdi = new Date();
    a.href = url;
    a.download = indirmeDosyaAdiOlustur(
      {
        kayitEtiketi: "GENEL İSTATİSTİK",
        dosyaNo: "Tablo",
        kayitTarihi: simdi
      },
      { ek: "Excel", uzanti: ".xlsx" }
    );
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
  } catch (err) {
    console.error(err);
    alert("Excel dosyası oluşturulurken bir hata oluştu.");
  }
}

async function genelIstatistikTabloExcelYedekle(satirlar) {
  const liste = Array.isArray(satirlar) ? satirlar : [];
  if (!liste.length) return;
  try {
    const ExcelJSImport = await import("exceljs");
    const ExcelJS = ExcelJSImport.default ?? ExcelJSImport;
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet("Genel İstatistik", { views: [{ state: "frozen", ySplit: 1 }] });
    ws.pageSetup = {
      paperSize: 9, orientation: "landscape", fitToPage: false,
      margins: { left: 0.25, right: 0.25, top: 0.4, bottom: 0.4, header: 0.2, footer: 0.2 }
    };
    const basliklar = GENEL_ISTATISTIK_KOLONLARI.map((kolon) => genelIstatistikExcelBaslikHucreMetni(kolon));
    const sirali = liste.slice().sort(genelIstatistikOperasyonKoduKiyaslama);
    const veriSatirlari = sirali.map((satir, satirIdx) =>
      GENEL_ISTATISTIK_KOLONLARI.map((kolon) => {
        const deger = genelIstatistikTabloHucreDegeri(kolon, satir, satirIdx);
        return deger == null ? "" : String(deger);
      })
    );
    const widths = GENEL_ISTATISTIK_KOLONLARI.map((kolon) => excelSutunGenisligiPxden(GENEL_ISTATISTIK_TABLO_KOLON_GENISLIK_PX[kolon] ?? 100));
    ws.addRow(basliklar);
    const baslikSatiri = ws.getRow(1);
    baslikSatiri.font = { bold: true, color: { argb: "FFF8FBFF" }, name: "Calibri", size: 11 };
    const baslikDolgu = { type: "pattern", pattern: "solid", fgColor: { argb: "FF6AA3DE" } };
    baslikSatiri.height = Math.min(52, Math.max(28, basliklar.reduce((m, baslik, idx) => Math.max(m, excelHucreSarmaSatirSayisi(baslik, widths[idx])), 2) * 14));
    baslikSatiri.eachCell({ includeEmpty: true }, (cell, colNumber) => {
      if (colNumber > GENEL_ISTATISTIK_KOLONLARI.length) return;
      cell.fill = baslikDolgu; cell.alignment = { vertical: "middle", horizontal: "center", wrapText: true };
      cell.border = { bottom: { style: "medium", color: { argb: "FF4A7DB8" } }, right: { style: "thin", color: { argb: "FF5B8FC9" } } };
    });
    veriSatirlari.forEach((satir) => ws.addRow(satir));
    ws.columns = widths.map((w) => ({ width: w }));
    for (let r = 2; r <= veriSatirlari.length + 1; r += 1) {
      const row = ws.getRow(r);
      row.eachCell({ includeEmpty: true }, (cell, colNumber) => {
        if (colNumber > GENEL_ISTATISTIK_KOLONLARI.length) return;
        const kolon = GENEL_ISTATISTIK_KOLONLARI[colNumber - 1];
        const yatay = GENEL_ISTATISTIK_SAYISAL_KOLONLAR.has(kolon) ? "center" : GENEL_ISTATISTIK_SOLA_KOLONLAR.has(kolon) ? "left" : "center";
        cell.alignment = { vertical: "top", horizontal: yatay, wrapText: true };
        cell.font = { name: "Calibri", size: 11 };
        cell.border = { bottom: { style: "thin", color: { argb: "FFD7E0E9" } }, right: { style: "thin", color: { argb: "FFD7E0E9" } } };
        if (r % 2 === 0) { cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFF8FAFC" } }; }
      });
    }
    const buffer = await wb.xlsx.writeBuffer();
    const blob = new Blob([buffer], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });

    // Proxy üzerinden gönder: Vite (5181) → sunucu (5182). Tüm PC'lerden çalışır.
    await fetch(`${window.location.origin}/genel-istatistik-yedek-kaydet`, {
      method: "POST",
      body: blob
    });
    console.log("Genel istatistik arka planda yedeklendi.");
  } catch (err) {
    console.error("Yedekleme hatası:", err);
  }
}

const GENEL_ISTATISTIK_SOLA_KOLONLAR = new Set([
  "OPERASYON ADI-KODU",
  "OPERASYON TARİHİ",
  "OPERASYON ŞEKLİ",
  "SUÇ MADDESİ",
  "SUÇ ŞUBE BÜROSU",
  "İSTATİSTİĞE DAHİL EDİLEN BÜROSU",
  "SORUŞTURMA NO",
  "SUÇ NO",
  "KONUSU",
  "ÖRGÜTLÜ DURUMU"
]);

const GENEL_ISTATISTIK_SAYISAL_KOLONLAR = new Set([
  "SIRA NO",
  "ŞÜPHELİ SAYISI",
  "YAKALANAN",
  "TUTUKLU",
  "ADLİ KONTROL EV HAPSİ",
  "ADLİ KONTROL YURTDIŞI İMZA",
  "SERBEST",
  "TCK 135 UYGULANAN ŞAHIS SAYISI"
]);

const GENEL_ISTATISTIK_SATIR_ALANLARI = [
  { kolon: "OPERASYON ADI-KODU", anahtar: "operasyonAdiKodu" },
  { kolon: "OPERASYON TARİHİ", anahtar: "operasyonTarihi" },
  { kolon: "OPERASYON ŞEKLİ", anahtar: "operasyonSekli" },
  { kolon: "SUÇ MADDESİ", anahtar: "sucMaddesi" },
  { kolon: "SUÇ ŞUBE BÜROSU", anahtar: "sucSubeBurosu" },
  { kolon: "İSTATİSTİĞE DAHİL EDİLEN BÜROSU", anahtar: "istatistigeDahilEdilenBurosu" },
  { kolon: "SORUŞTURMA NO", anahtar: "sorusturmaNo" },
  { kolon: "SUÇ NO", anahtar: "sucNo" },
  { kolon: "ŞÜPHELİ SAYISI", anahtar: "supheliSayisi" },
  { kolon: "YAKALANAN", anahtar: "yakalanan" },
  { kolon: "TUTUKLU", anahtar: "tutuklu" },
  { kolon: "ADLİ KONTROL EV HAPSİ", anahtar: "adliKontrolEvHapsi" },
  { kolon: "ADLİ KONTROL YURTDIŞI İMZA", anahtar: "adliKontrolYurtdisiImza" },
  { kolon: "SERBEST", anahtar: "serbest" },
  { kolon: "ÖRGÜTLÜ DURUMU", anahtar: "orgutluDurumu" },
  { kolon: "TCK 135 UYGULANAN ŞAHIS SAYISI", anahtar: "tck135UygulananSahisSayisi" }
];

const GENEL_ISTATISTIK_TABLO_DUZENLEME_ALANLARI = [
  ...GENEL_ISTATISTIK_SATIR_ALANLARI.slice(0, 13),
  { kolon: "KONUSU (RUMUZ)", anahtar: "konusu" },
  ...GENEL_ISTATISTIK_SATIR_ALANLARI.slice(13)
];

function bosGenelIstatistikSatir() {
  return {
    id: `arsiv-istat-${Date.now()}`,
    operasyonAdiKodu: "",
    operasyonTarihi: "",
    operasyonSekli: "",
    sucMaddesi: "",
    sucSubeBurosu: "",
    istatistigeDahilEdilenBurosu: "",
    sorusturmaNo: "",
    sucNo: "",
    supheliSayisi: "",
    yakalanan: "",
    tutuklu: "",
    adliKontrolEvHapsi: "",
    adliKontrolYurtdisiImza: "",
    serbest: "",
    konusu: "",
    orgutluDurumu: "",
    tck135UygulananSahisSayisi: ""
  };
}

/** Eski tek `adliKontrol` alanını YURTDIŞI İMZA sütununa taşır; EV HAPSİ boş kalır. */
function genelIstatistikAdliKontrolMigrate(satir) {
  if (!satir || typeof satir !== "object") return satir;
  const cikti = { ...satir };
  const eski = String(cikti.adliKontrol ?? "").trim();
  const evHapsi = String(cikti.adliKontrolEvHapsi ?? "").trim();
  let yurtdisi = String(cikti.adliKontrolYurtdisiImza ?? "").trim();
  if (!yurtdisi && eski) yurtdisi = eski;
  cikti.adliKontrolEvHapsi = evHapsi;
  cikti.adliKontrolYurtdisiImza = yurtdisi;
  if ("adliKontrol" in cikti) delete cikti.adliKontrol;
  return cikti;
}

function genelIstatistikTaslakSatirHazirla(kaynak) {
  const taban = bosGenelIstatistikSatir();
  const birlesik = genelIstatistikAdliKontrolMigrate({ ...taban, ...(kaynak || {}) });
  birlesik.operasyonAdiKodu = operasyonAdiKoduFormatla(birlesik.operasyonAdiKodu);
  birlesik.konusu = "";
  if (!String(birlesik.id ?? "").trim()) birlesik.id = taban.id;
  return birlesik;
}

/** Tabloda sıra no görünüm sırasına göre 1…n */
function genelIstatistikSiraNoGoster(_satir, satirIdx) {
  return String(satirIdx + 1);
}

function genelIstatistikTabloHucreSinifi(kolon) {
  const parcalar = ["genelIstatistikTabloHucre"];
  if (GENEL_ISTATISTIK_SOLA_KOLONLAR.has(kolon)) parcalar.push("genelIstatistikTabloHucre--sola");
  else parcalar.push("genelIstatistikTabloHucre--orta");
  if (GENEL_ISTATISTIK_SAYISAL_KOLONLAR.has(kolon)) parcalar.push("genelIstatistikTabloHucre--sayisal");
  return parcalar.join(" ");
}

function genelIstatistikTabloBaslikSinifi(kolon, siralama, filtreAktif) {
  const parcalar = ["genelIstatistikTabloBaslik"];
  if (siralama?.kolon === kolon) {
    parcalar.push(
      siralama.yon === "desc"
        ? "genelIstatistikTabloBaslik--azalan"
        : "genelIstatistikTabloBaslik--artan"
    );
  }
  if (filtreAktif) parcalar.push("genelIstatistikTabloBaslik--filtreli");
  return parcalar.join(" ");
}

function genelIstatistikIlkHarfBuyukMetin(ham) {
  const s = String(ham ?? "").trim();
  if (!s || s === "-") return s;
  return s
    .split(/\s+/)
    .map((kelime) => kelime.charAt(0).toLocaleUpperCase("tr-TR") + kelime.slice(1).toLocaleLowerCase("tr-TR"))
    .join(" ");
}

function genelIstatistikSucMaddesiParcalari(ham) {
  const metin = String(ham ?? "").trim();
  if (!metin) return [];
  return metin
    .split(/\s*[|,]\s*/)
    .map((parca) => parca.trim())
    .filter(Boolean);
}

function genelIstatistikSucMaddesiOzetMetin(ham) {
  return genelIstatistikSucMaddesiParcalari(ham).join(", ");
}

function genelIstatistikSucMaddesiTabloIcerigi(ham) {
  const parcalar = genelIstatistikSucMaddesiParcalari(ham);
  if (parcalar.length === 0) return "";
  return (
    <span className="genelIstatistikSucMaddesiDizisi">
      {parcalar.map((parca, idx) => (
        <Fragment key={`${parca}-${idx}`}>
          {idx > 0 ? <span className="genelIstatistikSucMaddesiAyirici">, </span> : null}
          {idx === 0 ? (
            <span className="genelIstatistikSucMaddesiOncul">
              <span className="genelIstatistikSucMaddesiOnculMetin">{parca}</span>
              <span className="genelIstatistikSucMaddesiOnculIpuclugu" role="tooltip">
                öncül suç
              </span>
            </span>
          ) : (
            <span className="genelIstatistikSucMaddesiDiger">{parca}</span>
          )}
        </Fragment>
      ))}
    </span>
  );
}

function genelIstatistikTabloHucreDegeri(kolon, satir, satirIdx) {
  switch (kolon) {
    case "SIRA NO":
      return genelIstatistikSiraNoGoster(satir, satirIdx);
    case "OPERASYON ADI-KODU":
      return operasyonAdiKoduFormatla(satir.operasyonAdiKodu ?? "");
    case "OPERASYON TARİHİ":
      return satir.operasyonTarihi ?? "";
    case "OPERASYON ŞEKLİ":
      return genelIstatistikIlkHarfBuyukMetin(satir.operasyonSekli ?? "");
    case "SUÇ MADDESİ":
      return genelIstatistikSucMaddesiOzetMetin(satir.sucMaddesi ?? "");
    case "SUÇ ŞUBE BÜROSU":
      return satir.sucSubeBurosu ?? "";
    case "İSTATİSTİĞE DAHİL EDİLEN BÜROSU":
      return satir.istatistigeDahilEdilenBurosu ?? "";
    case "SORUŞTURMA NO":
      return satir.sorusturmaNo ?? "";
    case "SUÇ NO":
      return satir.sucNo ?? "";
    case "ŞÜPHELİ SAYISI":
      return satir.supheliSayisi ?? "";
    case "YAKALANAN":
      return satir.yakalanan ?? "";
    case "TUTUKLU":
      return satir.tutuklu ?? "";
    case "ADLİ KONTROL EV HAPSİ":
      return satir.adliKontrolEvHapsi ?? "";
    case "ADLİ KONTROL YURTDIŞI İMZA":
      return satir.adliKontrolYurtdisiImza ?? "";
    case "SERBEST":
      return satir.serbest ?? "";
    case "KONUSU":
      return genelIstatistikIlkHarfBuyukMetin(satir.konusu ?? "");
    case "ÖRGÜTLÜ DURUMU":
      return genelIstatistikIlkHarfBuyukMetin(satir.orgutluDurumu ?? "");
    case "TCK 135 UYGULANAN ŞAHIS SAYISI":
      return satir.tck135UygulananSahisSayisi ?? "";
    case "DÜZENLEME TARİHÇESİ": {
      const dt = satir.duzenlemeTarihcesi;
      if (!dt) return "Sistem Başlangıç";
      const parts = String(dt).split(" - ");
      if (parts.length === 2 && parts[1].includes("T")) {
        return `${parts[0]} - ${tarihSaatSaniyeGoster(parts[1])}`;
      }
      return dt;
    }
    default:
      return "";
  }
}

function genelIstatistikSatirBirlestirmeAnahtari(satir) {
  const id = String(satir?.id ?? "").trim();

  const kod = operasyonAdiKoduFormatla(satir?.operasyonAdiKodu ?? "");
  if (kod) return `kod:${kod}`;
  const sn = String(satir?.sorusturmaNo ?? "").trim();
  const tarih = String(satir?.operasyonTarihi ?? "").trim();
  if (sn && tarih) return `sn:${genelIstatistikSorusturmaNoBirlestirmeAnahtari(sn)}-tarih:${tarih}`;
  if (sn) return `sn:${genelIstatistikSorusturmaNoBirlestirmeAnahtari(sn)}`;
  if (id) return `id:${id}`;
  return "";
}

function genelIstatistikSatirAlaniBosMu(deger) {
  return deger == null || String(deger).trim() === "";
}

/** Kütüphaneden otomatik yansıyan alanlar — kök arşiv satırında bile güncellenir. */
const GENEL_ISTATISTIK_KUTUPHANE_CANLI_ALANLAR = [
  "operasyonAdiKodu",
  "operasyonTarihi",
  "operasyonSekli",
  "sucMaddesi",
  "sucSubeBurosu",
  "istatistigeDahilEdilenBurosu",
  "sorusturmaNo",
  "sucNo",
  "supheliSayisi",
  "yakalanan",
  "tutuklu",
  "adliKontrolEvHapsi",
  "adliKontrolYurtdisiImza",
  "serbest",
  "tck135UygulananSahisSayisi"
];

/** Kütüphane satırlarını soruşturma no anahtarına göre indeksler. */
function genelIstatistikKutuphaneSnHaritasi(satirlar) {
  const map = new Map();
  (satirlar || []).forEach((satir) => {
    const snKey = genelIstatistikSorusturmaNoKarsilastirmaAnahtari(satir?.sorusturmaNo);
    if (!snKey) return;
    map.set(snKey, satir);
  });
  return map;
}

/** Mevcut satıra kütüphaneden gelen canlı alanları uygular (konusu/orgutlu korunur). */
function genelIstatistikSatirKutuphanedenCanliGuncelle(mevcut, kutuphane) {
  if (!mevcut || !kutuphane) return mevcut;
  const cikti = { ...mevcut };
  for (const alan of GENEL_ISTATISTIK_KUTUPHANE_CANLI_ALANLAR) {
    if (!genelIstatistikSatirAlaniBosMu(kutuphane[alan])) {
      cikti[alan] =
        alan === "operasyonAdiKodu"
          ? operasyonAdiKoduFormatla(kutuphane[alan])
          : kutuphane[alan];
    }
  }
  return genelIstatistikAdliKontrolMigrate(cikti);
}

function genelIstatistikSatirAlanlariBirlestir(mevcut, yeni) {
  const mevcutArsiv = genelIstatistikKokuArsivSatiriMi(mevcut);
  const yeniArsiv = genelIstatistikKokuArsivSatiriMi(yeni);

  // Kök arşiv satırı, yeni veriyle (Excel yükleme veya S Formu aktarımı) güncellenebilir.
  // Yalnızca id ve arsivKoku flag'i korunur; sayısal ve metin alanlar yeni veriyle yazılır.
  if (mevcutArsiv && !yeniArsiv) {
    // Yeni (Excel/kullanıcı) satırının dolu alanlarını kök üzerine uygula
    const ciktiArsiv = { ...mevcut };
    const GUNCELLENEN_ALANLAR = [
      "supheliSayisi", "yakalanan", "tutuklu", "adliKontrolEvHapsi",
      "adliKontrolYurtdisiImza", "serbest", "halenGozalti", "firar",
      "operasyonSekli", "sucMaddesi", "sucSubeBurosu", "istatistigeDahilEdilenBurosu",
      "sorusturmaNo", "sucNo", "operasyonTarihi", "operasyonAdiKodu",
      "konusu", "orgutluDurumu", "tck135UygulananSahisSayisi"
    ];
    GUNCELLENEN_ALANLAR.forEach((alan) => {
      if (!genelIstatistikSatirAlaniBosMu(yeni[alan])) {
        ciktiArsiv[alan] = yeni[alan];
      }
    });
    return ciktiArsiv;
  }
  if (yeniArsiv && !mevcutArsiv) return { ...yeni };
  const cikti = { ...mevcut, ...yeni };
  const koruDolu = (alan) => {
    if (genelIstatistikSatirAlaniBosMu(yeni[alan]) && !genelIstatistikSatirAlaniBosMu(mevcut[alan])) {
      cikti[alan] = mevcut[alan];
    }
  };
  [
    "sorusturmaNo",
    "sucNo",
    "operasyonAdiKodu",
    "operasyonTarihi",
    "operasyonSekli",
    "sucMaddesi",
    "sucSubeBurosu",
    "istatistigeDahilEdilenBurosu",
    "konusu",
    "orgutluDurumu",
    "yakalanan",
    "tutuklu",
    "adliKontrolEvHapsi",
    "adliKontrolYurtdisiImza",
    "serbest",
    "supheliSayisi",
    "tck135UygulananSahisSayisi"
  ].forEach(koruDolu);
  if (genelIstatistikSatirAlaniBosMu(cikti.id) && !genelIstatistikSatirAlaniBosMu(mevcut.id)) {
    cikti.id = mevcut.id;
  }
  if (mevcut.arsivKalici || yeni.arsivKalici) {
    cikti.arsivKalici = true;
  }
  return genelIstatistikAdliKontrolMigrate(cikti);
}

function genelIstatistikKaynakHaritalariOlustur(
  operasyonKutuphane,
  sFormuKutuphane,
  mahkemeKutuphane,
  ekSatirlar = []
) {
  const snByKod = new Map();
  const sucNoByKod = new Map();
  const sucNoBySn = new Map();
  const kodBySn = new Map();

  const kayitEkle = (snHam, kodHam, sucNoHam) => {
    const sn = String(snHam ?? "").trim();
    const kod = operasyonAdiKoduFormatla(kodHam ?? "");
    const sucNo = String(sucNoHam ?? "").trim();
    if (kod && sn) snByKod.set(kod, sn);
    if (kod && sucNo) sucNoByKod.set(kod, sucNo);
    if (sn) {
      const snKey = genelIstatistikSorusturmaNoBirlestirmeAnahtari(sn);
      if (sucNo) sucNoBySn.set(snKey, sucNo);
      if (kod) kodBySn.set(snKey, kod);
    }
  };

  (operasyonKutuphane || []).forEach((k) =>
    kayitEkle(k.dosyaNo, k.ssmOperasyonNo || k.operasyonAdiKodu, k.sucNo)
  );
  (sFormuKutuphane || []).forEach((k) =>
    kayitEkle(k.savcilikHazirlikNo, k.operasyonAdiKodu, k.olayNumarasi)
  );
  (mahkemeKutuphane || []).forEach((k) =>
    kayitEkle(k.dosyaNo, k.ssmOperasyonNo || k.operasyonAdiKodu, k.sucNo)
  );
  (ekSatirlar || []).forEach((s) => kayitEkle(s.sorusturmaNo, s.operasyonAdiKodu, s.sucNo));

  return { snByKod, sucNoByKod, sucNoBySn, kodBySn };
}

function genelIstatistikSatirKaynaklardanTamamla(satir, haritalar) {
  if (!satir || !haritalar) return satir;
  if (genelIstatistikKokuArsivSatiriMi(satir)) return satir;
  const kod = operasyonAdiKoduFormatla(satir.operasyonAdiKodu ?? "");
  let sorusturmaNo = String(satir.sorusturmaNo ?? "").trim();
  let sucNo = String(satir.sucNo ?? "").trim();
  let operasyonAdiKodu = kod;

  if (genelIstatistikSatirAlaniBosMu(sorusturmaNo) && kod && haritalar.snByKod.has(kod)) {
    sorusturmaNo = haritalar.snByKod.get(kod);
  }
  if (genelIstatistikSatirAlaniBosMu(sucNo) && kod && haritalar.sucNoByKod.has(kod)) {
    sucNo = haritalar.sucNoByKod.get(kod);
  }
  const snKey = sorusturmaNo
    ? genelIstatistikSorusturmaNoBirlestirmeAnahtari(sorusturmaNo)
    : "";
  if (genelIstatistikSatirAlaniBosMu(sucNo) && snKey && haritalar.sucNoBySn.has(snKey)) {
    sucNo = haritalar.sucNoBySn.get(snKey);
  }
  if (genelIstatistikSatirAlaniBosMu(operasyonAdiKodu) && snKey && haritalar.kodBySn.has(snKey)) {
    operasyonAdiKodu = haritalar.kodBySn.get(snKey);
  }

  if (
    sorusturmaNo === String(satir.sorusturmaNo ?? "").trim() &&
    sucNo === String(satir.sucNo ?? "").trim() &&
    operasyonAdiKoduFormatla(operasyonAdiKodu) === kod
  ) {
    return satir;
  }
  return {
    ...satir,
    sorusturmaNo: sorusturmaNo || satir.sorusturmaNo,
    sucNo: sucNo || satir.sucNo,
    operasyonAdiKodu: operasyonAdiKoduFormatla(operasyonAdiKodu || satir.operasyonAdiKodu || "")
  };
}

function genelIstatistikSatirlariBirlestir(opSatirlar, aktarimSatirlar) {
  const birlesik = new Map();
  const ekle = (satir) => {
    const key = genelIstatistikSatirBirlestirmeAnahtari(satir);
    if (!key) return;
    const mevcut = birlesik.get(key);
    birlesik.set(
      key,
      mevcut ? genelIstatistikSatirAlanlariBirlestir(mevcut, satir) : { ...satir }
    );
  };
  (opSatirlar || []).forEach(ekle);
  (aktarimSatirlar || []).forEach(ekle);
  return [...birlesik.values()];
}

function genelIstatistikOperasyonKoduKiyaslama(a, b) {
  const ak = operasyonAdiKoduFormatla(a?.operasyonAdiKodu ?? "");
  const bk = operasyonAdiKoduFormatla(b?.operasyonAdiKodu ?? "");
  if (!ak && !bk) {
    return String(a?.sorusturmaNo ?? "").localeCompare(String(b?.sorusturmaNo ?? ""), "tr", {
      numeric: true,
      sensitivity: "base"
    });
  }
  if (!ak) return 1;
  if (!bk) return -1;
  const kodKiyas = ak.localeCompare(bk, "tr", { numeric: true, sensitivity: "base" });
  if (kodKiyas !== 0) return kodKiyas;
  return String(a?.sorusturmaNo ?? "").localeCompare(String(b?.sorusturmaNo ?? ""), "tr", {
    numeric: true,
    sensitivity: "base"
  });
}

function genelIstatistikFiltreMetniNormalize(ham) {
  return String(ham ?? "")
    .trim()
    .toLocaleLowerCase("tr-TR");
}

function genelIstatistikTarihDamgasi(ham) {
  const s = String(ham ?? "").trim();
  const eslesme = s.match(/(\d{1,2})[./](\d{1,2})[./](\d{2,4})/);
  if (!eslesme) return Number.NaN;
  const gun = Number(eslesme[1]);
  const ay = Number(eslesme[2]);
  const yilHam = eslesme[3];
  const yil = Number(yilHam.length === 2 ? `20${yilHam}` : yilHam);
  const damga = new Date(yil, ay - 1, gun).getTime();
  return Number.isFinite(damga) ? damga : Number.NaN;
}

function genelIstatistikIsoTarihDamga(ham) {
  const s = String(ham ?? "").trim();
  if (!s) return Number.NaN;
  const eslesme = s.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (eslesme) {
    const yil = Number(eslesme[1]);
    const ay = Number(eslesme[2]);
    const gun = Number(eslesme[3]);
    const damga = new Date(yil, ay - 1, gun).getTime();
    return Number.isFinite(damga) ? damga : Number.NaN;
  }
  const damga = new Date(s).getTime();
  return Number.isFinite(damga) ? damga : Number.NaN;
}

function genelIstatistikAramaFiltresiBos() {
  return {
    tarihBaslangic: "",
    tarihBitis: "",
    yil: "",
    istatistigeDahilBuro: "",
    sorusturmaNo: "",
    sucNo: "",
    orgutluDurumu: "",
    tck135UygulanmaDurumu: ""
  };
}

function genelIstatistikMetinAramaEslesir(hucre, arama) {
  const filtre = genelIstatistikFiltreMetniNormalize(arama);
  if (!filtre) return true;
  return genelIstatistikFiltreMetniNormalize(hucre).includes(filtre);
}

function genelIstatistikOperasyonYiliAl(satir) {
  const damga = genelIstatistikTarihDamgasi(satir?.operasyonTarihi ?? "");
  if (!Number.isFinite(damga)) return null;
  return new Date(damga).getFullYear();
}

function genelIstatistikTck135UygulanmaVerisiVarMi(satir) {
  return String(satir?.tck135UygulananSahisSayisi ?? "").trim() !== "";
}

function genelIstatistikAramaFiltresineUyuyor(satir, arama) {
  if (!arama || typeof arama !== "object") return true;
  const baslangic = genelIstatistikIsoTarihDamga(arama.tarihBaslangic);
  const bitis = genelIstatistikIsoTarihDamga(arama.tarihBitis);
  if (Number.isFinite(baslangic) || Number.isFinite(bitis)) {
    const operasyonDamgasi = genelIstatistikTarihDamgasi(satir?.operasyonTarihi ?? "");
    if (!Number.isFinite(operasyonDamgasi)) return false;
    if (Number.isFinite(baslangic) && operasyonDamgasi < baslangic) return false;
    if (Number.isFinite(bitis) && operasyonDamgasi > bitis + 86400000 - 1) return false;
  }
  const yilFiltre = String(arama.yil ?? "").trim();
  if (yilFiltre) {
    const operasyonYili = genelIstatistikOperasyonYiliAl(satir);
    if (operasyonYili === null || String(operasyonYili) !== yilFiltre) return false;
  }
  const buroFiltre = String(arama.istatistigeDahilBuro ?? "").trim();
  if (buroFiltre) {
    const buro = String(satir?.istatistigeDahilEdilenBurosu ?? "");
    if (!genelIstatistikMetinAramaEslesir(buro, buroFiltre)) return false;
  }
  if (!genelIstatistikMetinAramaEslesir(satir?.sorusturmaNo ?? "", arama.sorusturmaNo)) return false;
  if (!genelIstatistikMetinAramaEslesir(satir?.sucNo ?? "", arama.sucNo)) return false;
  if (!genelIstatistikMetinAramaEslesir(satir?.orgutluDurumu ?? "", arama.orgutluDurumu)) return false;
  const tck135DurumFiltre = String(arama.tck135UygulanmaDurumu ?? "")
    .trim()
    .toLocaleLowerCase("tr-TR");
  if (tck135DurumFiltre) {
    const tck135VerisiVar = genelIstatistikTck135UygulanmaVerisiVarMi(satir);
    if (tck135DurumFiltre === "evet" && !tck135VerisiVar) return false;
    if ((tck135DurumFiltre === "hayır" || tck135DurumFiltre === "hayir") && tck135VerisiVar) return false;
  }
  return true;
}

function genelIstatistikAramaFiltresiAktifMi(arama) {
  if (!arama || typeof arama !== "object") return false;
  return Object.values(arama).some((deger) => String(deger ?? "").trim() !== "");
}

function genelIstatistikAlanBenzersizParcalari(satirlar, alan) {
  const gorulen = new Set();
  const degerler = [];
  (satirlar || []).forEach((satir) => {
    const ham = String(satir?.[alan] ?? "").trim();
    if (!ham) return;
    ham
      .split(",")
      .map((x) => x.trim())
      .filter(Boolean)
      .forEach((parca) => {
        if (gorulen.has(parca)) return;
        gorulen.add(parca);
        degerler.push(parca);
      });
  });
  degerler.sort((a, b) => a.localeCompare(b, "tr", { numeric: true, sensitivity: "base" }));
  return degerler;
}

function genelIstatistikSayiDegeri(ham) {
  const rakam = String(ham ?? "").replace(/[^\d.-]/g, "");
  if (!rakam) return Number.NaN;
  const sayi = Number(rakam);
  return Number.isFinite(sayi) ? sayi : Number.NaN;
}

function genelIstatistikSiralamaDegeri(kolon, satir, kaynakIdx) {
  switch (kolon) {
    case "SIRA NO":
      return kaynakIdx;
    case "OPERASYON ADI-KODU":
      return operasyonAdiKoduFormatla(satir.operasyonAdiKodu ?? "");
    case "OPERASYON TARİHİ":
      return genelIstatistikTarihDamgasi(satir.operasyonTarihi ?? "");
    case "OPERASYON ŞEKLİ":
      return genelIstatistikIlkHarfBuyukMetin(satir.operasyonSekli ?? "");
    case "SUÇ MADDESİ":
      return genelIstatistikSucMaddesiOzetMetin(satir.sucMaddesi ?? "");
    case "SUÇ ŞUBE BÜROSU":
      return satir.sucSubeBurosu ?? "";
    case "İSTATİSTİĞE DAHİL EDİLEN BÜROSU":
      return satir.istatistigeDahilEdilenBurosu ?? "";
    case "SORUŞTURMA NO":
      return satir.sorusturmaNo ?? "";
    case "SUÇ NO":
      return satir.sucNo ?? "";
    case "ŞÜPHELİ SAYISI":
      return genelIstatistikSayiDegeri(satir.supheliSayisi);
    case "YAKALANAN":
      return genelIstatistikSayiDegeri(satir.yakalanan);
    case "TUTUKLU":
      return genelIstatistikSayiDegeri(satir.tutuklu);
    case "ADLİ KONTROL EV HAPSİ":
      return genelIstatistikSayiDegeri(satir.adliKontrolEvHapsi);
    case "ADLİ KONTROL YURTDIŞI İMZA":
      return genelIstatistikSayiDegeri(satir.adliKontrolYurtdisiImza);
    case "SERBEST":
      return genelIstatistikSayiDegeri(satir.serbest);
    case "KONUSU":
      return genelIstatistikIlkHarfBuyukMetin(satir.konusu ?? "");
    case "ÖRGÜTLÜ DURUMU":
      return genelIstatistikIlkHarfBuyukMetin(satir.orgutluDurumu ?? "");
    case "TCK 135 UYGULANAN ŞAHIS SAYISI":
      return genelIstatistikSayiDegeri(satir.tck135UygulananSahisSayisi);
    case "DÜZENLEME TARİHÇESİ":
      return satir.duzenlemeTarihcesi ?? "";
    default:
      return "";
  }
}

function genelIstatistikSiralamaKiyaslama(kolon, a, b, aIdx, bIdx) {
  const aDeger = genelIstatistikSiralamaDegeri(kolon, a, aIdx);
  const bDeger = genelIstatistikSiralamaDegeri(kolon, b, bIdx);
  const sayisalKolon =
    kolon === "SIRA NO" ||
    kolon === "ŞÜPHELİ SAYISI" ||
    kolon === "YAKALANAN" ||
    kolon === "TUTUKLU" ||
    kolon === "ADLİ KONTROL EV HAPSİ" ||
    kolon === "ADLİ KONTROL YURTDIŞI İMZA" ||
    kolon === "SERBEST" ||
    kolon === "TCK 135 UYGULANAN ŞAHIS SAYISI";
  const tarihKolon = kolon === "OPERASYON TARİHİ";

  if (sayisalKolon || tarihKolon) {
    const aSayi = typeof aDeger === "number" ? aDeger : Number(aDeger);
    const bSayi = typeof bDeger === "number" ? bDeger : Number(bDeger);
    const aGecerli = Number.isFinite(aSayi);
    const bGecerli = Number.isFinite(bSayi);
    if (!aGecerli && !bGecerli) return 0;
    if (!aGecerli) return 1;
    if (!bGecerli) return -1;
    if (aSayi < bSayi) return -1;
    if (aSayi > bSayi) return 1;
    return 0;
  }

  const aMetin = String(aDeger ?? "").trim();
  const bMetin = String(bDeger ?? "").trim();
  if (!aMetin && !bMetin) return 0;
  if (!aMetin) return 1;
  if (!bMetin) return -1;
  return aMetin.localeCompare(bMetin, "tr", { numeric: true, sensitivity: "base" });
}

function genelIstatistikSatirFiltreyeUyuyor(satir, kaynakIdx, filtreler) {
  if (!filtreler || typeof filtreler !== "object") return true;
  return GENEL_ISTATISTIK_KOLONLARI.every((kolon) => {
    const secili = filtreler[kolon];
    if (!Array.isArray(secili)) return true;
    const deger = genelIstatistikHucreFiltreDegeri(kolon, satir, kaynakIdx);
    return secili.includes(deger);
  });
}

const GENEL_ISTATISTIK_BOS_HUCRE_ETIKETI = "(Boş)";

function genelIstatistikHucreFiltreDegeri(kolon, satir, kaynakIdx) {
  const ham = genelIstatistikTabloHucreDegeri(kolon, satir, kaynakIdx);
  if (ham == null || String(ham).trim() === "") return GENEL_ISTATISTIK_BOS_HUCRE_ETIKETI;
  return String(ham).trim();
}

function genelIstatistikKolonBenzersizDegerleri(kolon, satirlar) {
  const gorulen = new Set();
  const degerler = [];
  (satirlar || []).forEach((satir, kaynakIdx) => {
    const deger = genelIstatistikHucreFiltreDegeri(kolon, satir, kaynakIdx);
    if (gorulen.has(deger)) return;
    gorulen.add(deger);
    degerler.push(deger);
  });
  degerler.sort((a, b) => a.localeCompare(b, "tr", { numeric: true, sensitivity: "base" }));
  return degerler;
}

function genelIstatistikKolonFiltreAktifMi(kolon, filtreler, benzersizDegerler) {
  const secili = filtreler?.[kolon];
  if (!Array.isArray(secili)) return false;
  if (!benzersizDegerler.length) return false;
  return secili.length < benzersizDegerler.length;
}

function genelIstatistikSiralamaArtanMetin(kolon) {
  if (kolon === "OPERASYON TARİHİ") return "Eskiden yeniye";
  if (GENEL_ISTATISTIK_SAYISAL_KOLONLAR.has(kolon)) return "Artan";
  return "A'dan Z'ye";
}

function genelIstatistikSiralamaAzalanMetin(kolon) {
  if (kolon === "OPERASYON TARİHİ") return "Yeniden eskiye";
  if (GENEL_ISTATISTIK_SAYISAL_KOLONLAR.has(kolon)) return "Azalan";
  return "Z'den A'ya";
}

const SUC_MADDESI_SECENEKLERI = [
  "TCK 158/1-f",
  "7258 Bahis",
  "TCK 282"
];
const SUC_SUBE_BUROSU_SECENEKLERI = [
  "S1 (Çevrimiçi Dolandırıcılıkla Mücadele) Büro Amirliği",
  "S2 (Çevrimiçi Yasa Dışı Bahis ve Kumarla Mücadele) Büro Amirliği",
  "S3 (Çevrimiçi Çocuk Müstehcenliği ve Tacizi ile Mücadele) Büro Amirliği",
  "S4 (Suç Gelirleriyle Mücadele) Büro Amirliği",
  "S5 (Bilişim Suçlarıyla Mücadele) Büro Amirliği",
  "Teknik ve Operasyonel Destek Büro Amirliği"
];

/* ===== Daire O ve S Formları için sabitler ===== */
const S_FORMU_KUTUPHANE_KEY = "s_formu_kutuphanesi_v1";

/** Onay satırı tarih bölümü — Word matbuu (sabit gösterim) */
const S_FORMU_ONAY_TARIH_MATBUU = "....../....../2026";

/** Yeni S formunda imza ve onay satırı — örnek formla aynı sabit değerler */
const S_FORMU_IMZA_VARSAYILAN = {
  duzenleyenAdSoyad: "Özkan SAKARYA",
  duzenleyenUnvani: "Siber Suçlarla Mücadele Şube Müdür V.",
  duzenleyenBirim: "Başkomiser",
  onaylayanAdSoyad: "Cengiz SEHER",
  onaylayanUnvani: "P.M."
};

const S_FORMU_OPERASYON_BURO_SECENEKLERI = ["S1", "S2", "S3", "S4", "S5", "TEKNIK", "TEKNİK", "Teknik"];

/** S formu — Operasyon Yapan Büro Amirliği satırında her zaman önce yazılır */
const S_FORMU_TEKNIK_BURO_METIN = "Teknik ve Operasyonel Destek Büro Amirliği";

const S_FORMU_OLAY_INTIKAL_SECENEKLERI = [
  "SSMDB EVRAK / ARAŞTIRMA RAPORUNA İSTİNADEN",
  "İhbar",
  "Müşteki / Mağdur Müracaatı",
  "Resen",
  "Savcılık",
  "Kurum/Kuruluşlardan Alınan Raporlar",
  "Diğer"
];

/* Word'deki yerleşime göre büro sütunları altındaki TCK maddeleri */
const S_FORMU_TCK_SUTUNLARI = {
  S1: ["TCK 158/1-f", "TCK 245", "5464 SKM 38", "5464 SKM 39"],
  S2: ["TCK 228/3", "7258 5/a", "7258 5/b", "7258 5/c", "7258 5/ç"],
  S3: ["TCK 105/2-d", "TCK 226/1", "TCK 226/3", "TCK 226/5"],
  S4: ["TCK 282"],
  S5: [
    "TCK 142/2-e",
    "TCK 124",
    "TCK 239",
    "TCK 243",
    "TCK 244",
    "TCK 245/A",
    "5070 SKM 16",
    "5070 SKM 17"
  ]
};

const S_FORMU_TCK_AYRIK = "TCK 220";

const S_FORMU_TCK_SECENEKLERI = [
  ...S_FORMU_TCK_SUTUNLARI.S1,
  ...S_FORMU_TCK_SUTUNLARI.S2,
  ...S_FORMU_TCK_SUTUNLARI.S3,
  ...S_FORMU_TCK_SUTUNLARI.S4,
  ...S_FORMU_TCK_SUTUNLARI.S5,
  S_FORMU_TCK_AYRIK
];

const S_FORMU_ORGUT_KATEGORILERI = ["Ulusal", "Bölgesel", "Uluslar Arası", "Diğer"];

const S_FORMU_CMK_TEDBIRLERI = ["CMK 135", "CMK 139", "CMK 140", "CMK 128"];

/** Kütüphanede sabit «ÖRNEK FORM» satırı; ilk açılışta boş form gelir. */
const S_FORMU_ORNEK_KAYIT_ID = "sform-ornek-sabit";

/* Kullanıcının verdiği örnek Word dosyasındaki değerler — ÖRNEK FORM kaydı */
const S_FORMU_ORNEK_VERI = {
  id: "sform-ornek-2026-1779",
  formAdi: "S formu Tokat 2026-1779 ÖRNEK",
  kaynakOperasyonId: "",
  kaynakMahkemeId: "",
  olusturmaTarihi: "2026-04-08T00:00:00.000Z",
  guncellemeTarihi: "2026-04-08T00:00:00.000Z",
  operasyonSekli: "Planlı",
  ilBirimi: "TOKAT",
  duzenlemeTarihi: "08/04/2026",
  operasyonYapanBuroAmirligi: "Teknik ve Operasyonel Destek Büro Amirliği, S1, S4",
  operasyonYapanBuroKisaltmalari: ["S1", "S4"],
  savcilikHazirlikNo: "2026/1779",
  operasyonAdiKodu: "SİBER-2026-60-03",
  olayNumarasi: "2025/475",
  operasyonTarihi: "04/04/2026",
  olayIntikalSekli: ["SSMDB EVRAK / ARAŞTIRMA RAPORUNA İSTİNADEN", "Resen"],
  ebysNo: "",
  sucMaddeleri: ["TCK 158/1-f", "TCK 142/2-e"],
  orgutKategorisi: "",
  orgutAdi: "",
  orgutDigerAciklama: "",
  cmkTedbirleri: {
    "CMK 135": { uygulandi: true, supheliSayisi: "2", kararTarihi: "25/02/2026", sonlandirmaTarihi: "02.04.2026" },
    "CMK 139": { uygulandi: false, supheliSayisi: "", kararTarihi: "", sonlandirmaTarihi: "" },
    "CMK 140": { uygulandi: false, supheliSayisi: "", kararTarihi: "", sonlandirmaTarihi: "" },
    "CMK 128": { uygulandi: false, supheliSayisi: "", kararTarihi: "", sonlandirmaTarihi: "" }
  },
  elkonulanMateryaller: "Yapılan aramalarda; 5 adet telefon, 2 adet sim kart, 1 Av Tüfeği ve 16 fişek ele geçirilmiştir.",
  supheliSayisi: "2",
  yakalanan: "2",
  firar: "-",
  tutuklu: "2",
  adliKontrol: "-",
  serbest: "-",
  halenGozalti: "-",
  sahisListesi: [
    {
      sira: 1,
      kimlikNo: "10325472598",
      uyruk: "T.C.",
      adSoyad: "HAMZA ALYÜREK",
      dogumTarihi: "30.01.2004",
      yakalamaYapilanIl: "TOKAT",
      meslek: "GARSON",
      durum: "TUTUKLU"
    },
    {
      sira: 2,
      kimlikNo: "10388471798",
      uyruk: "T.C.",
      adSoyad: "MEHMET SANSAR",
      dogumTarihi: "18-09-2005",
      yakalamaYapilanIl: "TOKAT",
      meslek: "GARSON",
      durum: "TUTUKLU"
    }
  ],
  ozetMetni:
    "Tokat Cumhuriyet Başsavcılığının koordinesinde, TCK 158 1/f Nitelikli Dolandırıcılık ve TCK 282 Suçtan Kaynaklanan Malvarlığı Değerlerini Aklama suçlarından yürütülmekte olan 2026/1779 sayılı soruşturma dosyasına esas olmak üzere; CMK Md.135 İTDK tedbiri, teknik, projeli çalışma, banka, MASAK ve diğer kurum ve kuruluşlardan alınan belgeler ve Şube Müdürlüğümüzün sistemlerinde yapılan tüm araştırma ve sorgulamalar bir arada değerlendirildiğinde; dosya şüphelilerinden Hamza ALYÜREK (TCKNO: 10325472598) ve Mehmet SANSAR'ın, (TCKNO: 10388471798), yurt genelinde bilişim sistemleri üzerinden sahte ilanlar ile evde sabun paketleme ilanı, TOKİ başvurusu ilanı, araç kiralama ilanı ve ürün satma bahanesi ile birçok aldatıcı yöntemlerle meydana gelen birçok dolandırıcılık olayında şüpheli oldukları, olay kayıtlarındaki müştekilerin ifadelerine istinaden şüphelilerin, patates hat olarak tabir edilen hatlar ile kendilerini gizlemeye çalıştıkları, mağdur vatandaşları arayarak kendilerini kurumsal bir firmanın görevlileri olarak gösterip vatandaşa karşı güven telkin ettikleri, vatandaşların kendilerine ekonomik olarak ek gelir gördüğü sabun paketleme işini ve barınma ihtiyaçlarını gidermek amaçlı TOKİ ev projelerindeki hayallerini bir dolandırıcılık fırsatına çevirerek birçok vatandaşı maddi zarara uğrattıkları görülmüştür.\n\nSoruşturma dosyası bir bütün halinde incelendiğinde; şüphelilerin yapmış oldukları eylemlerin TCK Md. 158/1f NİTELİKLİ DOLANDIRICILIK ve TCK MD. 282 SUÇTAN KAYNAKLANAN MALVARLIĞI DEĞERLERİNİ AKLAMA suçlarını oluşturduğu değerlendirilmiştir.\n\nYapılan tüm çalışmalarda; Şüpheli şahısların dolandırıcılık faaliyetlerinde birlikte hareket ettikleri, fikir birliği içinde oldukları, elde edilen paraları kripto hesaplarına aktararak bankaların kısıtlamalarından etkilenmemek, para transferlerini daha kolay bir şekilde SOĞUK CÜZDANLARA aktararak paranın izini kaybettirmeye çalıştıkları görülmüş ve bu paralardan da menfaat sağladıkları değerlendirilmiştir.\n\nYürütülen çalışmalar sonucunda (2) dosya şüphelisine İTDK tedbiri uygulanmış, MASAK raporları ve yürütülen diğer çalışmalar sonucunda tespiti yapılan (2) şüpheli hedefe yakalama, arama ve el koyma yapılmasına yönelik olarak Tokat ilinde 04.04.2026 günü eş zamanlı operasyon icra edilmiştir.\n\nOperasyon kapsamında yakalaması yapılan şahısların gerekli iş ve işlemleri tamamlandıktan sonra 05.04.2026 günü Cumhuriyet Başsavcılığınca Sulh Ceza Hakimliğine sevk edilmiş, (2) şüpheli şahıs Tutuklanarak Ceza İnfaz Kurumuna teslim edilmiştir.",
  ...S_FORMU_IMZA_VARSAYILAN,
  onaylayanTarih: "08/04/2026"
};

/** S formu tarih alanını (GG/AA/YYYY veya GG.AA.YYYY) genel istatistik tablosu için GG.AA.YYYY yapar */
function sFormuTarihGenelIstatistikGosterim(tarihHam) {
  const s = String(tarihHam ?? "").trim();
  if (!s) return "";
  const m = s.match(/^(\d{1,2})[./](\d{1,2})[./](\d{4})$/);
  if (!m) return s;
  return `${m[1].padStart(2, "0")}.${m[2].padStart(2, "0")}.${m[3]}`;
}

function sFormuBuroKisaltmalariSirali(kisaltmalar) {
  const set = new Set(
    (kisaltmalar || [])
      .map((x) => String(x ?? "").trim().toUpperCase())
      .filter((x) => S_FORMU_OPERASYON_BURO_SECENEKLERI.includes(x))
  );
  return S_FORMU_OPERASYON_BURO_SECENEKLERI.filter((s) => set.has(s));
}

function sFormuOperasyonBuroAmirligiMetni(kisaltmalar) {
  const sirali = sFormuBuroKisaltmalariSirali(kisaltmalar);
  if (!sirali.length) return S_FORMU_TEKNIK_BURO_METIN;
  return `${S_FORMU_TEKNIK_BURO_METIN}, ${sirali.join(", ")}`;
}

function sFormuBuroKisaltmalariMetinden(metin) {
  const found = String(metin ?? "").match(/\bS[1-5]\b/gi);
  if (!found?.length) return [];
  return sFormuBuroKisaltmalariSirali(found);
}

function sFormuBuroKisaltmalariKaynaktan(sucSubeBuroDizisi) {
  const bulunan = [];
  const dizi = (sucSubeBuroDizisi || []).map((x) => String(x ?? "").trim()).filter(Boolean);
  dizi.forEach((tam) => {
    const bas = tam.match(/^(S[1-5])\b/i);
    if (bas) {
      bulunan.push(bas[1].toUpperCase());
      return;
    }
    // Teknik büroyu tanı (tam ad veya kısaltma olarak)
    const tamNorm = tam.toLocaleLowerCase("tr-TR");
    if (
      tamNorm === "teknik" ||
      tamNorm === "teknik ve operasyonel destek büro amirliği" ||
      tamNorm === "teknik ve operasyonel destek buro amirliği" ||
      tamNorm === "teknik ve operasyonel destek buro amirl." ||
      tamNorm.startsWith("teknik ve")
    ) {
      bulunan.push("TEKNİK");
      return;
    }
    for (const secenek of SUC_SUBE_BUROSU_SECENEKLERI) {
      if (!/^S[1-5]/.test(secenek)) continue;
      if (tam === secenek || tam.startsWith(`${secenek.slice(0, 2)} (`)) {
        bulunan.push(secenek.slice(0, 2).toUpperCase());
        return;
      }
    }
  });
  if (!bulunan.length) {
    const found = dizi.join(" ").match(/\bS[1-5]\b/gi);
    if (found) bulunan.push(...found.map((x) => x.toUpperCase()));
  }
  return sFormuBuroKisaltmalariSirali(bulunan);
}

/** Operasyon Takip kaydındaki Suç Şube Bürosu → S formu büro metni.
 * Ayrıca operasyonun istatistigeDahilEdilenBurosu alanını da ayrı saklar. */
function sFormuOperasyonBuroOperasyonKaydindan(operasyonKayit) {
  const sucSubeDizi = cokluSecimDegeriniDiziyeCevir(operasyonKayit?.sucSubeBurosu || "");
  const istDizi = cokluSecimDegeriniDiziyeCevir(operasyonKayit?.istatistigeDahilEdilenBurosu || "");
  const sucSubeKisalt = sFormuBuroKisaltmalariKaynaktan(sucSubeDizi);
  // İstatistiğe dahil edilen büro ayrıca saklanır; boşsa sucSubeBurosu'ndan türetilir
  const istKisalt = istDizi.length > 0
    ? sFormuBuroKisaltmalariKaynaktan(istDizi)
    : sucSubeKisalt;
  return sFormuOperasyonBuroAlanlariniHazirla(sucSubeKisalt, istKisalt);
}

function sFormuOperasyonBuroAlanlariniHazirla(kisaltmalar, istatistigeDahilKisaltmalar) {
  const k = sFormuBuroKisaltmalariSirali(kisaltmalar);
  const dk = istatistigeDahilKisaltmalar !== undefined
    ? sFormuBuroKisaltmalariSirali(istatistigeDahilKisaltmalar)
    : k;
  return {
    operasyonYapanBuroKisaltmalari: k,
    operasyonYapanBuroAmirligi: sFormuOperasyonBuroAmirligiMetni(k),
    istatistigeDahilBuroKisaltmalari: dk
  };
}

function sFormuBuroKisaltmalariListele(form) {
  const arr = Array.isArray(form?.operasyonYapanBuroKisaltmalari) ? form.operasyonYapanBuroKisaltmalari : [];
  const cleaned = sFormuBuroKisaltmalariSirali(arr);
  if (cleaned.length) return cleaned;
  return sFormuBuroKisaltmalariMetinden(form?.operasyonYapanBuroAmirligi);
}

/** S Formu sayı satırları — boş hücre önizleme/yazdırma «-» */
function sFormuSayiGosterim(ham) {
  const v = String(ham ?? "").trim();
  return v === "" ? "-" : v;
}

function sFormuSayiHtmlDeger(ham) {
  return String(ham ?? "").trim() || "-";
}

function sFormuGenelIstatistikSatirinaDonustur(form) {
  const sucList = Array.isArray(form?.sucMaddeleri)
    ? form.sucMaddeleri.map((x) => String(x ?? "").trim()).filter(Boolean)
    : [];
  // Suç Şube Bürosu — tüm bürolar (sucSubeBurosu sütunu için)
  const sucSubeBurolar = sFormuBuroKisaltmalariListele(form);
  const sucSubeBuroMetin = sucSubeBurolar.join(", ");
  // İstatistiğe Dahil Edilen Bürosu — operasyonda ayrıca seçilmişse onu kullan
  const istDahilKisalt = Array.isArray(form?.istatistigeDahilBuroKisaltmalari)
    && form.istatistigeDahilBuroKisaltmalari.length > 0
      ? sFormuBuroKisaltmalariSirali(form.istatistigeDahilBuroKisaltmalari)
      : sucSubeBurolar;
  const istDahilBuroMetin = istDahilKisalt.join(", ");
  const orgPar = [
    String(form?.orgutKategorisi ?? "").trim(),
    String(form?.orgutAdi ?? "").trim(),
    String(form?.orgutDigerAciklama ?? "").trim()
  ].filter(Boolean);
  const cmk135 = form?.cmkTedbirleri && form.cmkTedbirleri["CMK 135"];
  const tck135Sayi =
    cmk135 && cmk135.uygulandi ? String(cmk135.supheliSayisi ?? "").trim() : "";

  const sorusturmaNo = String(form?.savcilikHazirlikNo ?? "").trim();

  return {
    id: `sform-istat-${sorusturmaNo || "yeni"}-${Date.now()}`,
    operasyonAdiKodu: operasyonAdiKoduFormatla(form?.operasyonAdiKodu),
    operasyonTarihi: sFormuTarihGenelIstatistikGosterim(form?.operasyonTarihi),
    operasyonSekli: String(form?.operasyonSekli ?? "").trim() || "-",
    sucMaddesi: sucList.join(", "),
    sucSubeBurosu: sucSubeBuroMetin,
    istatistigeDahilEdilenBurosu: istDahilBuroMetin,
    sorusturmaNo,
    sucNo: String(form?.olayNumarasi ?? "").trim(),
    supheliSayisi: String(form?.supheliSayisi ?? "").trim(),
    yakalanan: String(form?.yakalanan ?? "").trim(),
    firar: String(form?.firar ?? "").trim(),
    tutuklu: String(form?.tutuklu ?? "").trim(),
    ...(() => {
      const sahislar = Array.isArray(form?.sahisListesi) ? form.sahisListesi : [];
      let evSayisi = 0;
      let yurtSayisi = 0;
      sahislar.forEach((s) => {
        const d = String(s.durum ?? "").toLocaleUpperCase("tr-TR").replace(/\s+/g, " ");
        if (d.includes("ADLİ KONTROL") || d.includes("ADLI KONTROL")) {
          if (d.includes("EV HAPSİ") || d.includes("EV HAPSI")) evSayisi++;
          else yurtSayisi++;
        }
      });
      const hamAdliSayi = parseInt(String(form?.adliKontrol ?? "").trim(), 10) || 0;
      if (evSayisi === 0 && yurtSayisi === 0) {
        return {
          adliKontrolEvHapsi: "",
          adliKontrolYurtdisiImza: String(form?.adliKontrol ?? "").trim()
        };
      }
      return {
        adliKontrolEvHapsi: evSayisi > 0 ? String(evSayisi) : "",
        adliKontrolYurtdisiImza: (hamAdliSayi > evSayisi + yurtSayisi ? hamAdliSayi - evSayisi : yurtSayisi) > 0 
          ? String(hamAdliSayi > evSayisi + yurtSayisi ? hamAdliSayi - evSayisi : yurtSayisi) 
          : ""
      };
    })(),
    serbest: String(form?.serbest ?? "").trim(),
    halenGozalti: String(form?.halenGozalti ?? "").trim(),
    konusu: "",
    orgutluDurumu: orgPar.join(" — "),
    tck135UygulananSahisSayisi: tck135Sayi
  };
}

const S_FORMU_DURUM_SECENEKLERI = [
  "TUTUKLU",
  "ADLİ KONTROL",
  "SERBEST",
  "HALEN GÖZALTI",
  "FİRAR",
  "YAKALANDI"
];

/** Şahıs listesi — ilk 7 kolon (%); DURUM kalan genişlik (toplam %100) */
const S_FORMU_SAHIS_KOLON_ILK_YUZDE = [5, 14, 10, 16, 11, 14, 10];
const S_FORMU_SAHIS_KOLON_YUZDE = [
  ...S_FORMU_SAHIS_KOLON_ILK_YUZDE,
  100 - S_FORMU_SAHIS_KOLON_ILK_YUZDE.reduce((a, b) => a + b, 0)
];
const S_FORMU_SAHIS_HUCRE_PADDING_CM = 0.05;

/* === S Formu Veri Kaynak Eşlemeleri ===
   Her alan için kullanıcı: Operasyon, Mahkeme, Sabit veya Manuel seçebilir.
   Seçim tarayıcıda localStorage'da saklanır.
   "Sabit" seçilirse o alandaki değer her yeni formda otomatik gelir. */
const S_FORMU_ESLESME_KEY = "s_formu_alan_eslemeleri_v1";

const S_FORMU_KAYNAK_SECENEKLERI = [
  { id: "OPERASYON", etiket: "Operasyon" },
  { id: "MAHKEME", etiket: "Mahkeme" },
  { id: "SABIT", etiket: "Sabit" },
  { id: "MANUEL", etiket: "Manuel" }
];

const S_FORMU_ALAN_LISTESI = [
  { id: "ilBirimi", etiket: "İl Birimi", varsayilan: "SABIT", sabitGoster: true },
  { id: "duzenlemeTarihi", etiket: "Formun Düzenlenme Tarihi", varsayilan: "MANUEL" },
  { id: "operasyonSekli", etiket: "Operasyon Şekli (Planlı / Ani Gelişen)", varsayilan: "OPERASYON" },
  { id: "operasyonYapanBuroAmirligi", etiket: "Operasyon Yapan Büro Amirliği", varsayilan: "OPERASYON" },
  { id: "savcilikHazirlikNo", etiket: "Savcılık Hazırlık Numarası", varsayilan: "OPERASYON" },
  { id: "operasyonAdiKodu", etiket: "Operasyon Adı-Kodu", varsayilan: "OPERASYON" },
  { id: "olayNumarasi", etiket: "Olay Numarası", varsayilan: "OPERASYON" },
  { id: "operasyonTarihi", etiket: "Operasyon Tarihi", varsayilan: "OPERASYON" },
  { id: "olayIntikalSekli", etiket: "Olay İntikal Şekli (tüm kutucuklar)", varsayilan: "MANUEL" },
  { id: "ebysNo", etiket: "EBYS NO", varsayilan: "MANUEL" },
  { id: "sucMaddeleri", etiket: "İşlenen Suç (TCK Maddeleri)", varsayilan: "OPERASYON" },
  { id: "orgutKategorisi", etiket: "Suç Örgütü Kategorisi", varsayilan: "MANUEL" },
  { id: "orgutAdi", etiket: "Örgüt İsmi / Lideri", varsayilan: "MANUEL" },
  { id: "orgutDigerAciklama", etiket: "Örgüt — Diğer açıklama", varsayilan: "MANUEL" },
  { id: "cmkTedbirleri", etiket: "CMK Tedbirleri tablosu (135 / 139 / 140 / 128)", varsayilan: "MANUEL" },
  { id: "elkonulanMateryaller", etiket: "Elkonulan Dijital Materyaller (metin)", varsayilan: "OPERASYON" },
  { id: "supheliSayisi", etiket: "Şüpheli Sayısı", varsayilan: "OPERASYON" },
  { id: "yakalanan", etiket: "Yakalanan Sayısı", varsayilan: "OPERASYON" },
  { id: "firar", etiket: "Firar Sayısı", varsayilan: "OPERASYON" },
  { id: "tutuklu", etiket: "Tutuklu Sayısı", varsayilan: "MAHKEME" },
  { id: "adliKontrol", etiket: "Adli Kontrol Sayısı", varsayilan: "MAHKEME" },
  { id: "serbest", etiket: "Serbest Sayısı", varsayilan: "MAHKEME" },
  { id: "halenGozalti", etiket: "Halen Gözaltı Sayısı", varsayilan: "MANUEL" },
  { id: "sahis_kimlikNo", etiket: "Şahıs Listesi — TC Kimlik No", varsayilan: "OPERASYON" },
  { id: "sahis_uyruk", etiket: "Şahıs Listesi — Uyruk", varsayilan: "SABIT", sabitGoster: true },
  { id: "sahis_adSoyad", etiket: "Şahıs Listesi — Ad Soyad", varsayilan: "OPERASYON" },
  { id: "sahis_dogumTarihi", etiket: "Şahıs Listesi — Doğum Tarihi", varsayilan: "MANUEL" },
  { id: "sahis_yakalamaYapilanIl", etiket: "Şahıs Listesi — Yakalama Yapılan İl", varsayilan: "OPERASYON" },
  { id: "sahis_meslek", etiket: "Şahıs Listesi — Meslek", varsayilan: "MANUEL" },
  { id: "sahis_durum", etiket: "Şahıs Listesi — Durum", varsayilan: "MAHKEME" },
  { id: "ozetMetni", etiket: "Operasyon Özet Metni (paragraflar)", varsayilan: "MANUEL" },
  { id: "duzenleyenAdSoyad", etiket: "Düzenleyen — Ad Soyad", varsayilan: "SABIT", sabitGoster: true },
  { id: "duzenleyenUnvani", etiket: "Düzenleyen — Unvan", varsayilan: "SABIT", sabitGoster: true },
  { id: "duzenleyenBirim", etiket: "Düzenleyen — Rütbe", varsayilan: "SABIT", sabitGoster: true },
  { id: "onaylayanTarih", etiket: "Onaylayan — Tarih", varsayilan: "MANUEL" },
  { id: "onaylayanUnvani", etiket: "Onaylayan — Unvan", varsayilan: "SABIT", sabitGoster: true },
  { id: "onaylayanAdSoyad", etiket: "Onaylayan — Ad Soyad", varsayilan: "SABIT", sabitGoster: true }
];

function sFormuVarsayilanEslemeler() {
  const out = {};
  S_FORMU_ALAN_LISTESI.forEach((alan) => {
    const sabitDeger =
      alan.varsayilan === "SABIT" && S_FORMU_IMZA_VARSAYILAN[alan.id]
        ? S_FORMU_IMZA_VARSAYILAN[alan.id]
        : "";
    out[alan.id] = { kaynak: alan.varsayilan, sabitDeger };
  });
  return out;
}

function sFormuEslemeleriOku() {
  try {
    const ham = localStorage.getItem(S_FORMU_ESLESME_KEY);
    if (!ham) return sFormuVarsayilanEslemeler();
    const parse = JSON.parse(ham);
    if (!parse || typeof parse !== "object") return sFormuVarsayilanEslemeler();
    const out = sFormuVarsayilanEslemeler();
    S_FORMU_ALAN_LISTESI.forEach((alan) => {
      const kayit = parse[alan.id];
      if (kayit && typeof kayit === "object") {
        const k = String(kayit.kaynak || "").toUpperCase();
        let sabitDeger = typeof kayit.sabitDeger === "string" ? kayit.sabitDeger : "";
        if (!sabitDeger && alan.varsayilan === "SABIT" && S_FORMU_IMZA_VARSAYILAN[alan.id]) {
          sabitDeger = S_FORMU_IMZA_VARSAYILAN[alan.id];
        }
        out[alan.id] = {
          kaynak: ["OPERASYON", "MAHKEME", "SABIT", "MANUEL"].includes(k) ? k : alan.varsayilan,
          sabitDeger
        };
      }
    });
    return out;
  } catch {
    return sFormuVarsayilanEslemeler();
  }
}

function sFormuEslemeleriYaz(eslemeler) {
  try {
    localStorage.setItem(S_FORMU_ESLESME_KEY, JSON.stringify(eslemeler || {}));
  } catch {
    /* localStorage erişimi reddedildi - sessiz geç */
  }
}

/** Operasyon Takip + Mahkeme Durumu dışı — S formunda elle / sabit doldurulan alanlar */
const S_FORMU_DIS_VERI_ALANLARI = S_FORMU_ALAN_LISTESI.filter(
  (a) => a.varsayilan !== "OPERASYON" && a.varsayilan !== "MAHKEME"
);

/**
 * S Formu dış veri şablonu: tek satır örnek. Olay intikal: seçenekleri | ile ayırın (formdaki metinlerle aynı).
 * CMK sütunları: uygulandı Evet/Hayır; tarihler GG.AA.YYYY veya GG/AA/YYYY.
 */
function sFormuDisVeriSablonExcelIndir() {
  const basliklar = [];
  const ornek = [];

  for (const alan of S_FORMU_DIS_VERI_ALANLARI) {
    if (alan.id === "cmkTedbirleri") {
      for (const cmkAd of S_FORMU_CMK_TEDBIRLERI) {
        basliklar.push(`${cmkAd} — uygulandı (Evet/Hayır)`);
        basliklar.push(`${cmkAd} — şüpheli sayısı`);
        basliklar.push(`${cmkAd} — karar tarihi`);
        basliklar.push(`${cmkAd} — sonlandırma tarihi`);
        const v = S_FORMU_ORNEK_VERI.cmkTedbirleri?.[cmkAd] || {};
        ornek.push(v.uygulandi ? "Evet" : "Hayır");
        ornek.push(String(v.supheliSayisi ?? ""));
        ornek.push(String(v.kararTarihi ?? "").replace(/\//g, "."));
        ornek.push(String(v.sonlandirmaTarihi ?? "").replace(/\//g, "."));
      }
      continue;
    }
    basliklar.push(alan.etiket);
    const ex = S_FORMU_ORNEK_VERI[alan.id];
    if (alan.id === "olayIntikalSekli" && Array.isArray(ex)) {
      ornek.push(ex.join("|"));
    } else if (alan.id === "ozetMetni") {
      const t = String(ex ?? "");
      ornek.push(t.length > 800 ? `${t.slice(0, 800)}...` : t);
    } else {
      ornek.push(ex == null || typeof ex === "object" ? "" : String(ex));
    }
  }

  const ws = XLSX.utils.aoa_to_sheet([basliklar, ornek]);
  ws["!cols"] = basliklar.map((h) => ({
    wch: Math.min(48, Math.max(12, String(h).length + 2))
  }));
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "S formu dis veriler");
  XLSX.writeFile(wb, "s_formu_dis_veriler_sablon.xlsx");
}

/* encoding-guard:ignore-start
   Bu sözlükte BİLİNÇLİ olarak Türkçe karakteri eksik varyantlar var
   (Excelden gelen bozuk başlıkları yakalamak için). Lütfen "düzeltmeyin". */
const ALAN_ESLESMELERI = {
  tc_no: ["tc_no", "tckn", "tc kimlik no", "t.c. kimlik no", "tc kimlik numarasi", "kimlik no"],
  ad_soyad: [
    "ad_soyad",
    "adi soyadi",
    "ad soyad",
    "adı soyadı",
    "isim soyisim",
    "ad ve soyad",
    "ahsın kimlik bilgileri ad soyad",
    "şahsın kimlik bilgileri ad soyad"
  ],
  anne_adi: ["anne_adi", "anne adi", "ana adi", "ana ad", "anne adı", "anne ad", "anne"],
  baba_adi: ["baba_adi", "baba adi", "baba adı", "baba ad", "baba"],
  dogum_tarihi: ["dogum_tarihi", "dogum tarihi", "doum tarihi", "doğum tarihi"],
  dogum_yeri: ["dogum_yeri", "dogum yeri", "doum yeri", "doğum yeri"],
  il: [
    "il",
    "sehir",
    "ehir",
    "nufusa kayitli il",
    "nüfusa kayıtlı il",
    "nufus il",
    "nüfus il"
  ],
  ilce: ["ilce", "ilçe", "nufusa kayitli ilce", "nüfusa kayıtlı ilçe", "nufus ilce", "nüfus ilçe"],
  /** Matbuu: İl ve İlçe tek hücrede (örn. NKO İLÇE/İL) — yalnızca bu kolon kullanılır */
  nufus_il_ilce: [
    "nufus_il_ilce",
    "nufusa kayitli il ilce",
    "nüfusa kayıtlı il ilçe",
    "nko ilçe/il",
    "nko ilce/il",
    "nko ilce il",
    "ilce/il",
    "ilce il"
  ],
  adres: ["adres", "ikamet adresi", "ikamet_adresi", "acik adres", "açık adres", "arama adresi", "aranan yerin adresi", "arama yeri adresi", "arama yeri", "tespit edilen adres", "sahsin adresi", "sahsın adresi"],
  telefon: ["telefon", "gsm", "telefon no", "telefon numarasi"],
  kimlik_beyan_tipi: ["kimlik_beyan_tipi", "kimlik beyan tipi", "kimlik beyanı tipi"],
  cilt_no: ["cilt_no", "cilt no"],
  aile_sira_no: ["aile_sira_no", "aile sira no", "aile sıra no"],
  sira_no: ["sira_no", "sıra no", "sira no"],
  mahalle: [
    "mahalle",
    "nufusa kayitli oldugu mahalle",
    "nüfusa kayıtlı olduu mahalle",
    "nko mahalle/köy",
    "nko mahalle koy",
    "mahalle/köy",
    "mahalle koy"
  ],
  koy: ["koy", "köy"],
  meslek: ["meslek", "meslegi", "meslei"],
  aylik_gelir: ["aylik_gelir", "aylık gelir", "aylik gelir"],
  is_adresi: ["is_adresi", "i adresi", "is adresi"],
  eposta: ["eposta", "e-posta", "elektronik posta adresi"],
  egitim_durumu: ["egitim_durumu", "eitim durumu", "egitim durumu"],
  medeni_hal: ["medeni_hal", "medeni hali", "medeni hal"],
  cinsiyet: ["cinsiyet", "cinsiyeti"],
  olay_no: ["olay_no", "olay no"],
  olay_turu: ["olay_turu", "olay türü", "olay turu"],
  ust_arama_nedeni: ["ust_arama_nedeni", "üst arama nedeni", "ust arama nedeni"],
  olay_yeri: ["olay_yeri", "olay yeri", "yer"],
  olay_tarihi: ["olay_tarihi", "olay tarihi", "yakalama tarihi/saat"],
  olay_saati: ["olay_saati", "olay saati", "saat"],
  olay_konusu: ["olay_konusu", "olayin konusu", "olayın konusu"],
  gorusme_durumu: ["gorusme_durumu", "gorusme durumu", "görüşme durumu", "görüme durumu"],
  haber_verilen_kisi: ["haber_verilen_kisi", "haber verilen kisi", "haber verilen kişi", "haber verilen kii"],
  yakinlik_derecesi: ["yakinlik_derecesi", "yakınlık derecesi", "yakinlik derecesi"],
  suc: ["suc", "suç", "suçun ilendii suç", "suçun isnat edildiği suç", "isnat edilen suc", "isnat edilen suç"],
  suc_yeri: ["suc_yeri", "suç yeri", "yer", "cadde", "sokak"],
  yakalama_kosullari: [
    "yakalama_kosullari",
    "yakalamanın hangi koullarda yapıldıı",
    "yakalamanın hangi koşullarda yapıldığı"
  ],
  yakalayan_gorevli: ["yakalayan_gorevli", "yakalamaya neden olan suç", "yakalama neden olan suc"],
  yakalamayi_yapan: [
    "yakalamayi_yapan",
    "yakalamayı yapan görevli kiiler",
    "yakalamayı yapan görevli kişiler"
  ],
  tespit_eden: ["tespit_eden", "yakalamayı tespit eden kolluk görevlileri"],
  savci: [
    "savci",
    "yakalamanın haber verildii cumhuriyet savcısı",
    "yakalamanın haber verildiği cumhuriyet savcısı",
    "cumhuriyet savcısı"
  ],
  gozalti_emri: ["gozalti_emri", "gözaltına alma emrini veren cumhuriyet savcısı"],
  gozalti_tarih_saat: ["gozalti_tarih_saat", "gözaltına alınmanın tarih ve saati"],
  yakalama_nedeni: ["yakalama_nedeni", "yakalama nedeni", "yakalamanın nedeni"],
  esya_listesi: ["esya_listesi", "eya listesi", "esya listesi"],
  aranan_yerin_adresi: [
    "aranan_yerin_adresi",
    "aranan yerin adresi",
    "aranan yer adresi",
    "arama adresi",
    "arama yeri adresi"
  ],
  arama_tarihi: ["arama_tarihi", "aramanin tarihi", "aramanın tarihi", "arama tarihi", "tutanak arama tarihi"],
  bassavcilik_yeri: [
    "bassavcilik_yeri",
    "bassavcilik",
    "cumhuriyet bassavciligi",
    "cumhuriyet basavcılıı",
    "cumhuriyet başsavcılığı",
    "savcilik yeri",
    "savcilik ili"
  ],
  sorusturma_sayisi: [
    "sorusturma_sayisi",
    "sorusturma sayisi",
    "soruturma sayısı",
    "sorusturma no",
    "soruturma no"
  ],
  savcilik_dosya_numarasi: [
    "savcilik_dosya_numarasi",
    "savcilik-dosya numarasi",
    "savcilik dosya numarasi",
    "savcılık dosya numarası",
    "savcilik-dosya numarası",
    "savcilik dosya no",
    "SAVCILIK-DOSYA NUMARASI"
  ],
  ssm_operasyon_no: [
    "ssm_operasyon_no",
    "ssm operasyon no",
    "ssmoperasyonno",
    "ssm operasyon numarasi",
    "ssm operasyon numarası"
  ],
  sulh_ceza_hakimligi: [
    "sulh_ceza_hakimligi",
    "sulh ceza hakimligi",
    "sulh ceza hakimlii",
    "sulh ceza hakimliği",
    "sulh ceza"
  ],
  arama_karari_yili: ["arama_karari_yili", "arama karari yili", "karar yili", "d is yili"],
  arama_karari_no: [
    "arama_karari_no",
    "arama karari no",
    "arama kararı no",
    "dis sayisi",
    "d is sayisi",
    "d. is sayisi",
    "d i sayısı"
  ],
  karar_konusu_sahis: [
    "karar_konusu_sahis",
    "karar konusu sahis",
    "kararda adi gecen",
    "kararda adı geçen"
  ],
  gelis_tarihi: ["gelis_tarihi", "geli tarihi", "varis tarihi", "adrese gelis", "adrese geli"],
  gelis_saati: ["gelis_saati", "geli saati", "varis saati", "varı saati"],
  kapiyi_acan: ["kapiyi_acan", "kapıyı açan", "kapiyi acan", "kapiyi açan", "kapi acan"],
  arama_baslama_saati: [
    "arama_baslama_saati",
    "arama baslama saati",
    "aranmaya baslama",
    "aranmaya balama saati",
    "aranmaya başlama saati",
    "arama saati"
  ],
  arac: [
    "arac",
    "araç",
    "aracı",
    "araci",
    "plaka",
    "tespit edilen arac",
    "tespit edilen araç",
    "arac bilgisi",
    "araç bilgisi",
    "aracı bilgisi",
    "araci bilgisi",
    "araçlar",
    "araclar",
    "arac_plaka",
    "araç_plaka"
  ]
};

/* encoding-guard:ignore-end */

const ZORUNLU_ALANLAR = ["anne_adi", "dogum_tarihi", "ad_soyad", "tc_no"];

/**
 * Op. Matbuu Form — bellekte yüklü Excel yokken kullanılacak hazır örnek şablon.
 * ExcelJS: dar sütun + metin kaydır; başlıklar manuel eşleştirme ile uyumlu.
 */
async function opMatbuuHazirSablonExcelIndir() {
  try {
    const ExcelJSImport = await import("exceljs");
    const ExcelJS = ExcelJSImport.default ?? ExcelJSImport;
    const basliklar = [
      "T.C. Kimlik No",
      "Adı ve Soyadı",
      "Baba Adı",
      "Anne Adı",
      "Doğum Yeri",
      "Doğum Tarihi",
      "Nüfusa Kayıtlı Olduğu İl - İlçe (tek kolon, örn. NKO İLÇE/İL)",
      "Nüfusa Kayıtlı Olduğu Mahalle / Köy",
      "İkamet Adresi",
      "Telefon",
      "Meslek",
      "Operasyon Adı-Kodu",
      "SAVCILIK-DOSYA NUMARASI (örn. TURHAL-2025/1462)"
    ];
    const degerler = [
      "10325472598",
      "HAMZA ALYÜREK",
      "MEHMET",
      "AYŞE",
      "TOKAT",
      "30.01.2004",
      "TURHAL / TOKAT",
      "YEŞİLYURT MAH.",
      "Örnek ikamet adresi",
      "05551112233",
      "GARSON",
      "2026-60-03",
      "TOKAT-2026/1779"
    ];
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet("Ornek");
    ws.addRow(basliklar);
    ws.addRow(degerler);
    /** Dar sütun; uzun başlıklar hücre içinde kayar */
    const genislikler = [11, 13, 9, 9, 9, 10, 10, 10, 10, 9, 8, 10, 11];
    ws.columns = genislikler.map((w) => ({ width: w }));
    for (let r = 1; r <= 2; r += 1) {
      const row = ws.getRow(r);
      row.height = r === 1 ? 52 : 32;
      row.eachCell({ includeEmpty: true }, (cell) => {
        cell.alignment = { wrapText: true, vertical: "top", horizontal: "left" };
        cell.font = { name: "Calibri", size: 11, ...(r === 1 ? { bold: true } : {}) };
      });
    }
    const buffer = await wb.xlsx.writeBuffer();
    const blob = new Blob([buffer], {
      type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = "matbuu_ornek_sablon.xlsx";
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
  } catch (err) {
    console.error(err);
    alert("Örnek Excel oluşturulurken bir hata oluştu.");
  }
}

const ESLESTIRME_STORAGE_KEY = "op_matbuu_eslestirme_v1";
const DEFAULT_SUC_MADDELERI = [
  {
    id: "tck_158_1_f",
    etiket: "TCK 158/1-f",
    metin: "TCK 158 1/f Nitelikli Dolandırıcılık"
  },
  {
    id: "kanun_7258_spor",
    etiket: "7258 Bahis",
    metin: "7258 sayılı Kanun kapsamında Futbol ve Diğer Spor Müsabakalarında Bahis ve Şans Oyunları Düzenlenmesi Hakkında Kanun"
  },
  {
    id: "tck_282",
    etiket: "TCK 282",
    metin: "TCK 282 Suçtan Kaynaklanan Malvarlığı Değerlerini Aklama"
  }
];

const YAKALAMA_DURUMU_TEMEL = ["ŞAHIS ELDE", "FİRAR", "ASKER", "YURTDIŞI", "CEZAEVİNDE"];
/** İşlem yapılmadı satırlarında özel durum alt istatistik sırası (operasyon yakalama ile uyumlu). */
const ISLEM_YAPILMADI_OZEL_DURUM_SIRASI = ["ASKER", "YURTDIŞI", "CEZAEVİNDE"];
const MAHKEME_DURUMU_SIRASI = [
  "TUTUKLAMA",
  "ADLİ KONTROL EV HAPSİ",
  "ADLİ KONTROL YURTDIŞI İMZA",
  "SERBEST",
  "İŞLEM YAPILMADI"
];
const MAHKEME_DURUMU_RENKLERI = {
  TUTUKLAMA: { backgroundColor: "#fecaca", color: "#7f1d1d" },
  "ADLİ KONTROL EV HAPSİ": { backgroundColor: "#fdba74", color: "#7c2d12" },
  "ADLİ KONTROL YURTDIŞI İMZA": { backgroundColor: "#fde68a", color: "#713f12" },
  SERBEST: { backgroundColor: "#86efac", color: "#14532d" },
  "İŞLEM YAPILMADI": { backgroundColor: "#e5e7eb", color: "#334155" }
};

const GENEL_ISTATISTIK_OZET_METRIK_RENKLERI = {
  supheliSayisi: { backgroundColor: "#e0f2fe", color: "#0b1f5e" },
  yakalanan: { backgroundColor: "#dcfce7", color: "#14532d" },
  tutuklu: MAHKEME_DURUMU_RENKLERI.TUTUKLAMA,
  adliKontrolEvHapsi: MAHKEME_DURUMU_RENKLERI["ADLİ KONTROL EV HAPSİ"],
  adliKontrolYurtdisiImza: MAHKEME_DURUMU_RENKLERI["ADLİ KONTROL YURTDIŞI İMZA"],
  serbest: MAHKEME_DURUMU_RENKLERI.SERBEST,
  tck135UygulananSahisSayisi: { backgroundColor: "#ede9fe", color: "#4c1d95" }
};

const GENEL_ISTATISTIK_OZET_METRIKLERI = [
  { anahtar: "supheliSayisi", satirlar: ["ŞÜPHELİ", "SAYISI"] },
  { anahtar: "yakalanan", satirlar: ["YAKALANAN"] },
  { anahtar: "tutuklu", satirlar: ["TUTUKLU"] },
  { anahtar: "adliKontrolEvHapsi", satirlar: ["ADLİ KONTROL", "EV HAPSİ"] },
  { anahtar: "adliKontrolYurtdisiImza", satirlar: ["ADLİ KONTROL", "YURTDIŞI İMZA"] },
  { anahtar: "serbest", satirlar: ["SERBEST"] },
  { anahtar: "tck135UygulananSahisSayisi", satirlar: ["TCK 135", "UYGULANAN ŞAHIS SAYISI"] }
];

function genelIstatistikOzetSayiDegeri(ham) {
  const n = Number(String(ham ?? "").replace(/[^\d]/g, ""));
  return Number.isFinite(n) ? n : 0;
}

function genelIstatistikOzetSayilariHesapla(satirlar) {
  const toplamAlan = (alan) =>
    (satirlar || []).reduce((toplam, { satir }) => toplam + genelIstatistikOzetSayiDegeri(satir?.[alan]), 0);
  return {
    supheliSayisi: toplamAlan("supheliSayisi"),
    yakalanan: toplamAlan("yakalanan"),
    tutuklu: toplamAlan("tutuklu"),
    adliKontrolEvHapsi: toplamAlan("adliKontrolEvHapsi"),
    adliKontrolYurtdisiImza: toplamAlan("adliKontrolYurtdisiImza"),
    serbest: toplamAlan("serbest"),
    tck135UygulananSahisSayisi: toplamAlan("tck135UygulananSahisSayisi")
  };
}

function genelIstatistikOzetMetrikStili(anahtar) {
  const renk = GENEL_ISTATISTIK_OZET_METRIK_RENKLERI[anahtar] || MAHKEME_DURUMU_RENKLERI["İŞLEM YAPILMADI"];
  return {
    backgroundColor: renk.backgroundColor,
    color: renk.color,
    borderColor: renk.color
  };
}

function renkHashiOlustur(metin) {
  let hash = 0;
  const t = String(metin ?? "");
  for (let i = 0; i < t.length; i += 1) hash = (hash * 31 + t.charCodeAt(i)) | 0;
  return Math.abs(hash);
}

function otomatikDurumRengiUret(durumHam) {
  const hash = renkHashiOlustur(durumHam);
  const hue = hash % 360;
  return {
    backgroundColor: `hsl(${hue} 75% 92%)`,
    color: `hsl(${hue} 45% 28%)`
  };
}

function mahkemeDurumlariniSirala(durumlar) {
  const oncelik = new Map(MAHKEME_DURUMU_SIRASI.map((durum, index) => [durum, index]));
  const tekil = Array.from(new Set(durumlar.filter(Boolean)));
  return tekil.sort((a, b) => {
    const aOncelik = oncelik.has(a) ? oncelik.get(a) : Number.MAX_SAFE_INTEGER;
    const bOncelik = oncelik.has(b) ? oncelik.get(b) : Number.MAX_SAFE_INTEGER;
    if (aOncelik !== bOncelik) return aOncelik - bOncelik;
    return a.localeCompare(b, "tr-TR", { sensitivity: "base" });
  });
}

/** Mahkeme durumu `<select>` / `<option>` sınıfı (tablo paleti ile uyumlu). */
function mahkemeDurumOptionSinifi(durumHam) {
  const d = String(durumHam ?? "").toLocaleUpperCase("tr-TR").trim();
  if (d === "TUTUKLAMA") return "opMahkemeOpt-tutuklama";
  if (d === "ADLİ KONTROL EV HAPSİ") return "opMahkemeOpt-ev-hapsi";
  if (d === "ADLİ KONTROL YURTDIŞI İMZA") return "opMahkemeOpt-yurtdisi-imza";
  if (d === "SERBEST") return "opMahkemeOpt-serbest";
  if (d === "İŞLEM YAPILMADI") return "opMahkemeOpt-islem-yapilmadi";
  return "";
}

const MAHKEME_DURUM_BOS_SECIM_STILI = { backgroundColor: "#f1f5f9", color: "#475569" };

/** MAHKEME DURUMU İSTATİSTİĞİ sırası (TUTUKLAMA → … → İŞLEM YAPILMADI). */
function mahkemeDurumSiraIndeksi(durumHam) {
  const d = String(durumHam ?? "").toLocaleUpperCase("tr-TR").trim();
  const idx = MAHKEME_DURUMU_SIRASI.indexOf(d);
  if (idx >= 0) return idx;
  if (!d) return MAHKEME_DURUMU_SIRASI.length;
  return MAHKEME_DURUMU_SIRASI.length + 1;
}

/** S formu şahıs DURUM sütunu — Mahkeme Takip sırası (TUTUKLU → ADLİ KONTROL … → SERBEST). */
function sFormuSahisDurumSiraIndeksi(durumHam) {
  const d = String(durumHam ?? "")
    .toLocaleUpperCase("tr-TR")
    .trim()
    .replace(/\s*\n\s*/g, " ");
  if (!d) return MAHKEME_DURUMU_SIRASI.length + 2;
  if (d === "TUTUKLU" || d === "TUTUKLAMA") return 0;
  if (d.includes("YURTDIŞI") || d.includes("YURTDISI")) return 2;
  if (d.includes("EV HAPSİ") || d.includes("EV HAPSI")) return 1;
  if (
    d.includes("ADLİ KONTROL") ||
    d.includes("ADLI KONTROL") ||
    d.startsWith("ADLİ KONTR") ||
    d.startsWith("ADLI KONTR")
  ) {
    return 1;
  }
  const mahkemeIdx = MAHKEME_DURUMU_SIRASI.indexOf(d);
  if (mahkemeIdx >= 0) return mahkemeIdx;
  if (d === "HALEN GÖZALTI" || d === "HALEN GOZALTI") return 3;
  if (d === "YAKALANDI") return 4;
  if (d === "SERBEST") return 5;
  if (d === "FİRAR" || d === "FIRAR") return 6;
  if (d === "İŞLEM YAPILMADI" || d === "ISLEM YAPILMADI") return 7;
  return MAHKEME_DURUMU_SIRASI.length + 1;
}

function sFormuSahisListesiSirala(liste) {
  const arr = Array.isArray(liste) ? liste : [];
  return [...arr]
    .sort((a, b) => {
      const ds = sFormuSahisDurumSiraIndeksi(a.durum) - sFormuSahisDurumSiraIndeksi(b.durum);
      if (ds !== 0) return ds;
      return (a.adSoyad || "").localeCompare(b.adSoyad || "", "tr", { sensitivity: "base" });
    })
    .map((s, idx) => ({
      ...s,
      sira: idx + 1,
      durum: sFormuDurumKayitNormalize(s.durum)
    }));
}

/** Mahkeme Takip metninden ADLİ KONTROL sonrası parantez satırı — örn. (EV HAPSİ), (YURTDIŞI İMZA) */
function sFormuAdliKontrolParantezSatir(mahkemeDurumHam) {
  const d = String(mahkemeDurumHam ?? "")
    .toLocaleUpperCase("tr-TR")
    .trim()
    .replace(/\s+/g, " ");
  const onEk = d.replace(/^ADL[Iİ]\s*KONTROL\s*/i, "").trim();
  if (!onEk || onEk === d) return "";
  return `(${onEk})`;
}

/** Mahkeme Takip yakalamaDurumu → S formu DURUM (Mahkeme metniyle birebir, parantez içi büyük harf). */
function sFormuMahkemeDurumMetni(dHam) {
  const ham = String(dHam ?? "").trim();
  const d = ham.toLocaleUpperCase("tr-TR").trim().replace(/\s+/g, " ");
  if (!d) return "";
  if (d === "TUTUKLAMA") return "TUTUKLU";
  if (d.startsWith("ADLİ KONTROL") || d.startsWith("ADLI KONTROL")) {
    const alt = sFormuAdliKontrolParantezSatir(ham);
    return alt ? `ADLİ KONTROL\n${alt}` : "ADLİ KONTROL";
  }
  if (d === "SERBEST") return "SERBEST";
  if (d === "HALEN GÖZALTI" || d === "HALEN GOZALTI") return "HALEN GÖZALTI";
  if (d === "İŞLEM YAPILMADI" || d === "ISLEM YAPILMADI") return "";
  return ham;
}

function sFormuDurumIkinciSatirDuzenle(satir2) {
  const s = String(satir2 ?? "").trim();
  if (!s) return "";
  const m = s.match(/^\((.+)\)$/);
  const icerik = (m ? m[1] : s).toLocaleUpperCase("tr-TR").trim().replace(/\s+/g, " ");
  if (!icerik) return "";
  return `(${icerik})`;
}

/** Tek satır veya mahkeme tam metnini tablo/Word için 2 satıra açar. */
function sFormuDurumIkiSatirGoster(durumHam) {
  const metin = String(durumHam ?? "").trim();
  if (!metin) return "";
  if (metin.includes("\n")) {
    const satirlar = metin.split("\n");
    const ust = satirlar[0].trim();
    const alt = satirlar.slice(1).join(" ").trim();
    const ustNorm = ust.toLocaleUpperCase("tr-TR");
    if (ustNorm.includes("ADLİ KONTROL") || ustNorm.includes("ADLI KONTROL")) {
      const altSatir = sFormuDurumIkinciSatirDuzenle(alt);
      return altSatir ? `ADLİ KONTROL\n${altSatir}` : "ADLİ KONTROL";
    }
    return metin;
  }
  return sFormuMahkemeDurumMetni(metin);
}

function sFormuSahisColgroupHtml() {
  return `<colgroup>\n${S_FORMU_SAHIS_KOLON_YUZDE.map((y) => `  <col style="width:${y}%" />`).join("\n")}\n</colgroup>`;
}

function sFormuDurumKayitNormalize(durumHam) {
  return sFormuDurumIkiSatirGoster(durumHam);
}

function sFormuDurumHtmlHucre(durumHam) {
  const esc = (v) =>
    String(v ?? "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;");
  return sFormuDurumIkiSatirGoster(durumHam)
    .split("\n")
    .map((satir) => esc(satir))
    .join("<br/>");
}

function sFormuDurumDocxParagraflar(durumHam) {
  const satirlar = sFormuDurumIkiSatirGoster(durumHam)
    .split("\n")
    .map((s) => s.trim())
    .filter(Boolean);
  if (satirlar.length === 0) {
    return [docxParag("", { align: DocxAlignment.CENTER, line: 260 })];
  }
  return satirlar.map((satir) => docxParag(satir, { align: DocxAlignment.CENTER, line: 260 }));
}

const OPERASYON_YAKALAMA_DURUMU_SET = new Set(
  [...YAKALAMA_DURUMU_TEMEL, "ASKERDE"].map((x) =>
    String(x).toLocaleUpperCase("tr-TR").trim()
  )
);

/** Operasyon satırından yakalama durumunu okur (mahkeme alanına dönüşmüş kayıtlarda ilce yedek). */
function operasyonKaynakYakalamaDurumu(satir) {
  const ham = String(satir?.yakalamaDurumu ?? "").trim();
  const norm = ham.toLocaleUpperCase("tr-TR");
  if (OPERASYON_YAKALAMA_DURUMU_SET.has(norm)) return ham;
  const ilceHam = String(satir?.ilce ?? "").trim();
  const ilceNorm = ilceHam.toLocaleUpperCase("tr-TR");
  if (ilceHam && OPERASYON_YAKALAMA_DURUMU_SET.has(ilceNorm)) return ilceHam;
  return ham;
}

function operasyonSahisEldeMi(satir) {
  return (
    String(operasyonKaynakYakalamaDurumu(satir) ?? "").toLocaleUpperCase("tr-TR").trim() ===
    "ŞAHIS ELDE"
  );
}

function ekGozaltiSahisSatirAnahtari(satir, tabloIndeks) {
  const id = String(satir?.id ?? "").trim();
  if (id) return id;
  return `idx-${tabloIndeks}`;
}

function mahkemeOzelDurumuYakalamaDurumundan(yakalamaDurumuHam) {
  const d = String(yakalamaDurumuHam ?? "").toLocaleUpperCase("tr-TR").trim();
  if (!d) return "";
  if (d === "ŞAHIS ELDE" || d === "FİRAR") return "";
  if (MAHKEME_DURUMU_SIRASI.includes(d)) return "";
  return String(yakalamaDurumuHam ?? "").trim() || d;
}

/** İşlem yapılmadı + özel durum (ilce) sayaçlarını kart listesine çevirir. */
function mahkemeIslemYapilmadiOzelIstatistikSatirlari(islemOzelHam) {
  const ham = islemOzelHam && typeof islemOzelHam === "object" ? islemOzelHam : {};
  const kalan = new Map();
  Object.entries(ham).forEach(([anahtar, sayi]) => {
    const n = Number(sayi) || 0;
    if (n <= 0) return;
    const norm = String(anahtar ?? "")
      .trim()
      .toLocaleUpperCase("tr-TR");
    kalan.set(norm, (kalan.get(norm) || 0) + n);
  });
  const sonuc = [];
  const sabitCek = (kod) => {
    let sayi = kalan.get(kod) || 0;
    if (kod === "ASKER") sayi += kalan.get("ASKERDE") || 0;
    if (sayi > 0) {
      sonuc.push({ etiket: kod, ozelDurum: kod, sayi });
    }
    kalan.delete(kod);
    if (kod === "ASKER") kalan.delete("ASKERDE");
  };
  ISLEM_YAPILMADI_OZEL_DURUM_SIRASI.forEach(sabitCek);
  if (kalan.has("")) {
    sonuc.push({ etiket: "ÖZEL DURUM BELİRTİLMEDİ", ozelDurum: "", sayi: kalan.get("") });
    kalan.delete("");
  }
  [...kalan.entries()]
    .sort(([a], [b]) => a.localeCompare(b, "tr-TR", { sensitivity: "base" }))
    .forEach(([norm, sayi]) => {
      sonuc.push({ etiket: norm, ozelDurum: norm, sayi });
    });
  return sonuc;
}

/** Modül düzeyi — operasyon→mahkeme dönüşümü App dışından da çağrılır. */
function adSoyadIsimNormalSoyisimBuyukYap(deger) {
  const parcali = String(deger ?? "")
    .trim()
    .split(/\s+/)
    .filter(Boolean);
  if (parcali.length === 0) return "";
  if (parcali.length === 1) return parcali[0].toLocaleUpperCase("tr-TR");
  const isimler = parcali.slice(0, -1).map((kelime) => {
    const lower = kelime.toLocaleLowerCase("tr-TR");
    return lower.charAt(0).toLocaleUpperCase("tr-TR") + lower.slice(1);
  });
  const soyisim = parcali[parcali.length - 1].toLocaleUpperCase("tr-TR");
  return [...isimler, soyisim].join(" ");
}

function operasyonSatirlariniMahkemeyeCevir(satirlar) {
  return (Array.isArray(satirlar) ? satirlar : []).map((satir) => {
    const opYakalama = operasyonKaynakYakalamaDurumu(satir);
    const ozelDurum = mahkemeOzelDurumuYakalamaDurumundan(opYakalama);
    return {
      ...satir,
      adSoyad: adSoyadIsimNormalSoyisimBuyukYap(satir.adSoyad),
      yakalamaDurumu: ozelDurum ? "İŞLEM YAPILMADI" : "",
      ilIciDisi: "",
      il: "",
      ilce: ozelDurum
    };
  });
}

function operasyonKaydindanMahkemeOturumMeta(kayit) {
  return {
    dosyaNo: kayit.dosyaNo || "",
    ssmNo: kayit.ssmOperasyonNo || "",
    sucNo: kayit.sucNo || "",
    operasyonTarihi: kayit.operasyonTarihi || "",
    excelFileName: `Operasyon · ${kayit.dosyaNo || kayit.id}`,
    satirlar: operasyonSatirlariniMahkemeyeCevir(kayit.satirlar)
  };
}

function mahkemeKayitlariOturumlaraEkle(prevListe, kayitlar) {
  let liste = [...(Array.isArray(prevListe) ? prevListe : [])];
  let sonOturumId = "";
  (Array.isArray(kayitlar) ? kayitlar : []).forEach((kayit) => {
    const oturum = yeniCokluDosyaOturumu(operasyonKaydindanMahkemeOturumMeta(kayit));
    const dosyaKey = String(oturum.dosyaNo ?? "").trim();
    const mevcut = liste.find((o) => o.dosyaNo === dosyaKey && dosyaKey && dosyaKey !== "Dosyasız");
    if (mevcut) {
      const hazirSatirlar = cokluDosyaOturumSatirlariniHazirla(oturum.satirlar, mevcut.id);
      liste = liste.map((o) =>
        o.id === mevcut.id ? { ...oturum, id: mevcut.id, satirlar: hazirSatirlar } : o
      );
      sonOturumId = mevcut.id;
    } else {
      liste.push(oturum);
      sonOturumId = oturum.id;
    }
  });
  return { liste: cokluDosyaOturumlarSatirIdleriniHazirla(liste), sonOturumId };
}

function kutuphaneStateOku(key) {
  try {
    const ham = localStorage.getItem(key);
    if (!ham) return { version: 0, records: [], silinenIdler: [] };
    const parsed = JSON.parse(ham);
    if (Array.isArray(parsed)) return { version: 0, records: parsed, silinenIdler: [] };
    if (parsed && typeof parsed === "object" && Array.isArray(parsed.records)) {
      const version = Number(parsed.version);
      const silinenIdler = Array.isArray(parsed.silinenIdler)
        ? parsed.silinenIdler.map((x) => String(x)).filter(Boolean)
        : [];
      return {
        version: Number.isFinite(version) ? version : 0,
        records: parsed.records,
        silinenIdler
      };
    }
    return { version: 0, records: [], silinenIdler: [] };
  } catch {
    return { version: 0, records: [], silinenIdler: [] };
  }
}

/**
 * Kütüphane state'ini yazar. `tombstoneAyar.ekle` ile silinen kayıt id'leri kalıcı
 * mezar taşı listesine eklenir; bu sayede silme tüm bilgisayarlara yayılır.
 * `records` içinde bulunan id'ler (yeniden eklenmiş kayıtlar) mezar taşından düşürülür.
 */
function kutuphaneStateYaz(key, records, oncekiVersion, tombstoneAyar) {
  const mevcut = kutuphaneStateOku(key);
  const baz =
    oncekiVersion !== undefined && oncekiVersion !== null
      ? Number(oncekiVersion)
      : mevcut.version;
  const yeniVersion = (Number.isFinite(baz) ? baz : 0) + 1;

  const silinenSet = new Set(mevcut.silinenIdler || []);
  if (tombstoneAyar && Array.isArray(tombstoneAyar.ekle)) {
    tombstoneAyar.ekle.forEach((id) => {
      const norm = String(id ?? "").trim();
      if (norm) silinenSet.add(norm);
    });
  }
  const kayitIdSet = new Set(
    (records || []).map((r) => (r && r.id ? String(r.id) : "")).filter(Boolean)
  );
  for (const id of [...silinenSet]) {
    if (kayitIdSet.has(id)) silinenSet.delete(id);
  }

  localStorage.setItem(
    key,
    JSON.stringify({
      version: yeniVersion,
      records,
      silinenIdler: [...silinenSet]
    })
  );
  return yeniVersion;
}

const KUTUPHANE_DISA_AKTAR_FORMAT = "tokat-kutuphane-v1";

/** Kütüphaneyi JSON dosyası olarak indirir (başka bilgisayara taşımak için). */
function kutuphaneDisaAktarIndir(anahtar, records, baglam, dosyaOnEki) {
  const liste = Array.isArray(records) ? records : [];
  const govde = {
    format: KUTUPHANE_DISA_AKTAR_FORMAT,
    anahtar,
    exportedAt: new Date().toISOString(),
    recordCount: liste.length,
    records: liste
  };
  const blob = new Blob([JSON.stringify(govde, null, 2)], {
    type: "application/json;charset=utf-8"
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = indirmeDosyaAdiOlustur(
    {
      kayitEtiketi: baglam?.kayitEtiketi || dosyaOnEki,
      dosyaNo: baglam?.dosyaNo || "Kütüphane Yedek",
      kayitTarihi: baglam?.kayitTarihi || new Date().toISOString()
    },
    { ek: "Kütüphane Yedek", uzanti: ".json" }
  );
  document.body.appendChild(a);
  a.click();
  a.remove();
  URL.revokeObjectURL(url);
}

function kutuphaneIceAktarKayitlariAyikla(parsed) {
  if (Array.isArray(parsed)) return { records: parsed, anahtar: null };
  if (parsed && typeof parsed === "object" && Array.isArray(parsed.records)) {
    return {
      records: parsed.records,
      anahtar: typeof parsed.anahtar === "string" ? parsed.anahtar : null
    };
  }
  return { records: null, anahtar: null };
}

function kutuphaneKayitlariniBirlestir(mevcutListe, yeniListe) {
  const map = new Map();
  (mevcutListe || []).forEach((k) => {
    if (k && k.id) map.set(k.id, k);
  });
  let yeniSayi = 0;
  let guncellenen = 0;
  (yeniListe || []).forEach((k, idx) => {
    if (!k || typeof k !== "object") return;
    const kayit = { ...k };
    if (!kayit.id) {
      const dosya = String(kayit.dosyaNo ?? "").trim() || "kayit";
      kayit.id = `${dosya}__${Date.now()}_${idx}`;
      yeniSayi += 1;
    } else if (map.has(kayit.id)) {
      guncellenen += 1;
    } else {
      yeniSayi += 1;
    }
    map.set(kayit.id, kayit);
  });
  const birlesik = [...map.values()].sort((a, b) => {
    const ta = Date.parse(a.kayitTarihi) || 0;
    const tb = Date.parse(b.kayitTarihi) || 0;
    return tb - ta;
  });
  return { birlesik, yeniSayi, guncellenen };
}

function genelIstatistikExcelSatirlariOku() {
  try {
    const raw = localStorage.getItem(GENEL_ISTATISTIK_EXCEL_STORAGE_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw);
    return Array.isArray(parsed) ? parsed : [];
  } catch {
    return [];
  }
}

function genelIstatistikExcelSatirlariYaz(satirlar) {
  try {
    localStorage.setItem(GENEL_ISTATISTIK_EXCEL_STORAGE_KEY, JSON.stringify(Array.isArray(satirlar) ? satirlar : []));
  } catch {
    /* localStorage erişimi reddedildi - sessiz geç */
  }
}

function genelIstatistikExcelSatirlariDepodanTemizle() {
  try {
    localStorage.removeItem(GENEL_ISTATISTIK_EXCEL_STORAGE_KEY);
  } catch {
    /* localStorage erişimi reddedildi - sessiz geç */
  }
}

function genelIstatistikExcelMukerrerTemizligiUygula() {
  genelIstatistikExcelSatirlariDepodanTemizle();
  try {
    localStorage.setItem(GENEL_ISTATISTIK_EXCEL_MUKERRER_TEMIZLIK_KEY, "1");
  } catch {
    /* localStorage erişimi reddedildi - sessiz geç */
  }
}

function genelIstatistikArsivSnAnahtarKumesi(satirlar) {
  const set = new Set();
  (satirlar || []).forEach((satir) => {
    const sn = String(satir?.sorusturmaNo ?? "").trim();
    if (!sn) return;
    set.add(genelIstatistikSorusturmaNoBirlestirmeAnahtari(sn));
  });
  return set;
}


/** Modül düzeyi — kayitKaydindanGenelIstatistikArsivSatir (App dışı) için */
function cokluSecimDegeriniDiziyeCevir(deger) {
  if (Array.isArray(deger)) return deger.map((x) => String(x ?? "").trim()).filter(Boolean);
  const ham = String(deger ?? "").trim();
  if (!ham) return [];
  return ham
    .split("|")
    .map((x) => String(x ?? "").trim())
    .filter(Boolean);
}

function cokluSecimDizisiniMetneCevir(dizi) {
  return (Array.isArray(dizi) ? dizi : [])
    .map((x) => String(x ?? "").trim())
    .filter(Boolean)
    .join(" | ");
}

function mahkemeSatirlarindanGenelIstatistikSayilari(satirlar) {
  const norm = (d) => String(d ?? "").toLocaleUpperCase("tr-TR").trim();
  const liste = Array.isArray(satirlar) ? satirlar : [];
  return {
    supheliSayisi: liste.length,
    tutuklu: liste.filter(
      (s) => norm(s.yakalamaDurumu) === "TUTUKLAMA" || norm(s.yakalamaDurumu) === "TUTUKLU"
    ).length,
    adliKontrolEvHapsi: liste.filter(
      (s) =>
        norm(s.yakalamaDurumu) === "ADLİ KONTROL EV HAPSİ" ||
        norm(s.yakalamaDurumu) === "ADLI KONTROL EV HAPSI"
    ).length,
    adliKontrolYurtdisiImza: liste.filter((s) => {
      const d = norm(s.yakalamaDurumu);
      return (
        d === "ADLİ KONTROL YURTDIŞI İMZA" ||
        d === "ADLI KONTROL YURTDISI IMZA" ||
        d === "ADLİ KONTROL YURTDIŞI IMZA"
      );
    }).length,
    serbest: liste.filter((s) => norm(s.yakalamaDurumu) === "SERBEST").length,
    yakalanan: liste.filter((s) => {
      const d = norm(s.yakalamaDurumu);
      return d !== "FİRAR" && d !== "FIRAR" && d !== "İŞLEM YAPILMADI";
    }).length,
    tck135UygulananSahisSayisi: liste.filter((s) => norm(s.tck135UygulanmaDurumu) === "VAR").length
  };
}

/**
 * Kütüphane kaydındaki büro tam adını genel istatistik için kısaltmaya çevirir.
 * - "S2 (Çevrimiçi...)" → "S2"
 * - "Teknik ve Operasyonel..." → "Teknik"
 * - Bilinmeyenler: ilk kelime
 */
function kayitBuruKisaltmasiAl(ad) {
  if (!ad) return "";
  const adNorm = ad.toLocaleLowerCase("tr-TR");
  if (adNorm.startsWith("teknik")) return "Teknik";
  const s = ad.match(/^(S[1-5])\b/i);
  if (s) return s[1].toUpperCase();
  return ad.split(/\s+/)[0] || "";
}

function kayitKaydindanGenelIstatistikArsivSatir(kayit) {
  const dosyaNo = String(kayit?.dosyaNo ?? "").trim();
  const satirlar = Array.isArray(kayit?.satirlar) ? kayit.satirlar : [];
  const mahkemeMi = String(kayit?.kayitEtiketi ?? "").toLocaleUpperCase("tr-TR") === "MAHKEME";
  const sayilar = mahkemeMi
    ? mahkemeSatirlarindanGenelIstatistikSayilari(satirlar)
    : {
        supheliSayisi: satirlar.length,
        tutuklu: 0,
        adliKontrolEvHapsi: 0,
        adliKontrolYurtdisiImza: 0,
        serbest: 0,
        yakalanan: 0,
        tck135UygulananSahisSayisi: satirlar.filter(
          (s) => String(s?.tck135UygulanmaDurumu ?? "").toLocaleUpperCase("tr-TR") === "VAR"
        ).length
      };

  return genelIstatistikSatirArsiveIsaretle({
    id: kayit?.id || `arsiv-${mahkemeMi ? "mh" : "op"}-${Date.now()}`,
    operasyonAdiKodu: operasyonAdiKoduFormatla(kayit?.ssmOperasyonNo || kayit?.operasyonAdiKodu || ""),
    operasyonTarihi: String(kayit?.operasyonTarihi ?? "").trim(),
    operasyonSekli: String(
      kayit?.operasyonSekli || kayit?.operasyonSekliTipi || kayit?.operasyonSekliDurumu || "-"
    ).trim(),
    sucMaddesi: cokluSecimDizisiniMetneCevir(cokluSecimDegeriniDiziyeCevir(kayit?.sucMaddesi || "")),
    sucSubeBurosu: cokluSecimDegeriniDiziyeCevir(kayit?.sucSubeBurosu || "")
      .map((ad) => kayitBuruKisaltmasiAl(String(ad ?? "").trim()))
      .filter(Boolean)
      .join(", "),
    duzenlemeTarihcesi: `Kütüphane (${mahkemeMi ? "Mahkeme" : "Operasyon"}) Aktarımı - ${new Date().toLocaleString("tr-TR")}`,
    istatistigeDahilEdilenBurosu: cokluSecimDegeriniDiziyeCevir(kayit?.istatistigeDahilEdilenBurosu || "")
      .map((ad) => kayitBuruKisaltmasiAl(String(ad ?? "").trim()))
      .filter(Boolean)
      .join(", "),
    sorusturmaNo: dosyaNo,
    sucNo: String(kayit?.sucNo ?? "").trim(),
    supheliSayisi: String(sayilar.supheliSayisi),
    yakalanan: mahkemeMi ? String(sayilar.yakalanan) : "",
    tutuklu: mahkemeMi ? String(sayilar.tutuklu) : "",
    adliKontrolEvHapsi: mahkemeMi ? String(sayilar.adliKontrolEvHapsi) : "",
    adliKontrolYurtdisiImza: mahkemeMi ? String(sayilar.adliKontrolYurtdisiImza) : "",
    serbest: mahkemeMi ? String(sayilar.serbest) : "",
    konusu: "",
    orgutluDurumu: "",
    tck135UygulananSahisSayisi: String(sayilar.tck135UygulananSahisSayisi)
  });
}

/**
 * Operasyon + Mahkeme kütüphanesinde «istatistiğe dahil» kayıtları Genel İstatistik satırına çevirir.
 * Aynı soruşturma no: en güncel kayıt; eşit tarihte Mahkeme öncelikli.
 */
function genelIstatistikKutuphanedenSatirlarUret(operasyonKutuphane, mahkemeKutuphane, canliDahil = null) {
  const tekil = new Map();
  const kayitIsle = (k) => {
    if (!k) return;
    let dahil = k.genelIstatistikteDahil !== false;
    if (canliDahil?.snKey) {
      const kayitSnKey = genelIstatistikSorusturmaNoKarsilastirmaAnahtari(k.dosyaNo);
      if (kayitSnKey && kayitSnKey === canliDahil.snKey && canliDahil.dahil) dahil = true;
    }
    if (!dahil) return;
    const satir = kayitKaydindanGenelIstatistikArsivSatir(k);
    const snKey = genelIstatistikSorusturmaNoKarsilastirmaAnahtari(satir.sorusturmaNo);
    if (!snKey) return;
    const buTarih = new Date(k.kayitTarihi || 0).getTime();
    const mahkemeMi = String(k.kayitEtiketi ?? "").toLocaleUpperCase("tr-TR") === "MAHKEME";
    const mevcut = tekil.get(snKey);
    if (
      !mevcut ||
      buTarih > mevcut.tarih ||
      (buTarih === mevcut.tarih && mahkemeMi && !mevcut.mahkemeMi)
    ) {
      tekil.set(snKey, { satir, tarih: buTarih, mahkemeMi });
    }
  };
  (operasyonKutuphane || []).forEach(kayitIsle);
  (mahkemeKutuphane || []).forEach(kayitIsle);
  return [...tekil.values()].map((g) => g.satir);
}

function genelIstatistikTabloDuzenlemeleriBos() {
  return { silinenAnahtarlar: [], guncellenenler: {} };
}

function genelIstatistikTabloDuzenlemeleriGovdeCoz(parsed) {
  if (!parsed || typeof parsed !== "object" || Array.isArray(parsed)) {
    return genelIstatistikTabloDuzenlemeleriBos();
  }
  const kaynak =
    parsed.guncellenenler &&
    typeof parsed.guncellenenler === "object" &&
    !Array.isArray(parsed.guncellenenler)
      ? parsed
      : parsed.records &&
          typeof parsed.records === "object" &&
          !Array.isArray(parsed.records)
        ? parsed.records
        : null;
  if (!kaynak) return genelIstatistikTabloDuzenlemeleriBos();
  const silinenAnahtarlar = Array.isArray(kaynak.silinenAnahtarlar)
    ? [
        ...new Set(
          kaynak.silinenAnahtarlar
            .map((anahtar) => String(anahtar ?? "").trim())
            .filter((anahtar) => anahtar && anahtar !== "kod:SİBER-2026-60-04")
        )
      ]
    : [];
  const guncellenenler =
    kaynak.guncellenenler &&
    typeof kaynak.guncellenenler === "object" &&
    !Array.isArray(kaynak.guncellenenler)
      ? { ...kaynak.guncellenenler }
      : {};
  return { silinenAnahtarlar, guncellenenler };
}

function genelIstatistikTabloDuzenlemeleriOku() {
  try {
    const raw = localStorage.getItem(GENEL_ISTATISTIK_TABLO_DUZENLEME_STORAGE_KEY);
    if (!raw) return genelIstatistikTabloDuzenlemeleriBos();
    return genelIstatistikTabloDuzenlemeleriGovdeCoz(JSON.parse(raw));
  } catch {
    return genelIstatistikTabloDuzenlemeleriBos();
  }
}

function genelIstatistikTabloDuzenlemeleriYaz(duzenlemeler) {
  try {
    const ham = localStorage.getItem(GENEL_ISTATISTIK_TABLO_DUZENLEME_STORAGE_KEY);
    let oncekiVersion = 0;
    if (ham) {
      const parsed = JSON.parse(ham);
      oncekiVersion = Number(parsed?.version) || 0;
    }
    localStorage.setItem(
      GENEL_ISTATISTIK_TABLO_DUZENLEME_STORAGE_KEY,
      JSON.stringify({
        version: oncekiVersion + 1,
        silinenAnahtarlar: duzenlemeler?.silinenAnahtarlar || [],
        guncellenenler: duzenlemeler?.guncellenenler || {}
      })
    );
  } catch {
    /* localStorage erişimi reddedildi - sessiz geç */
  }
}

function genelIstatistikTabloDuzenlemeTaslakHazirla(kaynak) {
  const taban = bosGenelIstatistikSatir();
  const birlesik = genelIstatistikAdliKontrolMigrate({ ...taban, ...(kaynak || {}) });
  birlesik.operasyonAdiKodu = operasyonAdiKoduFormatla(birlesik.operasyonAdiKodu);
  if (!String(birlesik.id ?? "").trim()) birlesik.id = taban.id;
  return birlesik;
}

function genelIstatistikTabloDuzenlemeleriniUygula(satirlar, duzenlemeler) {
  const silinen = new Set(duzenlemeler?.silinenAnahtarlar || []);
  const guncellenenler = duzenlemeler?.guncellenenler || {};
  return (satirlar || [])
    .map((satir) => {
      const anahtar = genelIstatistikSatirBirlestirmeAnahtari(satir);
      if (!anahtar || silinen.has(anahtar)) return null;
      const guncel = guncellenenler[anahtar];
      if (!guncel || typeof guncel !== "object") return satir;
      const birlesik = { ...satir, ...guncel };
      birlesik.operasyonAdiKodu = operasyonAdiKoduFormatla(
        birlesik.operasyonAdiKodu ?? satir.operasyonAdiKodu ?? ""
      );
      if (!String(birlesik.id ?? "").trim()) birlesik.id = satir.id;
      return genelIstatistikAdliKontrolMigrate(birlesik);
    })
    .filter(Boolean);
}

function operasyonAdiKoduGovde(ham) {
  return String(ham ?? "")
    .trim()
    .toLocaleUpperCase("tr-TR")
    .replace(/^SİBER[-_\s./]+/u, "")
    .replace(/^SIBER[-_\s./]+/i, "")
    .replace(/^SSM[-_\s./]+/i, "");
}

const OPERASYON_ADI_KODU_SABIT_PARCALARI = ["2026", "60"];

/**
 * Koddan yıl + son parça bilgisini çözer.
 * Örn: "SİBER-2025-60-03" → { yil: "2025", son: "03" }
 * Örn: "SİBER-2026-60-05" → { yil: "2026", son: "05" }
 * Örn: "03"               → { yil: null, son: "03" }  (varsayılan yıl kullanılır)
 */
function operasyonAdiKoduYilVeSonParca(ham) {
  const govde = operasyonAdiKoduGovde(ham);
  if (!govde) return { yil: null, son: "" };
  const sayilar = govde.match(/\d+/g) || [];
  if (!sayilar.length) return { yil: null, son: "" };
  const sabit = OPERASYON_ADI_KODU_SABIT_PARCALARI; // ["2026", "60"]
  const sabitYilsiz = sabit.slice(1); // ["60"]
  // Tam eşleşme: giriş zaten tüm sabit parçaları içeriyor (yıl dahil)
  // Örn: sayilar = ["2026", "60", "03"] veya ["2025", "60", "03"]
  if (
    sayilar.length >= sabit.length + 1 &&
    sayilar.slice(1, sabit.length).every((parca, idx) => parca === sabitYilsiz[idx])
  ) {
    const yilAdayi = sayilar[0];
    // 4 haneli ve 20xx formatında ise yıl olarak kabul et
    if (/^20\d{2}$/.test(yilAdayi)) {
      return { yil: yilAdayi, son: sayilar.slice(sabit.length).join("") };
    }
  }
  // Eski uyumlu davranış: varsayılan sabit parçalar eşleşiyorsa
  if (
    sayilar.length >= sabit.length + 1 &&
    sayilar.slice(0, sabit.length).every((parca, idx) => parca === sabit[idx])
  ) {
    return { yil: sabit[0], son: sayilar.slice(sabit.length).join("") };
  }
  if (sayilar.length === 1 && sabit.includes(sayilar[0])) return { yil: null, son: "" };
  return { yil: null, son: sayilar.at(-1) || "" };
}

function operasyonAdiKoduSonParca(ham) {
  return operasyonAdiKoduYilVeSonParca(ham).son;
}

function operasyonAdiKoduFormatla(ham) {
  const { yil, son } = operasyonAdiKoduYilVeSonParca(ham);
  const temizSon = String(son || String(ham ?? "").replace(/\D/g, "")).replace(/\D/g, "");
  if (!temizSon) return "";
  // Koddan okunan yıl varsa onu kullan, yoksa varsayılan (OPERASYON_ADI_KODU_SABIT_PARCALARI[0])
  const kullanilacakYil = yil ?? OPERASYON_ADI_KODU_SABIT_PARCALARI[0];
  const araKisimlar = [kullanilacakYil, ...OPERASYON_ADI_KODU_SABIT_PARCALARI.slice(1)];
  return ["SİBER", ...araKisimlar, temizSon].join("-");
}

/** Giriş alanı gövdesi: yıl + ara parçalar + son numara (ör. 2026-60-03 ya da 2025-60-03) */
function operasyonAdiKoduYazimGovdesi(ham) {
  const { yil, son } = operasyonAdiKoduYilVeSonParca(ham);
  if (!son) return "";
  const kullanilacakYil = yil ?? OPERASYON_ADI_KODU_SABIT_PARCALARI[0];
  const araKisimlar = [kullanilacakYil, ...OPERASYON_ADI_KODU_SABIT_PARCALARI.slice(1)];
  return [...araKisimlar, son].join("-");
}

function operasyonAdiKoduSonParcaGirildi(sonHam) {
  const son = String(sonHam ?? "").replace(/\D/g, "");
  if (!son) return "";
  return operasyonAdiKoduYazimGovdesi(son);
}

function ssmNoGovde(ham) {
  return operasyonAdiKoduGovde(ham);
}

function ssmNoFormatla(ham) {
  return operasyonAdiKoduFormatla(ham);
}

/** Operasyon üst form — Excel ile gelmeyen zorunlu alanlar */
function operasyonExcelDisiZorunluEksikler({
  operasyonTarihi,
  ssmNo,
  sucMaddesi,
  operasyonSekli,
  sucSubeBurosu,
  istatistigeDahilEdilenBurosu
}) {
  const eksik = [];
  if (!String(operasyonTarihi ?? "").trim()) eksik.push("Operasyon Tarihi");
  if (!operasyonAdiKoduSonParca(ssmNoFormatla(ssmNo))) eksik.push("Operasyon Adı-Kodu");
  const sucDizi = Array.isArray(sucMaddesi)
    ? sucMaddesi
    : String(sucMaddesi ?? "")
        .split(/[,;]+/)
        .map((x) => x.trim())
        .filter(Boolean);
  if (!sucDizi.length) eksik.push("Suç Maddesi");
  if (!String(operasyonSekli ?? "").trim()) eksik.push("Operasyon Şekli");
  const subeDizi = Array.isArray(sucSubeBurosu) ? sucSubeBurosu : [];
  if (!subeDizi.filter((x) => String(x ?? "").trim()).length) eksik.push("Suç Şube Bürosu");
  const istDizi = Array.isArray(istatistigeDahilEdilenBurosu) ? istatistigeDahilEdilenBurosu : [];
  if (!istDizi.filter((x) => String(x ?? "").trim()).length) {
    eksik.push("İstatistiğe Dahil Edilen Büro");
  }
  return eksik;
}

function operasyonExcelDisiKayitUyari(eksikAlanlar, { dosyaEtiketi } = {}) {
  if (!eksikAlanlar.length) return false;
  const dosyaSatir = dosyaEtiketi ? `\n(Dosya: ${dosyaEtiketi})` : "";
  alert(
    `Excel satırları yüklendi; kaydetmeden önce şu alanları doldurun:${dosyaSatir}\n\n• ${eksikAlanlar.join("\n• ")}`
  );
  return true;
}

const GENEL_ISTATISTIK_EXCEL_ESLEMELERI = {
  siraNo: ["SIRA NO", "SIRA", "SIRA NO."],
  operasyonAdiKodu: [
    "OPERASYON ADI-KODU",
    "OPERASYON ADI KODU",
    "OPERASYON KODU",
    "OPERASYON ADI",
    "SSM OPERASYON NO",
    "SSM NO",
    "SİBER OPERASYON NO",
    "SIBER OPERASYON NO"
  ],
  operasyonTarihi: ["OPERASYON TARİHİ", "OPERASYON TARIHI", "OPERASYON TARIH", "OP TARİHİ", "OP TARIHI"],
  operasyonSekli: ["OPERASYON ŞEKLİ", "OPERASYON SEKLI", "OPERASYON SEKIL", "OP ŞEKLİ", "OP SEKLI"],
  sucMaddesi: ["SUÇ MADDESİ", "SUC MADDESI", "SUÇ", "SUC", "İŞLENEN SUÇ", "ISLENEN SUC"],
  sucSubeBurosu: ["SUÇ ŞUBE BÜROSU", "SUC SUBE BUROSU", "SUÇ ŞUBE", "SUC SUBE", "ŞUBE BÜROSU", "SUBE BUROSU"],
  istatistigeDahilEdilenBurosu: [
    "İSTATİSTİĞE DAHİL EDİLEN BÜROSU",
    "ISTATISTIGE DAHIL EDILEN BUROSU",
    "İSTATİSTİĞE DAHİL BÜRO",
    "DAHİL EDİLEN BÜRO",
    "DAHIL EDILEN BURO"
  ],
  sorusturmaNo: [
    "SORUŞTURMA NO",
    "SORUSTURMA NO",
    "SORUŞTURMA NUMARASI",
    "SORUSTURMA NUMARASI",
    "SORUŞTURMA DOSYA NO",
    "SORUSTURMA DOSYA NO",
    "SAVCILIK HAZIRLIK NO",
    "SAVCILIK HAZIRLIK NUMARASI",
    "SAVCILIK DOSYA NO",
    "SAVCILIK DOSYA NUMARASI",
    "SAVCILIK-DOSYA NUMARASI",
    "HAZIRLIK NO",
    "SH NO",
    "SH. NO.",
    "DOSYA NO"
  ],
  sucNo: ["SUÇ NO", "SUC NO", "OLAY NO", "OLAY NUMARASI", "OLAY NUMARASI"],
  supheliSayisi: ["ŞÜPHELİ SAYISI", "SUPHELI SAYISI", "ŞÜPHELİ", "SUPHELI"],
  yakalanan: ["YAKALANAN", "YAKALANAN SAYISI"],
  tutuklu: ["TUTUKLU", "TUTUKLU SAYISI"],
  adliKontrolEvHapsi: [
    "ADLİ KONTROL EV HAPSİ",
    "ADLI KONTROL EV HAPSI",
    "ADLİ KONTROL EV HAPSİ SAYISI",
    "ADLI KONTROL EV HAPSI SAYISI"
  ],
  adliKontrolYurtdisiImza: [
    "ADLİ KONTROL YURTDIŞI İMZA",
    "ADLI KONTROL YURTDISI IMZA",
    "ADLİ KONTROL YURTDIŞI İMZA SAYISI",
    "ADLİ KONTROL",
    "ADLI KONTROL",
    "ADLİ KONTROL SAYISI"
  ],
  serbest: ["SERBEST", "SERBEST SAYISI"],
  konusu: ["KONUSU (RUMUZ)", "KONUSU", "KONU", "ÖZET", "OZET"],
  orgutluDurumu: ["ÖRGÜTLÜ DURUMU", "ORGUTLU DURUMU", "ÖRGÜT DURUMU", "ORGUT DURUMU"],
  tck135UygulananSahisSayisi: [
    "TCK 135 UYGULANAN ŞAHIS SAYISI",
    "TCK 135 UYGULANAN SAHIS SAYISI",
    "CMK 135 UYGULANAN ŞAHIS SAYISI",
    "CMK 135 UYGULANAN SAHIS SAYISI",
    "TCK 135"
  ]
};

function genelIstatistikExcelAnahtarNormalize(deger) {
  return String(deger ?? "")
    .toLocaleLowerCase("tr-TR")
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .replace(/ı/g, "i")
    .replace(/[^a-z0-9]/g, "");
}

function genelIstatistikSorusturmaNoGosterim(ham) {
  return String(ham ?? "")
    .trim()
    .replace(/\s*([./\-–—])\s*/g, "$1");
}

function genelIstatistikSorusturmaNoBirlestirmeAnahtari(ham) {
  const gosterim = genelIstatistikSorusturmaNoGosterim(ham);
  if (!gosterim) return "";
  const m = gosterim.match(/\b(20\d{2})\s*[/.\-–—]\s*(\d{2,6})\b/);
  if (!m) return gosterim.toLocaleLowerCase("tr-TR");
  return `${m[1]}/${m[2]}`;
}

/** Mükerrer / güncelleme — yalnızca SORUŞTURMA NO (dosya no) ile eşleşir. */
function genelIstatistikSorusturmaNoKarsilastirmaAnahtari(ham) {
  return genelIstatistikSorusturmaNoBirlestirmeAnahtari(genelIstatistikSorusturmaNoGosterim(ham));
}

function genelIstatistikSatirlarAyniSorusturmaNoMu(a, b) {
  const ka = genelIstatistikSorusturmaNoKarsilastirmaAnahtari(
    typeof a === "string" ? a : a?.sorusturmaNo
  );
  const kb = genelIstatistikSorusturmaNoKarsilastirmaAnahtari(
    typeof b === "string" ? b : b?.sorusturmaNo
  );
  return Boolean(ka && kb && ka === kb);
}

function genelIstatistikExcelHucreMetneCevir(ham) {
  if (ham == null) return "";
  if (typeof ham === "number" && Number.isFinite(ham)) return String(ham);
  return String(ham).trim();
}

function genelIstatistikExcelHucreOku(row, hedefAlan) {
  const anahtarHaritasi = new Map();
  Object.entries(row || {}).forEach(([key]) => {
    anahtarHaritasi.set(genelIstatistikExcelAnahtarNormalize(key), key);
  });
  const adaylar = GENEL_ISTATISTIK_EXCEL_ESLEMELERI[hedefAlan] || [];
  for (const aday of adaylar) {
    const norm = genelIstatistikExcelAnahtarNormalize(aday);
    let fiziksel = anahtarHaritasi.get(norm);
    if (!fiziksel) {
      if (norm.length < 8) continue;
      for (const [nKey, fKey] of anahtarHaritasi.entries()) {
        if (nKey.includes(norm) || norm.includes(nKey)) {
          fiziksel = fKey;
          break;
        }
      }
    }
    if (fiziksel == null) continue;
    const deger = genelIstatistikExcelHucreMetneCevir(row[fiziksel]);
    if (deger !== "") return deger;
  }
  return "";
}

function genelIstatistikExcelTarihFormatla(deger) {
  const ham = String(deger ?? "").trim();
  if (!ham) return "";

  const formatla = (tarih) => {
    if (!(tarih instanceof Date) || Number.isNaN(tarih.getTime())) return "";
    return new Intl.DateTimeFormat("tr-TR", {
      day: "2-digit",
      month: "2-digit",
      year: "numeric"
    }).format(tarih);
  };

  const sayisal = Number(ham.replace(",", "."));
  if (Number.isFinite(sayisal) && sayisal > 0 && sayisal < 60000) {
    const excelEpoch = Date.UTC(1899, 11, 30);
    const tarih = new Date(excelEpoch + Math.round(sayisal * 86400000));
    const sonuc = formatla(tarih);
    if (sonuc) return sFormuTarihGenelIstatistikGosterim(sonuc);
  }

  const dmy = ham.match(/^(\d{1,2})[./-](\d{1,2})[./-](\d{2,4})$/);
  if (dmy) {
    const gun = Number(dmy[1]);
    const ay = Number(dmy[2]);
    const yil = Number(dmy[3].length === 2 ? `20${dmy[3]}` : dmy[3]);
    const sonuc = formatla(new Date(yil, ay - 1, gun));
    if (sonuc) return sFormuTarihGenelIstatistikGosterim(sonuc);
  }

  const ymd = ham.match(/^(\d{4})[./-](\d{1,2})[./-](\d{1,2})$/);
  if (ymd) {
    const yil = Number(ymd[1]);
    const ay = Number(ymd[2]);
    const gun = Number(ymd[3]);
    const sonuc = formatla(new Date(yil, ay - 1, gun));
    if (sonuc) return sFormuTarihGenelIstatistikGosterim(sonuc);
  }

  return sFormuTarihGenelIstatistikGosterim(ham);
}

function genelIstatistikExcelSatirBosMu(satir) {
  if (!satir) return true;
  const kontrolAlanlari = [
    "operasyonAdiKodu",
    "operasyonTarihi",
    "operasyonSekli",
    "sucMaddesi",
    "sucSubeBurosu",
    "istatistigeDahilEdilenBurosu",
    "sorusturmaNo",
    "sucNo",
    "supheliSayisi",
    "yakalanan",
    "tutuklu",
    "adliKontrolEvHapsi",
    "adliKontrolYurtdisiImza",
    "serbest",
    "konusu",
    "orgutluDurumu",
    "tck135UygulananSahisSayisi"
  ];
  return !kontrolAlanlari.some((alan) => String(satir[alan] ?? "").trim() !== "");
}

function genelIstatistikExcelSatirBaslikGibiMi(row) {
  const kontrol = [
    ["sorusturmaNo", "SORUŞTURMA NO"],
    ["operasyonAdiKodu", "OPERASYON ADI-KODU"],
    ["operasyonTarihi", "OPERASYON TARİHİ"]
  ];
  return kontrol.some(([alan, baslik]) => {
    const deger = genelIstatistikExcelHucreOku(row, alan);
    return (
      deger &&
      genelIstatistikExcelAnahtarNormalize(deger) === genelIstatistikExcelAnahtarNormalize(baslik)
    );
  });
}

function genelIstatistikExcelSatirdanUret(row, index) {
  const sucSubeBurosu = genelIstatistikExcelHucreOku(row, "sucSubeBurosu");
  const satir = {
    id: `genel-excel-${index + 1}-${Date.now()}`,
    siraNo: genelIstatistikExcelHucreOku(row, "siraNo"),
    operasyonAdiKodu: operasyonAdiKoduFormatla(genelIstatistikExcelHucreOku(row, "operasyonAdiKodu")),
    operasyonTarihi: genelIstatistikExcelTarihFormatla(genelIstatistikExcelHucreOku(row, "operasyonTarihi")),
    operasyonSekli: genelIstatistikExcelHucreOku(row, "operasyonSekli") || "-",
    sucMaddesi: genelIstatistikExcelHucreOku(row, "sucMaddesi"),
    sucSubeBurosu,
    istatistigeDahilEdilenBurosu:
      genelIstatistikExcelHucreOku(row, "istatistigeDahilEdilenBurosu") || sucSubeBurosu,
    sorusturmaNo: genelIstatistikSorusturmaNoGosterim(genelIstatistikExcelHucreOku(row, "sorusturmaNo")),
    sucNo: genelIstatistikExcelHucreOku(row, "sucNo"),
    supheliSayisi: genelIstatistikExcelHucreOku(row, "supheliSayisi"),
    yakalanan: genelIstatistikExcelHucreOku(row, "yakalanan"),
    tutuklu: genelIstatistikExcelHucreOku(row, "tutuklu"),
    adliKontrolEvHapsi: genelIstatistikExcelHucreOku(row, "adliKontrolEvHapsi"),
    adliKontrolYurtdisiImza: genelIstatistikExcelHucreOku(row, "adliKontrolYurtdisiImza"),
    serbest: genelIstatistikExcelHucreOku(row, "serbest"),
    konusu: genelIstatistikExcelHucreOku(row, "konusu"),
    orgutluDurumu: genelIstatistikExcelHucreOku(row, "orgutluDurumu"),
    tck135UygulananSahisSayisi: genelIstatistikExcelHucreOku(row, "tck135UygulananSahisSayisi"),
    duzenlemeTarihcesi: `Excel Aktarımı - ${new Date().toLocaleString("tr-TR")}`
  };
  if (genelIstatistikExcelSatirBosMu(satir)) return null;
  return genelIstatistikAdliKontrolMigrate(satir);
}

function kutuphaneKaydindaOperasyonKoduFormatla(kayit) {
  if (!kayit || typeof kayit !== "object") return kayit;
  const out = { ...kayit };
  let degisti = false;

  const hamSsm = String(kayit.ssmOperasyonNo ?? "").trim();
  if (hamSsm) {
    const formatli = operasyonAdiKoduFormatla(hamSsm);
    if (formatli && formatli !== hamSsm) {
      out.ssmOperasyonNo = formatli;
      degisti = true;
    }
  }

  const hamOp = String(kayit.operasyonAdiKodu ?? "").trim();
  if (hamOp) {
    const formatli = operasyonAdiKoduFormatla(hamOp);
    if (formatli && formatli !== hamOp) {
      out.operasyonAdiKodu = formatli;
      degisti = true;
    }
  }

  return degisti ? out : kayit;
}

function kutuphaneKayitlariniOperasyonKodunaGoreFormatla(records) {
  if (!Array.isArray(records)) return { records: [], degisti: false };
  let degisti = false;
  const formatli = records.map((kayit) => {
    const yeni = kutuphaneKaydindaOperasyonKoduFormatla(kayit);
    if (yeni !== kayit) degisti = true;
    return yeni;
  });
  return { records: formatli, degisti };
}

function kutuphaneStateOperasyonKoduNormalizeEt(key) {
  const state = kutuphaneStateOku(key);
  const { records, degisti } = kutuphaneKayitlariniOperasyonKodunaGoreFormatla(state.records);
  if (!degisti) return state;
  const yeniVersion = kutuphaneStateYaz(key, records, state.version);
  return { version: yeniVersion, records };
}

/** Operasyon tablosu kolon anahtarları ve varsayılan genişlikleri (px) — kullanıcı sürükleyerek değiştirebilir */
const OPERASYON_TABLO_KOLONLARI = [
  { key: "sn", etiket: "S.N", varsayilan: 50 },
  { key: "tckn", etiket: "TCKN/YKN", varsayilan: 118 },
  { key: "adSoyad", etiket: "AD SOYAD", varsayilan: 268 },
  { key: "yakalamaDurumu", etiket: "YAKALAMA DURUMU", varsayilan: 210 },
  { key: "ilIciDisi", etiket: "İL İÇİ/İL DIŞI", varsayilan: 198, mahkemeVarsayilan: 236 },
  { key: "il", etiket: "YAKALANDIĞI İL", varsayilan: 142 },
  { key: "ilce", etiket: "YAKALANDIĞI İLÇE", varsayilan: 152 },
  { key: "tck135UygulanmaDurumu", etiket: "TCK 135 DURUMU", varsayilan: 172 },
  { key: "telefon", etiket: "TELEFON", varsayilan: 94 },
  { key: "simKart", etiket: "SİM KART", varsayilan: 96 },
  { key: "laptop", etiket: "PC/LAPTOP", varsayilan: 108 },
  { key: "tablet", etiket: "TABLET", varsayilan: 92 },
  { key: "hardDisk", etiket: "HARD DİSK", varsayilan: 106 },
  { key: "flashBellek", etiket: "FLASH BELLEK", varsayilan: 122 },
  { key: "hafizaKarti", etiket: "HAFIZA KARTI", varsayilan: 116 },
  { key: "tufek", etiket: "TÜFEK", varsayilan: 82 },
  { key: "tabanca", etiket: "TABANCA", varsayilan: 96 },
  { key: "fisek", etiket: "FİŞEK", varsayilan: 82 },
  { key: "paraMiktari", etiket: "PARA MİKTARI", varsayilan: 122 },
  { key: "diger", etiket: "DİĞER", varsayilan: 96 }
];

const MAHKEME_TABLO_TH_ETIKET = {
  yakalamaDurumu: "MAHKEME DURUMU",
  ilIciDisi: "İFADE ALINMA YÖNTEMİ",
  il: "SEGBİS İLİ",
  ilce: "ÖZEL DURUM"
};

/** Başlık en fazla 2 satırda, kelime ortası kırılmadan sığsın (sürükleyici alanı dahil) */
function operasyonThMinGenislikPx(baslikMetni) {
  const metin = String(baslikMetni ?? "").trim();
  if (!metin) return 48;
  const kelimeler = metin.split(/\s+/).filter(Boolean);
  const enUzunKelime = kelimeler.reduce((m, w) => Math.max(m, w.length), metin.length);
  const charPx = 7.25;
  const padding = 38;
  const tekSatir = metin.length * charPx + padding;
  const enUzunKelimeSatir = enUzunKelime * charPx + padding;
  const ikiSatirDengeli = Math.ceil((metin.length * charPx) / 2) + padding;
  return Math.round(Math.min(tekSatir, Math.max(enUzunKelimeSatir, ikiSatirDengeli, 76)));
}

function operasyonTabloKolonVarsayilanPx(kol, mahkemeSayfasi) {
  if (kol.kind === "ek") return kol.varsayilan ?? 100;
  const def = OPERASYON_TABLO_KOLONLARI.find((x) => x.key === kol.key);
  if (!def) return 100;
  const baslik =
    mahkemeSayfasi && MAHKEME_TABLO_TH_ETIKET[kol.key] ? MAHKEME_TABLO_TH_ETIKET[kol.key] : def.etiket;
  const taban =
    mahkemeSayfasi && def.mahkemeVarsayilan != null ? def.mahkemeVarsayilan : def.varsayilan;
  return Math.max(taban, operasyonThMinGenislikPx(baslik));
}

const OPERASYON_KOLON_GENISLIK_STORAGE_KEY = "operasyon_tablo_kolon_genislik_v2";

function operasyonKolonGenislikleriStorageOku() {
  try {
    const ham = localStorage.getItem(OPERASYON_KOLON_GENISLIK_STORAGE_KEY);
    if (!ham) return {};
    const p = JSON.parse(ham);
    return typeof p === "object" && p !== null && !Array.isArray(p) ? p : {};
  } catch {
    return {};
  }
}

const OPERASYON_EK_KOLON_STORAGE_KEY = "operasyon_tablo_ek_kolonlar_v1";
const OPERASYON_GIZLI_KOLON_STORAGE_KEY = "operasyon_tablo_gizli_kolonlar_v1";
const MAHKEME_GIZLI_KOLON_STORAGE_KEY = "mahkeme_tablo_gizli_kolonlar_v1";
const OPERASYON_TABLO_KAPSAYICI_GENISLIK_STORAGE_KEY = "operasyon_tablo_kapsayici_genislik_v1";
const MAHKEME_TABLO_KAPSAYICI_GENISLIK_STORAGE_KEY = "mahkeme_tablo_kapsayici_genislik_v1";
const OPERASYON_TABLO_KAPSAYICI_MIN_GENISLIK = 320;

const OPERASYON_MATERYAL_ANAHTARLARI = new Set([
  "telefon",
  "simKart",
  "laptop",
  "tablet",
  "hardDisk",
  "flashBellek",
  "hafizaKarti",
  "tufek",
  "tabanca",
  "fisek",
  "paraMiktari",
  "diger"
]);

function operasyonKolonMateryalMi(builtinKey) {
  return OPERASYON_MATERYAL_ANAHTARLARI.has(builtinKey);
}

function operasyonEkKolonlarStorageOku() {
  try {
    const ham = localStorage.getItem(OPERASYON_EK_KOLON_STORAGE_KEY);
    if (!ham) return [];
    const p = JSON.parse(ham);
    if (!Array.isArray(p)) return [];
    return p
      .filter((x) => x && typeof x.id === "string" && x.id && typeof x.insertAfter === "string")
      .map((x) => ({
        id: String(x.id),
        etiket: String(x.etiket ?? "SÜTUN").trim() || "SÜTUN",
        insertAfter: String(x.insertAfter),
        sira: Number.isFinite(Number(x.sira)) ? Number(x.sira) : 0
      }));
  } catch {
    return [];
  }
}

function operasyonGizliKolonAnahtarlariStorageOku(storageKey) {
  try {
    const ham = localStorage.getItem(storageKey);
    if (!ham) return [];
    const p = JSON.parse(ham);
    if (!Array.isArray(p)) return [];
    return p
      .map((x) => String(x ?? "").trim())
      .filter(Boolean);
  } catch {
    return [];
  }
}

function operasyonTabloKapsayiciGenisligiStorageOku(storageKey) {
  try {
    const ham = localStorage.getItem(storageKey);
    if (!ham) return null;
    const n = Number(ham);
    if (!Number.isFinite(n) || n < OPERASYON_TABLO_KAPSAYICI_MIN_GENISLIK) return null;
    return Math.round(n);
  } catch {
    return null;
  }
}

function excelHucreSarmaSatirSayisi(metin, sutunGenisligiKarakter = 14) {
  const s = String(metin ?? "").trim();
  if (!s) return 1;
  return Math.max(1, Math.ceil(s.length / Math.max(6, sutunGenisligiKarakter)));
}

function excelSutunGenisligiBelirle(baslikMetni, ornekDegerler = [], minGenislik = 10, maxGenislik = 40) {
  const baslik = String(baslikMetni ?? "").trim();
  const enUzunVeri = (Array.isArray(ornekDegerler) ? ornekDegerler : []).reduce(
    (m, v) => Math.max(m, String(v ?? "").length),
    0
  );
  const kelimeler = baslik.split(/\s+/).filter(Boolean);
  const enUzunKelime = kelimeler.reduce((m, kelime) => Math.max(m, kelime.length), baslik.length);
  const baslikTaban = Math.ceil(enUzunKelime * 0.92 + 2);
  const veriTaban = Math.ceil(Math.min(enUzunVeri, maxGenislik) + 1);
  return Math.min(maxGenislik, Math.max(minGenislik, baslikTaban, Math.min(veriTaban, 28)));
}

function operasyonEkInsertKoku(insertAfterHam, idToEkKayit) {
  let cur = insertAfterHam;
  const seen = new Set();
  while (cur && String(cur).startsWith("ek_")) {
    if (seen.has(cur)) break;
    seen.add(cur);
    const id = String(cur).slice(3);
    const p = idToEkKayit.get(id);
    if (!p || !p.insertAfter) return "telefon";
    cur = p.insertAfter;
  }
  return cur || "sn";
}

function operasyonKolonBolgesi(kol, idToEkKayit) {
  if (kol.kind === "builtin") return operasyonKolonMateryalMi(kol.key) ? "materyal" : "yakalanma";
  const kok = operasyonEkInsertKoku(kol.insertAfter, idToEkKayit);
  return operasyonKolonMateryalMi(kok) ? "materyal" : "yakalanma";
}

function operasyonKolonGenislikAnahtari(kol) {
  return kol.kind === "ek" ? `ek_${kol.id}` : kol.key;
}

function operasyonEkInsertSonrasiYurut(anchorKolKey, ekNode, idToEkKayit) {
  let cur = ekNode.insertAfter;
  const seen = new Set();
  while (cur) {
    if (cur === anchorKolKey) return true;
    if (seen.has(cur)) return false;
    seen.add(cur);
    if (!String(cur).startsWith("ek_")) return false;
    const pid = cur.slice(3);
    const p = idToEkKayit.get(pid);
    if (!p || !p.insertAfter) return false;
    cur = p.insertAfter;
  }
  return false;
}

function operasyonTabloKolonlariniDerle(mahkemeSayfasi, ekListeHam) {
  const temel = mahkemeSayfasi
    ? OPERASYON_TABLO_KOLONLARI.slice(0, 8)
    : [...OPERASYON_TABLO_KOLONLARI];
  const list = temel.map((d) => ({
    kind: "builtin",
    key: d.key,
    etiket: d.etiket,
    varsayilan: d.varsayilan
  }));
  const ekListe = Array.isArray(ekListeHam) ? ekListeHam : [];
  const idToEk = new Map(ekListe.map((e) => [e.id, e]));
  const sortedEk = [...ekListe].sort((a, b) => (a.sira || 0) - (b.sira || 0));
  for (const ek of sortedEk) {
    if (!ek || !ek.id || !ek.insertAfter) continue;
    const node = {
      kind: "ek",
      id: ek.id,
      etiket: ek.etiket || "SÜTUN",
      insertAfter: ek.insertAfter,
      varsayilan: 100
    };
    const anchorKey = ek.insertAfter;
    let anchorIdx = list.findIndex((c) => operasyonKolonGenislikAnahtari(c) === anchorKey);
    if (anchorIdx < 0) anchorIdx = list.length - 1;
    let j = anchorIdx;
    while (j + 1 < list.length && list[j + 1].kind === "ek") {
      if (!operasyonEkInsertSonrasiYurut(anchorKey, list[j + 1], idToEk)) break;
      j += 1;
    }
    list.splice(j + 1, 0, node);
  }
  return list;
}

/** Binlik noktalı veya düz sayı metnini tamsayıya çevirir */
function bilgiNotuSayiMetinden(s) {
  const sade = String(s ?? "").replace(/[^\d]/g, "");
  if (!sade) return 0;
  const n = Number(sade);
  return Number.isFinite(n) ? n : 0;
}

/**
 * DİĞER hücresinden miktar + birim + ürün çıkarır.
 * Birim yoksa "adet" kabul edilir; sadece metin (başta sayı yok) hamMetin döner.
 */
function bilgiNotuDigerParcala(digerHam) {
  let t = String(digerHam ?? "")
    .trim()
    .replace(/\s+/g, " ");
  if (!t) return null;
  t = t.replace(/[,;.]$/u, "");

  let m = t.match(/^(\d{1,3}(?:\.\d{3})+|\d+)\s+adet\s+(.+)$/iu);
  if (m) {
    const mik = bilgiNotuSayiMetinden(m[1]);
    const oz = m[2].trim().replace(/[,;.]$/u, "");
    if (!oz) return null;
    return { miktar: mik, birim: "adet", ozet: oz };
  }

  m = t.match(
    /^(\d{1,3}(?:\.\d{3})+|\d+)\s+(gr|g|gram|kg|ml|lt|l)\s+(.+)$/iu
  );
  if (m) {
    const mik = bilgiNotuSayiMetinden(m[1]);
    let bir = m[2].toLocaleLowerCase("tr-TR");
    if (bir === "gram" || bir === "g") bir = "gr";
    if (bir === "l") bir = "lt";
    const oz = m[3].trim().replace(/[,;.]$/u, "");
    if (!oz) return null;
    return { miktar: mik, birim: bir, ozet: oz };
  }

  m = t.match(/^(\d{1,3}(?:\.\d{3})+|\d+)\s+(.+)$/u);
  if (m) {
    const mik = bilgiNotuSayiMetinden(m[1]);
    let kalan = m[2].trim().replace(/[,;.]$/u, "");
    if (!kalan) return null;
    if (/^adet\s+/iu.test(kalan)) {
      kalan = kalan.replace(/^adet\s+/iu, "").trim();
      if (!kalan) return null;
    }
    return { miktar: mik, birim: "adet", ozet: kalan };
  }

  return { hamMetin: true, ozet: t };
}

/** Birleştirme anahtarı için ürün adını sadeleştirir */
function bilgiNotuDigerUrunAnahtari(ozet) {
  return String(ozet ?? "")
    .toLocaleLowerCase("tr-TR")
    .trim()
    .replace(/[,;.]$/u, "")
    .replace(/\s+/g, " ");
}

/**
 * Virgül dışında, tek hücrede bitişik yazılmış kalemleri ayırır.
 * Örn. "70 adet kart 3 ajanda" → ["70 adet kart", "3 ajanda"] (kart toplamları birleşebilir)
 */
function bilgiNotuDigerTekSatirdaCokKalemAyir(parca) {
  const t = String(parca ?? "").trim().replace(/[,;.]$/u, "");
  if (!t) return [];
  const re = /(\d{1,3}(?:\.\d{3})+|\d+)\s*(?:adet\s+)?/gi;
  const matches = [];
  let m;
  while ((m = re.exec(t)) !== null) {
    matches.push({ start: m.index, afterNum: re.lastIndex });
  }
  if (matches.length <= 1) return [t];
  const out = [];
  for (let i = 0; i < matches.length; i += 1) {
    const end = i + 1 < matches.length ? matches[i + 1].start : t.length;
    const slice = t.slice(matches[i].start, end).trim();
    if (slice) out.push(slice);
  }
  return out.length ? out : [t];
}

/** Hücre içi "a, b; c" ve "70 adet kart 3 ajanda" gibi tüm kalemleri ayrı diziye böler */
function bilgiNotuDigerHamParcalari(digerHucre) {
  const virgul = String(digerHucre ?? "")
    .split(/\s*[,;]\s*/)
    .map((x) => x.trim())
    .filter(Boolean);
  const son = [];
  virgul.forEach((v) => {
    bilgiNotuDigerTekSatirdaCokKalemAyir(v).forEach((p) => son.push(p));
  });
  return son;
}

/** Aynı ürün/birim satırlarını toplar — bilgi notu ve istatistik ortak */
function bilgiNotuDigerBloklariListele(digerParcalari) {
  const harita = new Map();

  for (const ham of digerParcalari) {
    const p = bilgiNotuDigerParcala(ham);
    if (!p) continue;
    if (p.hamMetin) {
      const ozNorm = bilgiNotuDigerUrunAnahtari(p.ozet);
      const k = `ham||${ozNorm}`;
      const ex = harita.get(k);
      if (ex) ex.toplam += 1;
      else harita.set(k, { toplam: 1, birim: "adet", ozetGoster: p.ozet });
      continue;
    }
    if (!p.miktar || p.miktar <= 0) continue;
    const ozNorm = bilgiNotuDigerUrunAnahtari(p.ozet);
    const k = `${p.birim}||${ozNorm}`;
    const ex = harita.get(k);
    if (ex) ex.toplam += p.miktar;
    else harita.set(k, { toplam: p.miktar, birim: p.birim, ozetGoster: p.ozet });
  }

  const bloklar = [...harita.values()].filter((v) => v.toplam > 0);
  bloklar.sort((a, b) =>
    a.ozetGoster.localeCompare(b.ozetGoster, "tr-TR", { sensitivity: "base" })
  );
  return bloklar;
}

function bilgiNotuDigerSatirlariDerle(digerParcalari) {
  return bilgiNotuDigerBloklariListele(digerParcalari).map(({ toplam, birim, ozetGoster }) =>
    birim === "adet"
      ? `➡️ ${toplam.toLocaleString("tr-TR")} adet ${ozetGoster},`
      : `➡️ ${toplam.toLocaleString("tr-TR")} ${birim} ${ozetGoster},`
  );
}

function bugunGgAaYyyy() {
  const d = new Date();
  const gg = String(d.getDate()).padStart(2, "0");
  const aa = String(d.getMonth() + 1).padStart(2, "0");
  const yyyy = d.getFullYear();
  return `${gg}/${aa}/${yyyy}`;
}

function tarihNoktayaCevir(deger) {
  return String(deger ?? "").replace(/[\/-]/g, ".");
}

/** Operasyon tarihi — saat varsa gösterir; Excel kesirli gün destekli */
function formatTarihVeSaat(deger) {
  const ham = String(deger ?? "").trim();
  if (!ham) return "";

  const saatliFormatla = (tarih) => {
    if (!(tarih instanceof Date) || Number.isNaN(tarih.getTime())) return "";
    return new Intl.DateTimeFormat("tr-TR", {
      day: "2-digit",
      month: "2-digit",
      year: "numeric",
      hour: "2-digit",
      minute: "2-digit",
      second: "2-digit",
      hour12: false
    }).format(tarih);
  };

  // Excel serial sayısı (örn. 32899) → UTC bazlı manuel gg.aa.yyyy
  const sayisal = Number(ham.replace(",", "."));
  if (Number.isFinite(sayisal) && sayisal > 0 && sayisal < 60000) {
    const excelEpoch = Date.UTC(1899, 11, 30);
    const tarih = new Date(excelEpoch + sayisal * 86400000);
    if (Number.isNaN(tarih.getTime())) return ham;
    const kesir = Math.abs(sayisal - Math.floor(sayisal));
    if (kesir > 1e-6) return saatliFormatla(tarih);
    const g = String(tarih.getUTCDate()).padStart(2, "0");
    const a = String(tarih.getUTCMonth() + 1).padStart(2, "0");
    const y = tarih.getUTCFullYear();
    return `${g}.${a}.${y}`;
  }

  // gg.aa.yyyy / gg/aa/yyyy / gg-aa-yyyy — metinsel tarih, olduğu gibi gg.aa.yyyy yaz
  const dmySaat = ham.match(
    /^(\d{1,2})[./-](\d{1,2})[./-](\d{2,4})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?)?$/
  );
  if (dmySaat) {
    const gun = Number(dmySaat[1]);
    const ay  = Number(dmySaat[2]);
    const yil = Number(dmySaat[3].length === 2 ? `20${dmySaat[3]}` : dmySaat[3]);
    if (dmySaat[4] != null) {
      const saat   = Number(dmySaat[4]);
      const dakika = Number(dmySaat[5]);
      const saniye = Number(dmySaat[6] ?? 0);
      return saatliFormatla(new Date(yil, ay - 1, gun, saat, dakika, saniye));
    }
    return `${String(gun).padStart(2, "0")}.${String(ay).padStart(2, "0")}.${String(yil)}`;
  }

  // yyyy-aa-gg / yyyy.aa.gg — ISO/standart format → gg.aa.yyyy'ye çevir
  const ymdSaat = ham.match(
    /^(\d{4})[./-](\d{1,2})[./-](\d{1,2})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?)?$/
  );
  if (ymdSaat) {
    const yil = Number(ymdSaat[1]);
    const ay  = Number(ymdSaat[2]);
    const gun = Number(ymdSaat[3]);
    if (ymdSaat[4] != null) {
      const saat   = Number(ymdSaat[4]);
      const dakika = Number(ymdSaat[5]);
      const saniye = Number(ymdSaat[6] ?? 0);
      return saatliFormatla(new Date(yil, ay - 1, gun, saat, dakika, saniye));
    }
    // Saat yok: doğrudan gg.aa.yyyy döndür — swap olmaz
    return `${String(gun).padStart(2, "0")}.${String(ay).padStart(2, "0")}.${String(yil)}`;
  }

  if (/\d{1,2}:\d{2}/.test(ham)) return ham;

  return ham;
}

/* =========================================================================
 * S Formu — gerçek .docx üretici
 * Microsoft Word "Belge" formatı; metin düzenlenebilir, görünüm önizlemeye yakın.
 * Boyut birimi: 1 cm = 567 twip · 11 pt = 22 yarımpunto (docx "size" alanı)
 * ========================================================================= */
const DOCX_FONT = "Times New Roman";
const DOCX_SIZE = 22; /* 11 pt — docx half-points */
const DOCX_BLACK = "000000";
const DOCX_RED = "FF0000";

/* twip cinsinden A4 ve kenar boşlukları */
const DOCX_PAGE_W = 11906; /* 21 cm */
const DOCX_PAGE_H = 16838; /* 29.7 cm */
const DOCX_MARGIN_TOP = 850; /* 1.5 cm */
const DOCX_MARGIN_BOTTOM = 850;
const DOCX_MARGIN_LEFT = 850;
const DOCX_MARGIN_RIGHT = 567; /* 1 cm */
const DOCX_CONTENT_W = DOCX_PAGE_W - DOCX_MARGIN_LEFT - DOCX_MARGIN_RIGHT; /* 10489 */

/** Tek satır yüksekliği = tam 5 pt (satır aralığı tam / twip; Word 1 pt = 20 twip) */
const DOCX_SATIR_5PT_TWIP = 100;

const docxBorderTek = {
  top: { style: DocxBorderStyle.SINGLE, size: 4, color: DOCX_BLACK },
  bottom: { style: DocxBorderStyle.SINGLE, size: 4, color: DOCX_BLACK },
  left: { style: DocxBorderStyle.SINGLE, size: 4, color: DOCX_BLACK },
  right: { style: DocxBorderStyle.SINGLE, size: 4, color: DOCX_BLACK }
};
const docxBorderYok = {
  top: { style: DocxBorderStyle.NONE, size: 0, color: "FFFFFF" },
  bottom: { style: DocxBorderStyle.NONE, size: 0, color: "FFFFFF" },
  left: { style: DocxBorderStyle.NONE, size: 0, color: "FFFFFF" },
  right: { style: DocxBorderStyle.NONE, size: 0, color: "FFFFFF" }
};

function docxRun(text, opts = {}) {
  return new DocxTextRun({
    text: text == null ? "" : String(text),
    font: DOCX_FONT,
    size: DOCX_SIZE,
    bold: !!opts.bold,
    italics: !!opts.italics,
    color: opts.color || DOCX_BLACK,
    ...(opts.break ? { break: opts.break } : {})
  });
}

function docxParag(text, opts = {}) {
  const runs = Array.isArray(text)
    ? text
    : [docxRun(text, { bold: opts.bold, color: opts.color })];
  return new DocxParagraph({
    alignment: opts.align || DocxAlignment.LEFT,
    spacing: { before: opts.before ?? 0, after: opts.after ?? 0, line: opts.line ?? 260 },
    indent: opts.indent || undefined,
    children: runs
  });
}

/**
 * Tablolar arası tek satır — boş paragraf + "sonrası boşluk" değil (Word çift satır göstermez).
 * Satır yüksekliği ve yazı boyutu 5 pt; görünmez karakter ile gerçek bir satır gibi davranır.
 */
function docxTabloArasiBosSatir5pt() {
  return new DocxParagraph({
    spacing: {
      before: 0,
      after: 0,
      line: DOCX_SATIR_5PT_TWIP,
      lineRule: DocxLineRule.EXACTLY
    },
    children: [
      new DocxTextRun({
        text: "\u200b",
        font: DOCX_FONT,
        size: 10
      })
    ]
  });
}

function docxHucre({
  text,
  paragraflar,
  cols = 1,
  align = DocxAlignment.LEFT,
  bold = false,
  rows = 1,
  vMerge,
  shading,
  width,
  cellMargins
}) {
  const icerik = paragraflar
    ? paragraflar
    : [
        new DocxParagraph({
          alignment: align,
          spacing: { before: 0, after: 0, line: 260 },
          children: [docxRun(text, { bold })]
        })
      ];
  const margins = cellMargins ?? { top: 40, bottom: 40, left: 60, right: 60 };
  return new DocxTableCell({
    children: icerik,
    columnSpan: cols > 1 ? cols : undefined,
    rowSpan: rows > 1 ? rows : undefined,
    verticalAlign: DocxVerticalAlign.CENTER,
    margins,
    width: width
      ? { size: width, type: DocxWidthType.DXA }
      : undefined,
    shading: shading ? { fill: shading } : undefined,
    borders: docxBorderTek,
    ...(vMerge ? { verticalMerge: vMerge } : {})
  });
}

function docxKutu(secili) {
  return secili ? "☒" : "☐";
}

const S_FORMU_DOCX_SAHIS_HUCRE_MARJIN = (() => {
  const t = Math.round(S_FORMU_SAHIS_HUCRE_PADDING_CM * 567);
  return { top: t, bottom: t, left: t, right: t };
})();

function docxHucreSahis(opts = {}) {
  return docxHucre({ ...opts, cellMargins: S_FORMU_DOCX_SAHIS_HUCRE_MARJIN });
}

function docxHucreEtKutu(etiket, secili, opts = {}) {
  const align = opts.align || DocxAlignment.LEFT;
  return new DocxTableCell({
    children: [
      new DocxParagraph({
        alignment: align,
        spacing: { before: 0, after: 0, line: 260 },
        children: [
          docxRun(etiket, { bold: !!opts.bold }),
          docxRun(`  ${docxKutu(secili)}`)
        ]
      })
    ],
    columnSpan: opts.cols && opts.cols > 1 ? opts.cols : undefined,
    verticalAlign: DocxVerticalAlign.CENTER,
    margins: { top: 40, bottom: 40, left: 60, right: 60 },
    borders: docxBorderTek
  });
}

function sFormuBaslikAltSatirHtml(ekForm) {
  if (!ekForm) return "OPERASYON SONUÇ FORMU (S)";
  return 'OPERASYON SONUÇ FORMU <span class="ek">EK</span> (S)';
}

function sFormuBaslikAltSatirDocxRuns(ekForm) {
  if (!ekForm) return [docxRun("OPERASYON SONUÇ FORMU (S)", { bold: true })];
  return [
    docxRun("OPERASYON SONUÇ FORMU ", { bold: true }),
    docxRun("EK", { bold: true, color: DOCX_RED }),
    docxRun(" (S)", { bold: true })
  ];
}

function sFormuDocxBelgesiOlustur(form) {
  const yuzdeyeTwip = (yuzde) => Math.round((DOCX_CONTENT_W * yuzde) / 100);
  const tckDahil = (k) => Array.isArray(form.sucMaddeleri) && form.sucMaddeleri.includes(k);
  const intikalDahil = (k) =>
    Array.isArray(form.olayIntikalSekli) && form.olayIntikalSekli.includes(k);
  const orgutSec = (k) => form.orgutKategorisi === k;
  const cmk = form.cmkTedbirleri || {};
  const sahis = Array.isArray(form.sahisListesi) ? form.sahisListesi : [];

  /* --- 1. META TABLOSU (4 sütun: 21/29/25/25) --- */
  const metaW = [21, 29, 25, 25].map(yuzdeyeTwip);
  const metaTbl = new DocxTable({
    width: { size: DOCX_CONTENT_W, type: DocxWidthType.DXA },
    columnWidths: metaW,
    layout: DocxTableLayout.FIXED,
    rows: [
      new DocxTableRow({
        children: [
          docxHucre({
            paragraflar: [
              docxParag(
                [docxRun("SİBER SUÇLARLA MÜCADELE DAİRE BAŞKANLIĞI", { bold: true })],
                { align: DocxAlignment.CENTER }
              ),
              docxParag(sFormuBaslikAltSatirDocxRuns(!!form.ekForm), {
                align: DocxAlignment.CENTER
              })
            ],
            cols: 4
          })
        ]
      }),
      new DocxTableRow({
        children: [
          docxHucreEtKutu("PLANLI", form.operasyonSekli === "Planlı", {
            cols: 2,
            align: DocxAlignment.CENTER
          }),
          docxHucreEtKutu("ANİ GELİŞEN", form.operasyonSekli === "Ani Gelişen", {
            cols: 2,
            align: DocxAlignment.CENTER
          })
        ]
      }),
      new DocxTableRow({
        children: [
          docxHucre({ text: "İl Birimi", align: DocxAlignment.LEFT }),
          docxHucre({ text: form.ilBirimi, align: DocxAlignment.LEFT }),
          docxHucre({ text: "Formun Düzenlenme Tarihi", align: DocxAlignment.LEFT }),
          docxHucre({
            text: tarihNoktayaCevir(form.duzenlemeTarihi),
            align: DocxAlignment.LEFT
          })
        ]
      }),
      new DocxTableRow({
        children: [
          docxHucre({ text: "Operasyon Yapan Büro Amirliği", align: DocxAlignment.LEFT }),
          docxHucre({ text: form.operasyonYapanBuroAmirligi, align: DocxAlignment.LEFT }),
          docxHucre({ text: "Savcılık Hazırlık Numarası", align: DocxAlignment.LEFT }),
          docxHucre({ text: form.savcilikHazirlikNo, align: DocxAlignment.LEFT })
        ]
      }),
      new DocxTableRow({
        children: [
          docxHucre({ text: "Operasyon Adı-Kodu", align: DocxAlignment.LEFT }),
          new DocxTableCell({
            verticalAlign: DocxVerticalAlign.CENTER,
            margins: { top: 40, bottom: 40, left: 60, right: 60 },
            borders: docxBorderTek,
            children: [
              new DocxParagraph({
                alignment: DocxAlignment.LEFT,
                spacing: { before: 0, after: 0, line: 260 },
                children: [docxRun(operasyonAdiKoduFormatla(form.operasyonAdiKodu), { color: "C00000" })]
              })
            ]
          }),
          docxHucre({ text: "Olay Numarası", align: DocxAlignment.LEFT }),
          docxHucre({ text: form.olayNumarasi, align: DocxAlignment.LEFT })
        ]
      }),
      new DocxTableRow({
        children: [
          docxHucre({ text: "Operasyon Tarihi", align: DocxAlignment.LEFT }),
          docxHucre({
            text: tarihNoktayaCevir(form.operasyonTarihi),
            align: DocxAlignment.LEFT
          }),
          docxHucre({ text: "", align: DocxAlignment.LEFT }),
          docxHucre({ text: "", align: DocxAlignment.LEFT })
        ]
      })
    ]
  });

  /* --- 2. OLAY İNTİKAL ŞEKLİ TABLOSU --- */
  const intikalW = [30, 30, 20, 20].map(yuzdeyeTwip);
  const intikalTbl = new DocxTable({
    width: { size: DOCX_CONTENT_W, type: DocxWidthType.DXA },
    columnWidths: intikalW,
    layout: DocxTableLayout.FIXED,
    rows: [
      new DocxTableRow({
        children: [
          docxHucre({
            text: "OLAY İNTİKAL ŞEKLİ",
            cols: 4,
            align: DocxAlignment.CENTER,
            bold: true
          })
        ]
      }),
      new DocxTableRow({
        children: [
          docxHucreEtKutu(
            "SSMDB EVRAK / ARAŞTIRMA RAPORUNA İSTİNADEN",
            intikalDahil("SSMDB EVRAK / ARAŞTIRMA RAPORUNA İSTİNADEN"),
            { cols: 2 }
          ),
          docxHucre({
            text: "EBYS NO",
            align: DocxAlignment.CENTER
          }),
          docxHucre({
            text: form.ebysNo || "",
            align: DocxAlignment.CENTER
          })
        ]
      }),
      new DocxTableRow({
        children: [
          docxHucreEtKutu("İhbar", intikalDahil("İhbar")),
          docxHucreEtKutu(
            "Müşteki / Mağdur Müracaatı",
            intikalDahil("Müşteki / Mağdur Müracaatı")
          ),
          docxHucreEtKutu("Resen", intikalDahil("Resen")),
          docxHucreEtKutu("Savcılık", intikalDahil("Savcılık"))
        ]
      }),
      new DocxTableRow({
        children: [
          docxHucreEtKutu(
            "Kurum/Kuruluşlardan Alınan Raporlar",
            intikalDahil("Kurum/Kuruluşlardan Alınan Raporlar"),
            { cols: 3 }
          ),
          docxHucreEtKutu("Diğer", intikalDahil("Diğer"))
        ]
      })
    ]
  });

  /* --- 3. TCK TABLOSU (5 sütun) + TCK 220 satırı + Diğer satırı --- */
  const tckSutunlar = ["S1", "S2", "S3", "S4", "S5"];
  const tckMaxSatir = Math.max(...tckSutunlar.map((s) => S_FORMU_TCK_SUTUNLARI[s].length));
  const tckW = [20, 20, 20, 20, 20].map(yuzdeyeTwip);
  const tckSatirlar = [];
  /* başlık */
  tckSatirlar.push(
    new DocxTableRow({
      children: tckSutunlar.map((s) =>
        docxHucre({ text: s, align: DocxAlignment.CENTER, bold: false })
      )
    })
  );
  for (let i = 0; i < tckMaxSatir; i += 1) {
    tckSatirlar.push(
      new DocxTableRow({
        children: tckSutunlar.map((s) => {
          const k = S_FORMU_TCK_SUTUNLARI[s][i];
          if (!k) return docxHucre({ text: "" });
          return docxHucreEtKutu(k, tckDahil(k));
        })
      })
    );
  }
  /* TCK 220 + Ulusal/Bölgesel/Uluslar Arası/Örgüt İsmi */
  tckSatirlar.push(
    new DocxTableRow({
      children: [
        docxHucreEtKutu(S_FORMU_TCK_AYRIK, tckDahil(S_FORMU_TCK_AYRIK)),
        docxHucreEtKutu("Ulusal", orgutSec("Ulusal")),
        docxHucreEtKutu("Bölgesel", orgutSec("Bölgesel")),
        docxHucreEtKutu("Uluslar Arası", orgutSec("Uluslar Arası")),
        new DocxTableCell({
          verticalAlign: DocxVerticalAlign.CENTER,
          margins: { top: 40, bottom: 40, left: 60, right: 60 },
          borders: docxBorderTek,
          children: [
            docxParag("Örgüt İsmi / Lideri"),
            docxParag(form.orgutAdi || "")
          ]
        })
      ]
    })
  );
  /* Diğer + açıklama (colspan 4) */
  tckSatirlar.push(
    new DocxTableRow({
      children: [
        docxHucreEtKutu("Diğer", orgutSec("Diğer")),
        docxHucre({ text: form.orgutDigerAciklama || "", cols: 4 })
      ]
    })
  );
  const tckTbl = new DocxTable({
    width: { size: DOCX_CONTENT_W, type: DocxWidthType.DXA },
    columnWidths: tckW,
    layout: DocxTableLayout.FIXED,
    rows: tckSatirlar
  });

  /* --- 4. CMK TEDBİR TABLOSU (7 sütun: 16/14/5/14/13/20/18) --- */
  const cmkW = [16, 14, 5, 14, 13, 20, 18].map(yuzdeyeTwip);
  const cmkSatirTam = (ad) => {
    const v = cmk[ad] || {};
    return new DocxTableRow({
      children: [
        docxHucreEtKutu(ad, !!v.uygulandi),
        docxHucre({ text: "Uygulanan şüpheli sayısı", align: DocxAlignment.LEFT }),
        docxHucre({ text: v.supheliSayisi || "", align: DocxAlignment.CENTER }),
        docxHucre({ text: "Karar Tarihi:", align: DocxAlignment.LEFT }),
        docxHucre({
          text: tarihNoktayaCevir(v.kararTarihi || ""),
          align: DocxAlignment.CENTER
        }),
        docxHucre({ text: "Sonlandırma Tarihi:", align: DocxAlignment.LEFT }),
        docxHucre({
          text: tarihNoktayaCevir(v.sonlandirmaTarihi || ""),
          align: DocxAlignment.CENTER
        })
      ]
    });
  };
  const cmkSatirBos = (ad) => {
    const v = cmk[ad] || {};
    return new DocxTableRow({
      children: [
        docxHucreEtKutu(ad, !!v.uygulandi),
        docxHucre({ text: "", cols: 6 })
      ]
    });
  };
  const tedbirTbl = new DocxTable({
    width: { size: DOCX_CONTENT_W, type: DocxWidthType.DXA },
    columnWidths: cmkW,
    layout: DocxTableLayout.FIXED,
    rows: [
      new DocxTableRow({
        children: [
          docxHucre({
            text: "UYGULANAN TEDBİR KARARLARI",
            cols: 7,
            align: DocxAlignment.CENTER,
            bold: true
          })
        ]
      }),
      cmkSatirTam("CMK 135"),
      cmkSatirTam("CMK 139"),
      cmkSatirTam("CMK 140"),
      cmkSatirBos("CMK 128"),
      cmkSatirBos("CMK 140")
    ]
  });

  /* --- 5. ELKONULAN MATERYALLER --- */
  const matW = [32, 68].map(yuzdeyeTwip);
  const matSatirlari = String(form.elkonulanMateryaller || "")
    .split(/\n/)
    .filter((s) => s.length > 0);
  const matTbl = new DocxTable({
    width: { size: DOCX_CONTENT_W, type: DocxWidthType.DXA },
    columnWidths: matW,
    layout: DocxTableLayout.FIXED,
    rows: [
      new DocxTableRow({
        children: [
          docxHucre({
            text: "ELKONULAN DİJİTAL MATERYALLER VE DİĞER UNSURLAR",
            align: DocxAlignment.LEFT,
            bold: true
          }),
          new DocxTableCell({
            verticalAlign: DocxVerticalAlign.CENTER,
            margins: { top: 40, bottom: 40, left: 60, right: 60 },
            borders: docxBorderTek,
            children:
              matSatirlari.length > 0
                ? matSatirlari.map((s) => docxParag(s, { bold: true }))
                : [docxParag("", { bold: true })]
          })
        ]
      })
    ]
  });

  /* --- 6. SAYI TABLOSU (üst 6 / alt 8 sütun) --- */
  const sayW = [26, 12, 19, 12, 15, 16].map(yuzdeyeTwip);
  const sayWAlt = [17, 8, 17, 8, 14, 8, 20, 8].map(yuzdeyeTwip);
  const dash = (v) => (String(v ?? "").trim() ? String(v) : "-");
  const sayiTblUst = new DocxTable({
    width: { size: DOCX_CONTENT_W, type: DocxWidthType.DXA },
    columnWidths: sayW,
    layout: DocxTableLayout.FIXED,
    rows: [
      new DocxTableRow({
        children: [
          docxHucre({ text: "ŞÜPHELİ SAYISI", align: DocxAlignment.LEFT, bold: true }),
          docxHucre({ text: dash(form.supheliSayisi), align: DocxAlignment.LEFT, bold: true }),
          docxHucre({ text: "YAKALANAN", align: DocxAlignment.LEFT, bold: true }),
          docxHucre({ text: dash(form.yakalanan), align: DocxAlignment.LEFT, bold: true }),
          docxHucre({ text: "FİRAR", align: DocxAlignment.LEFT, bold: true }),
          docxHucre({ text: dash(form.firar), align: DocxAlignment.LEFT, bold: true })
        ]
      })
    ]
  });
  const sayiTblAlt = new DocxTable({
    width: { size: DOCX_CONTENT_W, type: DocxWidthType.DXA },
    columnWidths: sayWAlt,
    layout: DocxTableLayout.FIXED,
    rows: [
      new DocxTableRow({
        children: [
          docxHucre({ text: "TUTUKLU", align: DocxAlignment.LEFT, bold: true }),
          docxHucre({ text: dash(form.tutuklu), align: DocxAlignment.LEFT, bold: true }),
          docxHucre({ text: "ADLİ KONTROL", align: DocxAlignment.LEFT, bold: true }),
          docxHucre({ text: dash(form.adliKontrol), align: DocxAlignment.LEFT, bold: true }),
          docxHucre({ text: "SERBEST", align: DocxAlignment.LEFT, bold: true }),
          docxHucre({ text: dash(form.serbest), align: DocxAlignment.LEFT, bold: true }),
          docxHucre({ text: "HALEN GÖZALTI", align: DocxAlignment.LEFT, bold: true }),
          docxHucre({ text: dash(form.halenGozalti), align: DocxAlignment.LEFT, bold: true })
        ]
      })
    ]
  });

  /* --- 7. ŞAHIS LİSTESİ (8 sütun — S_FORMU_SAHIS_KOLON_YUZDE) --- */
  const sahW = S_FORMU_SAHIS_KOLON_YUZDE.map(yuzdeyeTwip);
  const sahisBaslik = new DocxTableRow({
    tableHeader: true,
    children: [
      "Sıra",
      "KİMLİK NUMARASI",
      "UYRUK",
      "AD SOYAD",
      "DOĞUM TARİHİ",
      "YAKALAMA YAPILAN İL",
      "MESLEK",
      "DURUM"
    ].map((b) => docxHucreSahis({ text: b, align: DocxAlignment.CENTER, bold: true }))
  });
  const sahisSatirlari =
    sahis.length === 0
      ? [
          new DocxTableRow({
            children: [docxHucreSahis({ text: "-", cols: 8, align: DocxAlignment.CENTER })]
          })
        ]
      : sahis.map(
          (s) =>
            new DocxTableRow({
              children: [
                docxHucreSahis({ text: String(s.sira ?? ""), align: DocxAlignment.CENTER }),
                docxHucreSahis({ text: s.kimlikNo || "", align: DocxAlignment.CENTER }),
                docxHucreSahis({ text: s.uyruk || "", align: DocxAlignment.CENTER }),
                docxHucreSahis({ text: s.adSoyad || "", align: DocxAlignment.LEFT }),
                docxHucreSahis({
                  text: tarihNoktayaCevir(s.dogumTarihi || ""),
                  align: DocxAlignment.CENTER
                }),
                docxHucreSahis({ text: s.yakalamaYapilanIl || "", align: DocxAlignment.CENTER }),
                docxHucreSahis({ text: s.meslek || "", align: DocxAlignment.CENTER }),
                docxHucreSahis({ paragraflar: sFormuDurumDocxParagraflar(s.durum) })
              ]
            })
        );
  const sahisTbl = new DocxTable({
    width: { size: DOCX_CONTENT_W, type: DocxWidthType.DXA },
    columnWidths: sahW,
    layout: DocxTableLayout.FIXED,
    rows: [sahisBaslik, ...sahisSatirlari]
  });

  /* --- 8. ÖZET KUTU (yalnızca dış düz çerçeve; kesik iç çerçeve yok) + imza tablosu --- */
  const ozetRunGruplari = sFormuOzetHtmlParagrafRunleri(form.ozetMetni);
  const ozetGovdeParagraflar =
    ozetRunGruplari.length > 0
      ? ozetRunGruplari.map((runs) =>
          new DocxParagraph({
            alignment: DocxAlignment.JUSTIFIED,
            spacing: { after: 0, line: 320 },
            children: runs.map((r) =>
              r.break
                ? docxRun("", { break: true })
                : docxRun(r.text, { bold: r.bold, italics: r.italics })
            )
          })
        )
      : [docxParag("", { line: 320 })];

  /* İmza tablosu — sağa yaslı, kenarlıksız */
  const imzaW = Math.round(DOCX_CONTENT_W * 0.42);
  const imzaTbl = new DocxTable({
    width: { size: imzaW, type: DocxWidthType.DXA },
    columnWidths: [imzaW],
    layout: DocxTableLayout.FIXED,
    alignment: DocxAlignment.RIGHT,
    rows: [form.duzenleyenAdSoyad, form.duzenleyenUnvani, form.duzenleyenBirim].map(
      (deger) =>
        new DocxTableRow({
          children: [
            new DocxTableCell({
              verticalAlign: DocxVerticalAlign.CENTER,
              margins: { top: 0, bottom: 0, left: 60, right: 60 },
              borders: docxBorderYok,
              children: [
                docxParag(deger || "", { align: DocxAlignment.CENTER, line: 240 })
              ]
            })
          ]
        })
    )
  });

  /* Özet dış kutu (border solid) = tek hücreli tablo; gövde + Arz ederim + imza (Word/PDF’de başlık yok) */
  const ozetTbl = new DocxTable({
    width: { size: DOCX_CONTENT_W, type: DocxWidthType.DXA },
    columnWidths: [DOCX_CONTENT_W],
    layout: DocxTableLayout.FIXED,
    rows: [
      new DocxTableRow({
        children: [
          new DocxTableCell({
            verticalAlign: DocxVerticalAlign.TOP,
            margins: { top: 100, bottom: 160, left: 140, right: 140 },
            borders: docxBorderTek,
            children: [
              ...ozetGovdeParagraflar,
              docxParag("Arz ederim.", {
                align: DocxAlignment.JUSTIFIED,
                indent: { firstLine: 720 },
                before: 120,
                after: 0,
                line: 320
              }),
              imzaTbl
            ]
          })
        ]
      })
    ]
  });

  /* --- 9. ONAY TEK SATIR (sola yaslı, kenarlıksız) --- */
  const onayText =
    (() => {
      const u = String(form.onaylayanUnvani || "").trim();
      const a = String(form.onaylayanAdSoyad || "").trim();
      const orta = [u, a].filter(Boolean).join(" ");
      return orta ? `${S_FORMU_ONAY_TARIH_MATBUU} ${orta}` : S_FORMU_ONAY_TARIH_MATBUU;
    })();
  const onayParag = docxParag(onayText, {
    align: DocxAlignment.LEFT,
    before: 200,
    line: 260
  });

  /* --- ÜSTBİLGİ: GİZLİ (kırmızı) --- */
  const ustbilgi = new DocxHeader({
    children: [
      new DocxParagraph({
        alignment: DocxAlignment.CENTER,
        spacing: { before: 0, after: 0, line: 260 },
        children: [docxRun("GİZLİ", { color: DOCX_RED })]
      })
    ]
  });

  /* --- BELGE --- */
  return new DocxDocument({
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
            size: {
              width: DOCX_PAGE_W,
              height: DOCX_PAGE_H,
              orientation: DocxPageOrientation.PORTRAIT
            },
            margin: {
              top: DOCX_MARGIN_TOP,
              right: DOCX_MARGIN_RIGHT,
              bottom: DOCX_MARGIN_BOTTOM,
              left: DOCX_MARGIN_LEFT
            }
          }
        },
        headers: { default: ustbilgi },
        children: [
          metaTbl,
          docxTabloArasiBosSatir5pt(),
          intikalTbl,
          docxTabloArasiBosSatir5pt(),
          tckTbl,
          docxTabloArasiBosSatir5pt(),
          tedbirTbl,
          docxTabloArasiBosSatir5pt(),
          matTbl,
          docxTabloArasiBosSatir5pt(),
          sayiTblUst,
          sayiTblAlt,
          docxTabloArasiBosSatir5pt(),
          sahisTbl,
          docxTabloArasiBosSatir5pt(),
          ozetTbl,
          onayParag
        ]
      }
    ]
  });
}

function sFormuCmkBaslangic() {
  const m = {};
  S_FORMU_CMK_TEDBIRLERI.forEach((k) => {
    m[k] = { uygulandi: false, supheliSayisi: "", kararTarihi: "", sonlandirmaTarihi: "" };
  });
  return m;
}

function sFormuTcknNormalize(ham) {
  const digits = String(ham ?? "").replace(/\D/g, "");
  return digits.length === 11 ? digits : "";
}

function sFormuTcknDigerDosyaIndeksiOlustur(formlar, aktifFormId) {
  const index = new Map();
  (formlar || []).forEach((form) => {
    if (!form || form.id === aktifFormId) return;
    const sorusturmaNo = String(form.savcilikHazirlikNo ?? "").trim();
    const formAdi = String(form.formAdi ?? "").trim();
    const sahisListesi = Array.isArray(form.sahisListesi) ? form.sahisListesi : [];
    sahisListesi.forEach((sahis) => {
      const tckn = sFormuTcknNormalize(sahis?.kimlikNo);
      if (!tckn) return;
      const kayit = {
        formId: form.id,
        sorusturmaNo: sorusturmaNo || "-",
        formAdi: formAdi || sorusturmaNo || "Adsız form",
        adSoyad: String(sahis?.adSoyad ?? "").trim(),
        durum: String(sahis?.durum ?? "").trim() || "-"
      };
      const mevcut = index.get(tckn);
      if (!mevcut) {
        index.set(tckn, [kayit]);
        return;
      }
      if (!mevcut.some((k) => k.formId === form.id)) mevcut.push(kayit);
    });
  });
  return index;
}

function yeniSFormu() {
  return {
    id: `sform-${Date.now()}-${Math.random().toString(16).slice(2, 8)}`,
    formAdi: "",
    kaynakOperasyonId: "",
    kaynakMahkemeId: "",
    olusturmaTarihi: new Date().toISOString(),
    guncellemeTarihi: new Date().toISOString(),
    operasyonSekli: "Planlı",
    ilBirimi: "TOKAT",
    duzenlemeTarihi: bugunGgAaYyyy(),
    operasyonYapanBuroAmirligi: "",
    operasyonYapanBuroKisaltmalari: [],
    istatistigeDahilBuroKisaltmalari: [],
    savcilikHazirlikNo: "",
    operasyonAdiKodu: "",
    olayNumarasi: "",
    operasyonTarihi: "",
    olayIntikalSekli: [],
    ebysNo: "",
    sucMaddeleri: [],
    orgutKategorisi: "",
    orgutAdi: "",
    orgutDigerAciklama: "",
    cmkTedbirleri: sFormuCmkBaslangic(),
    elkonulanMateryaller: "",
    supheliSayisi: "",
    yakalanan: "",
    firar: "",
    tutuklu: "",
    adliKontrol: "",
    serbest: "",
    halenGozalti: "",
    sahisListesi: [],
    ozetMetni: "",
    ...S_FORMU_IMZA_VARSAYILAN,
    onaylayanTarih: "",
    ekForm: false,
    anaSFormId: ""
  };
}

function sFormuOrnekKaydiOlustur() {
  const taban = yeniSFormu();
  return {
    ...taban,
    ...S_FORMU_ORNEK_VERI,
    id: S_FORMU_ORNEK_KAYIT_ID,
    ornekForm: true,
    formAdi: "ÖRNEK FORM — 2026/1779",
    cmkTedbirleri: { ...sFormuCmkBaslangic(), ...(S_FORMU_ORNEK_VERI.cmkTedbirleri || {}) },
    olusturmaTarihi: S_FORMU_ORNEK_VERI.olusturmaTarihi || taban.olusturmaTarihi,
    guncellemeTarihi: S_FORMU_ORNEK_VERI.guncellemeTarihi || taban.guncellemeTarihi
  };
}

function sFormuKutuphaneOrnekKayitla(records) {
  const kullanici = (Array.isArray(records) ? records : []).filter((k) => k.id !== S_FORMU_ORNEK_KAYIT_ID);
  return [sFormuOrnekKaydiOlustur(), ...kullanici];
}

function sFormuOrnekFormuMu(id) {
  return String(id ?? "") === S_FORMU_ORNEK_KAYIT_ID;
}

const yeniOperasyonSatiri = (siraNo = 1, id = null) => ({
  id: id || `op-${Date.now()}-${Math.random().toString(16).slice(2, 8)}`,
  siraNo,
  tckn: "",
  adSoyad: "",
  yakalamaDurumu: "FİRAR",
  tck135UygulanmaDurumu: "",
  aramaAdresi: "",
  savcilikDosyaNumarasi: "",
  ilIciDisi: "",
  il: "",
  ilce: "",
  telefon: "",
  simKart: "",
  laptop: "",
  tablet: "",
  hardDisk: "",
  flashBellek: "",
  hafizaKarti: "",
  paraMiktariTl: "",
  paraMiktariUsd: "",
  tufek: "",
  tabanca: "",
  fisek: "",
  usdAktif: false,
  paraBirimi: "TL",
  diger: "",
  dogumTarihi: "",
  meslek: ""
});

/** Birden fazla tam HTML matbuu çıktısını tek önizleme belgesinde birleştirir */
function matbuuHtmlBelgeleriniBirlestir(htmlParcalari) {
  if (!htmlParcalari || htmlParcalari.length === 0) return "";
  if (htmlParcalari.length === 1) return htmlParcalari[0];
  const ilk = htmlParcalari[0];
  const headMatch = ilk.match(/<head[\s\S]*?<\/head>/i);
  const head = headMatch ? headMatch[0] : '<head><meta charset="UTF-8" /></head>';
  const bodyIcerikleri = htmlParcalari.map((h) => {
    const m = h.match(/<body[^>]*>([\s\S]*?)<\/body>/i);
    return m ? m[1].trim() : "";
  }).filter(Boolean);
  const ayirici =
    '<div style="page-break-after:always;break-after:page;height:0;overflow:hidden;"></div>';
  return `<!DOCTYPE html><html lang="tr">${head}<body>${bodyIcerikleri.join(ayirici)}</body></html>`;
}

const MATBUU_FORM_ANAHTARLARI_SIRASI = ["form1", "form2", "form3", "form4"];
const MATBUU_FORM_DOSYA_ETIKETI = {
  form1: "Ust_Arama",
  form2: "Yakalama",
  form3: "Haber_Verme",
  form4: "AYE_Tutanagi"
};

/** Başka kullanıcı aynı operasyon/mahkeme dosyasını canlı düzenliyor mu? (son 2 dk) */
function baskaKullaniciAyniTakipDosyasiniDuzenliyorMu({ kutuphaneId, dosyaNo, mahkemeMi }) {
  try {
    const ham = localStorage.getItem(SYNC_ANAHTAR_AKTIF_OPERASYON_EDIT);
    if (!ham) return null;
    const uzak = JSON.parse(ham);
    const benim = String(localStorage.getItem("tokat_sync_kullanici_adi") || "").trim();
    const baska = String(uzak.kullanici || "").trim();
    if (!baska || baska === benim) return null;
    if (!!uzak.mahkemeSayfasi !== !!mahkemeMi) return null;
    const yasMs = Date.now() - Number(uzak.zaman || 0);
    if (!Number.isFinite(yasMs) || yasMs > 120000) return null;
    if (kutuphaneId && uzak.seciliKutuphaneId === kutuphaneId) return baska;
    const dn = String(dosyaNo ?? "")
      .trim()
      .toLocaleUpperCase("tr-TR");
    const udn = String(uzak.aktifDosyaNo ?? "")
      .trim()
      .toLocaleUpperCase("tr-TR");
    if (dn && udn && dn === udn) return baska;
    return null;
  } catch {
    return null;
  }
}

function App() {
  const [customSucMaddeleri, setCustomSucMaddeleri] = useState(() => {
    try {
      const s = localStorage.getItem("custom_suc_maddeleri");
      return s ? JSON.parse(s) : [];
    } catch (e) {
      return [];
    }
  });

  /* Silinen suç maddesi ID'leri (hem default hem custom) */
  const [deletedSucIds, setDeletedSucIds] = useState(() => {
    try {
      const s = localStorage.getItem("deleted_suc_ids");
      return s ? JSON.parse(s) : [];
    } catch (e) {
      return [];
    }
  });

  /* Düzenleme state'leri */
  const [editingSucId, setEditingSucId] = useState(null);
  const [editSucKisaAd, setEditSucKisaAd] = useState("");
  const [editSucTamAd, setEditSucTamAd] = useState("");

  const TUM_SUC_MADDELERI = [...DEFAULT_SUC_MADDELERI, ...customSucMaddeleri]
    .filter((m) => !deletedSucIds.includes(m.id));

  const handleAddCustomSuc = (e) => {
    e.preventDefault();
    if (!yeniSucKisaAd.trim() || !yeniSucTamAd.trim()) {
      alert("Lütfen kısa ad (görünen ad) ve tam adı doldurun.");
      return;
    }
    const newSuc = {
      id: `custom_${Date.now()}`,
      etiket: yeniSucKisaAd.trim(),
      metin: yeniSucTamAd.trim()
    };
    const updated = [...customSucMaddeleri, newSuc];
    setCustomSucMaddeleri(updated);
    localStorage.setItem("custom_suc_maddeleri", JSON.stringify(updated));
    setYeniSucKisaAd("");
    setYeniSucTamAd("");
  };

  /* Suç maddesi silme */
  const handleDeleteSuc = (id) => {
    const madde = [...DEFAULT_SUC_MADDELERI, ...customSucMaddeleri].find((m) => m.id === id);
    const maddeAdi = madde ? madde.etiket : id;
    if (!window.confirm(`"${maddeAdi}" suç maddesini listeden kalıcı olarak silmek istediğinize emin misiniz?\n\nBu işlem tüm formlarda etkili olacaktır.`)) return;
    // Custom maddeyse doğrudan sil
    const isCustom = customSucMaddeleri.some((m) => m.id === id);
    if (isCustom) {
      const updated = customSucMaddeleri.filter((m) => m.id !== id);
      setCustomSucMaddeleri(updated);
      localStorage.setItem("custom_suc_maddeleri", JSON.stringify(updated));
    }
    // Tüm listeler için silinmiş olarak işaretle
    const updatedDeleted = [...deletedSucIds, id];
    setDeletedSucIds(updatedDeleted);
    localStorage.setItem("deleted_suc_ids", JSON.stringify(updatedDeleted));
    // Seçili listelerden de kaldır
    setSeciliSucMaddeleri((prev) => prev.filter((x) => x !== id));
  };

  /* Suç maddesi düzenleme başlat */
  const handleStartEditSuc = (madde) => {
    setEditingSucId(madde.id);
    setEditSucKisaAd(madde.etiket);
    setEditSucTamAd(madde.metin);
  };

  /* Suç maddesi düzenleme kaydet */
  const handleSaveEditSuc = (id) => {
    if (!editSucKisaAd.trim() || !editSucTamAd.trim()) {
      alert("Kısa ad ve tam ad boş olamaz.");
      return;
    }
    if (!window.confirm(`Suç maddesini aşağıdaki şekilde güncellemek istediğinize emin misiniz?\n\nKısa Ad: ${editSucKisaAd.trim()}\nTam Ad: ${editSucTamAd.trim()}\n\nBu değişiklik tüm formlara yansıyacaktır.`)) return;
    const isDefault = DEFAULT_SUC_MADDELERI.some((m) => m.id === id);
    if (isDefault) {
      // Default maddeyi gizle, yerine düzenlenmiş custom ekle
      const deletedUpd = [...deletedSucIds, id];
      setDeletedSucIds(deletedUpd);
      localStorage.setItem("deleted_suc_ids", JSON.stringify(deletedUpd));
      const editedSuc = {
        id: `edited_${id}`,
        etiket: editSucKisaAd.trim(),
        metin: editSucTamAd.trim()
      };
      const updatedCustom = [...customSucMaddeleri, editedSuc];
      setCustomSucMaddeleri(updatedCustom);
      localStorage.setItem("custom_suc_maddeleri", JSON.stringify(updatedCustom));
      // Seçimleri güncelle
      setSeciliSucMaddeleri((prev) => {
        const hadIt = prev.includes(id);
        const withoutOld = prev.filter((x) => x !== id);
        return hadIt ? [...withoutOld, editedSuc.id] : withoutOld;
      });
    } else {
      // Custom maddeyi güncelle
      const updatedCustom = customSucMaddeleri.map((m) =>
        m.id === id ? { ...m, etiket: editSucKisaAd.trim(), metin: editSucTamAd.trim() } : m
      );
      setCustomSucMaddeleri(updatedCustom);
      localStorage.setItem("custom_suc_maddeleri", JSON.stringify(updatedCustom));
    }
    setEditingSucId(null);
    setEditSucKisaAd("");
    setEditSucTamAd("");
  };

  const [yeniSucKisaAd, setYeniSucKisaAd] = useState("");
  const [yeniSucTamAd, setYeniSucTamAd] = useState("");

  /* ── Senkronizasyon state'leri ────────────────────────────────────────── */
  const [syncKullaniciAdiGiris, setSyncKullaniciAdiGiris] = useState(
    () => localStorage.getItem("tokat_sync_kullanici_adi") || ""
  );
  const [syncKullaniciAdiDialogAcik, setSyncKullaniciAdiDialogAcik] = useState(
    () => !(localStorage.getItem("tokat_sync_kullanici_adi") || "").trim()
  );
  const [syncKullaniciAdiGirisHata, setSyncKullaniciAdiGirisHata] = useState("");
  const [syncBagliDurum, setSyncBagliDurum] = useState(false);
  const [syncBagliKullanicilar, setSyncBagliKullanicilar] = useState([]);
  const [syncCakismaDialog, setSyncCakismaDialog] = useState(null);
  /** true yalnızca kullanıcı Kaydet'e bastıktan sonra — ağdan gelen çakışma asla diyalog açmaz */
  const [kaydetKaynakliCakismaDialog, setKaydetKaynakliCakismaDialog] = useState(false);
  const syncCakismaResolveRef = useRef(null);
  /** Ağdan gelen canlı güncelleme uygulanırken true — sonsuz döngüyü önler */
  const canliGuncellemeGeliyorRef = useRef(false);
  const [kullaniciPopupAcik, setKullaniciPopupAcik] = useState(false);
  const kullaniciPopupRef = useRef(null);

  /* ── Toplu Klasör Oluşturma State'i ── */
  const [topluKlasorAnaAd, setTopluKlasorAnaAd] = useState("OPERASYON DOSYASI");

  /* ── Yetki ve Rol state'leri ───────────────────────────────────────────── */
  const [adminMi, setAdminMi] = useState(() => isAdmin());
  const [girisPin, setGirisPin] = useState("");
  const [adminAyarlarModalAcik, setAdminAyarlarModalAcik] = useState(false);
  const [adminAyarlarHata, setAdminAyarlarHata] = useState("");
  const [adminAyarlarBasari, setAdminAyarlarBasari] = useState("");
  const [yetkiAyarlari, setYetkiAyarlariState] = useState(() => getYetkiAyarlari());
  const [adminAyarlarSekme, setAdminAyarlarSekme] = useState("kullanicilar");

  // Özel kullanıcı listesi ve formu state'leri
  const [ozelKullanicilar, setOzelKullanicilar] = useState(() => ozelKullanicilariHazirla());
  const [seciliKullaniciDuzenle, setSeciliKullaniciDuzenle] = useState(null);
  const [kullaniciFormHata, setKullaniciFormHata] = useState("");
  const [yeniKullaniciAdi, setYeniKullaniciAdi] = useState("");
  const [yeniKullaniciPin, setYeniKullaniciPin] = useState("");
  const [duzenleKullaniciPin, setDuzenleKullaniciPin] = useState("");
  const [yeniKullaniciRol, setYeniKullaniciRol] = useState("kullanici");
  const [yeniKullaniciSicil, setYeniKullaniciSicil] = useState("");
  const [yeniKullaniciAdSoyad, setYeniKullaniciAdSoyad] = useState("");

  const ozelKullanicilariKaydet = (yeniListe) => {
    const birlesik = ozelKullanicilariBirlestir(yeniListe);
    setOzelKullanicilar(birlesik);
    localStorage.setItem("tokat_ozel_kullanicilar", JSON.stringify(birlesik));
    window.dispatchEvent(new CustomEvent("tokat-kullanicilar-degisti", { detail: birlesik }));
  };

  useEffect(() => {
    setOzelKullanicilar(ozelKullanicilariHazirla());
  }, []);

  useEffect(() => {
    const onKullanicilarDegisti = () => {
      setOzelKullanicilar(ozelKullanicilariOku());
    };
    window.addEventListener("tokat-kullanicilar-degisti", onKullanicilarDegisti);
    return () => window.removeEventListener("tokat-kullanicilar-degisti", onKullanicilarDegisti);
  }, []);

  const girisKayitliKullanici = useMemo(
    () => ozelKullaniciBul(syncKullaniciAdiGiris, ozelKullanicilar),
    [syncKullaniciAdiGiris, ozelKullanicilar]
  );

  useEffect(() => {
    const ad = localStorage.getItem("tokat_sync_kullanici_adi");
    if (!ad?.trim() || syncKullaniciAdiDialogAcik) return;
    setAdminMi(oturumDurumunuYenile(ad, ozelKullanicilar));
  }, [ozelKullanicilar, syncKullaniciAdiDialogAcik]);

  // Kullanıcı popup'ı — dışarı tıklayınca kapat
  useEffect(() => {
    if (!kullaniciPopupAcik) return;
    const handler = (e) => {
      if (kullaniciPopupRef.current && !kullaniciPopupRef.current.contains(e.target)) {
        setKullaniciPopupAcik(false);
      }
    };
    document.addEventListener("mousedown", handler);
    return () => document.removeEventListener("mousedown", handler);
  }, [kullaniciPopupAcik]);

  const yetkiVarMi = useCallback((yetkiAdi) => {
    // Kullanıcının isteği: Ana PC / Admin kuralı kalksın, herkes excel ve kayıt yapabilsin
    if (yetkiAdi === "genelIstatistikDuzenle" || yetkiAdi === "excelYukle" || yetkiAdi === "kutuphaneKaydet") {
      return true;
    }

    const aktifKullanici = kullaniciAdiNorm(localStorage.getItem("tokat_sync_kullanici_adi") || "");

    // 1. Özel kullanıcı listesinde ara
    const eslesen = ozelKullanicilar.find((u) => kullaniciAdiNorm(u?.username) === aktifKullanici);
    if (eslesen) {
      if (eslesen.yetkiler && eslesen.yetkiler[yetkiAdi] !== undefined) {
        return !!eslesen.yetkiler[yetkiAdi];
      }
      return eslesen.rol === "admin";
    }

    // 2. Varsayılan rol bazlı yetkilere düş
    const rol = adminMi ? "admin" : "kullanici";
    return !!yetkiAyarlari[rol]?.[yetkiAdi];
  }, [adminMi, yetkiAyarlari, ozelKullanicilar]);

  const yetkiGuncelle = (rol, yetkiAdi, deger) => {
    const guncel = {
      ...yetkiAyarlari,
      [rol]: {
        ...yetkiAyarlari[rol],
        [yetkiAdi]: deger
      }
    };
    setYetkiAyarlariState(guncel);
    setYetkiAyarlari(guncel);
    window.dispatchEvent(new CustomEvent("tokat-yetki-degisti", { detail: guncel }));
  };

  const kullaniciEkle = () => {
    const ad = yeniKullaniciAdi.trim();
    const pinVal = yeniKullaniciPin.trim();
    if (!ad || !pinVal) {
      setKullaniciFormHata("Ad ve PIN alanları zorunludur.");
      return;
    }
    if (pinVal.length < 4) {
      setKullaniciFormHata("PIN en az 4 karakter olmalıdır.");
      return;
    }
    const eslesen = ozelKullanicilar.find((u) => kullaniciAdiNorm(u?.username) === kullaniciAdiNorm(ad));
    if (eslesen) {
      setKullaniciFormHata("Bu kullanıcı adı zaten mevcut.");
      return;
    }

    const yeniKullanici = {
      username: ad,
      pin: pinVal,
      rol: yeniKullaniciRol,
      sicil: yeniKullaniciSicil.trim(),
      adSoyad: yeniKullaniciAdSoyad.trim(),
      yetkiler: {
        excelYukle: true,
        kutuphaneKaydet: true,
        kutuphaneSil: true,
        kutuphaneIceAktar: true,
        sFormuKaydet: true,
        genelIstatistikDuzenle: yeniKullaniciRol === "admin",
        surumGuncelle: true,
        kullaniciEkle: yeniKullaniciRol === "admin"
      }
    };

    const yeniListe = [...ozelKullanicilar, yeniKullanici];
    ozelKullanicilariKaydet(yeniListe);
    setYeniKullaniciAdi("");
    setYeniKullaniciPin("");
    setYeniKullaniciSicil("");
    setYeniKullaniciAdSoyad("");
    setKullaniciFormHata("");
    setAdminAyarlarBasari(`"${ad}" kullanıcısı başarıyla eklendi.`);
  };

  const kullaniciSil = (ad) => {
    if (sabitKullaniciMi(ad)) {
      setKullaniciFormHata(`"${ad}" sistem admin kaydıdır; silinemez.`);
      return;
    }
    if (!confirm(`"${ad}" kullanıcısını silmek istediğinize emin misiniz?`)) return;
    const yeniListe = ozelKullanicilar.filter((u) => kullaniciAdiNorm(u?.username) !== kullaniciAdiNorm(ad));
    ozelKullanicilariKaydet(yeniListe);
    setAdminAyarlarBasari(`"${ad}" kullanıcısı silindi.`);
  };

  useEffect(() => {
    const onYetkiDegisti = () => {
      setYetkiAyarlariState(getYetkiAyarlari());
    };
    window.addEventListener("tokat-yetki-degisti", onYetkiDegisti);
    return () => window.removeEventListener("tokat-yetki-degisti", onYetkiDegisti);
  }, []);

  const oturumuKapat = () => {
    adminCikisYap();
    localStorage.removeItem("tokat_sync_kullanici_adi");
    setSyncKullaniciAdiGiris("");
    setGirisPin("");
    setAdminMi(false);
    setSyncKullaniciAdiDialogAcik(true);
  };

  const genelIstatistikVerileriniYereldenYenile = useCallback(() => {
    genelIstatistikAgdanGeliyorRef.current = true;
    setGenelIstatistikTabloDuzenlemeleri(genelIstatistikTabloDuzenlemeleriOku());
    setGenelIstatistikExcelSatirlari(genelIstatistikExcelSatirlariOku());
    setTimeout(() => {
      genelIstatistikAgdanGeliyorRef.current = false;
    }, 0);
  }, []);

  const genelIstatistikSunucudanYukle = useCallback(async () => {
    setGenelIstatistikSunucuYukleniyor(true);
    try {
      // Proxy üzerinden istek: window.location.origin/api/... → Vite (5181) → sunucu (5182)
      // Bu yöntemle hem ana PC (localhost) hem diğer PC'ler (120.60.1.226) sorunsuz çalışır.
      // Güvenlik duvarı veya IP tespiti sorunu yoktur; yalnızca 5181 portuna erişim yeterlidir.
      const timestamp = new Date().getTime();
      const res = await fetch(`${window.location.origin}/api/genel-istatistik?_t=${timestamp}`);
      if (!res.ok) throw new Error(`Sunucu hatası (${res.status})`);
      const data = await res.json();
      if (data && Array.isArray(data.satirlar)) {
        // Sunucu camelCase döndürüyor — doğrudan kullan
        const satirlar = data.satirlar.map(r => ({
          ...r,
          arsivKoku: true,
          arsivKalici: true
        }));
        setGenelIstatistikSunucuSatirlari(satirlar);
        setGenelIstatistikSunucuYukleniyorHata("");
      } else {
        setGenelIstatistikSunucuYukleniyorHata("Veri formati gecersiz: " + JSON.stringify(data).substring(0, 50));
      }
    } catch (err) {
      console.warn("Sunucudan Excel okuma hatası:", err.message);
      setGenelIstatistikSunucuYukleniyorHata(err.message);
    } finally {
      setGenelIstatistikSunucuYukleniyor(false);
    }
  }, []);

  const genelIstatistikSunucuyaYaz = useCallback(async (satirlar) => {
    try {
      // Proxy üzerinden istek: window.location.origin/api/... → Vite (5181) → sunucu (5182)
      const res = await fetch(`${window.location.origin}/api/genel-istatistik`, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ satirlar })
      });
      if (!res.ok) throw new Error(`Sunucuya yazma hatası (${res.status})`);
      
      // Kayıt başarılıysa diğer tüm PC'lere anlık yenileme emri gönder
      syncGenelIstatistikTetikle();
      
    } catch (err) {
      console.error("Sunucuya Excel yazma hatası:", err.message);
      alert("Excel'e kaydedilemedi. Sunucu bağlantısını kontrol edin. Hata: " + err.message);
    }
  }, []);

  /** Sync sunucusuna bağlan — kullanıcı adı kaydedildikten sonra çağrılır */
  const arsivleriAgdanYenile = useCallback((anahtar = "tumu") => {
    const tumu = anahtar === "tumu";
    if (tumu || anahtar === SYNC_ANAHTAR_OPERASYON) {
      const state = kutuphaneStateOperasyonKoduNormalizeEt(OPERASYON_KUTUPHANE_KEY);
      setOperasyonKutuphane(Array.isArray(state.records) ? state.records : []);
      setOperasyonKutuphaneVersiyon(state.version);
    }
    if (tumu || anahtar === SYNC_ANAHTAR_MAHKEME) {
      const state = kutuphaneStateOperasyonKoduNormalizeEt(MAHKEME_KUTUPHANE_KEY);
      setMahkemeKutuphane(Array.isArray(state.records) ? state.records : []);
      setMahkemeKutuphaneVersiyon(state.version);
    }
    if (tumu || anahtar === SYNC_ANAHTAR_S_FORMU) {
      const state = kutuphaneStateOperasyonKoduNormalizeEt(S_FORMU_KUTUPHANE_KEY);
      setSFormuKutuphane(sFormuKutuphaneOrnekKayitla(state.records));
      setSFormuKutuphaneVersiyon(state.version);
    }
    if (tumu || anahtar === SYNC_ANAHTAR_S_FORMU_PDF) {
      const ham = localStorage.getItem(SYNC_ANAHTAR_S_FORMU_PDF);
      sFormuPdfArsivSenkronDegerindenYukle(ham || "")
        .then((kayitlar) => setSFormuPdfArsivi(kayitlar))
        .catch(() => setSFormuPdfArsivi([]));
    }
    if (
      tumu ||
      anahtar === SYNC_ANAHTAR_GENEL_AKTARIM ||
      anahtar === SYNC_ANAHTAR_GENEL_EXCEL ||
      anahtar === SYNC_ANAHTAR_GENEL_DUZENLEME
    ) {
      genelIstatistikVerileriniYereldenYenile();
    }
    if (tumu || anahtar === "custom_suc_maddeleri" || anahtar === "deleted_suc_ids") {
      try {
        const cSuc = localStorage.getItem("custom_suc_maddeleri");
        if (cSuc) setCustomSucMaddeleri(JSON.parse(cSuc));
        const dIds = localStorage.getItem("deleted_suc_ids");
        if (dIds) setDeletedSucIds(JSON.parse(dIds));
      } catch {}
    }
    if (tumu || anahtar === "tokat_ozel_kullanicilar") {
      try {
        setOzelKullanicilar(ozelKullanicilariOku());
      } catch {}
    }
  }, [genelIstatistikVerileriniYereldenYenile]);

  const syncBaslatWrapper = useCallback((ad) => {
    // 5182 portuna bağımlılığı kaldırmak için WebSocket bağlantısı
    // doğrudan Vite üzerinden (5181) proxy ile yapılır.
    const protocol = window.location.protocol === "https:" ? "wss:" : "ws:";
    const sunucuUrl = `${protocol}//${window.location.host}/sync-ws`;
    
    syncBaslat(sunucuUrl, ad);
    syncTamYenileCallbackAyarla(arsivleriAgdanYenile);
  }, [arsivleriAgdanYenile]);

  // Giriş ekranı açıkken kullanıcı listesini ağdan çek (girişten önce sync gerekli)
  useEffect(() => {
    if (!syncKullaniciAdiDialogAcik) return;

    syncBaglantıDurumCallbackAyarla((bagliMi) => setSyncBagliDurum(bagliMi));
    syncTamYenileCallbackAyarla((anahtar) => {
      if (anahtar !== "tumu" && anahtar !== "tokat_ozel_kullanicilar") return;
      try {
        setOzelKullanicilar(ozelKullanicilariOku());
      } catch {
        /* localStorage okunamadı */
      }
    });
    syncBaslatWrapper("");
  }, [syncKullaniciAdiDialogAcik, syncBaslatWrapper]);

  // Uygulama açıldığında sync bağlantısını başlat
  useEffect(() => {
    const kaydedilmisAd = localStorage.getItem("tokat_sync_kullanici_adi") || "";
    if (!kaydedilmisAd.trim()) return; // Giriş ekranında erken sync başlatılır

    syncBaslatWrapper(kaydedilmisAd);

    // Kullanıcı listesi callback
    syncKullaniciListesiCallbackAyarla((liste) => setSyncBagliKullanicilar(liste));

    // Bağlantı durum callback
    syncBaglantıDurumCallbackAyarla((bagliMi) => setSyncBagliDurum(bagliMi));
    syncTamYenileCallbackAyarla(arsivleriAgdanYenile);

    // Sürüm bilgisi callback
    syncSurumBilgisiCallbackAyarla((sunucuSurum) => {
      setSunucuSurumu(sunucuSurum);
      setSurumKontrolYukleniyor(false);
      if (sunucuSurum && sunucuSurum !== UYGULAMA_SURUMU) {
        setYeniSurum(sunucuSurum);
        setGuncellemeBannerGizli(false);
      }
    });

    // Güncelleme paketi indirme callback
    syncGuncellemePaketiCallbackAyarla((zipData, surum) => {
      setGuncellemePaketiYukleniyor(false);
      try {
        const bin = atob(zipData);
        const len = bin.length;
        const arr = new Uint8Array(len);
        for (let i = 0; i < len; i++) {
          arr[i] = bin.charCodeAt(i);
        }
        const blob = new Blob([arr], { type: "application/zip" });
        const url = URL.createObjectURL(blob);
        const a = document.createElement("a");
        a.href = url;
        a.download = `S3BURO-Guncelleme-v${surum}.zip`;
        document.body.appendChild(a);
        a.click();
        document.body.removeChild(a);
        URL.revokeObjectURL(url);
        alert(`Sürüm ${surum} güncelleme paketi başarıyla indirildi. ZIP dosyasını ana bilgisayardaki klasöre çıkartarak güncelleyebilirsiniz.`);
      } catch (err) {
        console.error("Güncelleme paketi indirilemedi:", err);
        alert("Güncelleme paketi indirilirken hata oluştu.");
      }
    });

    const syncOlayDinleyici = (e) => arsivleriAgdanYenile(e.detail?.anahtar || "tumu");
    window.addEventListener("tokat-sync-tam-yenile", syncOlayDinleyici);
    return () => {
      window.removeEventListener("tokat-sync-tam-yenile", syncOlayDinleyici);
      syncTamYenileCallbackAyarla(null);
    };
  }, [arsivleriAgdanYenile]); // eslint-disable-line react-hooks/exhaustive-deps

  /** Kullanıcı adı diyaloğundan onay */
  const syncKullaniciAdiOnayla = () => {
    const ad = syncKullaniciAdiGiris.trim();
    const guncelKullaniciListesi = ozelKullanicilariOku();
    if (guncelKullaniciListesi.length !== ozelKullanicilar.length) {
      setOzelKullanicilar(guncelKullaniciListesi);
    }
    const sonuc = oturumRolunuHesapla(ad, girisPin, guncelKullaniciListesi);
    if (!sonuc.basarili) {
      setSyncKullaniciAdiGirisHata(sonuc.hata);
      return;
    }
    setAdminMi(sonuc.admin);

    localStorage.setItem("tokat_sync_kullanici_adi", ad);
    setSyncKullaniciAdiDialogAcik(false);
    setSyncKullaniciAdiGirisHata("");

    syncBaslatWrapper(ad);
    syncKullaniciAdiGuncelle(ad);

    syncKullaniciListesiCallbackAyarla((liste) => setSyncBagliKullanicilar(liste));
    syncBaglantıDurumCallbackAyarla((bagliMi) => setSyncBagliDurum(bagliMi));
    syncTamYenileCallbackAyarla(arsivleriAgdanYenile);
    syncSurumBilgisiCallbackAyarla((sunucuSurum) => {
      setSunucuSurumu(sunucuSurum);
      setSurumKontrolYukleniyor(false);
      if (sunucuSurum && sunucuSurum !== UYGULAMA_SURUMU) {
        setYeniSurum(sunucuSurum);
        setGuncellemeBannerGizli(false);
      }
    });
    syncGuncellemePaketiCallbackAyarla((zipData, surum) => {
      setGuncellemePaketiYukleniyor(false);
      try {
        const bin = atob(zipData);
        const len = bin.length;
        const arr = new Uint8Array(len);
        for (let i = 0; i < len; i++) {
          arr[i] = bin.charCodeAt(i);
        }
        const blob = new Blob([arr], { type: "application/zip" });
        const url = URL.createObjectURL(blob);
        const a = document.createElement("a");
        a.href = url;
        a.download = `S3BURO-Guncelleme-v${surum}.zip`;
        document.body.appendChild(a);
        a.click();
        document.body.removeChild(a);
        URL.revokeObjectURL(url);
        alert(`Sürüm ${surum} güncelleme paketi başarıyla indirildi. ZIP dosyasını ana bilgisayardaki klasöre çıkartarak güncelleyebilirsiniz.`);
      } catch (err) {
        console.error("Güncelleme paketi indirilemedi:", err);
        alert("Güncelleme paketi indirilirken hata oluştu.");
      }
    });
  };

  /** Çakışma diyaloğu yanıtı */
  const syncCakismaYanit = (karar) => {
    if (syncCakismaResolveRef.current) {
      syncCakismaResolveRef.current(karar);
      syncCakismaResolveRef.current = null;
    }
    setKaydetKaynakliCakismaDialog(false);
    setSyncCakismaDialog(null);
  };

  /* ── Eş Zamanlı Operasyon Takip state'leri ────────────────────────────── */
  const [esZamanliDialogAcik, setEsZamanliDialogAcik] = useState(false);
  /** kutuphane: sayfa kütüphanesi | operasyon: mahkeme sayfasında operasyon kütüphanesinden doldurma */
  const [esZamanliDialogKaynak, setEsZamanliDialogKaynak] = useState("kutuphane");
  const [esZamanliSecimler, setEsZamanliSecimler] = useState(new Set());
  // URL'den operasyon ID'si (otomatik yükleme için)
  const urlOpIdRef = useRef(
    (() => {
      try { return new URLSearchParams(window.location.search).get("op") || ""; }
      catch { return ""; }
    })()
  );
  const urlAutoYuklendi = useRef(false);

  const [aktifMenu, setAktifMenu] = useState("ana_sayfa");
  const [headers, setHeaders] = useState([]);
  const [rows, setRows] = useState([]);
  /** Önizleme ve tekil PDF için odaklanan satır */
  const [onizlemeIndeks, setOnizlemeIndeks] = useState(0);
  /** Toplu PDF/ZIP için dahil edilen satır indeksleri (Excel yüklenince varsayılan: tümü) */
  const [dahilIndeksler, setDahilIndeksler] = useState([]);
  const [excelFileName, setExcelFileName] = useState("");
  const [indiriliyor, setIndiriliyor] = useState(false);
  /** Önizleme ve «tek form» PDF için seçilen matbuu formları (birden fazla olabilir, sabit sırada) */
  const [seciliOnizlemeFormlari, setSeciliOnizlemeFormlari] = useState(["form1"]);
  const [pdfFormKapsami, setPdfFormKapsami] = useState("tum_formlar");
  const [ayeSadeceIlkSayfa, setAyeSadeceIlkSayfa] = useState(false);
  const [ayeBaslikSecimi, setAyeBaslikSecimi] = useState(["hepsi"]);
  const [manuelEslestirme, setManuelEslestirme] = useState({});
  const [gelismisEslestirmeAcik, setGelismisEslestirmeAcik] = useState(false);
  const [seciliSucMaddeleri, setSeciliSucMaddeleri] = useState([]);
  const [kararTalebiSucMaddeleri, setKararTalebiSucMaddeleri] = useState([]);
  const [excelBellekteVar, setExcelBellekteVar] = useState(false);
  const [excelOtomatikTarama, setExcelOtomatikTarama] = useState(false);
  const [kisiListesiEvrakModalAcik, setKisiListesiEvrakModalAcik] = useState(false);
  const [disIlceEvrakModalAcik, setDisIlceEvrakModalAcik] = useState(false);
  const [mevcutDisIlceler, setMevcutDisIlceler] = useState([]);
  const [seciliDisIlceler, setSeciliDisIlceler] = useState([]);
  const [operasyonSatirlari, setOperasyonSatirlari] = useState([]);
  const [mahkemeSatirlari, setMahkemeSatirlari] = useState([]);
  const [yakalamaDurumuSecenekleri, setYakalamaDurumuSecenekleri] = useState(YAKALAMA_DURUMU_TEMEL);
  const [mahkemeDurumuSecenekleri, setMahkemeDurumuSecenekleri] = useState(MAHKEME_DURUMU_SIRASI);
  const [yeniDurumMetni, setYeniDurumMetni] = useState("");
  const [operasyonExcelFileName, setOperasyonExcelFileName] = useState("");
  const [mahkemeExcelFileName, setMahkemeExcelFileName] = useState("");
  const [operasyonDosyaNo, setOperasyonDosyaNo] = useState("");
  const [mahkemeDosyaNo, setMahkemeDosyaNo] = useState("");
  const [operasyonSucNo, setOperasyonSucNo] = useState("");
  const [mahkemeSucNo, setMahkemeSucNo] = useState("");
  const [operasyonTarihi, setOperasyonTarihi] = useState("");
  const [mahkemeOperasyonTarihi, setMahkemeOperasyonTarihi] = useState("");
  const [operasyonSsmNo, setOperasyonSsmNo] = useState("");
  const [mahkemeOperasyonSsmNo, setMahkemeOperasyonSsmNo] = useState("");
  const [operasyonSekli, setOperasyonSekli] = useState("");
  const [mahkemeOperasyonSekli, setMahkemeOperasyonSekli] = useState("");
  const [operasyonSucMaddesi, setOperasyonSucMaddesi] = useState([]);
  const [mahkemeSucMaddesi, setMahkemeSucMaddesi] = useState([]);
  const [operasyonSucSubeBurosu, setOperasyonSucSubeBurosu] = useState([]);
  const [mahkemeSucSubeBurosu, setMahkemeSucSubeBurosu] = useState([]);
  const [operasyonIstatistigeDahilEdilenBurosu, setOperasyonIstatistigeDahilEdilenBurosu] = useState([]);
  const [mahkemeIstatistigeDahilEdilenBurosu, setMahkemeIstatistigeDahilEdilenBurosu] = useState([]);
  const [operasyonGenelIstatistikteDahil, setOperasyonGenelIstatistikteDahil] = useState(false);
  const [mahkemeGenelIstatistikteDahil, setMahkemeGenelIstatistikteDahil] = useState(false);
  const [sucSubeSecimAcik, setSucSubeSecimAcik] = useState(false);
  const [istatistikBurosuSecimAcik, setIstatistikBurosuSecimAcik] = useState(false);
  const [operasyonKutuphane, setOperasyonKutuphane] = useState([]);
  const [mahkemeKutuphane, setMahkemeKutuphane] = useState([]);
  const [seciliEvrakKaydi, setSeciliEvrakKaydi] = useState("");
  const [operasyonKutuphaneVersiyon, setOperasyonKutuphaneVersiyon] = useState(0);
  const [mahkemeKutuphaneVersiyon, setMahkemeKutuphaneVersiyon] = useState(0);
  const [seciliOperasyonKutuphaneId, setSeciliOperasyonKutuphaneId] = useState("");
  const [seciliMahkemeKutuphaneId, setSeciliMahkemeKutuphaneId] = useState("");
  const [operasyonCokluOturumlar, setOperasyonCokluOturumlar] = useState([]);
  const [mahkemeCokluOturumlar, setMahkemeCokluOturumlar] = useState([]);
  const [operasyonCokluSecim, setOperasyonCokluSecim] = useState("");
  const [mahkemeCokluSecim, setMahkemeCokluSecim] = useState("");
  const [aktifIstatistikFiltresi, setAktifIstatistikFiltresi] = useState(null);
  const [genelIstatistikExcelSatirlari, setGenelIstatistikExcelSatirlari] = useState([]);
  const [genelIstatistikSunucuSatirlari, setGenelIstatistikSunucuSatirlari] = useState([]);
  const [genelIstatistikSunucuYukleniyor, setGenelIstatistikSunucuYukleniyor] = useState(false);
  const [genelIstatistikSunucuYukleniyorHata, setGenelIstatistikSunucuYukleniyorHata] = useState("");
  const [genelIstatistikSeciliSatirlar, setGenelIstatistikSeciliSatirlar] = useState(new Set());
  const [genelIstatistikTabloDuzenlemeleri, setGenelIstatistikTabloDuzenlemeleri] = useState(
    genelIstatistikTabloDuzenlemeleriOku
  );
  const [genelIstatistikTabloSatirDuzenleme, setGenelIstatistikTabloSatirDuzenleme] = useState(null);
  const [genelIstatistikTabloSiralama, setGenelIstatistikTabloSiralama] = useState({ kolon: "OPERASYON TARİHİ", yon: "desc" });
  const [genelIstatistikKolonFiltreleri, setGenelIstatistikKolonFiltreleri] = useState({});
  const [genelIstatistikAcikFiltreKolon, setGenelIstatistikAcikFiltreKolon] = useState(null);
  const [genelIstatistikFiltreMenuTaslak, setGenelIstatistikFiltreMenuTaslak] = useState(null);
  const [genelIstatistikFiltreMenuKonum, setGenelIstatistikFiltreMenuKonum] = useState(null);
  const [genelIstatistikAramaFiltresi, setGenelIstatistikAramaFiltresi] = useState(
    genelIstatistikAramaFiltresiBos
  );
  const genelIstatistikExcelKayitHazirRef = useRef(false);

  const genelIstatistikTabloDuzenlemeKayitHazirRef = useRef(false);
  /** Ağdan gelen Genel İstatistik güncellemesinde yerel yazmayı geçici olarak durdurur */
  const genelIstatistikAgdanGeliyorRef = useRef(false);
  const [operasyonKolonGenislikleri, setOperasyonKolonGenislikleri] = useState(
    operasyonKolonGenislikleriStorageOku
  );
  const [operasyonEkKolonlar, setOperasyonEkKolonlar] = useState(operasyonEkKolonlarStorageOku);
  const [operasyonGizliKolonAnahtarlari, setOperasyonGizliKolonAnahtarlari] = useState(() =>
    operasyonGizliKolonAnahtarlariStorageOku(OPERASYON_GIZLI_KOLON_STORAGE_KEY)
  );
  const [mahkemeGizliKolonAnahtarlari, setMahkemeGizliKolonAnahtarlari] = useState(() =>
    operasyonGizliKolonAnahtarlariStorageOku(MAHKEME_GIZLI_KOLON_STORAGE_KEY)
  );
  const [operasyonTabloKapsayiciGenisligiPx, setOperasyonTabloKapsayiciGenisligiPx] = useState(() =>
    operasyonTabloKapsayiciGenisligiStorageOku(OPERASYON_TABLO_KAPSAYICI_GENISLIK_STORAGE_KEY)
  );
  const [mahkemeTabloKapsayiciGenisligiPx, setMahkemeTabloKapsayiciGenisligiPx] = useState(() =>
    operasyonTabloKapsayiciGenisligiStorageOku(MAHKEME_TABLO_KAPSAYICI_GENISLIK_STORAGE_KEY)
  );
  const [operasyonTabloKenarSurukleniyor, setOperasyonTabloKenarSurukleniyor] = useState(false);
  const [operasyonKolonEkleHoverAnahtar, setOperasyonKolonEkleHoverAnahtar] = useState(null);
  const [sFormuKutuphane, setSFormuKutuphane] = useState([]);
  const [sFormuKutuphaneVersiyon, setSFormuKutuphaneVersiyon] = useState(0);
  const [aktifSFormu, setAktifSFormu] = useState(() => yeniSFormu());
  const [seciliSFormuId, setSeciliSFormuId] = useState("");
  const [sFormuKaynakOperasyonSecimi, setSFormuKaynakOperasyonSecimi] = useState("");
  const [sFormuKaynakMahkemeSecimi, setSFormuKaynakMahkemeSecimi] = useState("");
  const [sFormuEslemeleri, setSFormuEslemeleri] = useState(() => sFormuVarsayilanEslemeler());
  const [sFormuEslemePaneliAcik, setSFormuEslemePaneliAcik] = useState(false);
  const [sFormuPdfArsivi, setSFormuPdfArsivi] = useState([]);
  const [sFormuPdfArsivYukleniyor, setSFormuPdfArsivYukleniyor] = useState(false);
  const [sFormuOrtakSahisDetay, setSFormuOrtakSahisDetay] = useState(null);
  const [sFormuYukleSecim, setSFormuYukleSecim] = useState(null);
  const [sFormuBelgeArsivDurum, setSFormuBelgeArsivDurum] = useState("");
  const [belgeArsivDuzenleme, setBelgeArsivDuzenleme] = useState(null);
  const sFormuYazdirAlaniRef = useRef(null);
  const sFormuOzetEditorRef = useRef(null);
  const sFormuOzetSonKayitliRef = useRef("");
  const sFormuPdfArsivInputRef = useRef(null);
  const genelIstatistikPdfInputRef = useRef(null);
  const belgeArsivModalTamamRef = useRef(null);
  const [bilgiNotuAcik, setBilgiNotuAcik] = useState(false);
  const [surumNotuAcik, setSurumNotuAcik] = useState(false);
  const [yeniSurum, setYeniSurum] = useState(null);
  const [guncellemeBannerGizli, setGuncellemeBannerGizli] = useState(false);
  const [sunucuSurumu, setSunucuSurumu] = useState(null);
  const [surumKontrolAcik, setSurumKontrolAcik] = useState(false);
  const [surumKontrolYukleniyor, setSurumKontrolYukleniyor] = useState(false);
  const [guncellemePaketiYukleniyor, setGuncellemePaketiYukleniyor] = useState(false);
  const [kaynaKoduYukleniyor, setKaynaKoduYukleniyor] = useState(false);
  const [manuelSunucuAdresi5181, setManuelSunucuAdresi5181] = useState(
    () => localStorage.getItem("tokat_manuel_sunucu_5181") || ""
  );
  const [surumAdresDuzenle, setSurumAdresDuzenle] = useState(false);
  const [surumAdresGecici, setSurumAdresGecici] = useState("");

  /* ── Kalıcı Disk Deposu ve Yedekleme state ── */
  const [diskDepoModalAcik, setDiskDepoModalAcik] = useState(false);
  const [diskDepoDurum, setDiskDepoDurum] = useState(null);
  const [diskDepoYukleniyor, setDiskDepoYukleniyor] = useState(false);
  const diskYedekInputRef = useRef(null);

  const diskDepoDurumuGetir = useCallback(async () => {
    try {
      setDiskDepoYukleniyor(true);
      const res = await fetch(`${window.location.origin}/api/depo-durum`);
      if (res.ok) {
        const data = await res.json();
        setDiskDepoDurum(data);
      }
    } catch (err) {
      console.warn("Disk depo durumu alınamadı:", err);
    } finally {
      setDiskDepoYukleniyor(false);
    }
  }, []);

  const diskYedekYukle = async (e) => {
    const dosya = e.target.files?.[0];
    if (!dosya) return;
    if (!confirm(`"${dosya.name}" yedeği bilgisayar diskine geri yüklenecektir.\nTüm operasyonlar, mahkeme kayıtları ve istatistikler bu yedekle güncellenecektir.\n\nOnaylıyor musunuz?`)) {
      e.target.value = "";
      return;
    }
    try {
      setDiskDepoYukleniyor(true);
      const metin = await dosya.text();
      const res = await fetch(`${window.location.origin}/api/yedek-yukle`, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: metin
      });
      const data = await res.json();
      if (data.success) {
        alert("Yedek başarıyla diske geri yüklendi!");
        diskDepoDurumuGetir();
        arsivleriAgdanYenile("tumu");
      } else {
        alert("Geri yükleme hatası: " + (data.error || "Bilinmeyen hata"));
      }
    } catch (err) {
      alert("Yedek yükleme başarısız: " + err.message);
    } finally {
      setDiskDepoYukleniyor(false);
      e.target.value = "";
    }
  };

  const [ekGozaltiAcikSira, setEkGozaltiAcikSira] = useState(null);
  const [ekGozaltiImza, setEkGozaltiImza] = useState(() => ({ ...EK_GOZALTI_IMZA_VARSAYILAN }));
  const [ekGozaltiSeciliSahisAnahtarlari, setEkGozaltiSeciliSahisAnahtarlari] = useState([]);
  /* Karar Talebi state */
  const [kararTalebiImza, setKararTalebiImza] = useState(() => ({ ...KARAR_TALEBI_IMZA_VARSAYILAN }));
  const [kararTalebiSeciliAnahtarlar, setKararTalebiSeciliAnahtarlar] = useState([]);
  const [kararTalebiSorusturmaNo, setKararTalebiSorusturmaNo] = useState("");
  const [kararTalebiBelgeTarihi, setKararTalebiBelgeTarihi] = useState("");
  const [kararTalebiEvrakNo, setKararTalebiEvrakNo] = useState("");
  const [kararTalebiCokluOturumlar, setKararTalebiCokluOturumlar] = useState([]);
  const [kararTalebiCokluSecim, setKararTalebiCokluSecim] = useState("");
  const [kararTalebiExcelDosyaAdi, setKararTalebiExcelDosyaAdi] = useState("");
  const KT_COKLU_DOSYA_TUMU = "__KT_TUMU__";
  /* Savcı İlk Gözaltı İşlemleri state */
  const [sigImza, setSigImza] = useState(() => ({ ...SIG_IMZA_VARSAYILAN }));
  const [sigSeciliAnahtarlar, setSigSeciliAnahtarlar] = useState([]);
  const [sigSorusturmaNo, setSigSorusturmaNo] = useState("");
  const [sigBelgeTarihi, setSigBelgeTarihi] = useState("");
  const [sigEvrakNo, setSigEvrakNo] = useState("");
  const [sigCokluOturumlar, setSigCokluOturumlar] = useState([]);
  const [sigCokluSecim, setSigCokluSecim] = useState("");
  const [sigExcelDosyaAdi, setSigExcelDosyaAdi] = useState("");
  const SIG_COKLU_DOSYA_TUMU = "__SIG_TUMU__";
  const [sigSucMaddeleri, setSigSucMaddeleri] = useState([]);
  const [operasyonTakipUstPanelAcik, setOperasyonTakipUstPanelAcik] = useState(true);
  const bilgiNotuMetinRef = useRef(null);
  const operasyonTabloKapsayiciRef = useRef(null);
  const kutuphaneIceAktarInputRef = useRef(null);
  const genelIstatistikExcelInputRef = useRef(null);
  const excelSonBufferRef = useRef(null);
  const excelDosyaHandleRef = useRef(null);
  const applyExcelParseRef = useRef(() => {});
  const metin = (deger) => String(deger ?? "").trim();
  const cokluSecimDegeriniDiziyeCevir = (deger) => {
    if (Array.isArray(deger)) return deger.map((x) => metin(x)).filter(Boolean);
    const ham = metin(deger);
    if (!ham) return [];
    return ham
      .split("|")
      .map((x) => metin(x))
      .filter(Boolean);
  };
  const cokluSecimDizisiniMetneCevir = (dizi) =>
    (Array.isArray(dizi) ? dizi : [])
      .map((x) => metin(x))
      .filter(Boolean)
      .join(" | ");
  const paraRakamlariniAyikla = (deger) => String(deger ?? "").replace(/[^\d]/g, "");
  const metindekiSayilariTopla = (deger) => {
    const metinDeger = String(deger ?? "");
    const eslesmeler = metinDeger.match(/(?:\d{1,3}(?:[.\s]\d{3})+|\d+)/g);
    if (!eslesmeler) return 0;
    return eslesmeler.reduce((toplam, parcali) => {
      const sayi = Number(String(parcali).replace(/[^\d]/g, ""));
      return toplam + (Number.isFinite(sayi) ? sayi : 0);
    }, 0);
  };
  const toInt = (v) => {
    const n = Number(paraRakamlariniAyikla(v));
    return Number.isFinite(n) ? n : 0;
  };
  const paraTrGoster = (deger) => {
    const temiz = paraRakamlariniAyikla(deger);
    if (!temiz) return "";
    return Number(temiz).toLocaleString("tr-TR");
  };
  const OPERASYON_KUTUPHANE_KEY = "operasyon_materyal_kutuphanesi_v1";
  const MAHKEME_KUTUPHANE_KEY = "mahkeme_durumu_kutuphanesi_v1";
  const mahkemeDurumuSayfasi = aktifMenu === "mahkeme_durumu_takip";
  const aktifKutuphane = mahkemeDurumuSayfasi ? mahkemeKutuphane : operasyonKutuphane;
  const setAktifKutuphane = mahkemeDurumuSayfasi ? setMahkemeKutuphane : setOperasyonKutuphane;
  const seciliKutuphaneId = mahkemeDurumuSayfasi ? seciliMahkemeKutuphaneId : seciliOperasyonKutuphaneId;
  /** handleStorage closure'ı için güncel seciliKutuphaneId referansı */
  const seciliKutuphaneIdRef = useRef(seciliKutuphaneId);
  seciliKutuphaneIdRef.current = seciliKutuphaneId;
  const setSeciliKutuphaneId = mahkemeDurumuSayfasi
    ? setSeciliMahkemeKutuphaneId
    : setSeciliOperasyonKutuphaneId;
  const aktifKutuphaneStorageKey = mahkemeDurumuSayfasi ? MAHKEME_KUTUPHANE_KEY : OPERASYON_KUTUPHANE_KEY;
  const aktifKutuphaneVersiyon = mahkemeDurumuSayfasi
    ? mahkemeKutuphaneVersiyon
    : operasyonKutuphaneVersiyon;
  const setAktifKutuphaneVersiyon = mahkemeDurumuSayfasi
    ? setMahkemeKutuphaneVersiyon
    : setOperasyonKutuphaneVersiyon;
  const aktifSatirlar = mahkemeDurumuSayfasi ? mahkemeSatirlari : operasyonSatirlari;
  const setAktifSatirlar = mahkemeDurumuSayfasi ? setMahkemeSatirlari : setOperasyonSatirlari;
  const aktifKayitEtiketi = mahkemeDurumuSayfasi ? "MAHKEME" : "OPERASYON";
  const aktifExcelDosyaAdi = mahkemeDurumuSayfasi ? mahkemeExcelFileName : operasyonExcelFileName;
  const setAktifExcelDosyaAdi = mahkemeDurumuSayfasi ? setMahkemeExcelFileName : setOperasyonExcelFileName;
  const aktifDosyaNo = mahkemeDurumuSayfasi ? mahkemeDosyaNo : operasyonDosyaNo;
  const setAktifDosyaNo = mahkemeDurumuSayfasi ? setMahkemeDosyaNo : setOperasyonDosyaNo;
  const aktifSucNo = mahkemeDurumuSayfasi ? mahkemeSucNo : operasyonSucNo;
  const setAktifSucNo = mahkemeDurumuSayfasi ? setMahkemeSucNo : setOperasyonSucNo;
  const aktifOperasyonTarihi = mahkemeDurumuSayfasi ? mahkemeOperasyonTarihi : operasyonTarihi;
  const setAktifOperasyonTarihi = mahkemeDurumuSayfasi ? setMahkemeOperasyonTarihi : setOperasyonTarihi;
  const aktifSsmNo = mahkemeDurumuSayfasi ? mahkemeOperasyonSsmNo : operasyonSsmNo;
  const setAktifSsmNo = mahkemeDurumuSayfasi ? setMahkemeOperasyonSsmNo : setOperasyonSsmNo;
  const aktifOperasyonSekli = mahkemeDurumuSayfasi ? mahkemeOperasyonSekli : operasyonSekli;
  const setAktifOperasyonSekli = mahkemeDurumuSayfasi ? setMahkemeOperasyonSekli : setOperasyonSekli;
  const aktifSucMaddesi = mahkemeDurumuSayfasi ? mahkemeSucMaddesi : operasyonSucMaddesi;
  const setAktifSucMaddesi = mahkemeDurumuSayfasi ? setMahkemeSucMaddesi : setOperasyonSucMaddesi;
  const aktifSucSubeBurosu = mahkemeDurumuSayfasi ? mahkemeSucSubeBurosu : operasyonSucSubeBurosu;
  const setAktifSucSubeBurosu = mahkemeDurumuSayfasi
    ? setMahkemeSucSubeBurosu
    : setOperasyonSucSubeBurosu;
  const aktifIstatistigeDahilEdilenBurosu = mahkemeDurumuSayfasi
    ? mahkemeIstatistigeDahilEdilenBurosu
    : operasyonIstatistigeDahilEdilenBurosu;
  const setAktifIstatistigeDahilEdilenBurosu = mahkemeDurumuSayfasi
    ? setMahkemeIstatistigeDahilEdilenBurosu
    : setOperasyonIstatistigeDahilEdilenBurosu;
  const aktifGenelIstatistikteDahil = mahkemeDurumuSayfasi
    ? mahkemeGenelIstatistikteDahil
    : operasyonGenelIstatistikteDahil;
  const setAktifGenelIstatistikteDahil = mahkemeDurumuSayfasi
    ? setMahkemeGenelIstatistikteDahil
    : setOperasyonGenelIstatistikteDahil;
  const aktifGizliKolonAnahtarlari = mahkemeDurumuSayfasi
    ? mahkemeGizliKolonAnahtarlari
    : operasyonGizliKolonAnahtarlari;
  const setAktifGizliKolonAnahtarlari = mahkemeDurumuSayfasi
    ? setMahkemeGizliKolonAnahtarlari
    : setOperasyonGizliKolonAnahtarlari;
  const aktifGizliKolonStorageKey = mahkemeDurumuSayfasi
    ? MAHKEME_GIZLI_KOLON_STORAGE_KEY
    : OPERASYON_GIZLI_KOLON_STORAGE_KEY;
  const aktifTabloKapsayiciGenisligiPx = mahkemeDurumuSayfasi
    ? mahkemeTabloKapsayiciGenisligiPx
    : operasyonTabloKapsayiciGenisligiPx;
  const setAktifTabloKapsayiciGenisligiPx = mahkemeDurumuSayfasi
    ? setMahkemeTabloKapsayiciGenisligiPx
    : setOperasyonTabloKapsayiciGenisligiPx;
  const aktifTabloKapsayiciStorageKey = mahkemeDurumuSayfasi
    ? MAHKEME_TABLO_KAPSAYICI_GENISLIK_STORAGE_KEY
    : OPERASYON_TABLO_KAPSAYICI_GENISLIK_STORAGE_KEY;
  const takipCokluOturumlar = mahkemeDurumuSayfasi ? mahkemeCokluOturumlar : operasyonCokluOturumlar;
  const setTakipCokluOturumlar = mahkemeDurumuSayfasi ? setMahkemeCokluOturumlar : setOperasyonCokluOturumlar;
  const takipCokluSecim = mahkemeDurumuSayfasi ? mahkemeCokluSecim : operasyonCokluSecim;
  const setTakipCokluSecim = mahkemeDurumuSayfasi ? setMahkemeCokluSecim : setOperasyonCokluSecim;

  useEffect(() => {
    try {
      localStorage.setItem(OPERASYON_EK_KOLON_STORAGE_KEY, JSON.stringify(operasyonEkKolonlar));
    } catch {
      /* */
    }
  }, [operasyonEkKolonlar]);

  useEffect(() => {
    try {
      localStorage.setItem(aktifGizliKolonStorageKey, JSON.stringify(aktifGizliKolonAnahtarlari));
    } catch {
      /* */
    }
  }, [aktifGizliKolonAnahtarlari, aktifGizliKolonStorageKey]);

  useEffect(() => {
    try {
      if (aktifTabloKapsayiciGenisligiPx == null) {
        localStorage.removeItem(aktifTabloKapsayiciStorageKey);
      } else {
        localStorage.setItem(aktifTabloKapsayiciStorageKey, String(aktifTabloKapsayiciGenisligiPx));
      }
    } catch {
      /* */
    }
  }, [aktifTabloKapsayiciGenisligiPx, aktifTabloKapsayiciStorageKey]);

  useEffect(() => {
    const ekKeys = operasyonEkKolonlar.map((e) => `ek_${e.id}`);
    if (ekKeys.length === 0) return;
    const merge = (prev) =>
      prev.map((s) => {
        const o = { ...s };
        for (const k of ekKeys) {
          if (!(k in o)) o[k] = "";
        }
        return o;
      });
    setOperasyonSatirlari(merge);
    setMahkemeSatirlari(merge);
  }, [operasyonEkKolonlar]);

  const sucMaddesiSeciminiGuncelle = (yeniSecimler) => {
    const temizYeniSecimler = (Array.isArray(yeniSecimler) ? yeniSecimler : [])
      .map((x) => metin(x))
      .filter(Boolean);
    const seciliSet = new Set(temizYeniSecimler);
    const oncekiSecimler = Array.isArray(aktifSucMaddesi) ? aktifSucMaddesi : [];
    const korunanSira = oncekiSecimler.filter((x) => seciliSet.has(x));
    const eklenenler = temizYeniSecimler.filter((x) => !oncekiSecimler.includes(x));
    setAktifSucMaddesi([...korunanSira, ...eklenenler]);
  };
  const sucMaddesiSeceneginiDegistir = (secenek) => {
    const deger = metin(secenek);
    if (!deger) return;
    const oncekiSecimler = Array.isArray(aktifSucMaddesi) ? aktifSucMaddesi : [];
    if (oncekiSecimler.includes(deger)) {
      setAktifSucMaddesi(oncekiSecimler.filter((x) => x !== deger));
      return;
    }
    setAktifSucMaddesi([...oncekiSecimler, deger]);
  };
  const sucSubeBurosuSeceneginiDegistir = (secenek) => {
    const deger = metin(secenek);
    if (!deger) return;
    const oncekiSecimler = Array.isArray(aktifSucSubeBurosu) ? aktifSucSubeBurosu : [];
    if (oncekiSecimler.includes(deger)) {
      setAktifSucSubeBurosu(oncekiSecimler.filter((x) => x !== deger));
      return;
    }
    setAktifSucSubeBurosu([...oncekiSecimler, deger]);
  };
  const istatistikBurosuSeceneginiDegistir = (secenek) => {
    const deger = metin(secenek);
    if (!deger) return;
    const oncekiSecimler = Array.isArray(aktifIstatistigeDahilEdilenBurosu)
      ? aktifIstatistigeDahilEdilenBurosu
      : [];
    if (oncekiSecimler.includes(deger)) {
      setAktifIstatistigeDahilEdilenBurosu(oncekiSecimler.filter((x) => x !== deger));
      return;
    }
    setAktifIstatistigeDahilEdilenBurosu([...oncekiSecimler, deger]);
  };
  const aktifSucSubeBurosuOzeti =
    Array.isArray(aktifSucSubeBurosu) && aktifSucSubeBurosu.length > 0
      ? aktifSucSubeBurosu.join(", ")
      : "Seçin";
  const aktifIstatistikBurosuOzeti =
    Array.isArray(aktifIstatistigeDahilEdilenBurosu) && aktifIstatistigeDahilEdilenBurosu.length > 0
      ? aktifIstatistigeDahilEdilenBurosu.join(", ")
      : "Seçin";
  const tumEvrakKayitlari = useMemo(() => {
    const operasyon = operasyonKutuphane.map((k) => ({ ...k, kaynak: "OPERASYON" }));
    const mahkeme = mahkemeKutuphane.map((k) => ({ ...k, kaynak: "MAHKEME" }));
    return [...operasyon, ...mahkeme].sort(
      (a, b) => new Date(b.kayitTarihi).getTime() - new Date(a.kayitTarihi).getTime()
    );
  }, [operasyonKutuphane, mahkemeKutuphane]);
  /** Açık sayfaya göre yalnızca ilgili kütüphane evrakları (diğer sayfa listelenmez) */
  const sayfaEvrakKayitlari = useMemo(() => {
    const kaynak = mahkemeDurumuSayfasi ? "MAHKEME" : "OPERASYON";
    return tumEvrakKayitlari.filter((k) => k.kaynak === kaynak);
  }, [mahkemeDurumuSayfasi, tumEvrakKayitlari]);

  useEffect(() => {
    setSeciliEvrakKaydi("");
  }, [mahkemeDurumuSayfasi]);

  const aktifCalismaOzeti = useMemo(() => {
    const seciliKayit = aktifKutuphane.find((k) => k.id === seciliKutuphaneId) || null;
    return {
      kaynak: aktifKayitEtiketi,
      dosyaNo: metin(aktifDosyaNo) || "-",
      kayitId: seciliKayit?.id || "-",
      sonGuncelleme: seciliKayit?.kayitTarihi
        ? tarihSaatSaniyeGoster(seciliKayit.kayitTarihi)
        : "-"
    };
  }, [aktifKutuphane, seciliKutuphaneId, aktifKayitEtiketi, aktifDosyaNo]);

  const takipIndirmeDosyaAdi = useCallback(
    (ek, uzanti = "") => {
      const secili = aktifKutuphane.find((k) => k.id === seciliKutuphaneId);
      return indirmeDosyaAdiOlustur(
        {
          kayitEtiketi: secili?.kayitEtiketi || aktifKayitEtiketi,
          kaynak: mahkemeDurumuSayfasi ? "MAHKEME" : "OPERASYON",
          dosyaNo: secili?.dosyaNo || metin(aktifDosyaNo) || "Dosyasız",
          kayitTarihi: secili?.kayitTarihi
        },
        { ek, uzanti }
      );
    },
    [
      aktifKutuphane,
      seciliKutuphaneId,
      aktifKayitEtiketi,
      aktifDosyaNo,
      mahkemeDurumuSayfasi
    ]
  );

  const matbuuIndirmeDosyaAdi = useCallback((kayit, ek, uzanti = "") => {
    return indirmeDosyaAdiOlustur(
      {
        kayitEtiketi: "MATBUU",
        dosyaNo: savcilikDosyaNoMetni(kayitAlani(kayit, "savcilik_dosya_numarasi")),
        kayitTarihi: new Date().toISOString()
      },
      { ek, uzanti }
    );
  }, []);

  const genelIstatistikKutuphaneSatirlari = useMemo(() => {
    // Sadece S formu aktarımları kullanılacak, kütüphaneden yansıma iptal edildi
    return [];
  }, [

    operasyonKutuphane,
    mahkemeKutuphane,
    aktifDosyaNo,
    aktifGenelIstatistikteDahil,
    aktifSatirlar,
    aktifSucNo,
    aktifSucMaddesi,
    aktifSucSubeBurosu,
    aktifIstatistigeDahilEdilenBurosu,
    aktifOperasyonSekli,
    aktifOperasyonTarihi,
    aktifSsmNo,
    aktifKayitEtiketi,
    seciliKutuphaneId
  ]);
  const sFormuPdfArsivIstatistikSatirlari = useMemo(
    () =>
      (sFormuPdfArsivi || [])
        .map((k) => k.istatistikSatir)
        .filter((satir) => satir && metin(satir.sorusturmaNo)),
    [sFormuPdfArsivi, metin]
  );
  const genelIstatistikGosterimSatirlari = useMemo(() => {
    // Tüm kayıtlar aynı storage'da yaşıyor — kök/ek ayrımı yok.
    const temel = genelIstatistikSatirlariBirlestir(
      genelIstatistikSunucuSatirlari,
      genelIstatistikExcelSatirlari
    );

    const kutuphaneAnahtarMap = new Map();
    genelIstatistikKutuphaneSatirlari.forEach(satir => {
      const anahtar = genelIstatistikSatirBirlestirmeAnahtari(satir);
      if (anahtar) kutuphaneAnahtarMap.set(anahtar, satir);
    });
    const islenmisAnahtarlar = new Set();

    const canliGuncellenmis = temel.map((satir) => {
      const anahtar = genelIstatistikSatirBirlestirmeAnahtari(satir);
      if (!anahtar) return satir;
      const kutuphane = kutuphaneAnahtarMap.get(anahtar);
      if (!kutuphane) return satir;
      islenmisAnahtarlar.add(anahtar);
      return genelIstatistikSatirKutuphanedenCanliGuncelle(satir, kutuphane);
    });

    const yeniKutuphaneSatirlari = genelIstatistikKutuphaneSatirlari.filter((satir) => {
      const anahtar = genelIstatistikSatirBirlestirmeAnahtari(satir);
      return anahtar && !islenmisAnahtarlar.has(anahtar);
    });

    const birlesik = genelIstatistikSatirlariBirlestir(canliGuncellenmis, yeniKutuphaneSatirlari);

    const nihai = genelIstatistikTabloDuzenlemeleriniUygula(birlesik, genelIstatistikTabloDuzenlemeleri).filter(satir => {
      const konusu = String(satir.konusu || "").trim();
      if (konusu.includes("Muhatara")) return false;
      return true;
    });

    console.log("DEBUG GENEL ISTATISTIK:", {
      sunucuSatirlar: genelIstatistikSunucuSatirlari?.length,
      temel: temel.length,
      birlesik: birlesik.length,
      nihai: nihai.length,
      duzenlemeler: genelIstatistikTabloDuzenlemeleri
    });

    return nihai.sort(genelIstatistikOperasyonKoduKiyaslama);
  }, [
    genelIstatistikExcelSatirlari,
    genelIstatistikSunucuSatirlari,
    genelIstatistikTabloDuzenlemeleri,
    genelIstatistikKutuphaneSatirlari,
    metin
  ]);

  const genelIstatistikKolonBenzersizDegerHaritasi = useMemo(() => {
    const harita = {};
    GENEL_ISTATISTIK_KOLONLARI.forEach((kolon) => {
      harita[kolon] = genelIstatistikKolonBenzersizDegerleri(
        kolon,
        genelIstatistikGosterimSatirlari
      );
    });
    return harita;
  }, [genelIstatistikGosterimSatirlari]);

  const genelIstatistikTabloSatirlari = useMemo(() => {
    const kaynak = genelIstatistikGosterimSatirlari.map((satir, kaynakIdx) => ({ satir, kaynakIdx }));
    const filtreli = kaynak.filter(
      ({ satir, kaynakIdx }) =>
        genelIstatistikSatirFiltreyeUyuyor(satir, kaynakIdx, genelIstatistikKolonFiltreleri) &&
        genelIstatistikAramaFiltresineUyuyor(satir, genelIstatistikAramaFiltresi)
    );
    const siralama = genelIstatistikTabloSiralama;
    if (!siralama?.kolon) {
      return filtreli
        .slice()
        .sort((a, b) => genelIstatistikOperasyonKoduKiyaslama(a.satir, b.satir));
    }
    const yon = siralama.yon === "desc" ? -1 : 1;
    return filtreli.slice().sort((a, b) => {
      const kiyas = genelIstatistikSiralamaKiyaslama(
        siralama.kolon,
        a.satir,
        b.satir,
        a.kaynakIdx,
        b.kaynakIdx
      );
      if (kiyas !== 0) return kiyas * yon;
      return genelIstatistikOperasyonKoduKiyaslama(a.satir, b.satir);
    });
  }, [
    genelIstatistikGosterimSatirlari,
    genelIstatistikKolonFiltreleri,
    genelIstatistikTabloSiralama,
    genelIstatistikAramaFiltresi
  ]);

  const genelIstatistikAktifFiltreSayisi = useMemo(
    () =>
      GENEL_ISTATISTIK_KOLONLARI.filter((kolon) =>
        genelIstatistikKolonFiltreAktifMi(
          kolon,
          genelIstatistikKolonFiltreleri,
          genelIstatistikKolonBenzersizDegerHaritasi[kolon] || []
        )
      ).length,
    [genelIstatistikKolonFiltreleri, genelIstatistikKolonBenzersizDegerHaritasi]
  );

  const genelIstatistikOzetSayilari = useMemo(
    () => genelIstatistikOzetSayilariHesapla(genelIstatistikTabloSatirlari),
    [genelIstatistikTabloSatirlari]
  );

  const genelIstatistikFiltreMenuKapat = () => {
    setGenelIstatistikAcikFiltreKolon(null);
    setGenelIstatistikFiltreMenuTaslak(null);
    setGenelIstatistikFiltreMenuKonum(null);
  };

  useEffect(() => {
    if (!genelIstatistikAcikFiltreKolon) return undefined;
    const kapat = (olay) => {
      if (olay.target.closest?.("[data-genel-istatistik-filtre-menu='1']")) return;
      if (olay.target.closest?.("[data-genel-istatistik-filtre-baslik]")) return;
      genelIstatistikFiltreMenuKapat();
    };
    const konumGuncelle = () => {
      const baslik = document.querySelector(
        `[data-genel-istatistik-filtre-baslik="${genelIstatistikAcikFiltreKolon}"]`
      );
      if (!baslik) return;
      const rect = baslik.getBoundingClientRect();
      setGenelIstatistikFiltreMenuKonum({
        top: rect.bottom + 4,
        left: rect.left,
        minWidth: Math.max(rect.width, 280)
      });
    };
    document.addEventListener("mousedown", kapat);
    window.addEventListener("resize", konumGuncelle);
    window.addEventListener("scroll", konumGuncelle, true);
    konumGuncelle();
    return () => {
      document.removeEventListener("mousedown", kapat);
      window.removeEventListener("resize", konumGuncelle);
      window.removeEventListener("scroll", konumGuncelle, true);
    };
  }, [genelIstatistikAcikFiltreKolon]);

  const genelIstatistikFiltreMenuAc = (kolon, olay) => {
    if (genelIstatistikAcikFiltreKolon === kolon) {
      genelIstatistikFiltreMenuKapat();
      return;
    }
    const benzersiz = genelIstatistikKolonBenzersizDegerHaritasi[kolon] || [];
    const uygulanan = genelIstatistikKolonFiltreleri[kolon];
    const rect = olay.currentTarget.getBoundingClientRect();
    setGenelIstatistikFiltreMenuKonum({
      top: rect.bottom + 4,
      left: rect.left,
      minWidth: Math.max(rect.width, 280)
    });
    setGenelIstatistikFiltreMenuTaslak({
      arama: "",
      secili: uygulanan ? [...uygulanan] : [...benzersiz]
    });
    setGenelIstatistikAcikFiltreKolon(kolon);
  };

  const genelIstatistikKolonBaslikSirala = (kolon) => {
    genelIstatistikFiltreMenuKapat();
    setGenelIstatistikTabloSiralama((onceki) => {
      if (onceki?.kolon !== kolon) return { kolon, yon: "asc" };
      return { kolon, yon: onceki.yon === "asc" ? "desc" : "asc" };
    });
  };

  const genelIstatistikKolonSiralaVeMenuKapat = (kolon, yon) => {
    setGenelIstatistikTabloSiralama({ kolon, yon });
    genelIstatistikFiltreMenuKapat();
  };

  const genelIstatistikFiltreMenuAramaDegistir = (deger) => {
    setGenelIstatistikFiltreMenuTaslak((onceki) =>
      onceki ? { ...onceki, arama: String(deger ?? "") } : onceki
    );
  };

  const genelIstatistikFiltreMenuSecimDegistir = (deger, secili) => {
    setGenelIstatistikFiltreMenuTaslak((onceki) => {
      if (!onceki) return onceki;
      const sonraki = new Set(onceki.secili);
      if (secili) sonraki.add(deger);
      else sonraki.delete(deger);
      return { ...onceki, secili: [...sonraki] };
    });
  };

  const genelIstatistikFiltreMenuTumunuSec = (secili) => {
    if (!genelIstatistikAcikFiltreKolon) return;
    const benzersiz = genelIstatistikKolonBenzersizDegerHaritasi[genelIstatistikAcikFiltreKolon] || [];
    const arama = genelIstatistikFiltreMetniNormalize(genelIstatistikFiltreMenuTaslak?.arama);
    const gorunen = arama
      ? benzersiz.filter((deger) => genelIstatistikFiltreMetniNormalize(deger).includes(arama))
      : benzersiz;
    setGenelIstatistikFiltreMenuTaslak((onceki) => {
      if (!onceki) return onceki;
      const sonraki = new Set(onceki.secili);
      gorunen.forEach((deger) => {
        if (secili) sonraki.add(deger);
        else sonraki.delete(deger);
      });
      return { ...onceki, secili: [...sonraki] };
    });
  };

  const genelIstatistikFiltreMenuUygula = () => {
    if (!genelIstatistikAcikFiltreKolon || !genelIstatistikFiltreMenuTaslak) return;
    const kolon = genelIstatistikAcikFiltreKolon;
    const benzersiz = genelIstatistikKolonBenzersizDegerHaritasi[kolon] || [];
    const secili = [...new Set(genelIstatistikFiltreMenuTaslak.secili)];
    setGenelIstatistikKolonFiltreleri((onceki) => {
      const sonraki = { ...onceki };
      if (!secili.length || secili.length >= benzersiz.length) delete sonraki[kolon];
      else sonraki[kolon] = secili;
      return sonraki;
    });
    genelIstatistikFiltreMenuKapat();
  };

  const genelIstatistikFiltreMenuTemizle = () => {
    if (!genelIstatistikAcikFiltreKolon) return;
    const kolon = genelIstatistikAcikFiltreKolon;
    const benzersiz = genelIstatistikKolonBenzersizDegerHaritasi[kolon] || [];
    setGenelIstatistikKolonFiltreleri((onceki) => {
      const sonraki = { ...onceki };
      delete sonraki[kolon];
      return sonraki;
    });
    setGenelIstatistikFiltreMenuTaslak({ arama: "", secili: [...benzersiz] });
  };

  const genelIstatistikTabloSiralamaVeFiltreyiSifirla = () => {
    setGenelIstatistikTabloSiralama({ kolon: "OPERASYON TARİHİ", yon: "desc" });
    setGenelIstatistikKolonFiltreleri({});
    setGenelIstatistikAramaFiltresi(genelIstatistikAramaFiltresiBos());
    genelIstatistikFiltreMenuKapat();
  };

  const genelIstatistikTabloSatirDuzenlemeyiAc = (satir) => {
    const kaynakAnahtar = genelIstatistikSatirBirlestirmeAnahtari(satir);
    if (!kaynakAnahtar) {
      alert("Bu satır düzenlenemiyor; Soruşturma No veya Operasyon Adı-Kodu eksik.");
      return;
    }
    setGenelIstatistikTabloSatirDuzenleme({
      kaynakAnahtar,
      yeniKayit: false,
      taslakSatir: genelIstatistikTabloDuzenlemeTaslakHazirla(satir)
    });
  };

  const genelIstatistikYeniTekilKayitAc = () => {
    setGenelIstatistikTabloSatirDuzenleme({
      kaynakAnahtar: null,
      yeniKayit: true,
      taslakSatir: genelIstatistikTabloDuzenlemeTaslakHazirla(bosGenelIstatistikSatir())
    });
  };

  const genelIstatistikTabloSatirDuzenlemeyiKapat = () => {
    setGenelIstatistikTabloSatirDuzenleme(null);
  };

  const genelIstatistikTabloTaslakAlaniGuncelle = (anahtar, deger) => {
    setGenelIstatistikTabloSatirDuzenleme((onceki) => {
      if (!onceki) return onceki;
      const taslakSatir = { ...onceki.taslakSatir, [anahtar]: deger };
      if (anahtar === "operasyonAdiKodu") {
        taslakSatir.operasyonAdiKodu = operasyonAdiKoduFormatla(deger);
      }
      return { ...onceki, taslakSatir };
    });
  };

  const genelIstatistikTabloSatirDuzenlemeyiKaydet = () => {
    if (!genelIstatistikTabloSatirDuzenleme) return;
    const yeniKayit = !!genelIstatistikTabloSatirDuzenleme.yeniKayit;
    const taslak = genelIstatistikTabloDuzenlemeTaslakHazirla(genelIstatistikTabloSatirDuzenleme.taslakSatir);

    if (yeniKayit) {
      const sn = genelIstatistikSorusturmaNoGosterim(taslak.sorusturmaNo);
      if (!sn) {
        alert("Yeni kayıt için Soruşturma No zorunludur.");
        return;
      }
      const tablodaVar = genelIstatistikGosterimSatirlari.some((satir) =>
        genelIstatistikSatirlarAyniSorusturmaNoMu(satir, sn)
      );
      if (tablodaVar) {
        alert(
          `${sn} soruşturma numarası tabloda zaten var. Mevcut verinin üzerine yazılmaz; farklı bir numara girin veya ilgili satırı düzenleyin.`
        );
        return;
      }
      if (
        !window.confirm(
          `${sn} soruşturma numaralı yeni kayıt tabloya eklenecek. Devam edilsin mi?`
        )
      ) {
        return;
      }
      const yeniSatir = genelIstatistikSatirArsiveIsaretle({
        ...taslak,
        duzenlemeTarihcesi: `Manuel Ekleme - ${new Date().toLocaleString("tr-TR")}`,
        id: `arsiv-manuel-${Date.now()}-${Math.random().toString(16).slice(2, 8)}`,
        sorusturmaNo: sn
      });
      const guncel = genelIstatistikSatirlariBirlestir(genelIstatistikSunucuSatirlari, [yeniSatir]);
      genelIstatistikSunucuyaYaz(guncel);
      setGenelIstatistikTabloSatirDuzenleme(null);
      return;
    }

    if (
      !window.confirm(
        "Değişiklikleri kaydetmek istediğinize emin misiniz? Kayıt tabloda üzerine yazılacaktır."
      )
    ) {
      return;
    }
    if (!metin(taslak.sorusturmaNo) && !metin(taslak.operasyonAdiKodu)) {
      alert("Kaydetmek için en az Soruşturma No veya Operasyon Adı-Kodu girin.");
      return;
    }
    const kaynakAnahtar =
      genelIstatistikTabloSatirDuzenleme.kaynakAnahtar || genelIstatistikSatirBirlestirmeAnahtari(taslak);
    if (!kaynakAnahtar) {
      alert("Satır anahtarı oluşturulamadı; kayıt kaydedilemedi.");
      return;
    }
    const kaliciTaslak = genelIstatistikSatirArsiveIsaretle({
      ...taslak,
      duzenlemeTarihcesi: `Manuel Düzenleme - ${new Date().toLocaleString("tr-TR")}`
    });
    const guncel = genelIstatistikSatirlariBirlestir(genelIstatistikSunucuSatirlari, [kaliciTaslak]);
      genelIstatistikSunucuyaYaz(guncel);
    setGenelIstatistikTabloDuzenlemeleri((onceki) => {
      const guncellenenler = { ...onceki.guncellenenler, [kaynakAnahtar]: kaliciTaslak };
      const silinenAnahtarlar = onceki.silinenAnahtarlar.filter((anahtar) => anahtar !== kaynakAnahtar);
      const yeni = { silinenAnahtarlar, guncellenenler };
      try { genelIstatistikTabloDuzenlemeleriYaz(yeni); } catch {}
      return yeni;
    });
    setGenelIstatistikTabloSatirDuzenleme(null);
  };

  const genelIstatistikKorumaliAnahtarlar = useMemo(() => {
    // Artık yalnızca kütüphane kaydıyla bağlantılı satırlar "korumalı" sayılır.
    // arsivKalici / arsivKoku flag'ine göre koruma kaldırıldı —
    // tüm kayıtlar admin tarafından eşit şekilde düzenlenebilir/silinebilir.
    const set = new Set();
    const kutuphaneKorumaliEkle = (liste) => {
      (liste || []).forEach((k) => {
        if (k.genelIstatistikteDahil === false) return;
        const sn = metin(k.dosyaNo || "");
        if (sn) {
          set.add(`sn:${genelIstatistikSorusturmaNoBirlestirmeAnahtari(sn)}`);
        }
        const kod = operasyonAdiKoduFormatla(k.ssmOperasyonNo || k.operasyonAdiKodu || "");
        if (kod) set.add(`kod:${kod}`);
      });
    };
    kutuphaneKorumaliEkle(operasyonKutuphane);
    kutuphaneKorumaliEkle(mahkemeKutuphane);
    return set;
  }, [operasyonKutuphane, mahkemeKutuphane, metin]);

  const genelIstatistikSatirSilinemezMi = useCallback(
    (satir) => {
      const anahtar = genelIstatistikSatirBirlestirmeAnahtari(satir);
      return Boolean(anahtar && genelIstatistikKorumaliAnahtarlar.has(anahtar));
    },
    [genelIstatistikKorumaliAnahtarlar]
  );



  const genelIstatistikTabloSatirSil = (satir) => {
    const kaynakAnahtar = genelIstatistikSatirBirlestirmeAnahtari(satir);
    if (!kaynakAnahtar) {
      alert("Bu satır silinemiyor; Soruşturma No veya Operasyon Adı-Kodu eksik.");
      return;
    }
    // Tüm kullanıcılar korumalı satırları bileilebilir; admin zorunluluğu kalktı
    if (genelIstatistikSatirSilinemezMi(satir)) {
      alert(
        "Bu satır kalıcı arşiv kaydıdır veya istatistiğe dahil operasyon kaydıyla bağlıdır; silinemez."
      );
      return;
    }
    const korumaliUyari = genelIstatistikSatirSilinemezMi(satir)
      ? "\n⚠️ DİKKAT: Bu arşiv/operasyon kaydıyla bağlı korumalı bir satırdır."
      : "";
    if (
      !window.confirm(
        `Bu satırı silmek istediğinize emin misiniz? Satır tablodan kaldırılır; bu işlem geri alınamaz.${korumaliUyari}`
      )
    ) {
      return;
    }
    const guncel = genelIstatistikSunucuSatirlari.filter((s) => genelIstatistikSatirBirlestirmeAnahtari(s) !== kaynakAnahtar);
    genelIstatistikSunucuyaYaz(guncel);
    setGenelIstatistikTabloDuzenlemeleri((onceki) => {
      const silinenAnahtarlar = [...new Set([...onceki.silinenAnahtarlar, kaynakAnahtar])];
      const { [kaynakAnahtar]: _, ...guncellenenler } = onceki.guncellenenler;
      const yeni = { silinenAnahtarlar, guncellenenler };
      try { genelIstatistikTabloDuzenlemeleriYaz(yeni); } catch {}
      return yeni;
    });
  };

  const genelIstatistikAramaAlaniniGuncelle = (alan, deger) => {
    setGenelIstatistikAramaFiltresi((onceki) => ({ ...onceki, [alan]: deger }));
  };

  const genelIstatistikAramaFiltresiniTemizle = () => {
    setGenelIstatistikAramaFiltresi(genelIstatistikAramaFiltresiBos());
  };

  const genelIstatistikAramaYilSecenekleri = useMemo(() => {
    const yillar = new Set();
    genelIstatistikGosterimSatirlari.forEach((satir) => {
      const yil = genelIstatistikOperasyonYiliAl(satir);
      if (yil) yillar.add(yil);
    });
    return [...yillar].sort((a, b) => b - a);
  }, [genelIstatistikGosterimSatirlari]);

  useEffect(() => {
    if (!genelIstatistikGosterimSatirlari || genelIstatistikGosterimSatirlari.length === 0) return;
    const timer = setTimeout(() => {
      void genelIstatistikTabloExcelYedekle(genelIstatistikGosterimSatirlari);
    }, 900000); // 15 dakika (önceden 1 saatti)
    return () => clearTimeout(timer);
  }, [genelIstatistikGosterimSatirlari]);

  const genelIstatistikAramaBuroSecenekleri = useMemo(
    () => genelIstatistikAlanBenzersizParcalari(genelIstatistikGosterimSatirlari, "istatistigeDahilEdilenBurosu"),
    [genelIstatistikGosterimSatirlari]
  );

  const genelIstatistikAramaFiltresiAktif = useMemo(
    () => genelIstatistikAramaFiltresiAktifMi(genelIstatistikAramaFiltresi),
    [genelIstatistikAramaFiltresi]
  );

  const genelIstatistikAcikFiltreMenuGorunenDegerler = useMemo(() => {
    if (!genelIstatistikAcikFiltreKolon) return [];
    const benzersiz = genelIstatistikKolonBenzersizDegerHaritasi[genelIstatistikAcikFiltreKolon] || [];
    const arama = genelIstatistikFiltreMetniNormalize(genelIstatistikFiltreMenuTaslak?.arama);
    if (!arama) return benzersiz;
    return benzersiz.filter((deger) => genelIstatistikFiltreMetniNormalize(deger).includes(arama));
  }, [
    genelIstatistikAcikFiltreKolon,
    genelIstatistikFiltreMenuTaslak?.arama,
    genelIstatistikKolonBenzersizDegerHaritasi
  ]);

  const genelIstatistikAcikFiltreSecimSet = useMemo(
    () => new Set(genelIstatistikFiltreMenuTaslak?.secili || []),
    [genelIstatistikFiltreMenuTaslak?.secili]
  );

  const genelIstatistikAcikFiltreTumunuSecili = useMemo(
    () =>
      genelIstatistikAcikFiltreMenuGorunenDegerler.length > 0 &&
      genelIstatistikAcikFiltreMenuGorunenDegerler.every((deger) =>
        genelIstatistikAcikFiltreSecimSet.has(deger)
      ),
    [genelIstatistikAcikFiltreMenuGorunenDegerler, genelIstatistikAcikFiltreSecimSet]
  );

  const genelIstatistikAcikFiltreHicbiriSecili = useMemo(
    () =>
      genelIstatistikAcikFiltreMenuGorunenDegerler.length > 0 &&
      genelIstatistikAcikFiltreMenuGorunenDegerler.every(
        (deger) => !genelIstatistikAcikFiltreSecimSet.has(deger)
      ),
    [genelIstatistikAcikFiltreMenuGorunenDegerler, genelIstatistikAcikFiltreSecimSet]
  );

  const sFormuTcknDigerDosyalarIndeksi = useMemo(
    () => sFormuTcknDigerDosyaIndeksiOlustur(sFormuKutuphane, aktifSFormu.id),
    [sFormuKutuphane, aktifSFormu.id]
  );

  const genelIstatistikTabloExcelIndirTikla = () => {
    void genelIstatistikTabloExcelIndir(genelIstatistikGosterimSatirlari);
  };

  const genelIstatistikExcelSablonIndir = () => {
    const satirlar = genelIstatistikTabloSatirlari.map(({ satir }, idx) => ({
      "SIRA NO": genelIstatistikSiraNoGoster(satir, idx),
      "OPERASYON ADI-KODU": operasyonAdiKoduFormatla(satir.operasyonAdiKodu || ""),
      "OPERASYON TARİHİ": satir.operasyonTarihi || "",
      "OPERASYON ŞEKLİ": satir.operasyonSekli || "",
      "SUÇ MADDESİ": satir.sucMaddesi || "",
      "SUÇ ŞUBE BÜROSU": satir.sucSubeBurosu || "",
      "İSTATİSTİĞE DAHİL EDİLEN BÜROSU": satir.istatistigeDahilEdilenBurosu || "",
      "SORUŞTURMA NO": satir.sorusturmaNo || "",
      "SUÇ NO": satir.sucNo || "",
      "ŞÜPHELİ SAYISI": satir.supheliSayisi ?? "",
      YAKALANAN: satir.yakalanan || "",
      TUTUKLU: satir.tutuklu || "",
      "ADLİ KONTROL EV HAPSİ": satir.adliKontrolEvHapsi || "",
      "ADLİ KONTROL YURTDIŞI İMZA": satir.adliKontrolYurtdisiImza || "",
      SERBEST: satir.serbest || "",
      "KONUSU (RUMUZ)": satir.konusu || "",
      "ÖRGÜTLÜ DURUMU": satir.orgutluDurumu || "",
      "TCK 135 UYGULANAN ŞAHIS SAYISI": satir.tck135UygulananSahisSayisi ?? ""
    }));
    const ws = XLSX.utils.json_to_sheet(satirlar, { header: genelIstatistikExcelBaslikleri() });
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Genel Istatistik");
    XLSX.writeFile(wb, "genel_istatistik_sablon.xlsx");
  };
  const genelIstatistikOnbellegiTemizle = () => {
    if (window.confirm("Bu işlem tarayıcınızdaki mevcut tablo verilerini silecek ve sunucudan en güncel halini yeniden çekecektir. Devam etmek istiyor musunuz? (Sadece bu bilgisayarı etkiler, sunucudaki veriler silinmez)")) {
      syncDurdur();
      try {
        localStorage.removeItem(GENEL_ISTATISTIK_KAYITLI_AKTARIM_STORAGE_KEY);
        localStorage.removeItem(GENEL_ISTATISTIK_EXCEL_STORAGE_KEY);
        localStorage.removeItem(GENEL_ISTATISTIK_TABLO_DUZENLEME_STORAGE_KEY);
        localStorage.removeItem(GENEL_ISTATISTIK_TOHUM_DUZELTME_KEY);
        localStorage.removeItem(GENEL_ISTATISTIK_ADLI_KONTROL_AYRIM_KEY);
        localStorage.removeItem(GENEL_ISTATISTIK_EXCEL_MUKERRER_TEMIZLIK_KEY);
      } catch (e) {
        console.error(e);
      }
      window.location.reload();
    }
  };

  const genelIstatistikExceliDigerVerilereKaydet = () => {
    if (!genelIstatistikExcelSatirlari.length) {
      alert("Kaydedilecek Excel satırı yok. Önce EXCEL YÜKLE ile dosya seçin.");
      return;
    }
    const islenecek = genelIstatistikExcelSatirlari.length;

    // Yüklenen Excel satırlarının eşleştiği ID'leri bulalım
    const guncellenenIdler = new Set();
    const prevKayitlar = genelIstatistikSunucuSatirlari;
    genelIstatistikExcelSatirlari.forEach(satir => {
       const key = genelIstatistikSatirBirlestirmeAnahtari(satir);
       if (!key) return;
       // Var olan kayıtlardan eşleşeni bul (ID'sini almak için)
       const mevcut = prevKayitlar.find(k => genelIstatistikSatirBirlestirmeAnahtari(k) === key);
       if (mevcut && mevcut.id) {
          guncellenenIdler.add(mevcut.id);
       }
    });

    // Birleştirilmiş sonucu ÖNCE hesapla
    const birlesikSatirlar = genelIstatistikSatirlariBirlestir(
      genelIstatistikSunucuSatirlari,
      genelIstatistikExcelSatirlari
    );

    if (birlesikSatirlar.length > 0) {
      genelIstatistikSunucuyaYaz(birlesikSatirlar);
      setGenelIstatistikExcelSatirlari([]);
    }

    // Excel'den gelen güncel verilerin, eski manuel tablo düzenlemeleri (guncellenenler)
    // tarafından maskelenmesini önlemek için, güncellenen satırların manuel düzenlemelerini temizliyoruz.
    setGenelIstatistikTabloDuzenlemeleri((prev) => {
      const guncellenenler = { ...prev.guncellenenler };
      const silinenAnahtarlar = [...(prev.silinenAnahtarlar || [])];
      let degisti = false;

      const maskeTemizle = (key) => {
        if (!key) return;
        if (guncellenenler[key]) {
          delete guncellenenler[key];
          degisti = true;
        }
        const sIdx = silinenAnahtarlar.indexOf(key);
        if (sIdx !== -1) {
          silinenAnahtarlar.splice(sIdx, 1);
          degisti = true;
        }
      };

      genelIstatistikExcelSatirlari.forEach((satir) => {
        maskeTemizle(genelIstatistikSatirBirlestirmeAnahtari(satir));
        maskeTemizle(satir.id);
      });

      guncellenenIdler.forEach(id => maskeTemizle(id));

      if (!degisti) return prev;
      const yeni = { silinenAnahtarlar, guncellenenler };
      try { genelIstatistikTabloDuzenlemeleriYaz(yeni); } catch {}
      return yeni;
    });

    alert(
      `${islenecek} Excel satırı kayıtlı istatistik verisine eklendi veya güncellendi; operasyon ve PDF kayıtlarıyla tabloda birleştirilir.`
    );
    genelIstatistikExcelVerisiniTemizle();
  };

  const genelIstatistikExcelVerisiniTemizle = () => {
    setGenelIstatistikExcelSatirlari([]);
    try {
      localStorage.removeItem(GENEL_ISTATISTIK_EXCEL_STORAGE_KEY);
    } catch {
      /* localStorage erişimi reddedildi - sessiz geç */
    }
  };

  const genelIstatistikSatirlariUzerineYaz = (mevcutSatirlar, yeniSatirlar) => {
    const birlesik = new Map();
    (mevcutSatirlar || []).forEach(satir => {
      const key = genelIstatistikSatirBirlestirmeAnahtari(satir);
      if (key) birlesik.set(key, { ...satir });
    });
    (yeniSatirlar || []).forEach(satir => {
      const key = genelIstatistikSatirBirlestirmeAnahtari(satir);
      if (!key) return;
      const mevcut = birlesik.get(key);
      if (mevcut) {
        birlesik.set(key, {
          ...satir,
          id: mevcut.id,
          arsivKoku: mevcut.arsivKoku,
          arsivKalici: satir.arsivKalici !== undefined ? satir.arsivKalici : mevcut.arsivKalici
        });
      } else {
        birlesik.set(key, { ...satir, arsivKalici: satir.arsivKalici !== undefined ? satir.arsivKalici : true });
      }
    });
    return [...birlesik.values()];
  };

  const handleGenelIstatistikExcelYukle = async (event) => {
    const file = event.target.files?.[0];
    if (!file) return;
    try {
      const buffer = await file.arrayBuffer();
      const { jsonRows } = parseExcelArrayBuffer(buffer);
      const yeniSatirlar = jsonRows
        .filter((row) => !genelIstatistikExcelSatirBaslikGibiMi(row))
        .map((row, idx) => genelIstatistikExcelSatirdanUret(row, idx))
        .filter(Boolean);
      if (!yeniSatirlar.length) {
        alert("Excel dosyasında Genel İstatistik tablosuna aktarılabilecek satır bulunamadı.");
        return;
      }
      const tabloyaGirebilen = yeniSatirlar.filter((satir) =>
        Boolean(genelIstatistikSatirBirlestirmeAnahtari(satir))
      );
      if (!tabloyaGirebilen.length) {
        alert(
          "Excel satırları okundu ancak tabloya eklemek için soruşturma no, operasyon adı-kodu veya tanımlayıcı satır bilgisi bulunamadı."
        );
        return;
      }
      setGenelIstatistikExcelSatirlari(tabloyaGirebilen);
      const atlanan = yeniSatirlar.length - tabloyaGirebilen.length;
      alert(
        atlanan > 0
          ? `${tabloyaGirebilen.length} satır tabloya eklendi veya güncellendi; ${atlanan} satır tanımlayıcı olmadığı için atlandı.`
          : `${tabloyaGirebilen.length} satır Excel'den okundu; tabloya eklendi veya güncellendi.`
      );
    } catch (err) {
      alert(`Excel yüklenemedi: ${err?.message || err}`);
    } finally {
      if (event.target) event.target.value = "";
    }
  };

  const formatTarih = (deger) => formatTarihVeSaat(deger);

  const tarihParcalaGunAyYil = (formatliTr) => {
    const s = String(formatliTr ?? "").trim();
    const nokta = s.match(/^(\d{1,2})\.(\d{1,2})\.(\d{4})$/);
    if (nokta) {
      return {
        gun: nokta[1].padStart(2, "0"),
        ay: nokta[2].padStart(2, "0"),
        yil: nokta[3]
      };
    }
    const slash = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
    if (slash) {
      return {
        gun: slash[1].padStart(2, "0"),
        ay: slash[2].padStart(2, "0"),
        yil: slash[3]
      };
    }
    return { gun: "", ay: "", yil: "" };
  };

  const saatParcala = (ham) => {
    const s = String(ham ?? "").trim();
    const m = s.match(/(\d{1,2})\s*[.:]\s*(\d{2})/);
    if (m) return { saat: m[1].padStart(2, "0"), dakika: m[2] };
    return { saat: "", dakika: "" };
  };

  /** Örn. "TURHAL-2025/1462" — yer + dosya no (ilk "-" ayıracı) */
  const savcilikDosyaTekKolonParcala = (ham) => {
    const s = String(ham ?? "").trim();
    if (!s) return { yer: "", dosya: "" };
    const idx = s.indexOf("-");
    if (idx === -1) return { yer: "", dosya: s };
    return {
      yer: s.slice(0, idx).trim(),
      dosya: s.slice(idx + 1).trim()
    };
  };

  const normalizeKey = (deger) =>
    String(deger ?? "")
      .toLocaleLowerCase("tr-TR")
      .normalize("NFD")
      .replace(/[\u0300-\u036f]/g, "")
      .replace(/ı/g, "i")
      .replace(/[^a-z0-9]/g, "");

  const rowKeyMap = (kayit) => {
    const map = {};
    Object.keys(kayit || {}).forEach((key) => {
      map[normalizeKey(key)] = key;
    });
    return map;
  };

  const otomatikEslestirmeOlustur = (kolonlar) => {
    const map = {};
    const normalizeToHeader = {};
    const normalizedHeaders = [];

    kolonlar.forEach((kolon) => {
      const normalized = normalizeKey(kolon);
      normalizeToHeader[normalized] = kolon;
      normalizedHeaders.push([normalized, kolon]);
    });

    Object.keys(ALAN_ESLESMELERI).forEach((alanKodu) => {
      const adaylar = ALAN_ESLESMELERI[alanKodu] || [alanKodu];
      let bulunan = adaylar.map((a) => normalizeToHeader[normalizeKey(a)]).find(Boolean);
      if (!bulunan) {
        for (const aday of adaylar) {
          const nAday = normalizeKey(aday);
          const esnek = normalizedHeaders.find(
            ([nKolon]) =>
              nKolon.includes(nAday) || (nKolon.length >= 4 && nAday.includes(nKolon))
          );
          if (esnek) {
            bulunan = esnek[1];
            break;
          }
        }
      }
      if (bulunan) map[alanKodu] = bulunan;
    });

    return map;
  };

  const kayitliEslestirmeOku = () => {
    try {
      const ham = localStorage.getItem(ESLESTIRME_STORAGE_KEY);
      const parsed = ham ? JSON.parse(ham) : {};
      return parsed && typeof parsed === "object" ? parsed : {};
    } catch {
      return {};
    }
  };

  const eslestirmeKaydet = (eslestirme) => {
    try {
      localStorage.setItem(ESLESTIRME_STORAGE_KEY, JSON.stringify(eslestirme));
    } catch {
      // localStorage erişimi engellenirse sessizce devam et
    }
  };

  const kayitAlani = (kayit, alanKodu) => {
    const manuelKolon = manuelEslestirme[alanKodu];
    if (manuelKolon && metin(kayit?.[manuelKolon])) {
      return metin(kayit[manuelKolon]);
    }
    const adaylar = ALAN_ESLESMELERI[alanKodu] || [alanKodu];
    const map = rowKeyMap(kayit);
    const bulunanAnahtar = adaylar
      .map((a) => map[normalizeKey(a)])
      .find((anahtar) => metin(kayit?.[anahtar]));
    return bulunanAnahtar ? metin(kayit[bulunanAnahtar]) : "";
  };

  const tarihAlani = (kayit, alanKodu) => formatTarih(kayitAlani(kayit, alanKodu));

  const birlesikDogumYeriTarihi = (kayit) => {
    const yer = kayitAlani(kayit, "dogum_yeri");
    const tarih = tarihAlani(kayit, "dogum_tarihi");
    if (yer && tarih) return `${yer} / ${tarih}`;
    return yer || tarih || "-";
  };

  /**
   * Nüfusa kayıtlı il-ilçe: yalnızca `nufus_il_ilce` (tek kolon, örn. NKO İLÇE/İL).
   * Eski Excel eşlemesinde sadece `il` dolu ve `ilce` boşsa (NKO tek kolona map), geçici olarak `il` kullanılır.
   * İki ayrı kolon (il + ilce) birlikte doldurulursa bu satır boş kalır — tek kolon eşlemesi kullanın.
   */
  const matbuuNufusIlIlceTekSutun = (kayit) => {
    const tek = metin(kayitAlani(kayit, "nufus_il_ilce"));
    if (tek) return tek;
    const il = metin(kayitAlani(kayit, "il"));
    const ilce = metin(kayitAlani(kayit, "ilce"));
    if (il && !ilce) return il;
    return "";
  };

  const birlesikNufusIlIlce = (kayit) => matbuuNufusIlIlceTekSutun(kayit) || "-";

  /** Exceldeki anlamsız / yer tutucu değerler matbuuda gösterilmez (boş kalır) */
  const matbuuYerTutucuMu = (ham) => {
    const t = metin(ham);
    if (!t) return true;
    const u = t.toLocaleUpperCase("tr-TR").replace(/\s+/g, " ").trim();
    const bosSay = new Set([
      "TESPİT YOK",
      "TESPIT YOK",
      "BELİRSİZ",
      "BELIRSIZ",
      "YOK",
      "YOK.",
      "ADRES YOK",
      "ADR YOK",
      "ADR.YOK",
      "BİLİNMİYOR",
      "BILINMIYOR",
      "BİLİNMEYEN",
      "BILINMEYEN",
      "-",
      "—",
      "…",
      "NA",
      "N/A",
      "YOK ADRES",
      "ADRES BELİRSİZ",
      "ADRES BELIRSIZ"
    ]);
    if (bosSay.has(u)) return true;
    if (/^(MAH\.?|MAHALLE\.?)$/i.test(u)) return true;
    return false;
  };

  const matbuuIkametAdresiGoster = (kayit) => {
    const ham = kayitAlani(kayit, "adres");
    return matbuuYerTutucuMu(ham) ? "" : metin(ham);
  };

  /** Plaka veya «… ve …» ile birden fazla araç mı (matbuu ARANAN ARAÇ/ARAÇLAR) */
  const matbuuAracCokluMu = (govde) => {
    const t = metin(govde);
    if (!t) return false;
    const plakalar =
      t.match(/\b\d{2}\s*[A-Za-zÇĞİÖŞÜçğıöşü]{1,3}\s*\d{2,5}\b/gi) || [];
    if (plakalar.length >= 2) return true;
    if (/\s+ve\s+/i.test(t) && (plakalar.length >= 1 || /\bmodel\b/i.test(t))) return true;
    const satirlar = t.split(/\n/).map((s) => s.trim()).filter(Boolean);
    if (satirlar.length >= 2) return true;
    if (/[;|]/.test(t) && t.split(/[;|]/).map((s) => s.trim()).filter(Boolean).length >= 2) return true;
    return false;
  };

  /** Excel araç metni + son ek: «marka/model araç» veya «marka/model araçlar» */
  const matbuuAracGosterimMetni = (ham) => {
    if (matbuuYerTutucuMu(ham)) return "";
    const govde = metin(ham);
    if (!govde) return "";
    if (/\bmarka\/model\s+araç(lar)?\b/i.test(govde)) return govde;
    const ek = matbuuAracCokluMu(govde) ? "marka/model araçlar" : "marka/model araç";
    return `${govde} ${ek}`;
  };

  /** Mahalle ve köy aynı metinse (Excel ikisine de yazılmışsa) mükerrer yazdırma — tek göster */
  const matbuuMahalleVeKoyMetni = (mahalleHam, koyHam) => {
    const m = matbuuYerTutucuMu(mahalleHam) ? "" : metin(mahalleHam);
    const ko = matbuuYerTutucuMu(koyHam) ? "" : metin(koyHam);
    if (!m && !ko) return "";
    if (m && ko && m.toLocaleUpperCase("tr-TR") === ko.toLocaleUpperCase("tr-TR")) return m;
    return [m, ko].filter(Boolean).join(" / ");
  };

  const matbuuMahalleKoyBirlesikGoster = (kayit) =>
    matbuuMahalleVeKoyMetni(kayitAlani(kayit, "mahalle"), kayitAlani(kayit, "koy"));

  const matbuuMeslekGelirIsAdresi = (kayit) =>
    [
      matbuuYerTutucuMu(kayitAlani(kayit, "meslek")) ? "" : metin(kayitAlani(kayit, "meslek")),
      matbuuYerTutucuMu(kayitAlani(kayit, "aylik_gelir")) ? "" : metin(kayitAlani(kayit, "aylik_gelir")),
      matbuuYerTutucuMu(kayitAlani(kayit, "is_adresi")) ? "" : metin(kayitAlani(kayit, "is_adresi"))
    ]
      .filter(Boolean)
      .join(" / ");

  /** Yakalama formu: tek il-ilçe kolonu + mahalle + köy */
  const nufusKayitliYerIlIlceMahalleKoy = (kayit) => {
    const ilIlce = matbuuNufusIlIlceTekSutun(kayit);
    const mahalleKoy = matbuuMahalleVeKoyMetni(kayitAlani(kayit, "mahalle"), kayitAlani(kayit, "koy"));
    return [ilIlce, mahalleKoy].filter(Boolean).join(" / ");
  };

  const seciliSucMaddesiMetni = () => {
    const secilenler = TUM_SUC_MADDELERI.filter((madde) => seciliSucMaddeleri.includes(madde.id));
    const digerleri = secilenler.filter((m) => m.id !== "tck_282");
    const ikiSekizIki = secilenler.find((m) => m.id === "tck_282");
    const sirali = [...digerleri, ...(ikiSekizIki ? [ikiSekizIki] : [])];
    const metinler = sirali.map((m) => m.metin);
    if (metinler.length === 0) return "";
    if (metinler.length === 1) return metinler[0];
    if (metinler.length === 2) return `${metinler[0]} ve ${metinler[1]}`;
    return `${metinler.slice(0, -1).join(", ")} ve ${metinler[metinler.length - 1]}`;
  };

  const sucMaddesiSecimKontrolu = () => {
    if (seciliSucMaddeleri.length > 0) return true;
    alert("Yakalama Formu Suç Maddeleri bölümünden en az bir suç maddesi seçmeniz gerekiyor.");
    return false;
  };

  const normalizeHeaders = useMemo(() => new Set(headers.map((h) => normalizeKey(h))), [headers]);
  const onizlemeGuvenliIndeks = rows.length === 0 ? 0 : Math.min(onizlemeIndeks, rows.length - 1);
  const seciliKayit = rows.length === 0 ? null : rows[onizlemeGuvenliIndeks] ?? null;
  const durumSirasi = (durumHam) => {
    const d = String(durumHam ?? "")
      .toLocaleUpperCase("tr-TR")
      .replace(/İ/g, "I");
    const dNorm = d
      .replace(/Ş/g, "S")
      .replace(/Ç/g, "C")
      .replace(/Ğ/g, "G")
      .replace(/Ö/g, "O")
      .replace(/Ü/g, "U")
      .replace(/ı/g, "I")
      .replace(/\s+/g, " ")
      .trim();
    if (mahkemeDurumuSayfasi) {
      if (dNorm === "TUTUKLAMA") return 0;
      if (dNorm === "ADLI KONTROL EV HAPSI") return 1;
      if (dNorm === "ADLI KONTROL YURTDISI IMZA") return 2;
      if (dNorm === "SERBEST") return 3;
      if (!dNorm) return 4;
      if (dNorm === "ISLEM YAPILMADI") return 5;
      return 99;
    }
    if (dNorm === "SAHIS ELDE") return 0;
    if (dNorm === "FIRAR") return 1;
    if (dNorm === "ASKER" || dNorm === "ASKERDE") return 2;
    if (dNorm === "YURTDISI") return 3;
    return 4;
  };
  const satirFiltreyeUyuyor = (satir, filtre) => {
    if (!filtre) return false;
    if (filtre.tip === "durum") {
      const d = String(satir.yakalamaDurumu ?? "").toLocaleUpperCase("tr-TR").trim();
      if (filtre.kod === "toplam") return true;
      if (mahkemeDurumuSayfasi) {
        if (typeof filtre.kod === "string" && filtre.kod.startsWith("islem-ozel:")) {
          if (d !== "İŞLEM YAPILMADI") return false;
          const satirOzel = String(satir.ilce ?? "").toLocaleUpperCase("tr-TR").trim();
          return satirOzel === filtre.kod.slice("islem-ozel:".length);
        }
        return d === String(filtre.kod).toLocaleUpperCase("tr-TR").trim();
      }
      if (filtre.kod === "sahisElde") return d === "ŞAHIS ELDE";
      if (filtre.kod === "firar") return d === "FİRAR";
      if (filtre.kod === "asker") return d === "ASKER" || d === "ASKERDE";
      if (filtre.kod === "yurtdisi") return d === "YURTDIŞI";
      if (filtre.kod === "cezaevinde") return d === "CEZAEVİNDE";
      return false;
    }
    if (filtre.tip === "materyal") {
      if (filtre.kod === "telefon") return toInt(satir.telefon) > 0;
      if (filtre.kod === "simKart") return toInt(satir.simKart) > 0;
      if (filtre.kod === "laptop") return toInt(satir.laptop) > 0;
      if (filtre.kod === "tablet") return toInt(satir.tablet) > 0;
      if (filtre.kod === "hardDisk") return toInt(satir.hardDisk) > 0;
      if (filtre.kod === "flashBellek") return toInt(satir.flashBellek) > 0;
      if (filtre.kod === "hafizaKarti") return toInt(satir.hafizaKarti) > 0;
      if (filtre.kod === "paraTl") return toInt(satir.paraMiktariTl) > 0;
      if (filtre.kod === "tufek") return toInt(satir.tufek) > 0;
      if (filtre.kod === "tabanca") return toInt(satir.tabanca) > 0;
      if (filtre.kod === "fisek") return toInt(satir.fisek) > 0;
      if (filtre.kod === "diger") return metindekiSayilariTopla(satir.diger) > 0;
      if (typeof filtre.kod === "string" && filtre.kod.startsWith("ek:")) {
        const ekId = filtre.kod.slice(3);
        const v = satir[`ek_${ekId}`];
        return toInt(v) > 0 || metindekiSayilariTopla(v) > 0;
      }
      return false;
    }
    return false;
  };
  const istatistikKartSinifi = (temelSinif, tip, kod) => {
    const toplamModu = aktifIstatistikFiltresi?.tip === "durum" && aktifIstatistikFiltresi?.kod === "toplam";
    const aktif = aktifIstatistikFiltresi?.tip === tip && aktifIstatistikFiltresi?.kod === kod;
    const sonuk = !!aktifIstatistikFiltresi && !toplamModu && !aktif;
    return `${temelSinif}${aktif ? " is-aktif" : ""}${sonuk ? " is-sonuk" : ""}`;
  };
  const istatistikKartTikla = (tip, kod) => {
    if (tip === "durum" && kod === "toplam") {
      setAktifIstatistikFiltresi(null);
      return;
    }
    setAktifIstatistikFiltresi((prev) =>
      prev?.tip === tip && prev?.kod === kod ? null : { tip, kod }
    );
  };

  const cokluDosyaMevcutOturumuKaydet = useCallback(() => {
    if (!takipCokluSecim || takipCokluSecim === COKLU_DOSYA_TUMU) return;
    setTakipCokluOturumlar((prev) =>
      prev.map((o) =>
        o.id === takipCokluSecim
          ? cokluDosyaOturumMetaGuncelle(o, {
              satirlar: aktifSatirlar,
              dosyaNo: metin(aktifDosyaNo),
              sucNo: metin(aktifSucNo),
              operasyonTarihi: metin(aktifOperasyonTarihi),
              ssmNo: ssmNoFormatla(aktifSsmNo),
              excelFileName: aktifExcelDosyaAdi
            })
          : o
      )
    );
  }, [
    takipCokluSecim,
    aktifSatirlar,
    aktifDosyaNo,
    aktifSucNo,
    aktifOperasyonTarihi,
    aktifSsmNo,
    aktifExcelDosyaAdi,
    setTakipCokluOturumlar
  ]);

  const cokluDosyaOturumYukle = useCallback(
    (oturum) => {
      if (!oturum) return;
      const satirlar = cokluDosyaOturumSatirlariniHazirla(oturum.satirlar || [], oturum.id);
      setAktifSatirlar(satirlar);
      const idlerDegisti = (oturum.satirlar || []).some((s, i) => s.id !== satirlar[i]?.id);
      if (idlerDegisti) {
        setTakipCokluOturumlar((prev) =>
          prev.map((o) => (o.id === oturum.id ? { ...o, satirlar } : o))
        );
      }
      setAktifDosyaNo(oturum.dosyaNo || "");
      setAktifSucNo(oturum.sucNo || "");
      setAktifOperasyonTarihi(oturum.operasyonTarihi || "");
      setAktifSsmNo(operasyonAdiKoduYazimGovdesi(oturum.ssmNo || ""));
      setAktifExcelDosyaAdi(oturum.excelFileName || "");
    },
    [
      setAktifSatirlar,
      setAktifDosyaNo,
      setAktifSucNo,
      setAktifOperasyonTarihi,
      setAktifSsmNo,
      setAktifExcelDosyaAdi,
      setTakipCokluOturumlar
    ]
  );

  useEffect(() => {
    if (takipCokluOturumlar.length < 2) return;
    const gorulen = new Set();
    let cakisanId = false;
    for (const o of takipCokluOturumlar) {
      for (const s of o.satirlar || []) {
        if (gorulen.has(s.id)) {
          cakisanId = true;
          break;
        }
        gorulen.add(s.id);
      }
      if (cakisanId) break;
    }
    if (!cakisanId) return;
    setTakipCokluOturumlar((prev) => cokluDosyaOturumlarSatirIdleriniHazirla(prev));
  }, [takipCokluOturumlar, setTakipCokluOturumlar]);

  const cokluDosyaSec = useCallback(
    (secimId) => {
      cokluDosyaMevcutOturumuKaydet();
      setTakipCokluSecim(secimId);
      if (secimId === COKLU_DOSYA_TUMU) return;
      const oturum = takipCokluOturumlar.find((o) => o.id === secimId);
      if (oturum) cokluDosyaOturumYukle(oturum);
    },
    [cokluDosyaMevcutOturumuKaydet, takipCokluOturumlar, cokluDosyaOturumYukle, setTakipCokluSecim]
  );

  const cokluDosyaOturumEkle = useCallback(
    (oturumHam) => {
      const oturum = yeniCokluDosyaOturumu(oturumHam);
      cokluDosyaMevcutOturumuKaydet();
      let hedefId = oturum.id;
      setTakipCokluOturumlar((prev) => {
        const dosyaKey = metin(oturum.dosyaNo);
        const mevcut = prev.find((o) => o.dosyaNo === dosyaKey && dosyaKey && dosyaKey !== "Dosyasız");
        if (mevcut) {
          hedefId = mevcut.id;
          const hazirSatirlar = cokluDosyaOturumSatirlariniHazirla(oturum.satirlar, mevcut.id);
          return prev.map((o) =>
            o.id === mevcut.id ? { ...oturum, id: mevcut.id, satirlar: hazirSatirlar } : o
          );
        }
        return [...prev, oturum];
      });
      setTakipCokluSecim(hedefId);
      cokluDosyaOturumYukle({ ...oturum, id: hedefId });
      return { ...oturum, id: hedefId };
    },
    [cokluDosyaMevcutOturumuKaydet, cokluDosyaOturumYukle, setTakipCokluOturumlar, setTakipCokluSecim]
  );

  const cokluDosyaTumunuTemizle = useCallback(() => {
    if (!window.confirm("Yüklenen tüm dosya oturumları temizlensin mi?")) return;
    setTakipCokluOturumlar([]);
    setTakipCokluSecim("");
    setAktifSatirlar([]);
    setAktifDosyaNo("");
    setAktifSucNo("");
    setAktifOperasyonTarihi("");
    setAktifSsmNo("");
    setAktifExcelDosyaAdi("");
  }, [
    setTakipCokluOturumlar,
    setTakipCokluSecim,
    setAktifSatirlar,
    setAktifDosyaNo,
    setAktifSucNo,
    setAktifOperasyonTarihi,
    setAktifSsmNo,
    setAktifExcelDosyaAdi
  ]);

  const takipSatirlariSirala = useCallback(
    (satirlar) =>
      [...satirlar].sort((a, b) => {
        if (aktifIstatistikFiltresi) {
          const aUyuyor = satirFiltreyeUyuyor(a, aktifIstatistikFiltresi);
          const bUyuyor = satirFiltreyeUyuyor(b, aktifIstatistikFiltresi);
          if (aUyuyor !== bUyuyor) return aUyuyor ? -1 : 1;
        }
        if (mahkemeDurumuSayfasi) {
          const ds =
            mahkemeDurumSiraIndeksi(a.yakalamaDurumu) - mahkemeDurumSiraIndeksi(b.yakalamaDurumu);
          if (ds !== 0) return ds;
        } else {
          const ds = durumSirasi(a.yakalamaDurumu) - durumSirasi(b.yakalamaDurumu);
          if (ds !== 0) return ds;
        }
        return (a.adSoyad || "").localeCompare(b.adSoyad || "", "tr", { sensitivity: "base" });
      }),
    [aktifIstatistikFiltresi, mahkemeDurumuSayfasi]
  );

  const takipGorunenSatirlari = useMemo(() => {
    if (takipCokluSecim === COKLU_DOSYA_TUMU && takipCokluOturumlar.length > 0) {
      return takipCokluOturumlar.flatMap((o) => o.satirlar);
    }
    if (takipCokluSecim) {
      const oturum = takipCokluOturumlar.find((o) => o.id === takipCokluSecim);
      if (oturum) return oturum.satirlar;
    }
    return aktifSatirlar;
  }, [takipCokluSecim, takipCokluOturumlar, aktifSatirlar]);

  const operasyonTabloKolonSatiri = useMemo(
    () => operasyonTabloKolonlariniDerle(mahkemeDurumuSayfasi, operasyonEkKolonlar),
    [mahkemeDurumuSayfasi, operasyonEkKolonlar]
  );

  const operasyonTabloKolonGorunur = useMemo(() => {
    const gizli = new Set(aktifGizliKolonAnahtarlari);
    return operasyonTabloKolonSatiri.filter((kol) => !gizli.has(operasyonKolonGenislikAnahtari(kol)));
  }, [operasyonTabloKolonSatiri, aktifGizliKolonAnahtarlari]);

  const operasyonGizliKolonKayitlari = useMemo(() => {
    const gizli = new Set(aktifGizliKolonAnahtarlari);
    return operasyonTabloKolonSatiri.filter((kol) => gizli.has(operasyonKolonGenislikAnahtari(kol)));
  }, [operasyonTabloKolonSatiri, aktifGizliKolonAnahtarlari]);

  const operasyonUstGrupBasliklari = useMemo(() => {
    const liste = operasyonTabloKolonGorunur;
    const idToEk = new Map(operasyonEkKolonlar.map((e) => [e.id, e]));
    if (mahkemeDurumuSayfasi) {
      return [{ anahtar: "mahkeme", metin: "MAHKEME DURUMU", colSpan: liste.length }];
    }
    const parcalar = [];
    let i = 0;
    while (i < liste.length) {
      const b0 = operasyonKolonBolgesi(liste[i], idToEk);
      let j = i + 1;
      while (j < liste.length && operasyonKolonBolgesi(liste[j], idToEk) === b0) j += 1;
      parcalar.push({
        anahtar: b0,
        metin: b0 === "materyal" ? "MATERYAL DURUMU" : "YAKALANMA DURUMU",
        colSpan: j - i
      });
      i = j;
    }
    return parcalar;
  }, [operasyonTabloKolonGorunur, mahkemeDurumuSayfasi, operasyonEkKolonlar]);

  const operasyonMateryalEkKolonlari = useMemo(() => {
    const idToEk = new Map(operasyonEkKolonlar.map((e) => [e.id, e]));
    return operasyonTabloKolonSatiri.filter(
      (k) => k.kind === "ek" && operasyonKolonBolgesi(k, idToEk) === "materyal"
    );
  }, [operasyonTabloKolonSatiri, operasyonEkKolonlar]);

  const operasyonKolonPx = useMemo(() => {
    const cikti = {};
    operasyonTabloKolonSatiri.forEach((kol) => {
      const k = operasyonKolonGenislikAnahtari(kol);
      const varsayilan = operasyonTabloKolonVarsayilanPx(kol, mahkemeDurumuSayfasi);
      const o = operasyonKolonGenislikleri[k];
      const n = Number(o);
      cikti[k] = Number.isFinite(n) && n >= 36 && n <= 1200 ? Math.round(n) : varsayilan;
    });
    return cikti;
  }, [operasyonKolonGenislikleri, operasyonTabloKolonSatiri, mahkemeDurumuSayfasi]);

  /** Görünen kolonlar için oranlar (toplam %100); tablo her zaman kapsayıcı genişliğine sığar */
  const operasyonKolonGenislikYuzde = useMemo(() => {
    const gorunen = operasyonTabloKolonGorunur;
    const payda = gorunen.reduce((t, kol) => t + operasyonKolonPx[operasyonKolonGenislikAnahtari(kol)], 0);
    if (!payda || payda <= 0) return {};
    const cikti = {};
    gorunen.forEach((kol) => {
      const k = operasyonKolonGenislikAnahtari(kol);
      cikti[k] = (operasyonKolonPx[k] / payda) * 100;
    });
    return cikti;
  }, [operasyonTabloKolonGorunur, operasyonKolonPx]);

  const operasyonKolonSurukleBaslat = (kolonKey, e) => {
    e.preventDefault();
    e.stopPropagation();
    const baslangicX = e.clientX;
    const baslangicW = operasyonKolonPx[kolonKey];
    let sonW = baslangicW;
    const onMove = (ev) => {
      const delta = ev.clientX - baslangicX;
      sonW = Math.round(Math.max(36, Math.min(1200, baslangicW + delta)));
      setOperasyonKolonGenislikleri((prev) => ({ ...prev, [kolonKey]: sonW }));
    };
    const onUp = () => {
      window.removeEventListener("mousemove", onMove);
      window.removeEventListener("mouseup", onUp);
      setOperasyonKolonGenislikleri((prev) => {
        const next = { ...prev, [kolonKey]: sonW };
        try {
          localStorage.setItem(OPERASYON_KOLON_GENISLIK_STORAGE_KEY, JSON.stringify(next));
        } catch {
          /* */
        }
        return next;
      });
    };
    window.addEventListener("mousemove", onMove);
    window.addEventListener("mouseup", onUp);
  };

  const operasyonTabloKapsayiciSurukleBaslat = (e) => {
    e.preventDefault();
    e.stopPropagation();
    const kapsayici = operasyonTabloKapsayiciRef.current;
    const ustSinir = kapsayici?.parentElement?.clientWidth || window.innerWidth;
    const maxW = Math.max(960, Math.round(ustSinir * 2));
    const baslangicX = e.clientX;
    const baslangicW =
      aktifTabloKapsayiciGenisligiPx ??
      Math.round(kapsayici?.getBoundingClientRect().width || ustSinir);
    let sonW = baslangicW;
    setOperasyonTabloKenarSurukleniyor(true);
    const onMove = (ev) => {
      const delta = ev.clientX - baslangicX;
      sonW = Math.round(
        Math.max(OPERASYON_TABLO_KAPSAYICI_MIN_GENISLIK, Math.min(maxW, baslangicW + delta))
      );
      setAktifTabloKapsayiciGenisligiPx(sonW);
    };
    const onUp = () => {
      window.removeEventListener("mousemove", onMove);
      window.removeEventListener("mouseup", onUp);
      document.body.style.cursor = "";
      document.body.style.userSelect = "";
      setOperasyonTabloKenarSurukleniyor(false);
      setAktifTabloKapsayiciGenisligiPx(sonW);
    };
    document.body.style.cursor = "ew-resize";
    document.body.style.userSelect = "none";
    window.addEventListener("mousemove", onMove);
    window.addEventListener("mouseup", onUp);
  };

  const operasyonTabloKapsayiciGenisligiVarsayilanaSifirla = () => {
    setAktifTabloKapsayiciGenisligiPx(null);
    try {
      localStorage.removeItem(aktifTabloKapsayiciStorageKey);
    } catch {
      /* */
    }
  };

  const operasyonKolonGenislikleriVarsayilanaSifirla = () => {
    setOperasyonKolonGenislikleri({});
    try {
      localStorage.removeItem(OPERASYON_KOLON_GENISLIK_STORAGE_KEY);
    } catch {
      /* */
    }
  };

  const operasyonKolonGenislikManuel = (kolonKey, pxHam) => {
    const n = Number(String(pxHam ?? "").replace(",", ".").trim());
    if (!Number.isFinite(n)) return;
    const px = Math.round(Math.max(36, Math.min(1200, n)));
    setOperasyonKolonGenislikleri((prev) => {
      const next = { ...prev, [kolonKey]: px };
      try {
        localStorage.setItem(OPERASYON_KOLON_GENISLIK_STORAGE_KEY, JSON.stringify(next));
      } catch {
        /* */
      }
      return next;
    });
  };

  const operasyonKolonSaginaEkle = (insertAfterKolKey) => {
    const etiket = window.prompt("Yeni sütunun başlığı:", "Yeni sütun");
    if (etiket == null) return;
    const temiz = String(etiket).trim();
    if (!temiz) {
      alert("Başlık boş olamaz.");
      return;
    }
    const id = `ek${Date.now().toString(36)}${Math.random().toString(16).slice(2, 6)}`;
    const sira = Date.now();
    setOperasyonEkKolonlar((prev) => [...prev, { id, etiket: temiz, insertAfter: insertAfterKolKey, sira }]);
    setOperasyonKolonEkleHoverAnahtar(null);
  };

  const operasyonEkKolonKaldir = (ekId) => {
    const onay = window.confirm("Bu sütunu ve tüm satırlardaki verisini kaldırmak istiyor musunuz?");
    if (!onay) return;
    const ekAlan = `ek_${ekId}`;
    setOperasyonEkKolonlar((prev) => prev.filter((e) => e.id !== ekId));
    setOperasyonGizliKolonAnahtarlari((prev) => prev.filter((k) => k !== ekAlan));
    setMahkemeGizliKolonAnahtarlari((prev) => prev.filter((k) => k !== ekAlan));
    setOperasyonKolonGenislikleri((prev) => {
      const next = { ...prev };
      delete next[ekAlan];
      try {
        localStorage.setItem(OPERASYON_KOLON_GENISLIK_STORAGE_KEY, JSON.stringify(next));
      } catch {
        /* */
      }
      return next;
    });
    setOperasyonSatirlari((prev) =>
      prev.map((s) => {
        const o = { ...s };
        delete o[ekAlan];
        return o;
      })
    );
    setMahkemeSatirlari((prev) =>
      prev.map((s) => {
        const o = { ...s };
        delete o[ekAlan];
        return o;
      })
    );
  };

  const operasyonKolonGizlemeyiKaldir = (kol) => {
    const gKey = operasyonKolonGenislikAnahtari(kol);
    setAktifGizliKolonAnahtarlari((prev) => prev.filter((k) => k !== gKey));
  };

  const operasyonTabloKolonunuKaldir = (kol) => {
    if (kol.kind === "ek") {
      operasyonEkKolonKaldir(kol.id);
      setOperasyonKolonEkleHoverAnahtar(null);
      return;
    }
    if (operasyonTabloKolonGorunur.length <= 1) {
      alert("Tabloda en az bir sütun kalmalı.");
      return;
    }
    const onay = window.confirm(
      `"${operasyonThEtiketGoster(kol)}" sütununu tablodan kaldırmak istiyor musunuz? Satır verileri silinmez.`
    );
    if (!onay) return;
    const gKey = operasyonKolonGenislikAnahtari(kol);
    setAktifGizliKolonAnahtarlari((prev) => (prev.includes(gKey) ? prev : [...prev, gKey]));
    setOperasyonKolonEkleHoverAnahtar(null);
  };

  const operasyonSatirlariSirali = useMemo(
    () => takipSatirlariSirala(takipGorunenSatirlari),
    [takipGorunenSatirlari, takipSatirlariSirala]
  );

  const takipTabloOgeleri = useMemo(() => {
    if (takipCokluSecim === COKLU_DOSYA_TUMU && takipCokluOturumlar.length > 0) {
      const ogeler = [];
      takipCokluOturumlar.forEach((o) => {
        ogeler.push({
          tip: "ayirici",
          anahtar: `ay-${o.id}`,
          dosyaNo: o.dosyaNo,
          ssmNo: o.ssmNo,
          satirSayisi: o.satirlar.length
        });
        takipSatirlariSirala(o.satirlar).forEach((satir, idx) => {
          ogeler.push({ tip: "satir", anahtar: satir.id, satir, satirIdx: idx, oturumId: o.id });
        });
      });
      return ogeler;
    }
    const tekOturumId =
      takipCokluSecim && takipCokluSecim !== COKLU_DOSYA_TUMU ? takipCokluSecim : null;
    return operasyonSatirlariSirali.map((satir, satirIdx) => ({
      tip: "satir",
      anahtar: satir.id,
      satir,
      satirIdx,
      oturumId: tekOturumId
    }));
  }, [takipCokluSecim, takipCokluOturumlar, operasyonSatirlariSirali, takipSatirlariSirala]);

  const takipCokluTumuGorunumu =
    takipCokluSecim === COKLU_DOSYA_TUMU && takipCokluOturumlar.length > 0;

  const takipOrtakSupheli = useMemo(
    () => cokluDosyaOrtakSupheliHaritasi(takipCokluOturumlar),
    [takipCokluOturumlar]
  );

  const takipCokluOrtakAktif = takipCokluOturumlar.length > 1;

  const operasyonIstatistikKaynakSatirlari = useMemo(() => {
    if (takipCokluTumuGorunumu && takipCokluOrtakAktif) {
      return cokluDosyaBenzersizSatirlar(takipCokluOturumlar);
    }
    return operasyonSatirlariSirali;
  }, [
    takipCokluTumuGorunumu,
    takipCokluOrtakAktif,
    takipCokluOturumlar,
    operasyonSatirlariSirali
  ]);

  const operasyonIstatistik = useMemo(() => {
    const istatistikSatirlari = operasyonIstatistikKaynakSatirlari;
    const toplam =
      takipCokluTumuGorunumu && takipCokluOrtakAktif
        ? cokluDosyaTumuToplamSupheli(takipCokluOturumlar, takipOrtakSupheli)
        : istatistikSatirlari.length;
    const durum = { sahisElde: 0, firar: 0, asker: 0, yurtdisi: 0, cezaevinde: 0 };
    const materyal = {
      telefon: 0,
      simKart: 0,
      laptop: 0,
      tablet: 0,
      hardDisk: 0,
      flashBellek: 0,
      hafizaKarti: 0,
      paraMiktariTl: 0,
      paraMiktariUsd: 0,
      tufek: 0,
      tabanca: 0,
      fisek: 0,
      diger: 0
    };
    const materyalEk = {};
    operasyonMateryalEkKolonlari.forEach((k) => {
      materyalEk[k.id] = 0;
    });
    istatistikSatirlari.forEach((s) => {
      const d = String(s.yakalamaDurumu ?? "").toLocaleUpperCase("tr-TR");
      if (d === "ŞAHIS ELDE") durum.sahisElde += 1;
      else if (d === "FİRAR") durum.firar += 1;
      else if (d === "ASKER" || d === "ASKERDE") durum.asker += 1;
      else if (d === "YURTDIŞI") durum.yurtdisi += 1;
      else if (d === "CEZAEVİNDE") durum.cezaevinde += 1;

      materyal.telefon += toInt(s.telefon);
      materyal.simKart += toInt(s.simKart);
      materyal.laptop += toInt(s.laptop);
      materyal.tablet += toInt(s.tablet);
      materyal.hardDisk += toInt(s.hardDisk);
      materyal.flashBellek += toInt(s.flashBellek);
      materyal.hafizaKarti += toInt(s.hafizaKarti);
      materyal.paraMiktariTl += toInt(s.paraMiktariTl);
      materyal.paraMiktariUsd += toInt(s.paraMiktariUsd);
      materyal.tufek += toInt(s.tufek);
      materyal.tabanca += toInt(s.tabanca);
      materyal.fisek += toInt(s.fisek);
      materyal.diger += metindekiSayilariTopla(s.diger);
      operasyonMateryalEkKolonlari.forEach((k) => {
        const ham = s[`ek_${k.id}`];
        const n = toInt(ham);
        const m = metindekiSayilariTopla(ham);
        materyalEk[k.id] += n > 0 ? n : m;
      });
    });
    return { toplam, durum, materyal, materyalEk };
  }, [
    operasyonIstatistikKaynakSatirlari,
    operasyonMateryalEkKolonlari,
    takipCokluTumuGorunumu,
    takipCokluOrtakAktif,
    takipCokluOturumlar,
    takipOrtakSupheli
  ]);

  const mahkemeIstatistikKaynakSatirlari = operasyonIstatistikKaynakSatirlari;

  const mahkemeDurumuIstatistik = useMemo(() => {
    const sayac = Object.fromEntries(MAHKEME_DURUMU_SIRASI.map((durum) => [durum, 0]));
    const islemOzelHam = {};
    mahkemeIstatistikKaynakSatirlari.forEach((satir) => {
      const d = String(satir.yakalamaDurumu ?? "").toLocaleUpperCase("tr-TR").trim();
      if (d === "İŞLEM YAPILMADI") {
        const ozelHam = String(satir.ilce ?? "").trim();
        const ozelKey = ozelHam ? ozelHam.toLocaleUpperCase("tr-TR") : "";
        islemOzelHam[ozelKey] = (islemOzelHam[ozelKey] || 0) + 1;
        sayac["İŞLEM YAPILMADI"] += 1;
        return;
      }
      if (sayac[d] != null) sayac[d] += 1;
    });
    const islemYapilmadiOzel = mahkemeIslemYapilmadiOzelIstatistikSatirlari(islemOzelHam);
    const toplam =
      takipCokluTumuGorunumu && takipCokluOrtakAktif
        ? cokluDosyaTumuToplamSupheli(takipCokluOturumlar, takipOrtakSupheli)
        : mahkemeIstatistikKaynakSatirlari.length;
    return { durum: sayac, islemYapilmadiOzel, toplam };
  }, [
    mahkemeIstatistikKaynakSatirlari,
    takipCokluTumuGorunumu,
    takipCokluOrtakAktif,
    takipCokluOturumlar,
    takipOrtakSupheli
  ]);

  const operasyonSahisEldeDigerParcalari = useMemo(() => {
    const sahisElde = (d) => String(d ?? "").toLocaleUpperCase("tr-TR") === "ŞAHIS ELDE";
    const parcalar = [];
    operasyonSatirlariSirali.forEach((s) => {
      if (!sahisElde(s.yakalamaDurumu)) return;
      const d = metin(s.diger);
      if (d) bilgiNotuDigerHamParcalari(d).forEach((p) => parcalar.push(p));
    });
    return parcalar;
  }, [operasyonSatirlariSirali]);

  const operasyonDigerOzetBloklari = useMemo(
    () => bilgiNotuDigerBloklariListele(operasyonSahisEldeDigerParcalari),
    [operasyonSahisEldeDigerParcalari]
  );

  const operasyonDigerOzetMetni = useMemo(
    () =>
      operasyonDigerOzetBloklari
        .map((b) =>
          b.birim === "adet"
            ? `${b.toplam.toLocaleString("tr-TR")} adet ${b.ozetGoster}`
            : `${b.toplam.toLocaleString("tr-TR")} ${b.birim} ${b.ozetGoster}`
        )
        .join(", "),
    [operasyonDigerOzetBloklari]
  );

  const bilgiNotuMetni = useMemo(() => {
    const sahisElde = (d) => String(d ?? "").toLocaleUpperCase("tr-TR") === "ŞAHIS ELDE";
    const m = {
      telefon: 0,
      simKart: 0,
      laptop: 0,
      tablet: 0,
      hardDisk: 0,
      flashBellek: 0,
      hafizaKarti: 0,
      paraMiktariTl: 0,
      paraMiktariUsd: 0,
      tufek: 0,
      tabanca: 0,
      fisek: 0
    };
    operasyonSatirlariSirali.forEach((s) => {
      if (!sahisElde(s.yakalamaDurumu)) return;
      m.telefon += toInt(s.telefon);
      m.simKart += toInt(s.simKart);
      m.laptop += toInt(s.laptop);
      m.tablet += toInt(s.tablet);
      m.hardDisk += toInt(s.hardDisk);
      m.flashBellek += toInt(s.flashBellek);
      m.hafizaKarti += toInt(s.hafizaKarti);
      m.paraMiktariTl += toInt(s.paraMiktariTl);
      m.paraMiktariUsd += toInt(s.paraMiktariUsd);
      m.tufek += toInt(s.tufek);
      m.tabanca += toInt(s.tabanca);
      m.fisek += toInt(s.fisek);
    });

    const satirlar = [];
    const adetSatir = (n, etiket) => {
      const adet = Number(n) || 0;
      if (adet <= 0) return;
      satirlar.push(`➡️ ${adet.toLocaleString("tr-TR")} adet ${etiket},`);
    };

    adetSatir(m.telefon, "telefon");
    adetSatir(m.simKart, "sim kart");
    adetSatir(m.laptop + m.tablet, "laptop/tablet");
    adetSatir(m.hardDisk, "hard disk");
    adetSatir(m.flashBellek, "flash bellek");
    adetSatir(m.hafizaKarti, "hafıza kartı");
    adetSatir(m.tabanca, "tabanca");
    adetSatir(m.tufek, "av tüfeği");
    adetSatir(m.fisek, "fişek");

    if (m.paraMiktariTl > 0) {
      const tlYazi = paraTrGoster(String(m.paraMiktariTl));
      if (tlYazi) satirlar.push(`➡️ ${tlYazi} TL para,`);
    }
    if (m.paraMiktariUsd > 0) {
      satirlar.push(`➡️ ${m.paraMiktariUsd.toLocaleString("tr-TR")} USD,`);
    }

    operasyonMateryalEkKolonlari.forEach((kol) => {
      let t = 0;
      operasyonSatirlariSirali.forEach((s) => {
        if (!sahisElde(s.yakalamaDurumu)) return;
        const ham = s[`ek_${kol.id}`];
        const n = toInt(ham);
        const ms = metindekiSayilariTopla(ham);
        t += n > 0 ? n : ms;
      });
      if (t > 0) {
        const et = String(kol.etiket || "ek sütun").toLocaleLowerCase("tr-TR");
        satirlar.push(`➡️ ${t.toLocaleString("tr-TR")} adet ${et},`);
      }
    });

    bilgiNotuDigerSatirlariDerle(operasyonSahisEldeDigerParcalari).forEach((sat) => satirlar.push(sat));

    if (satirlar.length === 0) {
      return "Yapılan aramalarda;\n\nŞahıs elde satırlarında malzeme miktarı veya DİĞER alanında metin bulunmamaktadır.\n\nele geçirilmiştir.";
    }
    return `Yapılan aramalarda;\n\n${satirlar.join("\n")}\n\nele geçirilmiştir.`;
  }, [operasyonSatirlariSirali, operasyonSahisEldeDigerParcalari, operasyonMateryalEkKolonlari]);

  const bilgiNotuPanoyaKopyala = async () => {
    const metinKopya = bilgiNotuMetni;
    try {
      if (navigator.clipboard?.writeText) {
        await navigator.clipboard.writeText(metinKopya);
        alert("Bilgi notu panoya kopyalandı.");
        return;
      }
    } catch {
      /* */
    }
    const el = bilgiNotuMetinRef.current;
    if (el) {
      el.focus();
      el.select();
      el.setSelectionRange(0, metinKopya.length);
      try {
        document.execCommand("copy");
        alert("Bilgi notu panoya kopyalandı.");
      } catch {
        alert("Kopyalama başarısız; metni seçip Ctrl+C ile kopyalayın.");
      }
    }
  };

  const operasyonSahisEldeSatirlari = useMemo(() => {
    const liste = [];
    operasyonSatirlariSirali.forEach((satir, idx) => {
      if (!operasyonSahisEldeMi(satir)) return;
      liste.push({
        anahtar: ekGozaltiSahisSatirAnahtari(satir, idx),
        satir
      });
    });
    return liste;
  }, [operasyonSatirlariSirali]);

  const ekGozaltiSeciliSahisSet = useMemo(
    () => new Set(ekGozaltiSeciliSahisAnahtarlari),
    [ekGozaltiSeciliSahisAnahtarlari]
  );

  const ekGozaltiBelgeSatirlari = useMemo(
    () =>
      operasyonSahisEldeSatirlari
        .filter((o) => ekGozaltiSeciliSahisSet.has(o.anahtar))
        .map((o) => o.satir),
    [operasyonSahisEldeSatirlari, ekGozaltiSeciliSahisSet]
  );

  const ekGozaltiVeri = useMemo(() => {
    if (!ekGozaltiAcikSira) return null;
    return ekGozaltiVeriOlustur(
      {
        dosyaNo: aktifDosyaNo,
        operasyonTarihi: aktifOperasyonTarihi,
        satirlar: ekGozaltiBelgeSatirlari,
        imza: ekGozaltiImza,
        uzatmaSira: ekGozaltiAcikSira
      },
      ekGozaltiAcikSira
    );
  }, [
    ekGozaltiAcikSira,
    aktifDosyaNo,
    aktifOperasyonTarihi,
    ekGozaltiBelgeSatirlari,
    ekGozaltiImza
  ]);

  const ekGozaltiOnizlemeHtmlBelge = useMemo(
    () => (ekGozaltiVeri ? ekGozaltiOnizlemeHtml(ekGozaltiVeri) : ""),
    [ekGozaltiVeri]
  );

  const ekGozaltiTebligOnizlemeHtmlBelge = useMemo(
    () => (ekGozaltiVeri ? ekGozaltiTebligOnizlemeHtml(ekGozaltiVeri) : ""),
    [ekGozaltiVeri]
  );

  const ekGozaltiSahisEldeAnahtarlari = () =>
    operasyonSatirlariSirali
      .map((satir, idx) => (operasyonSahisEldeMi(satir) ? ekGozaltiSahisSatirAnahtari(satir, idx) : null))
      .filter(Boolean);

  const ekGozaltiUzatmaAc = (sira) => {
    setEkGozaltiAcikSira((acik) => {
      const yeni = acik === sira ? null : sira;
      if (yeni !== null) {
        setBilgiNotuAcik(false);
        setEkGozaltiSeciliSahisAnahtarlari(ekGozaltiSahisEldeAnahtarlari());
      }
      return yeni;
    });
  };

  const ekGozaltiSahisSecimDegistir = (anahtar, secili) => {
    setEkGozaltiSeciliSahisAnahtarlari((onceki) => {
      const set = new Set(onceki);
      if (secili) set.add(anahtar);
      else set.delete(anahtar);
      return [...set];
    });
  };

  const ekGozaltiTumSahisEldeSec = () => {
    setEkGozaltiSeciliSahisAnahtarlari(ekGozaltiSahisEldeAnahtarlari());
  };

  const ekGozaltiTumSahisSeciminiKaldir = () => {
    setEkGozaltiSeciliSahisAnahtarlari([]);
  };

  const ekGozaltiWordIndirTikla = async () => {
    if (!operasyonSahisEldeSatirlari.length) {
      alert("Belgede listelenecek ŞAHIS ELDE durumunda şahıs yok. Operasyon tablosunda yakalama durumunu kontrol edin.");
      return;
    }
    if (!ekGozaltiBelgeSatirlari.length) {
      alert("Belgeye dahil edilecek en az bir şahıs seçin.");
      return;
    }
    try {
      await ekGozaltiWordIndir(
        ekGozaltiVeri,
        takipIndirmeDosyaAdi(`Ek Gözaltı ${ekGozaltiVeri.uzatmaSira || 1}. Uzatma`, ".docx")
      );
    } catch (err) {
      alert(`Word indirme hatası: ${err.message || err}`);
    }
  };

  const ekGozaltiTebligWordIndirTikla = async () => {
    if (!ekGozaltiBelgeSatirlari.length) {
      alert("Tebliğ için belgeye dahil edilecek en az bir şahıs seçin.");
      return;
    }
    try {
      await ekGozaltiTebligWordIndir(
        ekGozaltiVeri,
        takipIndirmeDosyaAdi(`Ek Gözaltı ${ekGozaltiVeri.uzatmaSira || 1}. Uzatma Tebliğ`, ".docx")
      );
    } catch (err) {
      alert(`Tebliğ Word indirme hatası: ${err.message || err}`);
    }
  };

  const operasyonDurumSinifi = (durumHam) => {
    const d = String(durumHam ?? "").toLocaleUpperCase("tr-TR");
    if (d === "TUTUKLAMA") return "durum-mahkeme-tutuklama";
    if (d === "ADLİ KONTROL EV HAPSİ") return "durum-mahkeme-ev-hapsi";
    if (d === "ADLİ KONTROL YURTDIŞI İMZA") return "durum-mahkeme-yurtdisi-imza";
    if (d === "SERBEST") return "durum-mahkeme-serbest";
    if (d === "İŞLEM YAPILMADI") return "durum-mahkeme-islem-yapilmadi";
    if (d === "ŞAHIS ELDE") return "durum-sahis-elde";
    if (d === "FİRAR") return "durum-firar";
    if (d === "ASKER" || d === "ASKERDE") return "durum-asker";
    if (d === "YURTDIŞI") return "durum-yurtdisi";
    if (d === "CEZAEVİNDE") return "durum-cezaevi";
    return "";
  };

  /** Mahkeme tablosu — operasyon sayfasıyla aynı satır dolgu paleti */
  const mahkemeSatirDurumSinifi = (satir) => {
    const d = String(satir?.yakalamaDurumu ?? "")
      .toLocaleUpperCase("tr-TR")
      .trim();
    if (d) {
      const sinif = operasyonDurumSinifi(d);
      if (sinif) return sinif;
    }
    const ozel = String(satir?.ilce ?? "")
      .toLocaleUpperCase("tr-TR")
      .trim();
    if (ozel === "FİRAR") return "durum-firar";
    if (ozel === "CEZAEVİNDE") return "durum-cezaevi";
    if (ozel === "ASKER" || ozel === "ASKERDE") return "durum-asker";
    if (ozel === "YURTDIŞI") return "durum-yurtdisi";
    if (ozel === "ŞAHIS ELDE") return "durum-sahis-elde";
    if (ozel) return "durum-mahkeme-firar-ozel";
    return "durum-firar";
  };
  const operasyonDurumRenkStili = (durumHam) => {
    const d = String(durumHam ?? "").toLocaleUpperCase("tr-TR");
    if (MAHKEME_DURUMU_RENKLERI[d]) return MAHKEME_DURUMU_RENKLERI[d];
    if (d === "ŞAHIS ELDE") return { backgroundColor: "#dcfce7", color: "#14532d" };
    if (d === "FİRAR") return { backgroundColor: "#fee2e2", color: "#7f1d1d" };
    if (d === "ASKER" || d === "ASKERDE") return { backgroundColor: "#fef3c7", color: "#78350f" };
    if (d === "YURTDIŞI") return { backgroundColor: "#dbeafe", color: "#1e3a8a" };
    if (d === "CEZAEVİNDE") return { backgroundColor: "#e5e7eb", color: "#374151" };
    return otomatikDurumRengiUret(d);
  };
  const eksikAlanlar = useMemo(
    () =>
      ZORUNLU_ALANLAR.filter((alan) => {
        const adaylar = ALAN_ESLESMELERI[alan] || [alan];
        return !adaylar.some((a) => normalizeHeaders.has(normalizeKey(a)));
      }),
    [normalizeHeaders]
  );

  const dahilSatirToggle = (indeks) => {
    setDahilIndeksler((prev) => {
      if (prev.includes(indeks)) return prev.filter((i) => i !== indeks).sort((a, b) => a - b);
      return [...prev, indeks].sort((a, b) => a - b);
    });
  };

  const applyExcelParse = (jsonRows, kolonlar, kayitSeciminiSifirla, onizlemeyiForm1Yap = true) => {
    const otomatik = otomatikEslestirmeOlustur(kolonlar);
    const kayitli = kayitliEslestirmeOku();
    const kayitliUygun = Object.fromEntries(
      Object.entries(kayitli).filter(([, kolon]) => kolonlar.includes(kolon))
    );
    setRows(jsonRows);
    setHeaders(kolonlar);
    if (kayitSeciminiSifirla) {
      setOnizlemeIndeks(0);
      setDahilIndeksler(jsonRows.map((_, i) => i));
    } else {
      setOnizlemeIndeks((prev) => (jsonRows.length === 0 ? 0 : Math.min(prev, jsonRows.length - 1)));
      setDahilIndeksler((prev) => {
        const n = jsonRows.length;
        const kept = prev.filter((i) => i < n);
        if (kept.length === 0) return jsonRows.map((_, i) => i);
        let maxK = -1;
        for (const i of kept) maxK = Math.max(maxK, i);
        const extra = [];
        for (let i = maxK + 1; i < n; i += 1) extra.push(i);
        return [...kept, ...extra].sort((a, b) => a - b);
      });
    }
    if (onizlemeyiForm1Yap) setSeciliOnizlemeFormlari(["form1"]);
    setManuelEslestirme({ ...otomatik, ...kayitliUygun });
  };

  applyExcelParseRef.current = applyExcelParse;

  useEffect(() => {
    if (!excelOtomatikTarama) return undefined;
    const handle = excelDosyaHandleRef.current;
    if (!handle || typeof handle.getFile !== "function") return undefined;

    const tara = async () => {
      try {
        const file = await handle.getFile();
        setExcelFileName(file.name);
        const buffer = await file.arrayBuffer();
        excelSonBufferRef.current = buffer.slice(0);
        setExcelBellekteVar(true);
        const { jsonRows, kolonlar } = parseExcelArrayBuffer(buffer);
        applyExcelParseRef.current(jsonRows, kolonlar, false, false);
      } catch {
        /* dosya açık veya erişilemiyor */
      }
    };

    tara();
    const id = setInterval(tara, 5000);
    return () => clearInterval(id);
  }, [excelOtomatikTarama]);

  const handleExcelYenidenTara = () => {
    const buf = excelSonBufferRef.current;
    if (!buf) {
      alert("Önce Excel yükleyin veya aşağıdaki dosya izleme ile bir dosya seçin.");
      return;
    }
    const { jsonRows, kolonlar } = parseExcelArrayBuffer(buf);
    applyExcelParse(jsonRows, kolonlar, false, false);
  };

  const ornekCalismaExceliIndir = () => {
    const buf = excelSonBufferRef.current;
    if (buf) {
      const blob = new Blob([buf], {
        type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
      });
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = "matbuu form dosyası örnei.xlsx";
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
      return;
    }
    void opMatbuuHazirSablonExcelIndir();
  };

  const handleExcelIzlemeBaslat = async () => {
    if (typeof window.showOpenFilePicker !== "function") {
      alert(
        "Dosyayı kaydettikçe otomatik tarama için Chrome veya Edge kullanın. Diğer tarayıcılarda Exceli kaydettikten sonra Kolonları yeniden tara veya dosyayı yeniden yükleyin."
      );
      return;
    }
    try {
      const [handle] = await window.showOpenFilePicker({
        types: [
          {
            description: "Excel",
            accept: {
              "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": [".xlsx"],
              "application/vnd.ms-excel": [".xls"]
            }
          }
        ],
        multiple: false
      });
      excelDosyaHandleRef.current = handle;
      setExcelOtomatikTarama(true);
    } catch {
      /* iptal */
    }
  };

  const handleExcelIzlemeDurdur = () => {
    excelDosyaHandleRef.current = null;
    setExcelOtomatikTarama(false);
  };

  // --- TOPLU KLASÖR OLUŞTURMA (JSZIP İLE) ---
  const topluKlasorOlustur = async () => {
    const ad = topluKlasorAnaAd.trim() || "YENİ OPERASYON DOSYASI";
    try {
      const zip = new JSZip();
      const anaKlasor = zip.folder(ad);

      const altKlasorler = [
        "ADRES TESPİTLERİ",
        "ARAŞTIRMA RAPORU",
        "BİLGİ SAHİPLERİ",
        "İMAJ İNCELEME DEĞERLENDİRME",
        "KİŞİ KARTLARI",
        "MAHKEME-SAVCILIK YAZILARI",
        "MASAK",
        "O ve S FORMLARI",
        "ŞÜPHELİ ve BİLGİ SAHİBİ SORULARI"
      ];

      for (const klasor of altKlasorler) {
        // Klasörlerin Windows'ta boş olsa bile düzgün çıkması için
        anaKlasor.folder(klasor);
      }

      const content = await zip.generateAsync({ type: "blob" });
      const url = URL.createObjectURL(content);
      const a = document.createElement("a");
      a.href = url;
      a.download = `${ad}.zip`;
      document.body.appendChild(a);
      a.click();
      a.remove();
      URL.revokeObjectURL(url);
    } catch (err) {
      console.error("Toplu klasör oluşturma hatası:", err);
      alert("❌ Klasörler oluşturulamadı: " + err.message);
    }
  };

  const handleExcelUpload = async (event) => {
    const file = event.target.files?.[0];
    if (!file) return;
    setExcelFileName(file.name);
    const buffer = await file.arrayBuffer();
    excelSonBufferRef.current = buffer.slice(0);
    setExcelBellekteVar(true);
    excelDosyaHandleRef.current = null;
    setExcelOtomatikTarama(false);
    const { jsonRows, kolonlar } = parseExcelArrayBuffer(buffer);
    applyExcelParse(jsonRows, kolonlar, true, true);
    if (event.target) event.target.value = "";
  };

  /** KİŞİ LİSTESİ evrak kontrol listesini yüklü Excel'deki kişilerden oluşturur ve indirir */
  const kisiListesiEvrakExcelIndir = async () => {
    if (!rows || rows.length === 0) {
      alert("Önce Excel dosyası yükleyin.");
      return;
    }
    try {
      const ExcelJSImport = await import("exceljs");
      const ExcelJS = ExcelJSImport.default ?? ExcelJSImport;
      const wb = new ExcelJS.Workbook();
      const ws = wb.addWorksheet("evrak kontrol");

      // Sabit sütun başlıkları (görseldeki format)
      const BASLIKLAR = [
        "SIRA NO",
        "ADI SOYADI",
        "T.C.KNO",
        "Arama Tutanağı",
        "Yakınlarına Haber Verme",
        "Sanık Hakları",
        "Üst Arama",
        "Doktor Raporu",
        "Kimlik Kontrol",
        "Materyal Kontrol"
      ];

      // Sütun genişlikleri (görsel referansa göre)
      const GENISLIKLER = [8, 22, 16, 16, 20, 16, 12, 16, 16, 18];
      ws.columns = GENISLIKLER.map((w) => ({ width: w }));

      // Başlık satırı (1. satır)
      const baslikSatiri = ws.addRow(BASLIKLAR);
      baslikSatiri.height = 30;
      baslikSatiri.eachCell({ includeEmpty: true }, (cell) => {
        cell.font = { name: "Times New Roman", size: 11, bold: true };
        cell.alignment = { wrapText: true, vertical: "middle", horizontal: "center" };
        cell.border = {
          top: { style: "thin" },
          left: { style: "thin" },
          bottom: { style: "thin" },
          right: { style: "thin" }
        };
        cell.fill = {
          type: "pattern",
          pattern: "solid",
          fgColor: { argb: "FFD9E1F2" }
        };
      });

      // Veri satırları
      rows.forEach((row, idx) => {
        const adSoyad = kayitAlani(row, "ad_soyad") || "";
        const tcNo = kayitAlani(row, "tc_no") || "";
        const satirVerileri = [
          idx + 1,
          adSoyad,
          tcNo,
          "",
          "",
          "",
          "",
          "",
          "",
          ""
        ];
        const veriSatiri = ws.addRow(satirVerileri);
        veriSatiri.height = 40;
        veriSatiri.eachCell({ includeEmpty: true }, (cell, colNo) => {
          cell.font = { name: "Times New Roman", size: 11 };
          cell.alignment = {
            wrapText: true,
            vertical: colNo <= 3 ? "middle" : "top",
            horizontal: colNo === 1 ? "center" : "left"
          };
          cell.border = {
            top: { style: "thin" },
            left: { style: "thin" },
            bottom: { style: "thin" },
            right: { style: "thin" }
          };
        });
      });

      // TC No sütununu metin formatla (başındaki sıfır kaybolmasın)
      ws.getColumn(3).numFmt = "@";

      const buffer = await wb.xlsx.writeBuffer();
      const blob = new Blob([buffer], {
        type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
      });
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = "KİŞİ LİSTESİ evrak kontrol.xlsx";
      document.body.appendChild(a);
      a.click();
      a.remove();
      URL.revokeObjectURL(url);
    } catch (err) {
      console.error(err);
      alert("Evrak kontrol listesi oluşturulurken bir hata oluştu.");
    }
  };
  /** İL DIŞI EVRAK KONTROL Word Belgesi */

  const disIlceEvrakModalAc = () => {
    if (!rows || rows.length === 0) {
      alert("Ã–nce Excel dosyasÄ± yÃ¼kleyin.");
      return;
    }
    // YalnÄ±zca Excel'deki kiÅŸilerin ilÃ§elerini tespit et (Tokat ili, Merkez hariÃ§)
    const ilcelerdenGelen = new Set();
    rows.forEach((row) => {
      const ilce = (kayitAlani(row, "ilce") || "").toLocaleUpperCase("tr-TR").trim();
      const il = (kayitAlani(row, "il") || "").toLocaleUpperCase("tr-TR").trim();
      const adres = (kayitAlani(row, "adres") || "").toLocaleUpperCase("tr-TR");
      const tokatli = il === "TOKAT" || adres.includes("TOKAT");
      if (tokatli && ilce && ilce !== "MERKEZ") {
        ilcelerdenGelen.add(ilce);
      }
    });
    if (ilcelerdenGelen.size === 0) {
      alert("Excel'de Tokat iline baÄŸlÄ± merkez dÄ±ÅŸÄ± ilÃ§ede ikamet eden ÅŸahÄ±s bulunamadÄ±.");
      return;
    }
    const tumDisIlceler = [...ilcelerdenGelen].sort((a, b) => a.localeCompare(b, "tr"));
    setMevcutDisIlceler(tumDisIlceler);
    setSeciliDisIlceler([...tumDisIlceler]); // varsayÄ±lan: hepsi seÃ§ili
    setDisIlceEvrakModalAcik(true);
  };

  const disIlceEvrakKontrolWordIndir = async () => {
    if (!rows || rows.length === 0) {
      alert("Ã–nce Excel dosyasÄ± yÃ¼kleyin.");
      return;
    }
    if (seciliDisIlceler.length === 0) {
      alert("En az bir ilÃ§e seÃ§in.");
      return;
    }
    try {
      const disIlceKisiler = rows.filter((row) => {
        const ilce = (kayitAlani(row, "ilce") || "").toLocaleUpperCase("tr-TR").trim();
        const il = (kayitAlani(row, "il") || "").toLocaleUpperCase("tr-TR").trim();
        const adres = (kayitAlani(row, "adres") || "").toLocaleUpperCase("tr-TR");
        // Tokat ili olmalÄ±
        const tokatli = il === "TOKAT" || adres.includes("TOKAT");
        if (!tokatli) return false;
        // SeÃ§ili ilÃ§elerden biri ile eÅŸleÅŸmeli
        return seciliDisIlceler.some((si) =>
          ilce === si ||
          adres.includes(si)
        );
      });

      if (disIlceKisiler.length === 0) {
        alert("SeÃ§ili ilÃ§elerde ÅŸahÄ±s bulunamadÄ±.");
        return;
      }

      const children = [];
      const hucreselMargin = { top: 100, bottom: 100, left: 100, right: 100 };

      disIlceKisiler.forEach((kisi, idx) => {
        const adSoyad = (kayitAlani(kisi, "ad_soyad") || "").toLocaleUpperCase("tr-TR");
        const ilce = (kayitAlani(kisi, "ilce") || "").toLocaleUpperCase("tr-TR");

        if (idx > 0) {
          children.push(new DocxParagraph({ text: "", pageBreakBefore: true }));
        }

        children.push(new DocxParagraph({ text: "", spacing: { after: 1000 } }));

        children.push(new DocxTable({
          width: { size: 100, type: DocxWidthType.PERCENTAGE },
          layout: DocxTableLayout.FIXED,
          rows: [
            new DocxTableRow({
              children: [
                new DocxTableCell({
                  width: { size: 40, type: DocxWidthType.PERCENTAGE },
                  margins: hucreselMargin,
                  verticalAlign: DocxVerticalAlign.CENTER,
                  borders: docxBorderTek,
                  children: [new DocxParagraph({
                    children: [new DocxTextRun({ text: "ÅÃœPHELÄ° ÅAHIS AD SOYAD", bold: true, size: 24, font: "Times New Roman" })]
                  })]
                }),
                new DocxTableCell({
                  width: { size: 60, type: DocxWidthType.PERCENTAGE },
                  margins: hucreselMargin,
                  verticalAlign: DocxVerticalAlign.CENTER,
                  borders: docxBorderTek,
                  children: [new DocxParagraph({
                    alignment: DocxAlignment.CENTER,
                    children: [new DocxTextRun({ text: adSoyad, bold: true, size: 28, font: "Times New Roman", color: "1155cc" })]
                  })]
                })
              ]
            })
          ]
        }));

        if (ilce) {
          children.push(new DocxParagraph({
            spacing: { after: 100 },
            children: [new DocxTextRun({ text: `Ä°LÃ‡E: ${ilce}`, bold: true, size: 20, font: "Times New Roman", color: "7B0000" })]
          }));
        }

        children.push(new DocxParagraph({ text: "", spacing: { after: 600 } }));

        const evraklar = [
          "T.C. KÄ°MLÄ°K KARTI",
          "T.C. KÄ°MLÄ°K KARTI YOK Ä°SE KÄ°MLÄ°K TESPÄ°T TUTANAÄI",
          "MAHKEME KARARI",
          "SAVCILIK GÃ–ZALTI KARARI",
          "Ä°KAMET ARAMA TUTANAÄI",
          "ÃœST ARAMA TUTANAÄI",
          "YAKINLARINA HABER VERME TUTANAÄI",
          "SANIK HAKLARI TUTANAÄI",
          "SAÄLIK RAPORU"
        ];

        const tableRows = [];
        tableRows.push(
          new DocxTableRow({
            children: [
              new DocxTableCell({
                width: { size: 70, type: DocxWidthType.PERCENTAGE },
                margins: hucreselMargin,
                verticalAlign: DocxVerticalAlign.CENTER,
                borders: docxBorderTek,
                children: [new DocxParagraph({
                  children: [new DocxTextRun({ text: "ÅÃœPHELÄ°LER HAKKINDA TAMAMLANACAK EVRAKLAR/Ä°ÅLEMLER", bold: true, size: 20, font: "Times New Roman" })]
                })]
              }),
              new DocxTableCell({
                width: { size: 15, type: DocxWidthType.PERCENTAGE },
                margins: hucreselMargin,
                verticalAlign: DocxVerticalAlign.CENTER,
                borders: docxBorderTek,
                children: [new DocxParagraph({ alignment: DocxAlignment.CENTER, children: [new DocxTextRun({ text: "VAR", bold: true, size: 20, font: "Times New Roman" })] })]
              }),
              new DocxTableCell({
                width: { size: 15, type: DocxWidthType.PERCENTAGE },
                margins: hucreselMargin,
                verticalAlign: DocxVerticalAlign.CENTER,
                borders: docxBorderTek,
                children: [new DocxParagraph({ alignment: DocxAlignment.CENTER, children: [new DocxTextRun({ text: "YOK", bold: true, size: 20, font: "Times New Roman" })] })]
              })
            ]
          })
        );

        evraklar.forEach(evrak => {
          tableRows.push(
            new DocxTableRow({
              children: [
                new DocxTableCell({
                  width: { size: 70, type: DocxWidthType.PERCENTAGE },
                  margins: hucreselMargin,
                  verticalAlign: DocxVerticalAlign.CENTER,
                  borders: docxBorderTek,
                  children: [new DocxParagraph({ children: [new DocxTextRun({ text: evrak, size: 20, font: "Times New Roman" })] })]
                }),
                new DocxTableCell({
                  width: { size: 15, type: DocxWidthType.PERCENTAGE },
                  margins: hucreselMargin,
                  verticalAlign: DocxVerticalAlign.CENTER,
                  borders: docxBorderTek,
                  children: [new DocxParagraph({ text: "" })]
                }),
                new DocxTableCell({
                  width: { size: 15, type: DocxWidthType.PERCENTAGE },
                  margins: hucreselMargin,
                  verticalAlign: DocxVerticalAlign.CENTER,
                  borders: docxBorderTek,
                  children: [new DocxParagraph({ text: "" })]
                })
              ]
            })
          );
        });

        tableRows.push(
          new DocxTableRow({
            children: [
              new DocxTableCell({
                width: { size: 70, type: DocxWidthType.PERCENTAGE },
                margins: hucreselMargin,
                verticalAlign: DocxVerticalAlign.CENTER,
                borders: docxBorderTek,
                children: [new DocxParagraph({ children: [new DocxTextRun({ text: "MATERYALLERÄ°N BULUNDUÄU DELÄ°L TORBASI SERÄ° NUMARASI", size: 20, font: "Times New Roman" })] })]
              }),
              new DocxTableCell({
                columnSpan: 2,
                width: { size: 30, type: DocxWidthType.PERCENTAGE },
                margins: hucreselMargin,
                verticalAlign: DocxVerticalAlign.CENTER,
                borders: docxBorderTek,
                children: [new DocxParagraph({ text: "" })]
              })
            ]
          })
        );

        children.push(new DocxTable({
          width: { size: 100, type: DocxWidthType.PERCENTAGE },
          layout: DocxTableLayout.FIXED,
          rows: tableRows
        }));

        children.push(new DocxParagraph({ text: "", spacing: { after: 200 } }));

        children.push(new DocxTable({
          width: { size: 100, type: DocxWidthType.PERCENTAGE },
          layout: DocxTableLayout.FIXED,
          rows: [
            new DocxTableRow({
              children: [
                new DocxTableCell({
                  margins: { top: 200, bottom: 200, left: 200, right: 200 },
                  verticalAlign: DocxVerticalAlign.CENTER,
                  borders: docxBorderTek,
                  children: [
                    new DocxParagraph({
                      alignment: DocxAlignment.CENTER,
                      children: [
                        new DocxTextRun({ text: "YUKARIDA YAZILI OLAN EVRAKLAR ", bold: true, size: 20, font: "Times New Roman" }),
                        new DocxTextRun({ text: "TAM VE EKSÄ°KSÄ°Z", bold: true, size: 20, underline: {}, font: "Times New Roman" }),
                        new DocxTextRun({ text: " ÅEKÄ°LDE ALINARAK", bold: true, size: 20, font: "Times New Roman" })
                      ]
                    }),
                    new DocxParagraph({
                      alignment: DocxAlignment.CENTER,
                      children: [
                        new DocxTextRun({ text: "TOKAT SÄ°BER SUÃ‡LARLA MÃœCADELE ÅUBE MÃœDÃœRLÃœÄÃœNE TESLÄ°M EDÄ°LECEKTÄ°R.", bold: true, size: 20, font: "Times New Roman" })
                      ]
                    })
                  ]
                })
              ]
            })
          ]
        }));
      });

      const doc = new DocxDocument({
        sections: [{ properties: {}, children }]
      });
      const blob = await DocxPacker.toBlob(doc);
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = "Dis_Ilce_Evrak_Kontrol.docx";
      document.body.appendChild(a);
      a.click();
      a.remove();
      URL.revokeObjectURL(url);
      setDisIlceEvrakModalAcik(false);
    } catch (err) {
      console.error(err);
      alert("DÄ±ÅŸ Ä°lÃ§e evrak kontrol listesi oluÅŸturulurken bir hata oluÅŸtu.");
    }
  };

  const ilDisiEvrakKontrolWordIndir = async () => {
    if (!rows || rows.length === 0) {
      alert("Önce Excel dosyası yükleyin.");
      return;
    }

    try {
      const ilDisiKisiler = rows.filter((row) => {
        const adres = (kayitAlani(row, "adres") || "").toLocaleUpperCase("tr-TR");
        const il = (kayitAlani(row, "il") || "").toLocaleUpperCase("tr-TR").trim();
        
        if (adres.includes("TOKAT")) return false;
        if (adres && !adres.includes("TOKAT")) return true;
        if (il && il !== "TOKAT" && !il.includes("TOKAT")) return true;

        return false;
      });

      if (ilDisiKisiler.length === 0) {
        alert("Excel'de il dışı (Tokat ili hariç) şahıs bulunamadı.");
        return;
      }

      const children = [];
      const hucreselMargin = { top: 100, bottom: 100, left: 100, right: 100 };

      ilDisiKisiler.forEach((kisi, idx) => {
        const adSoyad = (kayitAlani(kisi, "ad_soyad") || "").toLocaleUpperCase("tr-TR");

        if (idx > 0) {
          children.push(new DocxParagraph({
            text: "",
            pageBreakBefore: true
          }));
        }

        children.push(new DocxParagraph({ text: "", spacing: { after: 1000 } }));

        children.push(new DocxTable({
          width: { size: 100, type: DocxWidthType.PERCENTAGE },
          layout: DocxTableLayout.FIXED,
          rows: [
            new DocxTableRow({
              children: [
                new DocxTableCell({
                  width: { size: 40, type: DocxWidthType.PERCENTAGE },
                  margins: hucreselMargin,
                  verticalAlign: DocxVerticalAlign.CENTER,
                  borders: docxBorderTek,
                  children: [new DocxParagraph({
                    children: [new DocxTextRun({ text: "ŞÜPHELİ ŞAHIS AD SOYAD", bold: true, size: 24, font: "Times New Roman" })]
                  })]
                }),
                new DocxTableCell({
                  width: { size: 60, type: DocxWidthType.PERCENTAGE },
                  margins: hucreselMargin,
                  verticalAlign: DocxVerticalAlign.CENTER,
                  borders: docxBorderTek,
                  children: [new DocxParagraph({
                    alignment: DocxAlignment.CENTER,
                    children: [new DocxTextRun({ text: adSoyad, bold: true, size: 28, font: "Times New Roman", color: "1155cc" })]
                  })]
                })
              ]
            })
          ]
        }));

        children.push(new DocxParagraph({ text: "", spacing: { after: 600 } }));

        const evraklar = [
          "T.C. KİMLİK KARTI",
          "T.C. KİMLİK KARTI YOK İSE KİMLİK TESPİT TUTANAĞI",
          "MAHKEME KARARI",
          "SAVCILIK GÖZALTI KARARI",
          "İKAMET ARAMA TUTANAĞI",
          "ÜST ARAMA TUTANAĞI",
          "YAKINLARINA HABER VERME TUTANAĞI",
          "SANIK HAKLARI TUTANAĞI",
          "SAĞLIK RAPORU"
        ];

        const tableRows = [];

        tableRows.push(
          new DocxTableRow({
            children: [
              new DocxTableCell({
                width: { size: 70, type: DocxWidthType.PERCENTAGE },
                margins: hucreselMargin,
                verticalAlign: DocxVerticalAlign.CENTER,
                borders: docxBorderTek,
                children: [new DocxParagraph({
                  children: [new DocxTextRun({ text: "ŞÜPHELİLER HAKKINDA TAMAMLANACAK EVRAKLAR/İŞLEMLER", bold: true, size: 20, font: "Times New Roman" })]
                })]
              }),
              new DocxTableCell({
                width: { size: 15, type: DocxWidthType.PERCENTAGE },
                margins: hucreselMargin,
                verticalAlign: DocxVerticalAlign.CENTER,
                borders: docxBorderTek,
                children: [new DocxParagraph({
                  alignment: DocxAlignment.CENTER,
                  children: [new DocxTextRun({ text: "VAR", bold: true, size: 20, font: "Times New Roman" })]
                })]
              }),
              new DocxTableCell({
                width: { size: 15, type: DocxWidthType.PERCENTAGE },
                margins: hucreselMargin,
                verticalAlign: DocxVerticalAlign.CENTER,
                borders: docxBorderTek,
                children: [new DocxParagraph({
                  alignment: DocxAlignment.CENTER,
                  children: [new DocxTextRun({ text: "YOK", bold: true, size: 20, font: "Times New Roman" })]
                })]
              })
            ]
          })
        );

        evraklar.forEach(evrak => {
          tableRows.push(
            new DocxTableRow({
              children: [
                new DocxTableCell({
                  width: { size: 70, type: DocxWidthType.PERCENTAGE },
                  margins: hucreselMargin,
                  verticalAlign: DocxVerticalAlign.CENTER,
                  borders: docxBorderTek,
                  children: [new DocxParagraph({
                    children: [new DocxTextRun({ text: evrak, size: 20, font: "Times New Roman" })]
                  })]
                }),
                new DocxTableCell({
                  width: { size: 15, type: DocxWidthType.PERCENTAGE },
                  margins: hucreselMargin,
                  verticalAlign: DocxVerticalAlign.CENTER,
                  borders: docxBorderTek,
                  children: [new DocxParagraph({ text: "" })]
                }),
                new DocxTableCell({
                  width: { size: 15, type: DocxWidthType.PERCENTAGE },
                  margins: hucreselMargin,
                  verticalAlign: DocxVerticalAlign.CENTER,
                  borders: docxBorderTek,
                  children: [new DocxParagraph({ text: "" })]
                })
              ]
            })
          );
        });

        tableRows.push(
          new DocxTableRow({
            children: [
              new DocxTableCell({
                width: { size: 70, type: DocxWidthType.PERCENTAGE },
                margins: hucreselMargin,
                verticalAlign: DocxVerticalAlign.CENTER,
                borders: docxBorderTek,
                children: [new DocxParagraph({
                  children: [new DocxTextRun({ text: "MATERYALLERİN BULUNDUĞU DELİL TORBASI SERİ NUMARASI", size: 20, font: "Times New Roman" })]
                })]
              }),
              new DocxTableCell({
                columnSpan: 2,
                width: { size: 30, type: DocxWidthType.PERCENTAGE },
                margins: hucreselMargin,
                verticalAlign: DocxVerticalAlign.CENTER,
                borders: docxBorderTek,
                children: [new DocxParagraph({ text: "" })]
              })
            ]
          })
        );

        children.push(new DocxTable({
          width: { size: 100, type: DocxWidthType.PERCENTAGE },
          layout: DocxTableLayout.FIXED,
          rows: tableRows
        }));
        
        children.push(new DocxParagraph({ text: "", spacing: { after: 200 } }));

        children.push(new DocxTable({
          width: { size: 100, type: DocxWidthType.PERCENTAGE },
          layout: DocxTableLayout.FIXED,
          rows: [
            new DocxTableRow({
              children: [
                new DocxTableCell({
                  margins: { top: 200, bottom: 200, left: 200, right: 200 },
                  verticalAlign: DocxVerticalAlign.CENTER,
                  borders: docxBorderTek,
                  children: [
                    new DocxParagraph({
                      alignment: DocxAlignment.CENTER,
                      children: [
                        new DocxTextRun({ text: "YUKARIDA YAZILI OLAN EVRAKLAR ", bold: true, size: 20, font: "Times New Roman" }),
                        new DocxTextRun({ text: "TAM VE EKSİKSİZ", bold: true, size: 20, underline: {}, font: "Times New Roman" }),
                        new DocxTextRun({ text: " ŞEKİLDE ALINARAK", bold: true, size: 20, font: "Times New Roman" })
                      ]
                    }),
                    new DocxParagraph({
                      alignment: DocxAlignment.CENTER,
                      children: [
                        new DocxTextRun({ text: "TOKAT SİBER SUÇLARLA MÜCADELE ŞUBE MÜDÜRLÜĞÜNE TESLİM EDİLECEKTİR.", bold: true, size: 20, font: "Times New Roman" })
                      ]
                    })
                  ]
                })
              ]
            })
          ]
        }));
      });

      const doc = new DocxDocument({
        sections: [{ properties: {}, children: children }]
      });

      const blob = await DocxPacker.toBlob(doc);
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = "Il_Disi_Evrak_Kontrol.docx";
      document.body.appendChild(a);
      a.click();
      a.remove();
      URL.revokeObjectURL(url);
    } catch (err) {
      console.error(err);
      alert("İl Dışı evrak kontrol listesi oluşturulurken bir hata oluştu.");
    }
  };

  const handleKararTalebiExcelUpload = async (event) => {
    const dosyalar = Array.from(event.target.files || []);
    if (!dosyalar.length) return;
    for (const file of dosyalar) {
      setKararTalebiExcelDosyaAdi(file.name);
      const buffer = await file.arrayBuffer();
      const { jsonRows } = parseExcelArrayBuffer(buffer);
      if (jsonRows.length === 0) continue;

      const satirlarYuklu = jsonRows.map((row, idx) => ({
        id: `kt-satir-${Date.now()}-${idx}-${Math.random().toString(36).slice(2, 5)}`,
        adSoyad: adSoyadIsimNormalSoyisimBuyukYap(kayitAlani(row, "ad_soyad")),
        tckn: kayitAlani(row, "tc_no"),
        anneAdi: kayitAlani(row, "anne_adi"),
        babaAdi: kayitAlani(row, "baba_adi"),
        dogumTarihi: formatTarih(kayitAlani(row, "dogum_tarihi")),
        dogumYeri: kayitAlani(row, "dogum_yeri"),
        cinsiyet: kayitAlani(row, "cinsiyet"),
        adres: kayitAlani(row, "adres"),
        arac: kayitAlani(row, "arac"),
        il: kayitAlani(row, "il"),
        ilce: kayitAlani(row, "ilce")
      })).filter(s => s.adSoyad || s.tckn);

      const excelDosyaNo = jsonRows.map((r) => kayitAlani(r, "savcilik_dosya_numarasi")).find(Boolean) || "";
      const excelSorusturmaNo = jsonRows.map((r) => kayitAlani(r, "sorusturma_sayisi")).find(Boolean) || "";

      const yeniOturum = {
        id: `kt-oturum-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
        dosyaNo: excelDosyaNo.trim() || "Dosyasız",
        sorusturmaNo: excelSorusturmaNo.trim(),
        excelFileName: file.name,
        satirlar: satirlarYuklu
      };

      let hedefId = yeniOturum.id;
      setKararTalebiCokluOturumlar((prev) => {
        const dosyaKey = yeniOturum.dosyaNo.trim();
        const mevcut = prev.find((o) => o.dosyaNo === dosyaKey && dosyaKey && dosyaKey !== "Dosyasız");
        if (mevcut) {
          hedefId = mevcut.id;
          return prev.map((o) =>
            o.id === mevcut.id ? { ...yeniOturum, id: mevcut.id } : o
          );
        }
        return [...prev, yeniOturum];
      });
      setKararTalebiCokluSecim(hedefId);

      if (yeniOturum.sorusturmaNo) {
        setKararTalebiSorusturmaNo(yeniOturum.sorusturmaNo);
      }
    }
    if (event.target) event.target.value = "";
  };

  const handleSigExcelUpload = async (event) => {
    const dosyalar = Array.from(event.target.files || []);
    if (!dosyalar.length) return;
    for (const file of dosyalar) {
      setSigExcelDosyaAdi(file.name);
      const buffer = await file.arrayBuffer();
      const { jsonRows } = parseExcelArrayBuffer(buffer);
      if (jsonRows.length === 0) continue;

      const satirlarYuklu = jsonRows.map((row, idx) => ({
        id: `sig-satir-${Date.now()}-${idx}-${Math.random().toString(36).slice(2, 5)}`,
        adSoyad: adSoyadIsimNormalSoyisimBuyukYap(kayitAlani(row, "ad_soyad")),
        tckn: kayitAlani(row, "tc_no"),
        anneAdi: kayitAlani(row, "anne_adi"),
        babaAdi: kayitAlani(row, "baba_adi"),
        dogumTarihi: formatTarih(kayitAlani(row, "dogum_tarihi")),
        dogumYeri: kayitAlani(row, "dogum_yeri"),
        cinsiyet: kayitAlani(row, "cinsiyet"),
        adres: kayitAlani(row, "adres"),
        arac: kayitAlani(row, "arac"),
        il: kayitAlani(row, "il"),
        ilce: kayitAlani(row, "ilce")
      })).filter(s => s.adSoyad || s.tckn);

      const excelDosyaNo = jsonRows.map((r) => kayitAlani(r, "savcilik_dosya_numarasi")).find(Boolean) || "";
      const excelSorusturmaNo = jsonRows.map((r) => kayitAlani(r, "sorusturma_sayisi")).find(Boolean) || "";

      const yeniOturum = {
        id: `sig-oturum-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
        dosyaNo: excelDosyaNo.trim() || "Dosyasız",
        sorusturmaNo: excelSorusturmaNo.trim(),
        excelFileName: file.name,
        satirlar: satirlarYuklu
      };

      let hedefId = yeniOturum.id;
      setSigCokluOturumlar((prev) => {
        const dosyaKey = yeniOturum.dosyaNo.trim();
        const mevcut = prev.find((o) => o.dosyaNo === dosyaKey && dosyaKey && dosyaKey !== "Dosyasız");
        if (mevcut) {
          hedefId = mevcut.id;
          return prev.map((o) =>
            o.id === mevcut.id ? { ...yeniOturum, id: mevcut.id } : o
          );
        }
        return [...prev, yeniOturum];
      });
      setSigCokluSecim(hedefId);

      if (yeniOturum.sorusturmaNo) {
        setSigSorusturmaNo(yeniOturum.sorusturmaNo);
      }
    }
    if (event.target) event.target.value = "";
  };

  useEffect(() => {
    const operasyonState = kutuphaneStateOperasyonKoduNormalizeEt(OPERASYON_KUTUPHANE_KEY);
    setOperasyonKutuphane(Array.isArray(operasyonState.records) ? operasyonState.records : []);
    setOperasyonKutuphaneVersiyon(operasyonState.version);
    const mahkemeState = kutuphaneStateOperasyonKoduNormalizeEt(MAHKEME_KUTUPHANE_KEY);
    setMahkemeKutuphane(Array.isArray(mahkemeState.records) ? mahkemeState.records : []);
    setMahkemeKutuphaneVersiyon(mahkemeState.version);
    const sFormuState = kutuphaneStateOperasyonKoduNormalizeEt(S_FORMU_KUTUPHANE_KEY);
    setSFormuKutuphane(sFormuKutuphaneOrnekKayitla(sFormuState.records));
    setSFormuKutuphaneVersiyon(sFormuState.version);
    setSFormuEslemeleri(sFormuEslemeleriOku());
  }, []);

  useEffect(() => {
    if (!genelIstatistikExcelKayitHazirRef.current) {
      genelIstatistikExcelKayitHazirRef.current = true;
      return;
    }
    if (genelIstatistikAgdanGeliyorRef.current) {
      genelIstatistikAgdanGeliyorRef.current = false;
      return;
    }

    // YARIŞ KOŞULUNU ÖNLEME: İlk render'da boş array'in sunucuya ezilmesini engelle
    if (!genelIstatistikExcelSatirlari || genelIstatistikExcelSatirlari.length === 0) return;

    try {
      genelIstatistikExcelSatirlariYaz(genelIstatistikExcelSatirlari);
    } catch {
      /* localStorage erişimi reddedildi - sessiz geç */
    }
  }, [genelIstatistikExcelSatirlari]);

  useEffect(() => {
    if (!genelIstatistikTabloDuzenlemeKayitHazirRef.current) {
      genelIstatistikTabloDuzenlemeKayitHazirRef.current = true;
      return;
    }
    if (genelIstatistikAgdanGeliyorRef.current) {
      genelIstatistikAgdanGeliyorRef.current = false;
      return;
    }

    // YARIŞ KOŞULUNU ÖNLEME: İlk render'da boş nesnenin sunucuyu ezmesini engelle
    if (!genelIstatistikTabloDuzenlemeleri ||
        (!genelIstatistikTabloDuzenlemeleri.silinenAnahtarlar?.length &&
         !Object.keys(genelIstatistikTabloDuzenlemeleri.guncellenenler || {}).length)) {
      return;
    }

    try {
      genelIstatistikTabloDuzenlemeleriYaz(genelIstatistikTabloDuzenlemeleri);
    } catch {
      /* localStorage erişimi reddedildi - sessiz geç */
    }
  }, [genelIstatistikTabloDuzenlemeleri]);

  useEffect(() => {
    const handleStorage = (e) => {
      if (e.key === OPERASYON_KUTUPHANE_KEY) {
        const state = kutuphaneStateOperasyonKoduNormalizeEt(OPERASYON_KUTUPHANE_KEY);
        setOperasyonKutuphane(state.records);
        setOperasyonKutuphaneVersiyon(state.version);
      }
      if (e.key === MAHKEME_KUTUPHANE_KEY) {
        const state = kutuphaneStateOperasyonKoduNormalizeEt(MAHKEME_KUTUPHANE_KEY);
        setMahkemeKutuphane(state.records);
        setMahkemeKutuphaneVersiyon(state.version);
      }
      if (e.key === S_FORMU_KUTUPHANE_KEY) {
        const state = kutuphaneStateOperasyonKoduNormalizeEt(S_FORMU_KUTUPHANE_KEY);
        setSFormuKutuphane(sFormuKutuphaneOrnekKayitla(state.records));
        setSFormuKutuphaneVersiyon(state.version);
      }
      if (e.key === S_FORMU_ESLESME_KEY) {
        setSFormuEslemeleri(sFormuEslemeleriOku());
      }
      // Genel istatistik: her anahtar bağımsız işlenir.
      if (e.key === SYNC_ANAHTAR_GENEL_AKTARIM) {
        genelIstatistikAgdanGeliyorRef.current = true;
      }
      if (e.key === SYNC_ANAHTAR_GENEL_DUZENLEME) {
        genelIstatistikAgdanGeliyorRef.current = true;
        setGenelIstatistikTabloDuzenlemeleri(genelIstatistikTabloDuzenlemeleriOku());
      }
      if (e.key === SYNC_ANAHTAR_GENEL_EXCEL) {
        genelIstatistikAgdanGeliyorRef.current = true;
        setGenelIstatistikExcelSatirlari(genelIstatistikExcelSatirlariOku());
      }
      if (e.key === "tokat_ozel_kullanicilar") {
        try {
          const liste = ozelKullanicilariOku();
          setOzelKullanicilar(liste);
          const ad = localStorage.getItem("tokat_sync_kullanici_adi");
          if (ad?.trim()) {
            setAdminMi(oturumDurumunuYenile(ad, liste));
          }
        } catch (err) {
          console.error(err);
        }
      }
      if (e.key === "tokat_yetki_ayarlari") {
        setYetkiAyarlariState(getYetkiAyarlari());
      }
      // Gerçek zamanlı canlı düzenleme — Operasyon / Mahkeme
      if (e.key === "aktif_operasyon_edit_state_v1" && e.newValue) {
        try {
          const uzak = JSON.parse(e.newValue);
          const benimKullanici = localStorage.getItem("tokat_sync_kullanici_adi") || "";
          // Aynı kişiden gelen güncellemeyi uygulama
          if (uzak.kullanici && uzak.kullanici === benimKullanici) return;
          // Sadece aynı operasyon/mahkeme dosyasını açıkken uygula
          if (uzak.seciliKutuphaneId && uzak.seciliKutuphaneId === seciliKutuphaneIdRef.current) {
            canliGuncellemeGeliyorRef.current = true;
            if (Array.isArray(uzak.satirlar)) {
              if (uzak.mahkemeSayfasi) {
                setMahkemeSatirlari(uzak.satirlar);
              } else {
                setOperasyonSatirlari(uzak.satirlar);
              }
            }
            if (uzak.aktifDosyaNo !== undefined) setAktifDosyaNo(uzak.aktifDosyaNo);
            if (uzak.aktifSucNo !== undefined) setAktifSucNo(uzak.aktifSucNo);
            setTimeout(() => { canliGuncellemeGeliyorRef.current = false; }, 50);
          }
        } catch { /* yok */ }
      }
      // Gerçek zamanlı canlı düzenleme — S Formu
      if (e.key === "aktif_sformu_edit_state_v1" && e.newValue) {
        try {
          const uzak = JSON.parse(e.newValue);
          const benimKullanici = localStorage.getItem("tokat_sync_kullanici_adi") || "";
          if (uzak.kullanici && uzak.kullanici === benimKullanici) return;
          if (uzak.seciliSFormuId && uzak.seciliSFormuId === seciliSFormuId) {
            canliGuncellemeGeliyorRef.current = true;
            if (uzak.aktifSFormu && typeof uzak.aktifSFormu === "object") {
              setAktifSFormu((prev) => ({ ...prev, ...uzak.aktifSFormu }));
            }
            setTimeout(() => { canliGuncellemeGeliyorRef.current = false; }, 50);
          }
        } catch { /* yok */ }
      }
    };
    window.addEventListener("storage", handleStorage);
    return () => window.removeEventListener("storage", handleStorage);
  }, []);

  // ── Canlı düzenleme yayını — Operasyon / Mahkeme ──────────────────────────
  // Kullanıcı düzenleme yaparken (kaydetmeden) diğer ekranlara anlık yayınlar.
  useEffect(() => {
    if (canliGuncellemeGeliyorRef.current) return; // Ağdan gelen güncelleme — yayınlama
    if (!seciliKutuphaneId) return;
    const kullanici = localStorage.getItem("tokat_sync_kullanici_adi") || "";
    const veri = {
      kullanici,
      seciliKutuphaneId,
      mahkemeSayfasi: !!mahkemeDurumuSayfasi,
      satirlar: aktifSatirlar,
      aktifDosyaNo,
      aktifSucNo,
      zaman: Date.now()
    };
    const timer = setTimeout(() => {
      try {
        localStorage.setItem("aktif_operasyon_edit_state_v1", JSON.stringify(veri));
      } catch { /* localStorage dolu olabilir */ }
    }, 300);
    return () => clearTimeout(timer);
  // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [seciliKutuphaneId, aktifSatirlar, aktifDosyaNo, aktifSucNo]);

  // ── Canlı düzenleme yayını — S Formu ──────────────────────────────────────
  useEffect(() => {
    if (canliGuncellemeGeliyorRef.current) return;
    if (!seciliSFormuId || sFormuOrnekFormuMu(seciliSFormuId)) return;
    const kullanici = localStorage.getItem("tokat_sync_kullanici_adi") || "";
    const veri = {
      kullanici,
      seciliSFormuId,
      aktifSFormu,
      zaman: Date.now()
    };
    const timer = setTimeout(() => {
      try {
        localStorage.setItem("aktif_sformu_edit_state_v1", JSON.stringify(veri));
      } catch { /* localStorage dolu olabilir */ }
    }, 300);
    return () => clearTimeout(timer);
  // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [seciliSFormuId, aktifSFormu]);

  // Genel İstatistik sayfası açılınca ağdan gelen en güncel veriyi yükle
  useEffect(() => {
    if (aktifMenu !== "baglanti_analizi") return;
    genelIstatistikVerileriniYereldenYenile();
    genelIstatistikSunucudanYukle();
  }, [aktifMenu, genelIstatistikVerileriniYereldenYenile, genelIstatistikSunucudanYukle]);

  // WebSocket sunucu güncelleme tetikleyicisi
  useEffect(() => {
    const yenile = () => {
      if (aktifMenu === "baglanti_analizi") {
        genelIstatistikSunucudanYukle();
      }
    };
    window.addEventListener("tokat-sync-genel-istatistik-guncellendi", yenile);
    return () => window.removeEventListener("tokat-sync-genel-istatistik-guncellendi", yenile);
  }, [aktifMenu, genelIstatistikSunucudanYukle]);

  // ── Genel İstatistik Tablosu Sığdırma ──────────────────────────────────────
  // Tabloyu x ekseninde ekrana sığdırmak için padding ve font boyutunu dinamik ayarlar.
  useEffect(() => {
    if (aktifMenu !== "baglanti_analizi") return;

    const tabloDis = document.querySelector(".genelIstatistikTabloDis");
    const tablo = document.querySelector(".genelIstatistikTablo");
    if (!tabloDis || !tablo) return;

    let calisiyor = false;
    let sonGenislik = 0;
    let rafId = null;

    const sigdir = () => {
      if (calisiyor) return;
      const containerGenisligi = tabloDis.clientWidth;
      if (!containerGenisligi) return;
      // Genişlik değişmediyse veya fark 4 pikselden azsa DOM'a dokunma (sonsuz döngüyü önler)
      if (Math.abs(containerGenisligi - sonGenislik) < 4) return;
      sonGenislik = containerGenisligi;
      calisiyor = true;

      try {
        tablo.style.setProperty("--istatistik-font-size", "");
        tablo.style.setProperty("--istatistik-header-font-size", "");
        tablo.style.setProperty("--istatistik-padding", "");
        tablo.classList.remove(
          "tablo-shrink-padding",
          "tablo-shrink-font-1",
          "tablo-shrink-font-2",
          "tablo-shrink-font-3"
        );

        let tabloGenisligi = tablo.scrollWidth;
        if (tabloGenisligi <= containerGenisligi) return;

        // 1. Aşama: Boşlukları (padding) daralt
        tablo.classList.add("tablo-shrink-padding");
        tabloGenisligi = tablo.scrollWidth;
        if (tabloGenisligi <= containerGenisligi) return;

        // 2. Aşama: Kademeli olarak font boyutlarını (puntosunu) düşür
        const fontSiniflari = ["tablo-shrink-font-1", "tablo-shrink-font-2", "tablo-shrink-font-3"];
        for (const sinif of fontSiniflari) {
          tablo.classList.add(sinif);
          tabloGenisligi = tablo.scrollWidth;
          if (tabloGenisligi <= containerGenisligi) return;
        }

        // 3. Aşama: Hala sığmadıysa, dinamik oranla font boyutunu hesapla
        if (tabloGenisligi > containerGenisligi) {
          const oran = containerGenisligi / tabloGenisligi;
          const yeniFontPx = Math.max(7, Math.floor(13 * oran));
          tablo.style.setProperty("--istatistik-font-size", `${yeniFontPx}px`);
          tablo.style.setProperty("--istatistik-header-font-size", `${Math.max(6, yeniFontPx - 1)}px`);
          tablo.style.setProperty("--istatistik-padding", "2px 1px");
        }
      } finally {
        setTimeout(() => {
          calisiyor = false;
        }, 150);
      }
    };

    let debounceTimer = null;
    const planla = () => {
      if (debounceTimer) clearTimeout(debounceTimer);
      debounceTimer = setTimeout(() => {
        rafId = requestAnimationFrame(sigdir);
      }, 120);
    };

    const observer = new ResizeObserver(() => {
      planla();
    });

    observer.observe(tabloDis);
    planla();

    return () => {
      if (debounceTimer) clearTimeout(debounceTimer);
      if (rafId) cancelAnimationFrame(rafId);
      observer.disconnect();
    };
  }, [aktifMenu, genelIstatistikGosterimSatirlari, genelIstatistikTabloSatirlari]);

  // Operasyon kütüphanesi güncellendiğinde aktif oturum verilerini otomatik güncelle
  useEffect(() => {
    if (!seciliOperasyonKutuphaneId) return;
    const kayit = operasyonKutuphane.find((k) => k.id === seciliOperasyonKutuphaneId);
    if (!kayit) return;

    const yeniOturum = kutuphaneKaydindanOturumMeta(kayit);
    const dosyaKey = metin(yeniOturum.dosyaNo);

    setOperasyonCokluOturumlar((prev) => {
      const mevcut = prev.find((o) => o.dosyaNo === dosyaKey && dosyaKey && dosyaKey !== "Dosyasız");
      if (mevcut) {
        const hazirSatirlar = cokluDosyaOturumSatirlariniHazirla(yeniOturum.satirlar || [], mevcut.id);
        if (JSON.stringify(mevcut.satirlar) !== JSON.stringify(hazirSatirlar) || mevcut.dosyaNo !== yeniOturum.dosyaNo) {
          if (operasyonCokluSecim === mevcut.id || !operasyonCokluSecim) {
            setTimeout(() => setOperasyonSatirlari(hazirSatirlar), 0);
          }
          return prev.map((o) => o.id === mevcut.id ? { ...mevcut, ...yeniOturum, satirlar: hazirSatirlar } : o);
        }
        return prev;
      } else {
        const oturum = yeniCokluDosyaOturumu(yeniOturum);
        if (prev.length === 0) {
          setTimeout(() => setOperasyonSatirlari(oturum.satirlar || []), 0);
        }
        return [...prev, oturum];
      }
    });
  }, [operasyonKutuphane, seciliOperasyonKutuphaneId, operasyonCokluSecim]);

  // Mahkeme kütüphanesi güncellendiğinde aktif oturum verilerini otomatik güncelle
  useEffect(() => {
    if (!seciliMahkemeKutuphaneId) return;
    const kayit = mahkemeKutuphane.find((k) => k.id === seciliMahkemeKutuphaneId);
    if (!kayit) return;

    const yeniOturum = kutuphaneKaydindanOturumMeta(kayit);
    const dosyaKey = metin(yeniOturum.dosyaNo);

    setMahkemeCokluOturumlar((prev) => {
      const mevcut = prev.find((o) => o.dosyaNo === dosyaKey && dosyaKey && dosyaKey !== "Dosyasız");
      if (mevcut) {
        const hazirSatirlar = cokluDosyaOturumSatirlariniHazirla(yeniOturum.satirlar || [], mevcut.id);
        if (JSON.stringify(mevcut.satirlar) !== JSON.stringify(hazirSatirlar) || mevcut.dosyaNo !== yeniOturum.dosyaNo) {
          if (mahkemeCokluSecim === mevcut.id || !mahkemeCokluSecim) {
            setTimeout(() => setMahkemeSatirlari(hazirSatirlar), 0);
          }
          return prev.map((o) => o.id === mevcut.id ? { ...mevcut, ...yeniOturum, satirlar: hazirSatirlar } : o);
        }
        return prev;
      } else {
        const oturum = yeniCokluDosyaOturumu(yeniOturum);
        if (prev.length === 0) {
          setTimeout(() => setMahkemeSatirlari(oturum.satirlar || []), 0);
        }
        return [...prev, oturum];
      }
    });
  }, [mahkemeKutuphane, seciliMahkemeKutuphaneId, mahkemeCokluSecim]);

  // S-Formu kütüphanesi güncellendiğinde aktif form verilerini otomatik güncelle
  useEffect(() => {
    if (!seciliSFormuId || sFormuOrnekFormuMu(seciliSFormuId)) return;
    const kayit = sFormuKutuphane.find((k) => k.id === seciliSFormuId);
    if (!kayit) return;

    const buroKaynak = (sFormuEslemeleri?.operasyonYapanBuroAmirligi?.kaynak) || "OPERASYON";
    const opKayit = kayit.kaynakOperasyonId
      ? operasyonKutuphane.find((k) => k.id === kayit.kaynakOperasyonId)
      : null;
    const buroAlanlar =
      opKayit && buroKaynak === "OPERASYON"
        ? sFormuOperasyonBuroOperasyonKaydindan(opKayit)
        : sFormuOperasyonBuroAlanlariniHazirla(sFormuBuroKisaltmalariListele(kayit));

    const guncellenmisForm = {
      ...yeniSFormu(),
      ...kayit,
      id: kayit.id,
      cmkTedbirleri: { ...sFormuCmkBaslangic(), ...(kayit.cmkTedbirleri || {}) },
      sahisListesi: sFormuSahisListesiSirala(kayit.sahisListesi),
      ...buroAlanlar
    };

    setAktifSFormu((prev) => {
      if (JSON.stringify(prev) !== JSON.stringify(guncellenmisForm)) {
        if (opKayit) {
          setTimeout(() => setSFormuKaynakOperasyonSecimi(opKayit.id), 0);
        }
        return guncellenmisForm;
      }
      return prev;
    });
  }, [sFormuKutuphane, seciliSFormuId, sFormuEslemeleri, operasyonKutuphane]);

  useEffect(() => {
    sFormuEslemeleriYaz(sFormuEslemeleri);
  }, [sFormuEslemeleri]);

  useEffect(() => {
    let iptal = false;
    tumSFormuPdfArsivKayitlari()
      .then((kayitlar) => {
        if (!iptal) setSFormuPdfArsivi(kayitlar);
      })
      .catch(() => {
        if (!iptal) setSFormuPdfArsivi([]);
      });
    return () => {
      iptal = true;
    };
  }, []);

  useEffect(() => {
    if (!mahkemeDurumuSayfasi) return;
    if (mahkemeCokluOturumlar.length > 0) return;
    if (mahkemeSatirlari.length > 0) return;
    let kaynak = null;
    if (operasyonCokluOturumlar.length === 1) {
      const s = operasyonCokluOturumlar[0]?.satirlar;
      if (Array.isArray(s) && s.length > 0) kaynak = s;
    } else if (operasyonCokluOturumlar.length === 0 && operasyonSatirlari.length > 0) {
      kaynak = operasyonSatirlari;
    }
    if (!kaynak?.length) return;
    setMahkemeSatirlari(operasyonSatirlariniMahkemeyeCevir(kaynak));
  }, [
    mahkemeDurumuSayfasi,
    mahkemeCokluOturumlar.length,
    mahkemeSatirlari.length,
    operasyonCokluOturumlar,
    operasyonSatirlari,
    setMahkemeSatirlari
  ]);

  const handleOperasyonExcelUpload = async (event) => {
    const dosyalar = Array.from(event.target.files || []);
    if (!dosyalar.length) return;
    for (const file of dosyalar) {
      await handleOperasyonExcelDosyasiIsle(file);
    }
    if (event.target) event.target.value = "";
  };

  const handleOperasyonExcelDosyasiIsle = async (file) => {
    if (!file) return;
    const buffer = await file.arrayBuffer();
    const { jsonRows, kolonlar } = parseExcelArrayBuffer(buffer);
    if (jsonRows.length === 0) {
      alert("Excelde veri bulunamadı.");
      return;
    }
    const adaylar = {
      siraNo: ["s.n", "sn", "sira no", "sıra no", "sira_no"],
      tckn: ["tckn", "tc kimlik no", "tc kimlik numarasi", "tc_no"],
      adSoyad: ["adi soyadi", "adı soyadı", "ad soyad", "ad_soyad"],
      dogumTarihi: ["dogum tarihi", "doğum tarihi", "dogum_tarihi"],
      meslek: ["meslek", "mesleği", "meslegi"],
      yakalamaDurumu: ["yakalanma durumu", "yakalama durumu", "yakalanma durumu"],
      sucNo: ["suç no", "suc no", "suç_no", "suc_no"],
      aramaAdresi: ["arama adresi", "aranan yerin adresi", "adres"],
      savcilikDosyaNumarasi: ["savcilik-dosya numarasi", "savcilik dosya numarasi", "savcilik-dosya numarası"],
      ilIciDisi: ["il ici/il disi", "il içi/il dıı", "il ici il disi"],
      il: ["adres ili", "adres il", "yakalandığı ili", "yakalandigi ili"],
      ilce: ["adres ilcesi", "adres ilçesi", "adres ilce", "yakalandığı ilçesi", "yakalandigi ilce"],
      telefon: ["telefon"],
      simKart: ["sim kart", "simkart"],
      laptop: ["laptop"],
      tablet: ["tablet"],
      hardDisk: ["hard disk", "harddisk"],
      flashBellek: ["flash bellek", "flashbellek"],
      hafizaKarti: ["hafiza karti", "hafıza kartı"],
      tufek: ["tüfek", "tufek"],
      tabanca: ["tabanca", "silah"],
      fisek: ["fişek", "fisek", "mermi"],
      paraMiktari: ["para miktarı", "para miktari", "para", "nakit", "miktar"],
      paraBirimi: ["para birimi", "döviz", "doviz", "birim"],
      diger: ["diger", "dier"]
    };
    const normalizeToHeader = {};
    const normalizedHeaders = [];
    kolonlar.forEach((kolon) => {
      const n = normalizeKey(kolon);
      normalizeToHeader[n] = kolon;
      normalizedHeaders.push([n, kolon]);
    });
    const operasyonExcelKolonAtla = (nh, alanKodu) => {
      if (nh.includes("tck") && nh.includes("135")) return true;
      if (alanKodu === "yakalamaDurumu" && nh.includes("tck") && nh.includes("135")) return true;
      if (alanKodu === "il" || alanKodu === "ilce") {
        if (nh === "il" || nh === "ilce") return true;
        if (nh.includes("nufus") || nh.includes("nko")) return true;
        if (!nh.includes("adres") && !nh.includes("yakaland")) return true;
      }
      return false;
    };
    const eslesme = {};
    Object.keys(adaylar).forEach((kod) => {
      const adayListe = adaylar[kod];
      let bulunan = adayListe
        .map((a) => normalizeToHeader[normalizeKey(a)])
        .find((kolon) => kolon && !operasyonExcelKolonAtla(normalizeKey(kolon), kod));
      if (!bulunan) {
        for (const a of adayListe) {
          const na = normalizeKey(a);
          if (na.length < 4) continue;
          const esnek = normalizedHeaders.find(
            ([nh]) =>
              !operasyonExcelKolonAtla(nh, kod) && (nh.includes(na) || na.includes(nh))
          );
          if (esnek) {
            bulunan = esnek[1];
            break;
          }
        }
      }
      eslesme[kod] = bulunan || "";
    });
    const oku = (row, kod) => (eslesme[kod] ? metin(row?.[eslesme[kod]]) : "");
    const mapDurum = (ham) => {
      const t = metin(ham).toLocaleUpperCase("tr-TR");
      if (mahkemeDurumuSayfasi) {
        return "";
      }
      if (!t) return "FİRAR";
      if (t === "BELİRSİZ" || t === "BELIRSIZ") return "FİRAR";
      return t;
    };
    const ilIciDisiBelirle = (ilHam, ilIciDisiHam) => {
      if (mahkemeDurumuSayfasi) return "";
      const ilNorm = metin(ilHam).toLocaleUpperCase("tr-TR");
      if (ilNorm.includes("TOKAT")) return "İL İÇİ";
      if (metin(ilIciDisiHam)) return metin(ilIciDisiHam);
      return "İL DIŞI";
    };
    const segbisIlBelirle = (ilHam) => {
      const ilMetni = metin(ilHam);
      if (!ilMetni) return "";
      return ilMetni.toLocaleUpperCase("tr-TR").includes("TOKAT") ? ilMetni : "";
    };
    const yeniSatirlar = jsonRows.map((row, i) => {
      const sn = Number(oku(row, "siraNo"));
      const aramaAdresi = oku(row, "aramaAdresi");
      const yakalamaDurumuHam = operasyonKaynakYakalamaDurumu({
        yakalamaDurumu: metin(oku(row, "yakalamaDurumu"))
      });
      const mahkemeOzelDurum = mahkemeOzelDurumuYakalamaDurumundan(yakalamaDurumuHam);
      const ilHam = oku(row, "il");
      const il = mahkemeDurumuSayfasi ? segbisIlBelirle(ilHam) : ilHam;
      const ilce = mahkemeDurumuSayfasi ? mahkemeOzelDurum : oku(row, "ilce");
      return {
        ...yeniOperasyonSatiri(i + 1),
        siraNo: Number.isFinite(sn) && sn > 0 ? sn : i + 1,
        tckn: oku(row, "tckn"),
        adSoyad: adSoyadIsimNormalSoyisimBuyukYap(oku(row, "adSoyad")),
        yakalamaDurumu: mahkemeDurumuSayfasi
          ? mahkemeOzelDurum
            ? "İŞLEM YAPILMADI"
            : ""
          : mapDurum(oku(row, "yakalamaDurumu")),
        aramaAdresi,
        savcilikDosyaNumarasi: oku(row, "savcilikDosyaNumarasi"),
        ilIciDisi: ilIciDisiBelirle(ilHam, oku(row, "ilIciDisi")),
        il,
        ilce,
        telefon: "",
        simKart: "",
        laptop: "",
        tablet: "",
        hardDisk: "",
        flashBellek: "",
        hafizaKarti: "",
        tufek: "",
        tabanca: "",
        fisek: "",
        paraMiktariTl: "",
        paraMiktariUsd: "",
        usdAktif: false,
        paraBirimi: "TL",
        diger: "",
        dogumTarihi: formatTarih(oku(row, "dogumTarihi")),
        meslek: oku(row, "meslek")
      };
    });
    const satirlarYuklu = yeniSatirlar.map((satir) => ({
      ...satir,
      adSoyad: adSoyadIsimNormalSoyisimBuyukYap(satir.adSoyad)
    }));
    const excelDosyaNo =
      satirlarYuklu.map((s) => metin(s.savcilikDosyaNumarasi)).find(Boolean) || "";
    const excelSucNo = jsonRows.map((row) => metin(oku(row, "sucNo"))).find(Boolean) || "";
    cokluDosyaOturumEkle({
      dosyaNo: excelDosyaNo || metin(aktifDosyaNo),
      sucNo: excelSucNo || metin(aktifSucNo),
      operasyonTarihi: "",
      ssmNo: ssmNoFormatla(aktifSsmNo),
      excelFileName: file.name,
      satirlar: satirlarYuklu
    });
    if (mahkemeDurumuSayfasi) {
      setMahkemeDurumuSecenekleri((prev) => {
        const set = new Set(prev);
        yeniSatirlar.forEach((s) => {
          if (s.yakalamaDurumu && s.yakalamaDurumu !== "BELİRSİZ" && s.yakalamaDurumu !== "BELIRSIZ") {
            set.add(s.yakalamaDurumu);
          }
        });
        return mahkemeDurumlariniSirala(Array.from(set));
      });
    } else {
      setYakalamaDurumuSecenekleri((prev) => {
        const set = new Set(prev);
        yeniSatirlar.forEach((s) => {
          if (s.yakalamaDurumu && s.yakalamaDurumu !== "BELİRSİZ" && s.yakalamaDurumu !== "BELIRSIZ") {
            set.add(s.yakalamaDurumu);
          }
        });
        return Array.from(set);
      });
    }
  };

  const operasyonAktifFormKayitEngelli = () => {
    if (mahkemeDurumuSayfasi) return false;
    const eksik = operasyonExcelDisiZorunluEksikler({
      operasyonTarihi: aktifOperasyonTarihi,
      ssmNo: aktifSsmNo,
      sucMaddesi: aktifSucMaddesi,
      operasyonSekli: aktifOperasyonSekli,
      sucSubeBurosu: aktifSucSubeBurosu,
      istatistigeDahilEdilenBurosu: aktifIstatistigeDahilEdilenBurosu
    });
    return operasyonExcelDisiKayitUyari(eksik, { dosyaEtiketi: metin(aktifDosyaNo) });
  };

  const operasyonOturumListesiKayitEngelli = (oturumlar) => {
    if (mahkemeDurumuSayfasi || !oturumlar?.length) return false;
    const ortakAlanlar = new Set([
      "Suç Maddesi",
      "Operasyon Şekli",
      "Suç Şube Bürosu",
      "İstatistiğe Dahil Edilen Büro"
    ]);
    const ortakSadece = operasyonExcelDisiZorunluEksikler({
      operasyonTarihi: "—",
      ssmNo: aktifSsmNo,
      sucMaddesi: aktifSucMaddesi,
      operasyonSekli: aktifOperasyonSekli,
      sucSubeBurosu: aktifSucSubeBurosu,
      istatistigeDahilEdilenBurosu: aktifIstatistigeDahilEdilenBurosu
    }).filter((a) => ortakAlanlar.has(a));
    if (operasyonExcelDisiKayitUyari(ortakSadece)) return true;

    const oturumEksikleri = [];
    for (const o of oturumlar) {
      const per = operasyonExcelDisiZorunluEksikler({
        operasyonTarihi: o.operasyonTarihi,
        ssmNo: o.ssmNo,
        sucMaddesi: aktifSucMaddesi,
        operasyonSekli: aktifOperasyonSekli,
        sucSubeBurosu: aktifSucSubeBurosu,
        istatistigeDahilEdilenBurosu: aktifIstatistigeDahilEdilenBurosu
      }).filter((a) => !ortakAlanlar.has(a));
      if (per.length) {
        oturumEksikleri.push({ dosyaNo: metin(o.dosyaNo) || "Dosyasız", eksik: per });
      }
    }
    if (!oturumEksikleri.length) return false;
    const metinListe = oturumEksikleri
      .map(({ dosyaNo, eksik }) => `• ${dosyaNo}: ${eksik.join(", ")}`)
      .join("\n");
    alert(
      `Excel satırları yüklendi; her dosya için eksik alanları doldurun:\n\n${metinListe}`
    );
    return true;
  };

  /** Operasyon/Mahkeme kaydında başka kullanıcı aynı dosyayı düzenliyorsa çakışma diyaloğu. */
  const kutuphaneKayitCakismaOnayIste = useCallback(
    ({ kutuphaneId, dosyaNo }) => {
      const takipSayfasi =
        aktifMenu === "bankacilik_nakit" || aktifMenu === "mahkeme_durumu_takip";
      if (!takipSayfasi) return Promise.resolve(true);

      const baska = baskaKullaniciAyniTakipDosyasiniDuzenliyorMu({
        kutuphaneId,
        dosyaNo,
        mahkemeMi: mahkemeDurumuSayfasi
      });
      if (!baska) return Promise.resolve(true);

      return new Promise((resolve) => {
        const resolveWrapper = (karar) => {
          syncCakismaResolveRef.current = null;
          setKaydetKaynakliCakismaDialog(false);
          setSyncCakismaDialog(null);
          resolve(karar === "kaydet");
        };
        syncCakismaResolveRef.current = resolveWrapper;
        setKaydetKaynakliCakismaDialog(true);
        setSyncCakismaDialog({
          mesaj: { sonGuncelleyen: baska, sonGuncellemeZamani: null },
          resolve: resolveWrapper
        });
      });
    },
    [aktifMenu, mahkemeDurumuSayfasi]
  );

  /** Word/Excel «Farklı Kaydet» — her zaman yeni kütüphane kaydı. */
  const operasyonKutuphaneFarkliKaydet = () => {
    if (operasyonSatirlariSirali.length === 0) {
      alert("Kaydedilecek veri bulunamadı.");
      return;
    }
    const dosyaNo = metin(aktifDosyaNo);
    if (!dosyaNo) {
      alert("Farklı kaydetmek için Dosya No zorunlu.");
      return;
    }
    if (operasyonAktifFormKayitEngelli()) return;
    operasyonKutuphaneFarkliKaydetDevam(dosyaNo);
  };

  const operasyonKutuphaneFarkliKaydetDevam = (dosyaNo) => {
    const kayit = {
      id: `${dosyaNo}__${Date.now()}`,
      dosyaNo,
      sucNo: metin(aktifSucNo),
      sucMaddesi: cokluSecimDizisiniMetneCevir(aktifSucMaddesi),
      sucSubeBurosu: cokluSecimDizisiniMetneCevir(aktifSucSubeBurosu),
      istatistigeDahilEdilenBurosu: cokluSecimDizisiniMetneCevir(aktifIstatistigeDahilEdilenBurosu),
      genelIstatistikteDahil: !!aktifGenelIstatistikteDahil,
      operasyonSekli: metin(aktifOperasyonSekli),
      operasyonTarihi: metin(aktifOperasyonTarihi),
      ssmOperasyonNo: ssmNoFormatla(aktifSsmNo),
      kayitEtiketi: aktifKayitEtiketi,
      kayitTarihi: new Date().toISOString(),
      kaydeden: localStorage.getItem("tokat_sync_kullanici_adi") || "Bilinmiyor",
      satirlar: aktifSatirlar,
      kolonGenislikleri: { ...operasyonKolonGenislikleri },
      ekKolonlar: [...operasyonEkKolonlar],
      gizliKolonAnahtarlari: [...aktifGizliKolonAnahtarlari],
      tabloKapsayiciGenisligiPx: aktifTabloKapsayiciGenisligiPx
    };
    const guncel = [kayit, ...aktifKutuphane];
    try {
      const anlik = kutuphaneStateOku(aktifKutuphaneStorageKey);
      const yeniVersion = kutuphaneStateYaz(aktifKutuphaneStorageKey, guncel, anlik.version);
      setAktifKutuphaneVersiyon(yeniVersion);
    } catch {
      alert("Kütüphane kaydı yerel depoya yazılamadı.");
      return;
    }
    setAktifKutuphane(guncel);
    setSeciliKutuphaneId(kayit.id);
    let istatistikBilgi = "";
    // Genel İstatistiğe aktarım yalnızca S-Formu üzerinden manuel yapılır.
    alert(`Farklı kaydedildi — yeni kayıt: ${dosyaNo}${istatistikBilgi}`);
  };

  /** Word/Excel «Kaydet» — seçili kütüphane kaydının üzerine yazar. */
  const operasyonKutuphaneKaydet = () => {
    const secili = aktifKutuphane.find((k) => k.id === seciliKutuphaneId);
    if (!secili) {
      alert(
        "Kaydetmek için kütüphaneden bir kayıt seçin. İlk kez kayıt için Farklı Kaydet kullanın."
      );
      return;
    }
    if (operasyonSatirlariSirali.length === 0) {
      alert("Kaydedilecek veri bulunamadı.");
      return;
    }
    if (operasyonAktifFormKayitEngelli()) return;
    const dosyaNo = metin(aktifDosyaNo) || secili.dosyaNo;
    kutuphaneKayitCakismaOnayIste({ kutuphaneId: seciliKutuphaneId, dosyaNo }).then((devam) => {
      if (!devam) return;
      operasyonKutuphaneKaydetDevam(secili, dosyaNo);
    });
  };

  const operasyonKutuphaneKaydetDevam = (secili, dosyaNo) => {
    const guncelKayit = {
      ...secili,
      dosyaNo,
      sucNo: metin(aktifSucNo),
      sucMaddesi: cokluSecimDizisiniMetneCevir(aktifSucMaddesi),
      sucSubeBurosu: cokluSecimDizisiniMetneCevir(aktifSucSubeBurosu),
      istatistigeDahilEdilenBurosu: cokluSecimDizisiniMetneCevir(aktifIstatistigeDahilEdilenBurosu),
      genelIstatistikteDahil: !!aktifGenelIstatistikteDahil,
      operasyonSekli: metin(aktifOperasyonSekli),
      operasyonTarihi: metin(aktifOperasyonTarihi),
      ssmOperasyonNo: ssmNoFormatla(aktifSsmNo),
      kayitEtiketi: aktifKayitEtiketi,
      kayitTarihi: new Date().toISOString(),
      kaydeden: localStorage.getItem("tokat_sync_kullanici_adi") || "Bilinmiyor",
      satirlar: aktifSatirlar,
      kolonGenislikleri: { ...operasyonKolonGenislikleri },
      ekKolonlar: [...operasyonEkKolonlar],
      gizliKolonAnahtarlari: [...aktifGizliKolonAnahtarlari],
      tabloKapsayiciGenisligiPx: aktifTabloKapsayiciGenisligiPx
    };
    const guncel = aktifKutuphane.map((k) => (k.id === secili.id ? guncelKayit : k));
    try {
      const anlik = kutuphaneStateOku(aktifKutuphaneStorageKey);
      const yeniVersion = kutuphaneStateYaz(aktifKutuphaneStorageKey, guncel, anlik.version);
      setAktifKutuphaneVersiyon(yeniVersion);
    } catch {
      alert("Kayıt depoya yazılamadı.");
      return;
    }
    setAktifKutuphane(guncel);
    let istatistikBilgi = "";
    // Genel İstatistiğe aktarım yalnızca S-Formu üzerinden manuel yapılır.
    alert(`Kaydedildi: ${dosyaNo}${istatistikBilgi}`);
  };

  const kutuphaneKaydiDosyaNoIleBul = (liste, dosyaNo) => {
    const anahtar = metin(dosyaNo).trim().toLocaleUpperCase("tr-TR");
    if (!anahtar || anahtar === "DOSYASIZ") return null;
    return (
      liste.find((k) => metin(k.dosyaNo).trim().toLocaleUpperCase("tr-TR") === anahtar) || null
    );
  };

  const kutuphaneKaydiFromOturum = (oturum, mevcutKayit = null) => {
    const dosyaNo = metin(oturum.dosyaNo).trim() || "Dosyasız";
    const satirlar = (oturum.satirlar || []).map((satir) => ({
      ...satir,
      adSoyad: adSoyadIsimNormalSoyisimBuyukYap(satir.adSoyad)
    }));
    return {
      id: mevcutKayit?.id || `${dosyaNo}__${Date.now()}`,
      dosyaNo,
      sucNo: metin(oturum.sucNo) || mevcutKayit?.sucNo || "",
      sucMaddesi: mevcutKayit?.sucMaddesi ?? cokluSecimDizisiniMetneCevir(aktifSucMaddesi),
      sucSubeBurosu: mevcutKayit?.sucSubeBurosu ?? cokluSecimDizisiniMetneCevir(aktifSucSubeBurosu),
      istatistigeDahilEdilenBurosu:
        mevcutKayit?.istatistigeDahilEdilenBurosu ??
        cokluSecimDizisiniMetneCevir(aktifIstatistigeDahilEdilenBurosu),
      genelIstatistikteDahil: mevcutKayit?.genelIstatistikteDahil ?? !!aktifGenelIstatistikteDahil,
      operasyonSekli: mevcutKayit?.operasyonSekli ?? metin(aktifOperasyonSekli),
      operasyonTarihi: metin(oturum.operasyonTarihi) || mevcutKayit?.operasyonTarihi || "",
      ssmOperasyonNo: ssmNoFormatla(oturum.ssmNo || mevcutKayit?.ssmOperasyonNo || aktifSsmNo),
      kayitEtiketi: mevcutKayit?.kayitEtiketi ?? aktifKayitEtiketi,
      kayitTarihi: new Date().toISOString(),
      kaydeden: localStorage.getItem("tokat_sync_kullanici_adi") || "Bilinmiyor",
      satirlar,
      kolonGenislikleri: { ...operasyonKolonGenislikleri },
      ekKolonlar: [...operasyonEkKolonlar],
      gizliKolonAnahtarlari: [...aktifGizliKolonAnahtarlari],
      tabloKapsayiciGenisligiPx: aktifTabloKapsayiciGenisligiPx
    };
  };

  const operasyonTabloVerileriniKaydet = () => {
    const tumuModu =
      takipCokluSecim === COKLU_DOSYA_TUMU && takipCokluOturumlar.length > 0;

    let oturumlarKaynak = [...takipCokluOturumlar];

    if (takipCokluSecim && takipCokluSecim !== COKLU_DOSYA_TUMU) {
      oturumlarKaynak = oturumlarKaynak.map((o) =>
        o.id === takipCokluSecim
          ? cokluDosyaOturumMetaGuncelle(o, {
              satirlar: aktifSatirlar,
              dosyaNo: metin(aktifDosyaNo),
              sucNo: metin(aktifSucNo),
              operasyonTarihi: metin(aktifOperasyonTarihi),
              ssmNo: ssmNoFormatla(aktifSsmNo),
              excelFileName: aktifExcelDosyaAdi
            })
          : o
      );
    } else if (!tumuModu && takipCokluOturumlar.length === 0) {
      if (aktifSatirlar.length === 0) {
        alert("Kaydedilecek veri bulunamadı.");
        return;
      }
      const dosyaNo = metin(aktifDosyaNo);
      if (!dosyaNo) {
        alert("Kaydetmek için Dosya No girin.");
        return;
      }
      oturumlarKaynak = [
        {
          dosyaNo,
          sucNo: metin(aktifSucNo),
          operasyonTarihi: metin(aktifOperasyonTarihi),
          ssmNo: aktifSsmNo,
          satirlar: aktifSatirlar
        }
      ];
    }

    const kaydedilecek = tumuModu
      ? oturumlarKaynak.filter((o) => (o.satirlar || []).length > 0)
      : oturumlarKaynak
          .filter((o) => (takipCokluSecim ? o.id === takipCokluSecim : true))
          .filter((o) => (o.satirlar || []).length > 0);

    if (!kaydedilecek.length) {
      alert("Kaydedilecek veri bulunamadı.");
      return;
    }

    for (const o of kaydedilecek) {
      if (!metin(o.dosyaNo).trim() || metin(o.dosyaNo).trim() === "Dosyasız") {
        alert("Her dosya için geçerli bir savcılık dosya numarası gerekli.");
        return;
      }
    }

    if (tumuModu) {
      if (operasyonOturumListesiKayitEngelli(kaydedilecek)) return;
    } else if (operasyonAktifFormKayitEngelli()) {
      return;
    }

    let cakismaKullanici = null;
    for (const o of kaydedilecek) {
      const baska = baskaKullaniciAyniTakipDosyasiniDuzenliyorMu({
        kutuphaneId: kutuphaneKaydiDosyaNoIleBul(aktifKutuphane, o.dosyaNo)?.id || "",
        dosyaNo: o.dosyaNo,
        mahkemeMi: mahkemeDurumuSayfasi
      });
      if (baska) {
        cakismaKullanici = baska;
        break;
      }
    }
    if (cakismaKullanici) {
      kutuphaneKayitCakismaOnayIste({
        kutuphaneId: seciliKutuphaneId,
        dosyaNo: kaydedilecek[0]?.dosyaNo
      }).then((devam) => {
        if (!devam) return;
        operasyonTabloVerileriniKaydetDevam(kaydedilecek, oturumlarKaynak, tumuModu);
      });
      return;
    }

    operasyonTabloVerileriniKaydetDevam(kaydedilecek, oturumlarKaynak, tumuModu);
  };

  const operasyonTabloVerileriniKaydetDevam = (kaydedilecek, oturumlarKaynak, tumuModu) => {
    let guncelKutuphane = [...aktifKutuphane];
    let yeniSay = 0;
    let guncellenenSay = 0;
    let istatistikYansiyan = 0;

    kaydedilecek.forEach((oturum) => {
      const mevcut = kutuphaneKaydiDosyaNoIleBul(guncelKutuphane, oturum.dosyaNo);
      const kayit = kutuphaneKaydiFromOturum(oturum, mevcut);
      if (mevcut) {
        guncelKutuphane = guncelKutuphane.map((k) => (k.id === mevcut.id ? kayit : k));
        guncellenenSay += 1;
      } else {
        guncelKutuphane = [kayit, ...guncelKutuphane];
        yeniSay += 1;
      }
      // Genel İstatistiğe aktarım yalnızca S-Formu üzerinden manuel yapılır.
      // if (kayit.genelIstatistikteDahil !== false) {
      //   if (genelIstatistikOperasyonKaydiniArsiveEkle(kayit, { sessiz: true })) istatistikYansiyan += 1;
      // }
    });

    try {
      const anlik = kutuphaneStateOku(aktifKutuphaneStorageKey);
      const yeniVersion = kutuphaneStateYaz(aktifKutuphaneStorageKey, guncelKutuphane, anlik.version);
      setAktifKutuphaneVersiyon(yeniVersion);
    } catch {
      alert("Kütüphane kaydı yerel depoya yazılamadı.");
      return;
    }

    if (takipCokluOturumlar.length > 0) {
      setTakipCokluOturumlar(oturumlarKaynak);
    }

    setAktifKutuphane(guncelKutuphane);

    const istatistikBilgi =
      istatistikYansiyan > 0
        ? ` · Genel İstatistik: ${istatistikYansiyan} kayıt yansıtıldı.`
        : "";

    if (tumuModu) {
      alert(
        `${kaydedilecek.length} dosya kaydedildi (${guncellenenSay} üzerine yazıldı${yeniSay > 0 ? `, ${yeniSay} yeni` : ""}).${istatistikBilgi}`
      );
      return;
    }

    const tekDosya = metin(kaydedilecek[0]?.dosyaNo);
    alert(
      (guncellenenSay > 0
        ? `Tablo kaydedildi: ${tekDosya}`
        : `Tablo verileri kütüphaneye kaydedildi: ${tekDosya}`) + istatistikBilgi
    );
  };

  const kutuphaneKayitSatirlariHazirla = (kayit) =>
    Array.isArray(kayit?.satirlar) && kayit.satirlar.length > 0
      ? kayit.satirlar.map((satir) => ({
          ...satir,
          adSoyad: adSoyadIsimNormalSoyisimBuyukYap(satir.adSoyad)
        }))
      : [];

  const kutuphaneKaydindanOturumMeta = (kayit) => ({
    dosyaNo: kayit.dosyaNo || "",
    ssmNo: kayit.ssmOperasyonNo || "",
    sucNo: kayit.sucNo || "",
    operasyonTarihi: kayit.operasyonTarihi || "",
    excelFileName: `Kütüphane · ${kayit.dosyaNo || kayit.id}`,
    satirlar: kutuphaneKayitSatirlariHazirla(kayit)
  });

  const kutuphaneKayitFormAlanlariniUygula = (kayit) => {
    setAktifSucMaddesi(cokluSecimDegeriniDiziyeCevir(kayit.sucMaddesi || ""));
    setAktifSucSubeBurosu(cokluSecimDegeriniDiziyeCevir(kayit.sucSubeBurosu || ""));
    setAktifIstatistigeDahilEdilenBurosu(cokluSecimDegeriniDiziyeCevir(kayit.istatistigeDahilEdilenBurosu || ""));
    setAktifGenelIstatistikteDahil(kayit.genelIstatistikteDahil !== false);
    setAktifOperasyonSekli(kayit.operasyonSekli || "");
  };

  const kutuphaneKayitTabloAyarlariniUygula = (kayit) => {
    if (kayit.kolonGenislikleri && typeof kayit.kolonGenislikleri === "object" && !Array.isArray(kayit.kolonGenislikleri)) {
      setOperasyonKolonGenislikleri(kayit.kolonGenislikleri);
      try {
        localStorage.setItem(
          OPERASYON_KOLON_GENISLIK_STORAGE_KEY,
          JSON.stringify(kayit.kolonGenislikleri)
        );
      } catch {
        /* */
      }
    }
    if (Array.isArray(kayit.ekKolonlar)) {
      setOperasyonEkKolonlar(kayit.ekKolonlar);
      try {
        localStorage.setItem(OPERASYON_EK_KOLON_STORAGE_KEY, JSON.stringify(kayit.ekKolonlar));
      } catch {
        /* */
      }
    }
    if (Array.isArray(kayit.gizliKolonAnahtarlari)) {
      setAktifGizliKolonAnahtarlari(kayit.gizliKolonAnahtarlari);
      try {
        localStorage.setItem(aktifGizliKolonStorageKey, JSON.stringify(kayit.gizliKolonAnahtarlari));
      } catch {
        /* */
      }
    }
    if (kayit.tabloKapsayiciGenisligiPx != null && Number.isFinite(Number(kayit.tabloKapsayiciGenisligiPx))) {
      const px = Math.round(Number(kayit.tabloKapsayiciGenisligiPx));
      if (px >= OPERASYON_TABLO_KAPSAYICI_MIN_GENISLIK) {
        setAktifTabloKapsayiciGenisligiPx(px);
        try {
          localStorage.setItem(aktifTabloKapsayiciStorageKey, String(px));
        } catch {
          /* */
        }
      }
    }
  };

  const operasyonKutuphaneYukle = () => {
    const kayit = aktifKutuphane.find((k) => k.id === seciliKutuphaneId);
    if (!kayit) {
      alert("Önce kütüphaneden bir kayıt seçin.");
      return;
    }
    kutuphaneKayitTabloAyarlariniUygula(kayit);
    kutuphaneKayitFormAlanlariniUygula(kayit);
    cokluDosyaOturumEkle(kutuphaneKaydindanOturumMeta(kayit));
  };

  const operasyonKutuphaneDisaAktar = () => {
    const onEk = mahkemeDurumuSayfasi ? "mahkeme-kutuphane" : "operasyon-kutuphane";
    const secili = aktifKutuphane.find((k) => k.id === seciliKutuphaneId);
    kutuphaneDisaAktarIndir(
      aktifKutuphaneStorageKey,
      aktifKutuphane,
      {
        kayitEtiketi: secili?.kayitEtiketi || aktifKayitEtiketi,
        dosyaNo: secili?.dosyaNo || metin(aktifDosyaNo) || "Tüm Kayıtlar",
        kayitTarihi: secili?.kayitTarihi || new Date().toISOString()
      },
      onEk
    );
    alert(
      aktifKutuphane.length === 0
        ? "Kütüphane boş; yine de boş bir yedek dosyası indirildi. Kayıtları başka bilgisayara taşımak için dolu kütüphaneden Dışa Aktar kullanın."
        : `${aktifKutuphane.length} kayıt JSON dosyasına aktarıldı. Bu dosyayı başka bilgisayarda İçe Aktar ile yükleyebilirsiniz.`
    );
  };

  const operasyonKutuphaneIceAktar = async (dosya) => {
    if (!dosya) return;
    let parsed;
    try {
      parsed = JSON.parse(await dosya.text());
    } catch {
      alert("Geçersiz JSON dosyası. Kütüphane yedek dosyasını seçin.");
      return;
    }
    const { records, anahtar } = kutuphaneIceAktarKayitlariAyikla(parsed);
    if (!records || records.length === 0) {
      alert("Dosyada içe aktarılacak kayıt bulunamadı.");
      return;
    }
    if (anahtar && anahtar !== aktifKutuphaneStorageKey) {
      const turEtiket =
        anahtar === MAHKEME_KUTUPHANE_KEY
          ? "mahkeme"
          : anahtar === OPERASYON_KUTUPHANE_KEY
            ? "operasyon"
            : anahtar;
      const mevcutTur = mahkemeDurumuSayfasi ? "mahkeme" : "operasyon";
      const onay = window.confirm(
        `Bu dosya ${turEtiket} kütüphanesinden. Şu an ${mevcutTur} sayfasındasınız. Kayıtlar yine de birleştirilsin mi?`
      );
      if (!onay) return;
    }
    const { birlesik, yeniSayi, guncellenen } = kutuphaneKayitlariniBirlestir(aktifKutuphane, records);
    try {
      const anlik = kutuphaneStateOku(aktifKutuphaneStorageKey);
      const yeniVersion = kutuphaneStateYaz(aktifKutuphaneStorageKey, birlesik, anlik.version);
      setAktifKutuphaneVersiyon(yeniVersion);
    } catch {
      alert("Kütüphane yerel depoya yazılamadı.");
      return;
    }
    setAktifKutuphane(birlesik);
    if (birlesik.length > 0 && !seciliKutuphaneId) {
      setSeciliKutuphaneId(birlesik[0].id);
    }
    const syncEk =
      syncBagliMi
        ? " Ağ senkronu açıksa diğer bilgisayarlar da güncellenecektir."
        : " Ağ paylaşımı için ana bilgisayarda Programi-Baslat.bat çalıştırıp aynı adresi (http://…:5181) kullanın veya Dışa Aktar dosyasını taşıyın.";
    alert(
      `İçe aktarma tamam: ${records.length} kayıt okundu (${yeniSayi} yeni, ${guncellenen} güncellendi). Toplam ${birlesik.length} kayıt.${syncEk}`
    );
  };

  const cokluDosyaDialogAc = useCallback((kaynak = "kutuphane") => {
    setEsZamanliDialogKaynak(kaynak);
    setEsZamanliSecimler(new Set());
    setEsZamanliDialogAcik(true);
  }, []);

  const cokluDosyaDialogKapat = useCallback(() => {
    setEsZamanliDialogAcik(false);
    setEsZamanliSecimler(new Set());
    setEsZamanliDialogKaynak("kutuphane");
  }, []);

  const cokluDosyaDialogKayitlari = useMemo(() => {
    if (mahkemeDurumuSayfasi && esZamanliDialogKaynak === "operasyon") {
      const gorulen = new Set();
      return operasyonKutuphane.filter((k) => {
        if (k.kayitEtiketi && k.kayitEtiketi !== "OPERASYON") return false;
        if (gorulen.has(k.id)) return false;
        gorulen.add(k.id);
        return true;
      });
    }
    return aktifKutuphane;
  }, [mahkemeDurumuSayfasi, esZamanliDialogKaynak, operasyonKutuphane, aktifKutuphane]);

  const cokluDosyaSavcilikRenkHaritasi = useMemo(
    () => kutuphaneSavcilikRenkHaritasiOlustur(cokluDosyaDialogKayitlari),
    [cokluDosyaDialogKayitlari]
  );

  /** Kütüphaneden seçilen kayıtları aynı sayfada dosya sekmelerine ekler. */
  const kutuphanedenCokluSayfayaEkle = () => {
    if (esZamanliSecimler.size === 0) {
      alert("En az bir kayıt seçin.");
      return;
    }
    const secilenIdler = [...esZamanliSecimler];
    const kaynakListe =
      mahkemeDurumuSayfasi && esZamanliDialogKaynak === "operasyon"
        ? operasyonKutuphane
        : aktifKutuphane;

    if (mahkemeDurumuSayfasi && esZamanliDialogKaynak === "operasyon") {
      const kayitlar = secilenIdler
        .map((id) => kaynakListe.find((k) => k.id === id))
        .filter((k) => k && (k.kayitEtiketi === "OPERASYON" || !k.kayitEtiketi));
      cokluDosyaDialogKapat();
      mahkemeOperasyonlariYukle(kayitlar);
      return;
    }

    cokluDosyaMevcutOturumuKaydet();
    let sonOturumId = "";
    setTakipCokluOturumlar((prev) => {
      let liste = [...prev];
      secilenIdler.forEach((kid) => {
        const kayit = kaynakListe.find((k) => k.id === kid);
        if (!kayit) return;
        const oturum = yeniCokluDosyaOturumu(kutuphaneKaydindanOturumMeta(kayit));
        const dosyaKey = metin(oturum.dosyaNo);
        const mevcut = liste.find((o) => o.dosyaNo === dosyaKey && dosyaKey && dosyaKey !== "Dosyasız");
        if (mevcut) {
          const hazirSatirlar = cokluDosyaOturumSatirlariniHazirla(oturum.satirlar, mevcut.id);
          liste = liste.map((o) =>
            o.id === mevcut.id ? { ...oturum, id: mevcut.id, satirlar: hazirSatirlar } : o
          );
          sonOturumId = mevcut.id;
        } else {
          liste.push(oturum);
          sonOturumId = oturum.id;
        }
      });
      return cokluDosyaOturumlarSatirIdleriniHazirla(liste);
    });
    cokluDosyaDialogKapat();
    if (secilenIdler.length >= 2) {
      setTakipCokluSecim(COKLU_DOSYA_TUMU);
      alert(`${secilenIdler.length} kayıt aynı sayfada birleştirildi. «Tümü» görünümündesiniz.`);
      return;
    }
    const kayit = kaynakListe.find((k) => k.id === secilenIdler[0]);
    if (!kayit) return;
    setSeciliKutuphaneId(kayit.id);
    kutuphaneKayitTabloAyarlariniUygula(kayit);
    kutuphaneKayitFormAlanlariniUygula(kayit);
    setTakipCokluSecim(sonOturumId);
    cokluDosyaOturumYukle({
      ...yeniCokluDosyaOturumu(kutuphaneKaydindanOturumMeta(kayit)),
      id: sonOturumId
    });
  };

  const mahkemeOperasyonKaydiFormAlanlariniUygula = (kayit) => {
    if (!kayit) return;
    setMahkemeDosyaNo(kayit.dosyaNo || "");
    setMahkemeSucNo(kayit.sucNo || "");
    setMahkemeOperasyonTarihi(kayit.operasyonTarihi || "");
    setMahkemeOperasyonSsmNo(kayit.ssmOperasyonNo || "");
    setMahkemeOperasyonSekli(kayit.operasyonSekli || "");
    setMahkemeSucMaddesi(cokluSecimDegeriniDiziyeCevir(kayit.sucMaddesi));
    setMahkemeSucSubeBurosu(cokluSecimDegeriniDiziyeCevir(kayit.sucSubeBurosu));
    setMahkemeIstatistigeDahilEdilenBurosu(
      cokluSecimDegeriniDiziyeCevir(kayit.istatistigeDahilEdilenBurosu)
    );
    setMahkemeGenelIstatistikteDahil(!!kayit.genelIstatistikteDahil);
  };

  const mahkemeOperasyonKutuphaneKayitlari = useMemo(() => {
    const gorulen = new Set();
    return operasyonKutuphane.filter((k) => {
      if (k.kayitEtiketi && k.kayitEtiketi !== "OPERASYON") return false;
      if (gorulen.has(k.id)) return false;
      gorulen.add(k.id);
      return true;
    });
  }, [operasyonKutuphane]);

  /** Kütüphane yerine ekranda açık operasyon satırlarını kullan (kaydedilmemiş düzenlemeler dahil). */
  const operasyonKayitCanliSatirlari = useCallback(
    (kayit) => {
      if (!kayit) return [];
      const kayitId = kayit.id;
      const dosyaNoNorm = String(kayit.dosyaNo ?? "")
        .trim()
        .toLocaleLowerCase("tr-TR");
      const opDosyaNorm = String(operasyonDosyaNo ?? "")
        .trim()
        .toLocaleLowerCase("tr-TR");
      const dosyaEslesir = dosyaNoNorm && dosyaNoNorm === opDosyaNorm;
      const kayitSecili = kayitId && seciliOperasyonKutuphaneId === kayitId;

      const cokluSatirlariBul = () => {
        if (operasyonCokluOturumlar.length === 0) return null;
        if (operasyonCokluOturumlar.length === 1) {
          const s = operasyonCokluOturumlar[0]?.satirlar;
          return Array.isArray(s) && s.length > 0 ? s : null;
        }
        const eslesen = operasyonCokluOturumlar.find(
          (o) =>
            String(o.dosyaNo ?? "").trim().toLocaleLowerCase("tr-TR") === dosyaNoNorm
        );
        if (eslesen?.satirlar?.length) return eslesen.satirlar;
        return null;
      };

      if (kayitSecili || dosyaEslesir) {
        const coklu = cokluSatirlariBul();
        if (coklu) return coklu;
        if (operasyonSatirlari.length > 0) return operasyonSatirlari;
      }

      return Array.isArray(kayit.satirlar) ? kayit.satirlar : [];
    },
    [
      operasyonDosyaNo,
      seciliOperasyonKutuphaneId,
      operasyonCokluOturumlar,
      operasyonSatirlari
    ]
  );

  const mahkemeOperasyonlariYukle = (kayitlarGirdi) => {
    const kayitlarHam = (Array.isArray(kayitlarGirdi) ? kayitlarGirdi : []).filter(
      (k) => k && (k.kayitEtiketi === "OPERASYON" || !k.kayitEtiketi)
    );
    const kayitlar = kayitlarHam.map((k) => ({
      ...k,
      satirlar: operasyonKayitCanliSatirlari(k)
    }));
    if (kayitlar.length === 0) {
      alert("En az bir operasyon dosyası seçin.");
      return;
    }
    const bosSatirli = kayitlar.filter(
      (k) => !Array.isArray(k.satirlar) || k.satirlar.length === 0
    );
    if (bosSatirli.length > 0) {
      alert(
        `Satır verisi olmayan dosya: ${bosSatirli.map((k) => k.dosyaNo || "Dosyasız").join(", ")}`
      );
      return;
    }
    const mevcutVar =
      mahkemeSatirlari.length > 0 || mahkemeCokluOturumlar.length > 0;
    if (
      mevcutVar &&
      !window.confirm(
        `Mevcut mahkeme takibi (${mahkemeCokluOturumlar.length > 0 ? mahkemeCokluOturumlar.length + " dosya" : mahkemeSatirlari.length + " satır"}), seçilen operasyon verileriyle birleştirilecek veya güncellenecek. Devam edilsin mi?`
      )
    ) {
      return;
    }
    cokluDosyaMevcutOturumuKaydet();
    if (mahkemeSatirlari.length > 0 && mahkemeCokluOturumlar.length === 0) {
      setMahkemeSatirlari([]);
    }
    let sonOturumId = "";
    setMahkemeCokluOturumlar((prev) => {
      const birlesik = mahkemeKayitlariOturumlaraEkle(prev, kayitlar);
      sonOturumId = birlesik.sonOturumId;
      return birlesik.liste;
    });
    mahkemeOperasyonKaydiFormAlanlariniUygula(kayitlar[0]);
    setMahkemeOperasyonSecimleri(new Set());
    if (kayitlar.length >= 2) {
      setMahkemeSatirlari([]);
      setMahkemeCokluSecim(COKLU_DOSYA_TUMU);
      alert(
        `${kayitlar.length} operasyon dosyası eş zamanlı takibe eklendi. Üstteki «Tümü» sekmesinden tüm şahısları görebilirsiniz.`
      );
      return;
    }
    const kayit = kayitlar[0];
    const hedefId =
      sonOturumId || yeniCokluDosyaOturumu(operasyonKaydindanMahkemeOturumMeta(kayit)).id;
    setMahkemeCokluSecim(hedefId);
    cokluDosyaOturumYukle({
      ...yeniCokluDosyaOturumu(operasyonKaydindanMahkemeOturumMeta(kayit)),
      id: hedefId
    });
    alert("Operasyon verileri mahkeme takibine yüklendi.");
  };

  /** URL ?op=ID parametresine göre otomatik yükleme (eş zamanlı pencere açılışı) */
  useEffect(() => {
    const opId = urlOpIdRef.current;
    if (!opId || urlAutoYuklendi.current) return;
    const kayit = operasyonKutuphane.find((k) => k.id === opId);
    if (!kayit) return;
    urlAutoYuklendi.current = true;
    // Menüyü operasyon takip'e aç ve kaydı yükle
    setAktifMenu("operasyon_takip");
    setSeciliOperasyonKutuphaneId(opId);
    // State setter sırası nedeniyle setTimeout kullanıyoruz
    setTimeout(() => {
      setAktifDosyaNo(kayit.dosyaNo || "");
      setAktifSucNo(kayit.sucNo || "");
      setAktifSucMaddesi(cokluSecimDegeriniDiziyeCevir(kayit.sucMaddesi || ""));
      setAktifSucSubeBurosu(cokluSecimDegeriniDiziyeCevir(kayit.sucSubeBurosu || ""));
      setAktifIstatistigeDahilEdilenBurosu(cokluSecimDegeriniDiziyeCevir(kayit.istatistigeDahilEdilenBurosu || ""));
      setAktifGenelIstatistikteDahil(kayit.genelIstatistikteDahil !== false);
      setAktifOperasyonSekli(kayit.operasyonSekli || "");
      setAktifOperasyonTarihi(kayit.operasyonTarihi || "");
      setAktifSsmNo(operasyonAdiKoduYazimGovdesi(kayit.ssmOperasyonNo || ""));
      setAktifSatirlar(
        Array.isArray(kayit.satirlar) && kayit.satirlar.length > 0
          ? kayit.satirlar.map((s) => ({ ...s, adSoyad: adSoyadIsimNormalSoyisimBuyukYap(s.adSoyad) }))
          : []
      );
    }, 0);
  }, [operasyonKutuphane]); // eslint-disable-line react-hooks/exhaustive-deps

  /** Eş Zamanlı Operasyon seçim dialogu — pencerelerde aç */
  const esZamanliPencereleriAc = () => {
    if (esZamanliSecimler.size === 0) {
      alert("En az bir kayıt seçin.");
      return;
    }
    esZamanliSecimler.forEach((id) => {
      const menu = mahkemeDurumuSayfasi ? "mahkeme_durumu_takip" : "bankacilik_nakit";
      const url = `${window.location.origin}${window.location.pathname}?menu=${encodeURIComponent(menu)}&op=${encodeURIComponent(id)}`;
      window.open(url, `tokat-op-${id}`, "noopener");
    });
    setEsZamanliDialogAcik(false);
    setEsZamanliSecimler(new Set());
  };

  const evrakKaydiAc = () => {
    if (!seciliEvrakKaydi) {
      alert("Önce evrak kaydı seçin.");
      return;
    }
    const [kaynak, id] = seciliEvrakKaydi.split("::");
    const liste = kaynak === "MAHKEME" ? mahkemeKutuphane : operasyonKutuphane;
    const kayit = liste.find((k) => k.id === id);
    if (!kayit) {
      alert("Seçili evrak kaydı bulunamadı.");
      return;
    }

    if (kaynak === "MAHKEME") {
      setMahkemeDosyaNo(kayit.dosyaNo || "");
      setMahkemeSucNo(kayit.sucNo || "");
      setMahkemeSucMaddesi(cokluSecimDegeriniDiziyeCevir(kayit.sucMaddesi || ""));
      setMahkemeSucSubeBurosu(cokluSecimDegeriniDiziyeCevir(kayit.sucSubeBurosu || ""));
      setMahkemeIstatistigeDahilEdilenBurosu(cokluSecimDegeriniDiziyeCevir(kayit.istatistigeDahilEdilenBurosu || ""));
      setMahkemeGenelIstatistikteDahil(kayit.genelIstatistikteDahil !== false);
      setMahkemeOperasyonSekli(kayit.operasyonSekli || "");
      setMahkemeOperasyonTarihi(kayit.operasyonTarihi || "");
      setMahkemeOperasyonSsmNo(operasyonAdiKoduYazimGovdesi(kayit.ssmOperasyonNo || ""));
    } else {
      setOperasyonDosyaNo(kayit.dosyaNo || "");
      setOperasyonSucNo(kayit.sucNo || "");
      setOperasyonSucMaddesi(cokluSecimDegeriniDiziyeCevir(kayit.sucMaddesi || ""));
      setOperasyonSucSubeBurosu(cokluSecimDegeriniDiziyeCevir(kayit.sucSubeBurosu || ""));
      setOperasyonIstatistigeDahilEdilenBurosu(cokluSecimDegeriniDiziyeCevir(kayit.istatistigeDahilEdilenBurosu || ""));
      setOperasyonGenelIstatistikteDahil(kayit.genelIstatistikteDahil !== false);
      setOperasyonSekli(kayit.operasyonSekli || "");
      setOperasyonTarihi(kayit.operasyonTarihi || "");
      setOperasyonSsmNo(operasyonAdiKoduYazimGovdesi(kayit.ssmOperasyonNo || ""));
    }
    if (
      kayit.kolonGenislikleri &&
      typeof kayit.kolonGenislikleri === "object" &&
      !Array.isArray(kayit.kolonGenislikleri)
    ) {
      setOperasyonKolonGenislikleri(kayit.kolonGenislikleri);
      try {
        localStorage.setItem(OPERASYON_KOLON_GENISLIK_STORAGE_KEY, JSON.stringify(kayit.kolonGenislikleri));
      } catch {
        /* */
      }
    }
    if (Array.isArray(kayit.ekKolonlar)) {
      setOperasyonEkKolonlar(kayit.ekKolonlar);
      try {
        localStorage.setItem(OPERASYON_EK_KOLON_STORAGE_KEY, JSON.stringify(kayit.ekKolonlar));
      } catch {
        /* */
      }
    }
    if (Array.isArray(kayit.gizliKolonAnahtarlari)) {
      const setGizliKolonlar =
        kaynak === "MAHKEME" ? setMahkemeGizliKolonAnahtarlari : setOperasyonGizliKolonAnahtarlari;
      const gizliKolonStorageKey =
        kaynak === "MAHKEME" ? MAHKEME_GIZLI_KOLON_STORAGE_KEY : OPERASYON_GIZLI_KOLON_STORAGE_KEY;
      setGizliKolonlar(kayit.gizliKolonAnahtarlari);
      try {
        localStorage.setItem(gizliKolonStorageKey, JSON.stringify(kayit.gizliKolonAnahtarlari));
      } catch {
        /* */
      }
    }
    if (kayit.tabloKapsayiciGenisligiPx != null && Number.isFinite(Number(kayit.tabloKapsayiciGenisligiPx))) {
      const px = Math.round(Number(kayit.tabloKapsayiciGenisligiPx));
      if (px >= OPERASYON_TABLO_KAPSAYICI_MIN_GENISLIK) {
        const setTabloGenisligi =
          kaynak === "MAHKEME" ? setMahkemeTabloKapsayiciGenisligiPx : setOperasyonTabloKapsayiciGenisligiPx;
        const tabloGenislikStorageKey =
          kaynak === "MAHKEME"
            ? MAHKEME_TABLO_KAPSAYICI_GENISLIK_STORAGE_KEY
            : OPERASYON_TABLO_KAPSAYICI_GENISLIK_STORAGE_KEY;
        setTabloGenisligi(px);
        try {
          localStorage.setItem(tabloGenislikStorageKey, String(px));
        } catch {
          /* */
        }
      }
    }

    const duzeltilmisSatirlar =
      Array.isArray(kayit.satirlar) && kayit.satirlar.length > 0
        ? kayit.satirlar.map((satir) => ({
            ...satir,
            adSoyad: adSoyadIsimNormalSoyisimBuyukYap(satir.adSoyad)
          }))
        : [];

    if (kaynak === "MAHKEME") {
      setMahkemeSatirlari(duzeltilmisSatirlar);
      setSeciliMahkemeKutuphaneId(kayit.id);
      setAktifMenu("mahkeme_durumu_takip");
    } else {
      setOperasyonSatirlari(duzeltilmisSatirlar);
      setSeciliOperasyonKutuphaneId(kayit.id);
      setAktifMenu("bankacilik_nakit");
    }
  };

  const operasyonKutuphaneKayitSil = () => {
    const kayit = aktifKutuphane.find((k) => k.id === seciliKutuphaneId);
    if (!kayit) {
      alert("Silmek için kütüphaneden kayıt seçin.");
      return;
    }
    const guncel = aktifKutuphane.filter((k) => k.id !== seciliKutuphaneId);
    try {
      const anlik = kutuphaneStateOku(aktifKutuphaneStorageKey);
      const yeniVersion = kutuphaneStateYaz(aktifKutuphaneStorageKey, guncel, anlik.version, {
        ekle: [seciliKutuphaneId]
      });
      setAktifKutuphaneVersiyon(yeniVersion);
    } catch {
      alert("Kütüphane güncellemesi kaydedilemedi.");
      return;
    }
    setAktifKutuphane(guncel);
    setSeciliKutuphaneId("");
  };

  /* ============ DAİRE O VE S FORMLARI - YARDIMCI FONKSİYONLAR ============ */

  useEffect(() => {
    const el = sFormuOzetEditorRef.current;
    if (!el) return;
    const kaynak = aktifSFormu.ozetMetni ?? "";
    if (kaynak === sFormuOzetSonKayitliRef.current) return;
    el.innerHTML = sFormuOzetHtmlHazirla(kaynak);
    sFormuOzetSonKayitliRef.current = kaynak;
  }, [aktifSFormu.ozetMetni, aktifSFormu.id, seciliSFormuId]);

  const sFormuAlaniGuncelle = (alan, deger) => {
    setAktifSFormu((prev) => ({ ...prev, [alan]: deger, guncellemeTarihi: new Date().toISOString() }));
  };

  const sFormuCmkAlaniGuncelle = (cmk, alan, deger) => {
    setAktifSFormu((prev) => ({
      ...prev,
      cmkTedbirleri: {
        ...prev.cmkTedbirleri,
        [cmk]: { ...(prev.cmkTedbirleri?.[cmk] || {}), [alan]: deger }
      },
      guncellemeTarihi: new Date().toISOString()
    }));
  };

  const sFormuIntikalSekliDegistir = (secenek) => {
    setAktifSFormu((prev) => {
      const mevcut = Array.isArray(prev.olayIntikalSekli) ? prev.olayIntikalSekli : [];
      const yeni = mevcut.includes(secenek) ? mevcut.filter((x) => x !== secenek) : [...mevcut, secenek];
      return { ...prev, olayIntikalSekli: yeni };
    });
  };

  const sFormuTckDegistir = (secenek) => {
    setAktifSFormu((prev) => {
      const mevcut = Array.isArray(prev.sucMaddeleri) ? prev.sucMaddeleri : [];
      const yeni = mevcut.includes(secenek) ? mevcut.filter((x) => x !== secenek) : [...mevcut, secenek];
      return { ...prev, sucMaddeleri: yeni };
    });
  };

  const sFormuYeni = () => {
    setAktifSFormu(sFormuSabitDegerleriUygula(yeniSFormu()));
    setSeciliSFormuId("");
    setSFormuKaynakOperasyonSecimi("");
    setSFormuKaynakMahkemeSecimi("");
  };

  const sFormuOrnegiYukle = () => {
    sFormuYukle(S_FORMU_ORNEK_KAYIT_ID);
    setSFormuKaynakMahkemeSecimi("");
  };

  const sFormuYukle = (id, { ekFormModu = null } = {}) => {
    const kayit = sFormuKutuphane.find((k) => k.id === id);
    if (!kayit) return;
    const ekForm = ekFormModu === "ek" ? true : !!kayit.ekForm;
    const yeniId =
      ekFormModu === "ek"
        ? `sform-${(metin(kayit.savcilikHazirlikNo) || "ek").replace(/[^\w.-]+/g, "_").slice(0, 40)}__${Date.now()}`
        : kayit.id;
    const buroKaynak = (sFormuEslemeleri?.operasyonYapanBuroAmirligi?.kaynak) || "OPERASYON";
    const opKayit = kayit.kaynakOperasyonId
      ? operasyonKutuphane.find((k) => k.id === kayit.kaynakOperasyonId)
      : null;
    const buroAlanlar =
      opKayit && buroKaynak === "OPERASYON"
        ? sFormuOperasyonBuroOperasyonKaydindan(opKayit)
        : sFormuOperasyonBuroAlanlariniHazirla(sFormuBuroKisaltmalariListele(kayit));
    setAktifSFormu({
      ...yeniSFormu(),
      ...kayit,
      id: yeniId,
      ekForm,
      anaSFormId: ekFormModu === "ek" ? kayit.id : kayit.anaSFormId || "",
      cmkTedbirleri: { ...sFormuCmkBaslangic(), ...(kayit.cmkTedbirleri || {}) },
      sahisListesi: sFormuSahisListesiSirala(kayit.sahisListesi),
      ...buroAlanlar
    });
    if (opKayit) setSFormuKaynakOperasyonSecimi(opKayit.id);
    setSeciliSFormuId(ekFormModu === "ek" ? "" : kayit.id);
  };

  const sFormuArsivKayitlari = useMemo(
    () => sFormuKutuphane.filter((k) => !sFormuOrnekFormuMu(k.id)),
    [sFormuKutuphane]
  );

  const sFormuKutuphaneYukle = () => {
    if (!seciliSFormuId) {
      alert("Önce arşivden bir kayıt seçin.");
      return;
    }
    if (sFormuOrnekFormuMu(seciliSFormuId)) {
      alert("ÖRNEK FORM için üstteki ÖRNEK FORM düğmesini kullanın.");
      return;
    }
    setSFormuYukleSecim({ kayitId: seciliSFormuId });
  };

  const sFormuYukleSecimEkForm = () => {
    if (!sFormuYukleSecim?.kayitId) return;
    sFormuYukle(sFormuYukleSecim.kayitId, { ekFormModu: "ek" });
    setSFormuYukleSecim(null);
  };

  const sFormuYukleSecimGuncelle = () => {
    if (!sFormuYukleSecim?.kayitId) return;
    sFormuYukle(sFormuYukleSecim.kayitId, { ekFormModu: "guncelle" });
    setSFormuYukleSecim(null);
  };

  /** Word/Excel «Kaydet» — seçili arşiv kaydının üzerine yazar. */
  const sFormuKaydet = () => {
    if (!seciliSFormuId || sFormuOrnekFormuMu(seciliSFormuId)) {
      alert(
        "Kaydetmek için arşivden bir kayıt seçin. İlk kayıt veya örnek formdan kopya için Farklı Kaydet kullanın."
      );
      return;
    }
    const mevcut = sFormuKutuphane.find((k) => k.id === seciliSFormuId);
    if (!mevcut) {
      alert("Seçilen kayıt bulunamadı.");
      return;
    }
    const dosyaNoYaDaAd = metin(aktifSFormu.savcilikHazirlikNo) || metin(aktifSFormu.formAdi);
    if (!dosyaNoYaDaAd) {
      alert("Kaydetmek için en azından Savcılık Hazırlık Numarası veya Form Adı doldurun.");
      return;
    }
    const kayit = {
      ...aktifSFormu,
      id: mevcut.id,
      kayitEtiketi: "S FORM",
      kayitTarihi: new Date().toISOString(),
      kaydeden: localStorage.getItem("tokat_sync_kullanici_adi") || "Bilinmiyor",
      olusturmaTarihi: mevcut.olusturmaTarihi || aktifSFormu.olusturmaTarihi,
      guncellemeTarihi: new Date().toISOString()
    };
    if (sFormuKayitListesineYaz(kayit)) {
      setAktifSFormu(kayit);
      alert(`Kaydedildi: ${dosyaNoYaDaAd}`);
    }
  };

  const sFormuAlanKaynagi = (alanId) =>
    (sFormuEslemeleri[alanId] && sFormuEslemeleri[alanId].kaynak) || "MANUEL";
  const sFormuAlanSabitDegeri = (alanId) =>
    (sFormuEslemeleri[alanId] && sFormuEslemeleri[alanId].sabitDeger) || "";

  useEffect(() => {
    if (sFormuAlanKaynagi("operasyonYapanBuroAmirligi") !== "OPERASYON") return;
    const opId = aktifSFormu.kaynakOperasyonId || sFormuKaynakOperasyonSecimi;
    if (!opId) return;
    const kayit = operasyonKutuphane.find((k) => k.id === opId);
    if (!kayit) return;
    const buro = sFormuOperasyonBuroOperasyonKaydindan(kayit);
    const oncekiK = JSON.stringify(aktifSFormu.operasyonYapanBuroKisaltmalari || []);
    const yeniK = JSON.stringify(buro.operasyonYapanBuroKisaltmalari || []);
    if (aktifSFormu.operasyonYapanBuroAmirligi === buro.operasyonYapanBuroAmirligi && oncekiK === yeniK) return;
    setAktifSFormu((prev) => ({ ...prev, ...buro }));
  }, [
    aktifSFormu.kaynakOperasyonId,
    aktifSFormu.operasyonYapanBuroAmirligi,
    aktifSFormu.operasyonYapanBuroKisaltmalari,
    sFormuKaynakOperasyonSecimi,
    operasyonKutuphane,
    sFormuEslemeleri
  ]);

  const sFormuKaynakOperasyondanDoldur = () => {
    if (!sFormuKaynakOperasyonSecimi) {
      alert("Önce Operasyon Takip'ten bir kayıt seçin.");
      return;
    }
    const kayit = operasyonKutuphane.find((k) => k.id === sFormuKaynakOperasyonSecimi);
    if (!kayit) {
      alert("Seçilen operasyon kaydı bulunamadı.");
      return;
    }

    const yeniKodu = operasyonAdiKoduFormatla(kayit.ssmOperasyonNo || "");
    const yeniTarihi = formatTarih(kayit.operasyonTarihi);

    const cakisiyorMu = genelIstatistikTabloSatirlari.some(({ satir }) => {
      const gKodu = metin(satir["OPERASYON ADI-KODU"]).toLocaleUpperCase("tr-TR").trim();
      const gTarih = metin(satir["OPERASYON TARİHİ"]).trim();
      const nKodu = metin(yeniKodu).toLocaleUpperCase("tr-TR").trim();
      const nTarih = metin(yeniTarihi).trim();
      return gKodu && nKodu && gKodu === nKodu && gTarih === nTarih;
    });

    let ekFormAktifMiyiz = false;
    if (cakisiyorMu) {
      if (!window.confirm("UYARI: Bu operasyon kodu ve tarihi ile Genel İstatistik sayfasında zaten bir kayıt mevcut.\n\nEğer verileri aktarırsanız, bu yeni form bir EK S FORMU olarak işaretlenecektir. Devam etmek istiyor musunuz?")) {
        return;
      }
      ekFormAktifMiyiz = true;
    }

    const sucMaddesiDizisi = cokluSecimDegeriniDiziyeCevir(kayit.sucMaddesi || "");
    const buroAlanlar = sFormuOperasyonBuroOperasyonKaydindan(kayit);

    const satirlar = Array.isArray(kayit.satirlar) ? kayit.satirlar : [];

    const sahisElde = (d) => String(d ?? "").toLocaleUpperCase("tr-TR").trim() === "ŞAHIS ELDE";
    const supheliSayisi = satirlar.length;
    const yakalananSayi = satirlar.filter((s) => {
      const d = String(s.yakalamaDurumu ?? "").toLocaleUpperCase("tr-TR").trim();
      return d.includes("ŞAHIS ELDE") || d.includes("CEZAEV") || d.includes("ASKER");
    }).length;
    const firarSayi = satirlar.filter((s) => String(s.yakalamaDurumu ?? "").toLocaleUpperCase("tr-TR").trim() === "FİRAR").length;

    let elkonulanMetni = "";
    try {
      const m = { telefon: 0, simKart: 0, laptop: 0, tablet: 0, hardDisk: 0, flashBellek: 0, hafizaKarti: 0, paraMiktariTl: 0, tufek: 0, tabanca: 0, fisek: 0 };
      satirlar.forEach((s) => {
        if (!sahisElde(s.yakalamaDurumu)) return;
        m.telefon += toInt(s.telefon);
        m.simKart += toInt(s.simKart);
        m.laptop += toInt(s.laptop);
        m.tablet += toInt(s.tablet);
        m.hardDisk += toInt(s.hardDisk);
        m.flashBellek += toInt(s.flashBellek);
        m.hafizaKarti += toInt(s.hafizaKarti);
        m.paraMiktariTl += toInt(s.paraMiktariTl);
        m.tufek += toInt(s.tufek);
        m.tabanca += toInt(s.tabanca);
        m.fisek += toInt(s.fisek);
      });
      const parcalar = [];
      if (m.telefon > 0) parcalar.push(`${m.telefon} adet telefon`);
      if (m.simKart > 0) parcalar.push(`${m.simKart} adet sim kart`);
      if (m.laptop + m.tablet > 0) parcalar.push(`${m.laptop + m.tablet} adet laptop/tablet`);
      if (m.hardDisk > 0) parcalar.push(`${m.hardDisk} adet hard disk`);
      if (m.flashBellek > 0) parcalar.push(`${m.flashBellek} adet flash bellek`);
      if (m.hafizaKarti > 0) parcalar.push(`${m.hafizaKarti} adet hafıza kartı`);
      if (m.tabanca > 0) parcalar.push(`${m.tabanca} adet tabanca`);
      if (m.tufek > 0) parcalar.push(`${m.tufek} adet av tüfeği`);
      if (m.fisek > 0) parcalar.push(`${m.fisek} adet fişek`);
      if (m.paraMiktariTl > 0) parcalar.push(`${paraTrGoster(String(m.paraMiktariTl))} TL para`);
      if (parcalar.length > 0) {
        elkonulanMetni = `Yapılan aramalarda; ${parcalar.join(", ")} ele geçirilmiştir.`;
      }
    } catch {
      /* yok */
    }

    setAktifSFormu((prev) => {
      const next = { ...prev, kaynakOperasyonId: kayit.id, guncellemeTarihi: new Date().toISOString() };
      const opOnay = (alanId) => sFormuAlanKaynagi(alanId) === "OPERASYON";

      if (opOnay("operasyonSekli")) next.operasyonSekli = kayit.operasyonSekli || prev.operasyonSekli || "Planlı";
      if (opOnay("operasyonYapanBuroAmirligi")) {
        Object.assign(next, buroAlanlar);
      }
      if (opOnay("savcilikHazirlikNo")) next.savcilikHazirlikNo = kayit.dosyaNo || prev.savcilikHazirlikNo;
      if (opOnay("olayNumarasi")) next.olayNumarasi = kayit.sucNo || prev.olayNumarasi;
      if (opOnay("operasyonTarihi")) next.operasyonTarihi = kayit.operasyonTarihi || prev.operasyonTarihi;
      if (opOnay("sucMaddeleri")) next.sucMaddeleri = sucMaddesiDizisi.length > 0 ? sucMaddesiDizisi : prev.sucMaddeleri;
      if (opOnay("operasyonAdiKodu")) {
        next.operasyonAdiKodu = operasyonAdiKoduFormatla(kayit.ssmOperasyonNo || prev.operasyonAdiKodu);
      }
      if (opOnay("supheliSayisi")) next.supheliSayisi = String(supheliSayisi || prev.supheliSayisi || "");
      if (opOnay("yakalanan")) next.yakalanan = String(yakalananSayi || prev.yakalanan || "");
      if (opOnay("firar")) next.firar = String(firarSayi || prev.firar || "");
      if (opOnay("elkonulanMateryaller")) next.elkonulanMateryaller = elkonulanMetni || prev.elkonulanMateryaller;

      if (ekFormAktifMiyiz) {
        next.ekForm = true;
      }

      const sahisListesi = satirlar.map((s, idx) => {
        const oncekiSahis = (prev.sahisListesi || []).find(
          (p) => (metin(p.kimlikNo) && metin(p.kimlikNo) === metin(s.tckn)) ||
                 (metin(p.adSoyad) && metin(p.adSoyad) === adSoyadIsimNormalSoyisimBuyukYap(s.adSoyad))
        ) || {};
        const yeni = { ...oncekiSahis, sira: idx + 1 };
        if (opOnay("sahis_kimlikNo")) yeni.kimlikNo = metin(s.tckn);
        else yeni.kimlikNo = oncekiSahis.kimlikNo || "";
        if (opOnay("sahis_adSoyad")) yeni.adSoyad = adSoyadIsimNormalSoyisimBuyukYap(s.adSoyad);
        else yeni.adSoyad = oncekiSahis.adSoyad || "";
        if (opOnay("sahis_yakalamaYapilanIl")) yeni.yakalamaYapilanIl = metin(s.il) || "TOKAT";
        else yeni.yakalamaYapilanIl = oncekiSahis.yakalamaYapilanIl || "";
        if (opOnay("sahis_durum")) {
          yeni.durum = sahisElde(s.yakalamaDurumu)
            ? "YAKALANDI"
            : sFormuMahkemeDurumMetni(s.yakalamaDurumu) || metin(s.yakalamaDurumu) || "";
        }
        else yeni.durum = oncekiSahis.durum || "";
        yeni.uyruk = sFormuAlanKaynagi("sahis_uyruk") === "SABIT"
          ? (sFormuAlanSabitDegeri("sahis_uyruk") || oncekiSahis.uyruk || "T.C.")
          : (oncekiSahis.uyruk || "T.C.");
        yeni.dogumTarihi = metin(s.dogumTarihi) || oncekiSahis.dogumTarihi || "";
        yeni.meslek = metin(s.meslek) || oncekiSahis.meslek || "";
        return yeni;
      });
      if (sahisListesi.length > 0) next.sahisListesi = sFormuSahisListesiSirala(sahisListesi);

      return next;
    });
    alert("Operasyon kaydından veriler aktarıldı (yalnızca 'Operasyon' eşlemesi olan alanlar). Eksik alanları tamamlayın.");
  };

  const sFormuKaynakMahkemedenDoldur = () => {
    if (!sFormuKaynakMahkemeSecimi) {
      alert("Önce Mahkeme Durumu Takip'ten bir kayıt seçin.");
      return;
    }
    const kayit = mahkemeKutuphane.find((k) => k.id === sFormuKaynakMahkemeSecimi);
    if (!kayit) {
      alert("Seçilen mahkeme kaydı bulunamadı.");
      return;
    }
    const satirlar = Array.isArray(kayit.satirlar) ? kayit.satirlar : [];
    const sucMaddesiDizisi = cokluSecimDegeriniDiziyeCevir(kayit.sucMaddesi || "");
    const sucSubeBuroDizisi = cokluSecimDegeriniDiziyeCevir(kayit.sucSubeBurosu || "");
    const istDahilDizisi = cokluSecimDegeriniDiziyeCevir(kayit.istatistigeDahilEdilenBurosu || "");
    const buroKisaltmalari = sFormuBuroKisaltmalariKaynaktan(sucSubeBuroDizisi);
    const istDahilKisaltmalari = istDahilDizisi.length > 0
      ? sFormuBuroKisaltmalariKaynaktan(istDahilDizisi)
      : buroKisaltmalari;

    const norm = (d) => String(d ?? "").toLocaleUpperCase("tr-TR").trim();
    const tutukluSayi = satirlar.filter((s) => norm(s.yakalamaDurumu) === "TUTUKLAMA").length;
    const adliKontrolSayi = satirlar.filter((s) => {
      const d = norm(s.yakalamaDurumu);
      return d.startsWith("ADLİ KONTROL") || d.startsWith("ADLI KONTROL");
    }).length;
    const serbestSayi = satirlar.filter((s) => norm(s.yakalamaDurumu) === "SERBEST").length;
    const halenGozaltiSayi = satirlar.filter((s) => {
      const d = norm(s.yakalamaDurumu);
      return d === "HALEN GÖZALTI" || d === "HALEN GOZALTI";
    }).length;

    setAktifSFormu((prev) => {
      const next = { ...prev, kaynakMahkemeId: kayit.id, guncellemeTarihi: new Date().toISOString() };
      const mkOnay = (alanId) => sFormuAlanKaynagi(alanId) === "MAHKEME";
      const oncekiSahisListesi = Array.isArray(prev.sahisListesi) ? prev.sahisListesi : [];
      const sahisListesiBos = oncekiSahisListesi.length === 0;

      if (mkOnay("operasyonSekli")) next.operasyonSekli = kayit.operasyonSekli || prev.operasyonSekli || "Planlı";
      if (mkOnay("operasyonYapanBuroAmirligi")) {
        Object.assign(next, sFormuOperasyonBuroAlanlariniHazirla(buroKisaltmalari, istDahilKisaltmalari));
      }
      if (mkOnay("savcilikHazirlikNo")) next.savcilikHazirlikNo = kayit.dosyaNo || prev.savcilikHazirlikNo;
      if (mkOnay("olayNumarasi")) next.olayNumarasi = kayit.sucNo || prev.olayNumarasi;
      if (mkOnay("operasyonTarihi")) next.operasyonTarihi = kayit.operasyonTarihi || prev.operasyonTarihi;
      if (mkOnay("sucMaddeleri")) {
        next.sucMaddeleri = sucMaddesiDizisi.length > 0 ? sucMaddesiDizisi : prev.sucMaddeleri;
      }
      if (mkOnay("operasyonAdiKodu")) {
        next.operasyonAdiKodu = operasyonAdiKoduFormatla(kayit.ssmOperasyonNo || prev.operasyonAdiKodu);
      }
      if (mkOnay("supheliSayisi")) next.supheliSayisi = String(satirlar.length);
      if (mkOnay("yakalanan")) {
        next.yakalanan = String(
          satirlar.filter((s) => norm(s.yakalamaDurumu) !== "FİRAR" && norm(s.yakalamaDurumu) !== "FIRAR").length
        );
      }
      if (mkOnay("firar")) {
        next.firar = String(satirlar.filter((s) => norm(s.yakalamaDurumu) === "FİRAR" || norm(s.yakalamaDurumu) === "FIRAR").length);
      }
      if (mkOnay("tutuklu")) next.tutuklu = String(tutukluSayi);
      if (mkOnay("adliKontrol")) next.adliKontrol = String(adliKontrolSayi);
      if (mkOnay("serbest")) next.serbest = String(serbestSayi);
      if (mkOnay("halenGozalti")) next.halenGozalti = String(halenGozaltiSayi);

      const sahisListesiMahkeme = satirlar.map((s, idx) => {
        const oncekiSahis = oncekiSahisListesi.find(
          (p) => (metin(p.kimlikNo) && metin(p.kimlikNo) === metin(s.tckn)) ||
                 (metin(p.adSoyad) && metin(p.adSoyad) === adSoyadIsimNormalSoyisimBuyukYap(s.adSoyad))
        ) || {};
        const yeni = { ...oncekiSahis, sira: idx + 1 };
        if (mkOnay("sahis_kimlikNo") || sahisListesiBos) yeni.kimlikNo = metin(s.tckn);
        else yeni.kimlikNo = oncekiSahis.kimlikNo || "";
        if (mkOnay("sahis_adSoyad") || sahisListesiBos) {
          yeni.adSoyad = adSoyadIsimNormalSoyisimBuyukYap(s.adSoyad);
        } else yeni.adSoyad = oncekiSahis.adSoyad || "";
        if (mkOnay("sahis_yakalamaYapilanIl") || sahisListesiBos) {
          yeni.yakalamaYapilanIl = metin(s.il) || oncekiSahis.yakalamaYapilanIl || "TOKAT";
        } else yeni.yakalamaYapilanIl = oncekiSahis.yakalamaYapilanIl || "";
        if (mkOnay("sahis_durum") || sahisListesiBos) {
          yeni.durum = sFormuMahkemeDurumMetni(s.yakalamaDurumu);
        } else yeni.durum = oncekiSahis.durum || "";
        yeni.uyruk =
          sFormuAlanKaynagi("sahis_uyruk") === "SABIT"
            ? sFormuAlanSabitDegeri("sahis_uyruk") || oncekiSahis.uyruk || "T.C."
            : oncekiSahis.uyruk || "T.C.";
        yeni.dogumTarihi = oncekiSahis.dogumTarihi || "";
        yeni.meslek = oncekiSahis.meslek || "";
        return yeni;
      });
      if (sahisListesiMahkeme.length > 0) {
        next.sahisListesi = sFormuSahisListesiSirala(sahisListesiMahkeme);
      } else if (mkOnay("sahis_durum") && oncekiSahisListesi.length > 0) {
        next.sahisListesi = sFormuSahisListesiSirala(
          oncekiSahisListesi.map((s) => {
            const yeniDurum = sFormuMahkemeDurumMetni(
              satirlar.find((satir) => metin(satir.tckn) === metin(s.kimlikNo))?.yakalamaDurumu
            );
            return yeniDurum ? { ...s, durum: yeniDurum } : s;
          })
        );
      }

      return next;
    });
    alert("Mahkeme kaydından veriler aktarıldı (yalnızca 'Mahkeme' eşlemesi olan alanlar; şahıs listesi boşsa tablodan oluşturulur).");
  };

  const sFormuSabitDegerleriUygula = (form) => {
    const sonuc = { ...form };
    S_FORMU_ALAN_LISTESI.forEach((alan) => {
      if (alan.id.startsWith("sahis_")) return;
      if (sFormuAlanKaynagi(alan.id) !== "SABIT") return;
      const sabit = sFormuAlanSabitDegeri(alan.id);
      if (!sabit) return;
      if (alan.id === "olayIntikalSekli") {
        sonuc.olayIntikalSekli = sabit
          .split("|")
          .map((x) => x.trim())
          .filter(Boolean);
      } else if (alan.id === "sucMaddeleri") {
        sonuc.sucMaddeleri = sabit
          .split("|")
          .map((x) => x.trim())
          .filter(Boolean);
      } else {
        sonuc[alan.id] = sabit;
      }
    });
    if (Array.isArray(sonuc.sahisListesi) && sonuc.sahisListesi.length > 0) {
      const uyrukKaynak = sFormuAlanKaynagi("sahis_uyruk");
      const uyrukSabit = sFormuAlanSabitDegeri("sahis_uyruk");
      if (uyrukKaynak === "SABIT" && uyrukSabit) {
        sonuc.sahisListesi = sonuc.sahisListesi.map((s) => ({ ...s, uyruk: uyrukSabit }));
      }
    }
    return sonuc;
  };

  const sFormuEslemeKaynakDegistir = (alanId, yeniKaynak) => {
    setSFormuEslemeleri((prev) => ({
      ...prev,
      [alanId]: { kaynak: yeniKaynak, sabitDeger: (prev[alanId] && prev[alanId].sabitDeger) || "" }
    }));
  };

  const sFormuEslemeSabitDegerDegistir = (alanId, deger) => {
    setSFormuEslemeleri((prev) => ({
      ...prev,
      [alanId]: { kaynak: (prev[alanId] && prev[alanId].kaynak) || "MANUEL", sabitDeger: deger }
    }));
  };

  const sFormuAktifFormdanSabitleriYaz = () => {
    const ilkSahis = (Array.isArray(aktifSFormu.sahisListesi) ? aktifSFormu.sahisListesi : [])[0] || {};
    const sahisHaritasi = {
      sahis_kimlikNo: ilkSahis.kimlikNo,
      sahis_uyruk: ilkSahis.uyruk,
      sahis_adSoyad: ilkSahis.adSoyad,
      sahis_dogumTarihi: ilkSahis.dogumTarihi,
      sahis_yakalamaYapilanIl: ilkSahis.yakalamaYapilanIl,
      sahis_meslek: ilkSahis.meslek,
      sahis_durum: ilkSahis.durum
    };
    setSFormuEslemeleri((prev) => {
      const next = { ...prev };
      let sayac = 0;
      S_FORMU_ALAN_LISTESI.forEach((alan) => {
        const mevcut = next[alan.id] || { kaynak: alan.varsayilan, sabitDeger: "" };
        if (mevcut.kaynak !== "SABIT") return;
        let deger = "";
        if (alan.id.startsWith("sahis_")) {
          deger = String(sahisHaritasi[alan.id] ?? "");
        } else if (alan.id === "olayIntikalSekli" || alan.id === "sucMaddeleri") {
          const arr = aktifSFormu[alan.id];
          deger = Array.isArray(arr) ? arr.join(" | ") : String(arr ?? "");
        } else if (alan.id === "cmkTedbirleri") {
          deger = "";
        } else {
          deger = String(aktifSFormu[alan.id] ?? "");
        }
        next[alan.id] = { ...mevcut, sabitDeger: deger };
        sayac += 1;
      });
      alert(
        sayac === 0
          ? "'Sabit' olarak işaretli alan bulunamadı. Önce eşleme tablosundan bazı alanları Sabit yapın."
          : `${sayac} adet 'Sabit' alanın değeri şu anki formdan alındı ve kaydedildi. Bundan sonra YENİ FORM açtığınızda bu değerler otomatik gelecek.`
      );
      return next;
    });
  };

  const sFormuKayitListesineYaz = (kayit) => {
    if (sFormuOrnekFormuMu(kayit.id)) return false;
    const guncel = sFormuKutuphaneOrnekKayitla([
      kayit,
      ...sFormuKutuphane.filter((k) => k.id !== kayit.id && !sFormuOrnekFormuMu(k.id))
    ]);
    try {
      const anlik = kutuphaneStateOku(S_FORMU_KUTUPHANE_KEY);
      const yeniVersion = kutuphaneStateYaz(S_FORMU_KUTUPHANE_KEY, guncel, anlik.version);
      setSFormuKutuphaneVersiyon(yeniVersion);
      setSFormuKutuphane(guncel);
      return true;
    } catch {
      alert("S formu kütüphanesi yerel depoya yazılamadı.");
      return false;
    }
  };

  /** Word/Excel «Farklı Kaydet» — her zaman yeni arşiv kaydı. */
  const sFormuFarkliKaydet = () => {
    const dosyaNoYaDaAd = metin(aktifSFormu.savcilikHazirlikNo) || metin(aktifSFormu.formAdi);
    if (!dosyaNoYaDaAd) {
      alert("Farklı kaydetmek için en azından Savcılık Hazırlık Numarası veya Form Adı doldurun.");
      return;
    }

    if (sFormuOrnekFormuMu(seciliSFormuId)) {
      const yeni = {
        ...aktifSFormu,
        id: `sform-${dosyaNoYaDaAd.replace(/[^\w.-]+/g, "_").slice(0, 48)}__${Date.now()}`,
        ornekForm: undefined,
        kayitEtiketi: "S FORM",
        kayitTarihi: new Date().toISOString(),
        kaydeden: localStorage.getItem("tokat_sync_kullanici_adi") || "Bilinmiyor",
        formAdi:
          metin(aktifSFormu.formAdi).replace(/^ÖRNEK FORM\s*—\s*/i, "").trim() ||
          `S formu ${aktifSFormu.savcilikHazirlikNo || ""}`.trim(),
        olusturmaTarihi: new Date().toISOString(),
        guncellemeTarihi: new Date().toISOString()
      };
      if (sFormuKayitListesineYaz(yeni)) {
        setAktifSFormu(yeni);
        setSeciliSFormuId(yeni.id);
        alert(`Farklı kaydedildi — örnek formdan yeni kayıt: ${dosyaNoYaDaAd}`);
      }
      return;
    }

    const yeni = {
      ...aktifSFormu,
      id: `sform-${dosyaNoYaDaAd.replace(/[^\w.-]+/g, "_").slice(0, 48)}__${Date.now()}`,
      kayitEtiketi: "S FORM",
      kayitTarihi: new Date().toISOString(),
      kaydeden: localStorage.getItem("tokat_sync_kullanici_adi") || "Bilinmiyor",
      olusturmaTarihi: new Date().toISOString(),
      guncellemeTarihi: new Date().toISOString()
    };
    if (sFormuKayitListesineYaz(yeni)) {
      setAktifSFormu(yeni);
      setSeciliSFormuId(yeni.id);
      alert(`Farklı kaydedildi — yeni kayıt: ${dosyaNoYaDaAd}`);
    }
  };

  const sFormuSil = () => {
    if (!seciliSFormuId) {
      alert("Önce kütüphaneden bir kayıt seçin.");
      return;
    }
    if (sFormuOrnekFormuMu(seciliSFormuId)) {
      alert("ÖRNEK FORM silinemez; yalnızca kendi kaydettiğiniz formları silebilirsiniz.");
      return;
    }
    if (!window.confirm("Seçili S formu silinsin mi? Bu işlem geri alınamaz.")) return;
    const guncel = sFormuKutuphaneOrnekKayitla(sFormuKutuphane.filter((k) => k.id !== seciliSFormuId));
    try {
      const anlik = kutuphaneStateOku(S_FORMU_KUTUPHANE_KEY);
      const yeniVersion = kutuphaneStateYaz(S_FORMU_KUTUPHANE_KEY, guncel, anlik.version, {
        ekle: [seciliSFormuId]
      });
      setSFormuKutuphaneVersiyon(yeniVersion);
      setSFormuKutuphane(guncel);
      setSeciliSFormuId("");
      sFormuYeni();
    } catch {
      alert("Silme işlemi tamamlanamadı.");
    }
  };

  const sFormuSahisSatiriEkle = () => {
    setAktifSFormu((prev) => {
      const liste = Array.isArray(prev.sahisListesi) ? prev.sahisListesi : [];
      return {
        ...prev,
        sahisListesi: sFormuSahisListesiSirala([
          ...liste,
          {
            sira: liste.length + 1,
            kimlikNo: "",
            uyruk: "T.C.",
            adSoyad: "",
            dogumTarihi: "",
            yakalamaYapilanIl: "TOKAT",
            meslek: "",
            durum: ""
          }
        ])
      };
    });
  };

  const sFormuSahisSatirSil = (index) => {
    setAktifSFormu((prev) => {
      const liste = Array.isArray(prev.sahisListesi) ? prev.sahisListesi : [];
      const hedef = sFormuSahisListesiSirala(liste)[index];
      if (!hedef) return prev;
      const kimlik = metin(hedef.kimlikNo);
      const ad = metin(hedef.adSoyad);
      const yeni = liste.filter(
        (s) =>
          !(
            (kimlik && metin(s.kimlikNo) === kimlik) ||
            (!kimlik && ad && metin(s.adSoyad) === ad) ||
            s === hedef
          )
      );
      return { ...prev, sahisListesi: sFormuSahisListesiSirala(yeni) };
    });
  };

  const sFormuSahisGuncelle = (index, alan, deger) => {
    setAktifSFormu((prev) => {
      const liste = Array.isArray(prev.sahisListesi) ? prev.sahisListesi : [];
      const hedef = sFormuSahisListesiSirala(liste)[index];
      if (!hedef) return prev;
      const kimlik = metin(hedef.kimlikNo);
      const ad = metin(hedef.adSoyad);
      const yeni = liste.map((s) => {
        const esles =
          (kimlik && metin(s.kimlikNo) === kimlik) ||
          (!kimlik && ad && metin(s.adSoyad) === ad) ||
          s === hedef;
        if (!esles) return s;
        return {
          ...s,
          [alan]: alan === "adSoyad" ? adSoyadIsimNormalSoyisimBuyukYap(deger) : deger
        };
      });
      return { ...prev, sahisListesi: sFormuSahisListesiSirala(yeni) };
    });
  };

  const sFormuSahisGorunenListe = useMemo(
    () => sFormuSahisListesiSirala(aktifSFormu.sahisListesi),
    [aktifSFormu.sahisListesi]
  );

  /** Onay: tek satır sola yaslı; tarih kısmı her zaman matbuu `....../....../2026` */
  const sFormuOnayTekSatirMetni = (form) => {
    const u = String(form?.onaylayanUnvani ?? "").trim();
    const a = String(form?.onaylayanAdSoyad ?? "").trim();
    const orta = [u, a].filter(Boolean).join(" ");
    return orta ? `${S_FORMU_ONAY_TARIH_MATBUU} ${orta}` : S_FORMU_ONAY_TARIH_MATBUU;
  };

  /* ---- S Formu HTML üretici (Word + PDF için ortak) ---- */
  const sFormuHtmlUret = (form) => {
    const esc = (v) => String(v ?? "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;");
    const cb = (secili) => (secili ? "☒" : "☐");
    const intikalDahil = (k) => Array.isArray(form.olayIntikalSekli) && form.olayIntikalSekli.includes(k);
    const tckDahil = (k) => Array.isArray(form.sucMaddeleri) && form.sucMaddeleri.includes(k);
    const cmk = form.cmkTedbirleri || {};
    const sahis = Array.isArray(form.sahisListesi) ? form.sahisListesi : [];
    const orgutSec = (k) => form.orgutKategorisi === k;

    const tckSutunlar = ["S1", "S2", "S3", "S4", "S5"];
    const tckMaxSatir = Math.max(...tckSutunlar.map((s) => S_FORMU_TCK_SUTUNLARI[s].length));

    const ozetGovdeHtml = sFormuOzetHtmlYazdirGovde(form.ozetMetni);

    /* --- Üst meta tablosu (4 sütunlu) --- */
    const ustTablo = `
<table class="meta" cellspacing="0" cellpadding="0">
  <tr><td colspan="4" class="baslik">SİBER SUÇLARLA MÜCADELE DAİRE BAŞKANLIĞI<br/>${sFormuBaslikAltSatirHtml(!!form.ekForm)}</td></tr>
  <tr>
    <td colspan="2" class="orta planli">PLANLI ${cb(form.operasyonSekli === "Planlı")}</td>
    <td colspan="2" class="orta planli">ANİ GELİŞEN ${cb(form.operasyonSekli === "Ani Gelişen")}</td>
  </tr>
  <tr>
    <td class="et orta">İl Birimi</td><td class="dg orta">${esc(form.ilBirimi)}</td>
    <td class="et orta">Formun Düzenlenme Tarihi</td><td class="dg orta">${esc(tarihNoktayaCevir(form.duzenlemeTarihi))}</td>
  </tr>
  <tr>
    <td class="et orta">Operasyon Yapan Büro Amirliği</td><td class="dg orta">${esc(form.operasyonYapanBuroAmirligi)}</td>
    <td class="et orta">Savcılık Hazırlık Numarası</td><td class="dg orta">${esc(form.savcilikHazirlikNo)}</td>
  </tr>
  <tr>
    <td class="et orta">Operasyon Adı-Kodu</td><td class="dg orta kirmizi">${esc(operasyonAdiKoduFormatla(form.operasyonAdiKodu))}</td>
    <td class="et orta">Olay Numarası</td><td class="dg orta">${esc(form.olayNumarasi)}</td>
  </tr>
  <tr>
    <td class="et orta">Operasyon Tarihi</td><td class="dg orta">${esc(tarihNoktayaCevir(form.operasyonTarihi))}</td>
    <td class="dg"></td><td class="dg"></td>
  </tr>
</table>`;

    /* --- Olay intikal tablosu --- */
    const intikalTablo = `
<table class="intikal" cellspacing="0" cellpadding="0">
  <tr><td colspan="4" class="bolBas">OLAY İNTİKAL ŞEKLİ</td></tr>
  <tr>
    <td colspan="2" class="dg">SSMDB EVRAK / ARAŞTIRMA RAPORUNA İSTİNADEN ${cb(intikalDahil("SSMDB EVRAK / ARAŞTIRMA RAPORUNA İSTİNADEN"))}</td>
    <td class="et orta">EBYS NO</td>
    <td class="dg orta">${esc(form.ebysNo)}</td>
  </tr>
  <tr>
    <td class="dg">İhbar ${cb(intikalDahil("İhbar"))}</td>
    <td class="dg">Müşteki / Mağdur Müracaatı ${cb(intikalDahil("Müşteki / Mağdur Müracaatı"))}</td>
    <td class="dg">Resen ${cb(intikalDahil("Resen"))}</td>
    <td class="dg">Savcılık ${cb(intikalDahil("Savcılık"))}</td>
  </tr>
  <tr>
    <td colspan="3" class="dg">Kurum/Kuruluşlardan Alınan Raporlar ${cb(intikalDahil("Kurum/Kuruluşlardan Alınan Raporlar"))}</td>
    <td class="dg">Diğer ${cb(intikalDahil("Diğer"))}</td>
  </tr>
</table>`;

    /* --- TCK 5 sütunlu tablo --- */
    let tckGovde = "";
    for (let i = 0; i < tckMaxSatir; i++) {
      tckGovde += "<tr>";
      tckSutunlar.forEach((s) => {
        const k = S_FORMU_TCK_SUTUNLARI[s][i];
        tckGovde += `<td class="tck">${k ? `${esc(k)} ${cb(tckDahil(k))}` : ""}</td>`;
      });
      tckGovde += "</tr>";
    }
    const tckTablo = `
<table class="tckTbl" cellspacing="0" cellpadding="0">
  <tr class="tckBas">
    <th>S1</th><th>S2</th><th>S3</th><th>S4</th><th>S5</th>
  </tr>
  ${tckGovde}
  <tr>
    <td class="tck">${esc(S_FORMU_TCK_AYRIK)} ${cb(tckDahil(S_FORMU_TCK_AYRIK))}</td>
    <td class="tck">Ulusal ${cb(orgutSec("Ulusal"))}</td>
    <td class="tck">Bölgesel ${cb(orgutSec("Bölgesel"))}</td>
    <td class="tck">Uluslar Arası ${cb(orgutSec("Uluslar Arası"))}</td>
    <td class="tck">Örgüt İsmi / Lideri<br/>${esc(form.orgutAdi)}</td>
  </tr>
  <tr>
    <td class="tck">Diğer ${cb(orgutSec("Diğer"))}</td>
    <td colspan="4" class="tck">${esc(form.orgutDigerAciklama || "")}</td>
  </tr>
</table>`;

    /* --- CMK tedbir tablosu --- */
    const tedbirSatiriTam = (k) => {
      const v = cmk[k] || {};
      return `<tr>
      <td class="et">${esc(k)} ${cb(!!v.uygulandi)}</td>
      <td class="et orta">Uygulanan şüpheli sayısı</td>
      <td class="dg orta">${esc(v.supheliSayisi || "")}</td>
      <td class="et orta">Karar Tarihi:</td>
      <td class="dg orta">${esc(tarihNoktayaCevir(v.kararTarihi || ""))}</td>
      <td class="et orta">Sonlandırma Tarihi:</td>
      <td class="dg orta">${esc(tarihNoktayaCevir(v.sonlandirmaTarihi || ""))}</td>
    </tr>`;
    };
    const tedbirSatiriBos = (etiket) => {
      const v = cmk[etiket] || {};
      return `<tr>
      <td class="et">${esc(etiket)} ${cb(!!v.uygulandi)}</td>
      <td colspan="6" class="dg"></td>
    </tr>`;
    };
    const tedbirTablo = `
<table class="tedbir" cellspacing="0" cellpadding="0">
  <colgroup>
    <col style="width:16%" />
    <col style="width:14%" />
    <col style="width:5%" />
    <col style="width:14%" />
    <col style="width:13%" />
    <col style="width:20%" />
    <col style="width:18%" />
  </colgroup>
  <tr><td colspan="7" class="bolBas">UYGULANAN TEDBİR KARARLARI</td></tr>
  ${tedbirSatiriTam("CMK 135")}
  ${tedbirSatiriTam("CMK 139")}
  ${tedbirSatiriTam("CMK 140")}
  ${tedbirSatiriBos("CMK 128")}
  ${tedbirSatiriBos("CMK 140")}
</table>`;

    /* --- Elkonulan materyaller --- */
    const matTablo = `
<table class="mat" cellspacing="0" cellpadding="0">
  <tr>
    <td class="et orta matEt b">ELKONULAN DİJİTAL MATERYALLER VE DİĞER UNSURLAR</td>
    <td class="dg matMetin b">${esc(form.elkonulanMateryaller).replace(/\n/g, "<br/>")}</td>
  </tr>
</table>`;

    /* --- Sayı tablosu (üst 6 / alt 8 sütun) --- */
    const sayiTablo = `
<table class="sayi" cellspacing="0" cellpadding="0">
  <colgroup>
    <col style="width:26%" /><col style="width:12%" /><col style="width:19%" />
    <col style="width:12%" /><col style="width:15%" /><col style="width:16%" />
  </colgroup>
  <tr>
    <td class="et orta b">ŞÜPHELİ SAYISI</td><td class="dg orta b">${esc(sFormuSayiHtmlDeger(form.supheliSayisi))}</td>
    <td class="et orta b">YAKALANAN</td><td class="dg orta b">${esc(sFormuSayiHtmlDeger(form.yakalanan))}</td>
    <td class="et orta b">FİRAR</td><td class="dg orta b">${esc(sFormuSayiHtmlDeger(form.firar))}</td>
  </tr>
</table>
<table class="sayi sayiAlt" cellspacing="0" cellpadding="0">
  <colgroup>
    <col style="width:17%" /><col style="width:8%" /><col style="width:17%" />
    <col style="width:8%" /><col style="width:14%" /><col style="width:8%" />
    <col style="width:20%" /><col style="width:8%" />
  </colgroup>
  <tr>
    <td class="et orta b">TUTUKLU</td><td class="dg orta b">${esc(sFormuSayiHtmlDeger(form.tutuklu))}</td>
    <td class="et orta b">ADLİ KONTROL</td><td class="dg orta b">${esc(sFormuSayiHtmlDeger(form.adliKontrol))}</td>
    <td class="et orta b">SERBEST</td><td class="dg orta b">${esc(sFormuSayiHtmlDeger(form.serbest))}</td>
    <td class="et orta b">HALEN GÖZALTI</td><td class="dg orta b">${esc(sFormuSayiHtmlDeger(form.halenGozalti))}</td>
  </tr>
</table>`;

    /* --- Şahıs listesi --- */
    const sahisTablo = `
<table class="sahis" cellspacing="0" cellpadding="0">
  ${sFormuSahisColgroupHtml()}
  <tr class="sahisBas">
    <th>Sıra</th><th>KİMLİK NUMARASI</th><th>UYRUK</th><th>AD SOYAD</th><th>DOĞUM TARİHİ</th><th>YAKALAMA YAPILAN İL</th><th>MESLEK</th><th>DURUM</th>
  </tr>
  ${
    sahis.length === 0
      ? `<tr><td colspan="8" class="orta">-</td></tr>`
      : sahis
          .map(
            (s) => `<tr>
            <td class="orta">${esc(s.sira)}</td>
            <td>${esc(s.kimlikNo)}</td>
            <td class="orta">${esc(s.uyruk)}</td>
            <td>${esc(s.adSoyad)}</td>
            <td class="orta">${esc(tarihNoktayaCevir(s.dogumTarihi))}</td>
            <td class="orta">${esc(s.yakalamaYapilanIl)}</td>
            <td>${esc(s.meslek)}</td>
            <td class="orta">${sFormuDurumHtmlHucre(s.durum)}</td>
          </tr>`
          )
          .join("\n  ")
  }
</table>`;

    return `
<header class="ustBilgiGizli">GİZLİ</header>
${ustTablo}
${intikalTablo}
${tckTablo}
${tedbirTablo}
${matTablo}
${sayiTablo}
${sahisTablo}

<div class="ozetKutu">
  <div class="ozetGovde">
    ${ozetGovdeHtml}
  </div>
  <p class="arzSonImza">Arz ederim.</p>
  <table class="imzaTablo" cellspacing="0" cellpadding="0">
    <tr><td class="imSade">${esc(form.duzenleyenAdSoyad)}</td></tr>
    <tr><td class="imSade">${esc(form.duzenleyenUnvani)}</td></tr>
    <tr><td class="imSade">${esc(form.duzenleyenBirim)}</td></tr>
  </table>
</div>
<div class="onayTekSatirDis">
  <p class="onayTekSatirSol">${esc(sFormuOnayTekSatirMetni(form))}</p>
</div>
`;
  };

  const sFormuYazdirCss = `
    @page { size: A4; margin: 1.5cm 1cm 1.5cm 1.5cm; }
    body { font-family: "Times New Roman", Times, serif; font-size: 11pt; color: #000; margin: 0; padding: 0; }
    header.ustBilgiGizli {
      display: block;
      text-align: center;
      color: #FF0000;
      font-size: 11pt;
      margin: 0 0 8px;
      padding: 0 0 8px;
      font-weight: 400;
      border-bottom: 1px dashed rgba(0, 0, 0, 0.25);
    }
    table { width: 100%; border-collapse: collapse; table-layout: fixed; }
    table.meta { margin-top: 0; }
    table.intikal,
    table.tckTbl,
    table.tedbir { margin-top: 10px; }
    table.mat { margin-top: 6px; }
    table.sayi { margin-top: 0; }
    table.sayi.sayiAlt { margin-top: 0; }
    table.sayi.sayiAlt tr:first-child td { border-top: none; }
    table.sahis { margin-top: 10px; table-layout: fixed; width: 100%; }
    table.sahis td,
    table.sahis th { padding: ${S_FORMU_SAHIS_HUCRE_PADDING_CM}cm !important; }
    td, th { border: 1px solid #000; padding: 2px 4px; vertical-align: middle; font-size: 11pt; line-height: 1.15; word-wrap: break-word; word-break: break-word; font-weight: 400; }
    .baslik { text-align: center; font-weight: 700; font-size: 11pt; background: #fff; padding: 4px 6px; line-height: 1.35; }
    .baslik .ek { color: #FF0000; font-weight: 700; }
    .bolBas { text-align: center; font-weight: 700; background: #fff; padding: 4px; font-size: 11pt; }
    .planli { font-size: 11pt; padding: 4px; font-weight: 400; }
    .et { font-weight: 400; background: #fff; font-size: 11pt; }
    .dg { background: #fff; font-size: 11pt; }
    .orta { text-align: center; }
    .b { font-weight: 400; }
    .kirmizi { color: #c00000; font-weight: 400; }
    /* Aşağıdakiler ön izlemedeki (.sFormuMetaTbl, .sFormuTedbirTbl, …) ile aynı yaslama */
    table.meta tr:nth-child(n + 3) td { text-align: left !important; }
    table.intikal td { text-align: left !important; }
    table.intikal tr:first-child td { text-align: center !important; }
    table.tckTbl .tckBas th { background: #fff; text-align: center !important; font-weight: 400; font-size: 11pt; }
    td.tck { font-size: 11pt; white-space: normal; padding: 2px 4px; word-break: break-word; text-align: left !important; }
    table.tedbir tr:first-child td { text-align: center !important; }
    table.tedbir tbody tr td:nth-child(1),
    table.tedbir tbody tr td:nth-child(2),
    table.tedbir tbody tr td:nth-child(4),
    table.tedbir tbody tr td:nth-child(6) { text-align: left !important; }
    table.tedbir tbody tr td:nth-child(3),
    table.tedbir tbody tr td:nth-child(5),
    table.tedbir tbody tr td:nth-child(7) { text-align: center !important; }
    table.mat td.matEt,
    table.mat td.matMetin { font-weight: 700 !important; text-align: left !important; }
    table.mat td.matEt { width: 32%; }
    table.mat td.matMetin { padding: 4px 6px; }
    table.sayi td { text-align: left !important; font-weight: 700 !important; }
    table.sahis tbody td:nth-child(1),
    table.sahis tbody td:nth-child(2),
    table.sahis tbody td:nth-child(3),
    table.sahis tbody td:nth-child(5),
    table.sahis tbody td:nth-child(6),
    table.sahis tbody td:nth-child(7),
    table.sahis tbody td:nth-child(8) { text-align: center !important; }
    table.sahis tbody td:nth-child(4) { text-align: left !important; }
    table.sahis tbody td:nth-child(8) {
      text-align: center !important;
      word-break: normal !important;
      overflow-wrap: normal !important;
    }
    table.sahis th { background: #fff; font-weight: 700 !important; text-align: center; font-size: 11pt; }
    .dgInline { display: inline-block; min-width: 60px; padding: 0 4px; }
    div.ozetKutu {
      border: 1px solid #000;
      padding: 8px 10px 14px;
      margin-top: 14px;
      box-sizing: border-box;
    }
    div.ozetGovde { text-align: justify; line-height: 1.45; font-size: 11pt; }
    div.ozetGovde p { margin: 0; padding: 0; text-indent: 0; }
    div.ozetGovde b, div.ozetGovde strong { font-weight: 700; }
    div.ozetGovde i, div.ozetGovde em { font-style: italic; }
    p.arzSonImza { text-align: justify; text-indent: 1.25cm; margin: 10px 0 0; font-size: 11pt; font-weight: 400; }
    table.imzaTablo {
      width: 42%;
      margin-left: auto;
      margin-right: 0;
      border-collapse: collapse;
      margin-top: 4px;
    }
    table.imzaTablo td.imSade {
      border: none !important;
      padding: 1px 4px;
      line-height: 1.2;
      text-align: center;
      vertical-align: middle;
      font-size: 11pt;
      font-weight: 400;
    }
    div.onayTekSatirDis {
      margin-top: 10px;
      width: 100%;
      box-sizing: border-box;
    }
    p.onayTekSatirSol {
      margin: 0;
      padding: 0;
      text-align: left;
      font-size: 11pt;
      font-weight: 400;
    }
  `;

  /**
   * Gerçek .docx üretici (Microsoft Word ile birebir uyumlu).
   * Word'de metin düzenlenebilir; görünüm önizlemeye yakın olur (Word kendi yerleşim motorunu kullanır).
   */
  const sFormuWordIndir = async () => {
    const f = aktifSFormu;
    const seciliK = sFormuKutuphane.find((k) => k.id === seciliSFormuId);
    const guvenliAd = indirmeDosyaAdiOlustur(
      {
        kayitEtiketi: "S FORM",
        dosyaNo: metin(f.savcilikHazirlikNo) || seciliK?.dosyaNo || "Dosyasız",
        kayitTarihi: seciliK?.kayitTarihi
      },
      { ek: metin(f.formAdi) || "S Formu Word", uzanti: ".docx" }
    );

    try {
      const doc = sFormuDocxBelgesiOlustur(f);
      const blob = await DocxPacker.toBlob(doc);
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = guvenliAd;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
    } catch (err) {
      alert(`Word indirme hatası: ${err.message || err}`);
    }
  };

  const sFormuPdfIndir = async () => {
    const govde = sFormuHtmlUret(aktifSFormu);
    const htmlIcerik = `<!DOCTYPE html><html><head><meta charset="UTF-8">
<style>${sFormuYazdirCss}</style></head>
<body><div style="padding:1.5cm 1cm 1.5cm 1.5cm; background:#fff; box-sizing:border-box;">${govde}</div></body></html>`;

    // iframe izolasyonu — ana sayfa düzenini bozmaz
    const iframe = document.createElement("iframe");
    iframe.setAttribute("aria-hidden", "true");
    iframe.style.cssText =
      "position:fixed;top:0;left:0;width:794px;height:1123px;" +
      "border:none;visibility:hidden;pointer-events:none;z-index:-9999;";
    document.body.appendChild(iframe);

    try {
      const iDoc = iframe.contentDocument || iframe.contentWindow.document;
      iDoc.open();
      iDoc.write(htmlIcerik);
      iDoc.close();

      await new Promise((resolve) => setTimeout(resolve, 200));

      const canvas = await html2canvas(iDoc.body, {
        scale: 2,
        useCORS: true,
        backgroundColor: "#ffffff",
        scrollX: 0,
        scrollY: 0,
        windowWidth: 794,
        windowHeight: 1123
      });

      const imgData = canvas.toDataURL("image/png");
      const pdf = new jsPDF({ unit: "mm", format: "a4", orientation: "portrait" });
      const sayfaGenislik = pdf.internal.pageSize.getWidth();
      const sayfaYukseklik = pdf.internal.pageSize.getHeight();
      const imgYuksekligiMm = (canvas.height * sayfaGenislik) / canvas.width;
      let kalanYukseklikMm = imgYuksekligiMm;
      let kaynakYBaslangic = 0;

      if (imgYuksekligiMm <= sayfaYukseklik) {
        pdf.addImage(imgData, "PNG", 0, 0, sayfaGenislik, imgYuksekligiMm);
      } else {
        while (kalanYukseklikMm > 0) {
          pdf.addImage(imgData, "PNG", 0, -kaynakYBaslangic, sayfaGenislik, imgYuksekligiMm);
          kalanYukseklikMm -= sayfaYukseklik;
          kaynakYBaslangic += sayfaYukseklik;
          if (kalanYukseklikMm > 0) pdf.addPage();
        }
      }

      const seciliK = sFormuKutuphane.find((k) => k.id === seciliSFormuId);
      pdf.save(
        indirmeDosyaAdiOlustur(
          {
            kayitEtiketi: "S FORM",
            dosyaNo: metin(aktifSFormu.savcilikHazirlikNo) || seciliK?.dosyaNo || "Dosyasız",
            kayitTarihi: seciliK?.kayitTarihi
          },
          { ek: metin(aktifSFormu.formAdi) || "S Formu PDF", uzanti: ".pdf" }
        )
      );
    } catch (err) {
      alert(`PDF indirme hatası: ${err.message || err}`);
    } finally {
      if (iframe.parentNode) document.body.removeChild(iframe);
    }
  };

  const belgeArsivModaliniBekle = () =>
    new Promise((resolve) => {
      belgeArsivModalTamamRef.current = resolve;
    });

  const belgeArsivDuzenlemeKapat = (sonuc) => {
    setBelgeArsivDuzenleme((onceki) => {
      if (onceki?.onizlemeUrl) URL.revokeObjectURL(onceki.onizlemeUrl);
      return null;
    });
    const tamam = belgeArsivModalTamamRef.current;
    belgeArsivModalTamamRef.current = null;
    if (typeof tamam === "function") tamam(sonuc);
  };

  const belgeArsivModaliniAc = (kayit, taslakSatir) => {
    const blob = sFormuPdfArsivBlobuOlustur(kayit);
    const onizlemeUrl = blob ? URL.createObjectURL(blob) : "";
    setBelgeArsivDuzenleme({
      kayit,
      taslakSatir: genelIstatistikTaslakSatirHazirla(taslakSatir),
      onizlemeUrl
    });
    return belgeArsivModaliniBekle();
  };

  const belgeArsivTaslakAlaniGuncelle = (anahtar, deger) => {
    setBelgeArsivDuzenleme((onceki) => {
      if (!onceki) return onceki;
      const taslakSatir = { ...onceki.taslakSatir, [anahtar]: deger };
      if (anahtar === "operasyonAdiKodu") {
        taslakSatir.operasyonAdiKodu = operasyonAdiKoduFormatla(deger);
      }
      if (anahtar === "konusu") taslakSatir.konusu = "";
      return { ...onceki, taslakSatir };
    });
  };

  const belgeArsivIstatistikKaydet = async () => {
    if (!belgeArsivDuzenleme) return;
    const taslak = genelIstatistikTaslakSatirHazirla(belgeArsivDuzenleme.taslakSatir);
    if (!metin(taslak.sorusturmaNo)) {
      alert("Genel İstatistik için Soruşturma No zorunludur.");
      return;
    }
    const guncelKayit = {
      ...belgeArsivDuzenleme.kayit,
      istatistikSatir: taslak
    };
    try {
      await sFormuPdfArsivKaydiniGuncelle(guncelKayit);
      setSFormuPdfArsivi((prev) => prev.map((k) => (k.id === guncelKayit.id ? guncelKayit : k)));

      const kaliciTaslak = genelIstatistikSatirArsiveIsaretle({
        ...taslak,
        duzenlemeTarihcesi: `S Formu Aktarımı - ${new Date().toLocaleString("tr-TR")}`,
        id: `arsiv-sform-${taslak.sorusturmaNo ? genelIstatistikSorusturmaNoBirlestirmeAnahtari(taslak.sorusturmaNo) : Date.now() + Math.random().toString(16).slice(2, 6)}`
      });
      const guncel = genelIstatistikSatirlariBirlestir(genelIstatistikSunucuSatirlari, [kaliciTaslak]);
      genelIstatistikSunucuyaYaz(guncel);
      alert("Kayıt Genel İstatistik tablosuna eklendi.");

      belgeArsivDuzenlemeKapat(true);
    } catch (err) {
      alert(`Arşiv kaydı güncellenemedi: ${err?.message || err}`);
    }
  };

  const belgeArsivIstatistikDuzenle = async (kayit) => {
    await belgeArsivModaliniAc(kayit, kayit.istatistikSatir || bosGenelIstatistikSatir());
  };

  const belgeArsivPdfOcrDurumuYaz = (dosyaAdi, durum) => {
    if (!durum) {
      setSFormuBelgeArsivDurum("");
      return;
    }
    if (durum.asama === "sayfa") {
      setSFormuBelgeArsivDurum(
        `${dosyaAdi} — PDF OCR: sayfa ${durum.sayfaNo}/${durum.toplamSayfa}`
      );
      return;
    }
    setSFormuBelgeArsivDurum(`${dosyaAdi} — PDF OCR %${durum.yuzde ?? 0}`);
  };

  const sFormuPdfArsiveYukle = async (event) => {
    const dosyalar = Array.from(event.target.files || []);
    if (!dosyalar.length) return;
    setSFormuPdfArsivYukleniyor(true);
    const basarisiz = [];
    try {
      for (const dosya of dosyalar) {
        try {
          const tampon = await dosya.arrayBuffer();
          const dosyaDizisi = new Uint8Array(new Uint8Array(tampon));
          let ocrKullanildi = false;

          setSFormuBelgeArsivDurum(`${dosya.name} — PDF okunuyor…`);
          const cikarilanForm = await sFormuPdfDosyasindanFormCikar(dosyaDizisi, (durum) => {
            if (durum?.asama === "sayfa" || durum?.asama === "ocr") {
              ocrKullanildi = true;
              belgeArsivPdfOcrDurumuYaz(dosya.name, durum);
            }
          });
          setSFormuBelgeArsivDurum("");

          const taslakSatir = cikarilanForm
            ? sFormuGenelIstatistikSatirinaDonustur(cikarilanForm)
            : bosGenelIstatistikSatir();

          const kayit = await sFormuPdfArsiveEkle({
            dosyaAdi: dosya.name,
            dosyaDizisi,
            cikarilanForm,
            istatistikSatir: null,
            belgeTuru: "pdf",
            mimeType: "application/pdf"
          });
          setSFormuPdfArsivi((prev) => [kayit, ...prev]);

          const otomatikKayit =
            !ocrKullanildi &&
            cikarilanForm &&
            sFormuPdfFormuYeterliMi(cikarilanForm) &&
            metin(taslakSatir.sorusturmaNo);

          if (otomatikKayit) {
            const guncelKayit = { ...kayit, istatistikSatir: taslakSatir };
            await sFormuPdfArsivKaydiniGuncelle(guncelKayit);
            setSFormuPdfArsivi((prev) => prev.map((k) => (k.id === guncelKayit.id ? guncelKayit : k)));
            continue;
          }

          const onaylandi = await belgeArsivModaliniAc(kayit, taslakSatir);
          if (!onaylandi) {
            await sFormuPdfArsivdenSil(kayit.id);
            setSFormuPdfArsivi((prev) => prev.filter((k) => k.id !== kayit.id));
          }
        } catch (err) {
          basarisiz.push(`${dosya.name}: ${err?.message || err}`);
        }
      }
      if (basarisiz.length) alert(basarisiz.join("\n"));
    } finally {
      setSFormuBelgeArsivDurum("");
      setSFormuPdfArsivYukleniyor(false);
      if (sFormuPdfArsivInputRef.current) sFormuPdfArsivInputRef.current.value = "";
      if (genelIstatistikPdfInputRef.current) genelIstatistikPdfInputRef.current.value = "";
    }
  };

  const sFormuPdfArsivKaydiSil = async (kayitId) => {
    if (!window.confirm("Seçili PDF arşiv kaydı silinsin mi?")) return;
    try {
      await sFormuPdfArsivdenSil(kayitId);
      setSFormuPdfArsivi((prev) => prev.filter((k) => k.id !== kayitId));
    } catch (err) {
      alert(`PDF arşiv kaydı silinemedi: ${err?.message || err}`);
    }
  };

  const sFormuPdfArsivIndir = (kayit) => {
    const blob = sFormuPdfArsivBlobuOlustur(kayit);
    if (!blob) {
      alert("PDF dosyası bulunamadı.");
      return;
    }
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = indirmeDosyaAdiOlustur(
      {
        kayitEtiketi: "S FORM",
        dosyaNo:
          kayit.istatistikSatir?.dosyaNo ||
          savcilikDosyaNoMetni(kayit.cikarilanForm?.savcilikHazirlikNo) ||
          String(kayit.dosyaAdi || "").replace(/\.pdf$/i, "") ||
          "Dosyasız",
        kayitTarihi: kayit.yuklemeTarihi
      },
      { ek: "PDF Arşiv", uzanti: ".pdf" }
    );
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  };

  const sFormuPdfArsivFormaAktar = (kayit) => {
    const form = kayit?.cikarilanForm;
    if (!form) {
      alert("Bu arşiv kaydından form verisi okunamadı.");
      return;
    }
    setAktifSFormu({
      ...yeniSFormu(),
      ...form,
      operasyonAdiKodu: operasyonAdiKoduFormatla(form.operasyonAdiKodu),
      cmkTedbirleri: { ...sFormuCmkBaslangic(), ...(form.cmkTedbirleri || {}) },
      sahisListesi: sFormuSahisListesiSirala(form.sahisListesi),
      olusturmaTarihi: new Date().toISOString(),
      guncellemeTarihi: new Date().toISOString()
    });
    setSeciliSFormuId("");
    setSFormuKaynakOperasyonSecimi("");
    setSFormuKaynakMahkemeSecimi("");
  };

  const sFormuGenelIstatistigeAktar = () => {
    const satir = sFormuGenelIstatistikSatirinaDonustur(aktifSFormu);

    const sn = metin(satir.sorusturmaNo);
    const kod = operasyonAdiKoduFormatla(satir?.operasyonAdiKodu ?? "");

    if (!sn && !kod) {
      alert(
        'Genel istatistiğe aktarmak için "Savcılık Hazırlık Numarası" veya "Operasyon Adı-Kodu" dolu olmalıdır.'
      );
      return;
    }

    // Tabloda çakışan bir kayıt var mı (kök arşiv veya daha önce eklenen) — bilgi amaçlı
    const hedefAnahtar = kod
      ? `kod:${kod}`
      : `sn:${genelIstatistikSorusturmaNoBirlestirmeAnahtari(sn)}`;

    const tablodaVarMi = genelIstatistikSunucuSatirlari.some(
      (s) => genelIstatistikSatirBirlestirmeAnahtari(s) === hedefAnahtar
    );

    // Mevcut arsiv-sform kaydını (varsa) bul ve ID'sini koru
    const snNorm = sn ? genelIstatistikSorusturmaNoBirlestirmeAnahtari(sn) : "";
    const mevcutArsivSform = genelIstatistikSunucuSatirlari.find((s) => {
      if (!String(s?.id ?? "").startsWith("arsiv-sform-")) return false;
      const sKod = operasyonAdiKoduFormatla(s.operasyonAdiKodu ?? "");
      const sSn = genelIstatistikSorusturmaNoBirlestirmeAnahtari(String(s.sorusturmaNo ?? "").trim());
      if (kod) return sKod === kod;
      if (snNorm && sSn === snNorm) return true;
      return false;
    });

    // ID belirle: eski arsiv-sform kaydı varsa ID'sini koru, yoksa yeni oluştur
    const benzersizIdEk = Date.now().toString(36) + Math.random().toString(16).slice(2, 5);
    const yeniId = mevcutArsivSform
      ? mevcutArsivSform.id
      : `arsiv-sform-${sn ? genelIstatistikSorusturmaNoBirlestirmeAnahtari(sn) : benzersizIdEk}-${benzersizIdEk}`;

    // S formu satırını kayıtlı aktarım listesine ekle / güncelle
    const kaliciTaslak = genelIstatistikSatirArsiveIsaretle({
      ...satir,
      duzenlemeTarihcesi: `S Formu Aktarımı - ${new Date().toLocaleString("tr-TR")}`,
      id: yeniId
    });

    let guncelSatirlar;
    try {
      const mevcutKayitlar = genelIstatistikSunucuSatirlari;
      // Birleştirme: mevcutArsivSform varsa onu satır üzerine güncelle;
      // kök arşiv satırıyla aynı anahtar ise genelIstatistikSatirAlanlariBirlestir
      // artık kök satırı da güncelleyecek (ilk fix sayesinde)
      if (mevcutArsivSform) {
        guncelSatirlar = mevcutKayitlar.map((s) =>
          s.id === mevcutArsivSform.id ? { ...s, ...satir, id: s.id } : s
        );
      } else {
        guncelSatirlar = genelIstatistikSatirlariBirlestir(mevcutKayitlar, [kaliciTaslak]);
      }
      genelIstatistikSunucuyaYaz(guncelSatirlar);
    } catch (err) {
      alert("Kayıt Genel İstatistik dosyasına yazılamadı: " + err.message);
      return;
    }

    // Kök arşiv satırı da varsa tablo düzenlemelerine de ekle (çift güvence)
    if (tablodaVarMi && hedefAnahtar) {
      const guncellenecekAlanlar = {};
      for (const key in satir) {
        if (satir[key] !== "" && satir[key] !== null && satir[key] !== undefined && satir[key] !== "-") {
          guncellenecekAlanlar[key] = satir[key];
        }
      }
      setGenelIstatistikTabloDuzenlemeleri((onceki) => {
        const yeniGuncellenenler = {
          ...onceki.guncellenenler,
          [hedefAnahtar]: { ...(onceki.guncellenenler[hedefAnahtar] || {}), ...guncellenecekAlanlar }
        };
        const yeni = { ...onceki, guncellenenler: yeniGuncellenenler };
        try { genelIstatistikTabloDuzenlemeleriYaz(yeni); } catch {}
        return yeni;
      });
    }

    // S formundan aktarım sonrası anlık Excel yedeği al
    void genelIstatistikTabloExcelYedekle(guncelSatirlar);

    if (tablodaVarMi) {
      alert("S Formu verileri tablodaki mevcut operasyon kaydına başarıyla işlendi!");
    } else {
      alert("S Formu verileri Genel İstatistik tablosuna yeni satır olarak eklendi!");
    }
    setAktifMenu("baglanti_analizi");
  };

  const operasyonSatiriGuncelle = (satirId, alan, deger) => {
    if (alan === "tckn" || alan === "adSoyad") return;
    const yakalamaDurumDegisimi = !mahkemeDurumuSayfasi && alan === "yakalamaDurumu";
    if (yakalamaDurumDegisimi) {
      const ozelDurum = mahkemeOzelDurumuYakalamaDurumundan(
        operasyonKaynakYakalamaDurumu({ yakalamaDurumu: deger })
      );
      if (ozelDurum) {
        setMahkemeSatirlari((prev) =>
          prev.map((satir) =>
            satir.id === satirId
              ? {
                  ...satir,
                  yakalamaDurumu: "İŞLEM YAPILMADI",
                  ilce: ozelDurum
                }
              : satir
          )
        );
      }
    }
    const alanUygula = (satir) => {
      const guncel = {
        ...satir,
        [alan]: alan === "adSoyad" ? adSoyadIsimNormalSoyisimBuyukYap(deger) : deger
      };
      if (alan === "paraMiktari") {
        const temiz = paraRakamlariniAyikla(deger);
        if ((satir.paraBirimi || "TL") === "USD") guncel.paraMiktariUsd = temiz;
        else guncel.paraMiktariTl = temiz;
      }
      if (
        mahkemeDurumuSayfasi &&
        alan === "ilIciDisi" &&
        String(deger).toLocaleUpperCase("tr-TR") !== "SEGBİS"
      ) {
        guncel.il = "";
      }
      if (
        mahkemeDurumuSayfasi &&
        alan === "il" &&
        String(satir.ilIciDisi).toLocaleUpperCase("tr-TR") !== "SEGBİS"
      ) {
        guncel.il = "";
      }
      return guncel;
    };

    const tumuModu = takipCokluSecim === COKLU_DOSYA_TUMU && takipCokluOturumlar.length > 0;
    const kaynakSatir = tumuModu
      ? takipCokluOturumlar.flatMap((o) => o.satirlar || []).find((s) => s.id === satirId)
      : aktifSatirlar.find((s) => s.id === satirId);
    const kaynakTckn = tcknTemizle(kaynakSatir?.tckn);
    const ortakSenkron =
      Boolean(kaynakTckn) && (takipOrtakSupheli.tcknOturumlar.get(kaynakTckn)?.length ?? 0) > 1;

    const satirGuncelle = (satir) => {
      const eslesir =
        satir.id === satirId ||
        (ortakSenkron && kaynakTckn && tcknTemizle(satir.tckn) === kaynakTckn);
      if (!eslesir) return satir;
      return alanUygula(satir);
    };

    if (tumuModu) {
      setTakipCokluOturumlar((prev) =>
        prev.map((o) => ({ ...o, satirlar: (o.satirlar || []).map(satirGuncelle) }))
      );
      return;
    }
    setAktifSatirlar((prev) => prev.map(satirGuncelle));
    if (takipCokluSecim && takipCokluSecim !== COKLU_DOSYA_TUMU) {
      setTakipCokluOturumlar((prev) =>
        prev.map((o) =>
          o.id === takipCokluSecim ? { ...o, satirlar: o.satirlar.map(satirGuncelle) } : o
        )
      );
    }
  };

  const operasyonSatiriEkle = () => {
    setAktifSatirlar((prev) => {
      const next = [...prev, yeniOperasyonSatiri(prev.length + 1)];
      if (takipCokluSecim && takipCokluSecim !== COKLU_DOSYA_TUMU) {
        setTakipCokluOturumlar((oturumlar) =>
          oturumlar.map((o) => (o.id === takipCokluSecim ? { ...o, satirlar: next } : o))
        );
      }
      return next;
    });
  };
  const materyalSatiriniTemizle = (satir) => {
    const guncel = {
      ...satir,
      telefon: "",
      simKart: "",
      laptop: "",
      tablet: "",
      hardDisk: "",
      flashBellek: "",
      hafizaKarti: "",
      tufek: "",
      tabanca: "",
      fisek: "",
      paraMiktariTl: "",
      paraMiktariUsd: "",
      usdAktif: false,
      paraBirimi: "TL",
      diger: ""
    };
    operasyonMateryalEkKolonlari.forEach((k) => {
      guncel[`ek_${k.id}`] = "";
    });
    return guncel;
  };

  const operasyonMateryalAlanlariniTemizle = () => {
    if (mahkemeDurumuSayfasi) return;

    const tumuModu =
      takipCokluSecim === COKLU_DOSYA_TUMU && takipCokluOturumlar.length > 0;
    const gorunenSatirSayisi = tumuModu
      ? takipCokluOturumlar.reduce((n, o) => n + (o.satirlar?.length || 0), 0)
      : operasyonSatirlariSirali.length;

    if (gorunenSatirSayisi === 0) {
      alert("Temizlenecek materyal verisi bulunamadı.");
      return;
    }

    const onay = window.confirm(
      tumuModu
        ? "Uyarı: Tüm dosyalardaki materyal alanları (telefon, sim kart, cihazlar, para, diğer) temizlenecek. Devam edilsin mi?"
        : "Uyarı: Bu dosyadaki tüm satırların materyal alanları temizlenecek. Devam edilsin mi?"
    );
    if (!onay) return;

    if (tumuModu) {
      setTakipCokluOturumlar((prev) =>
        prev.map((o) => ({
          ...o,
          satirlar: (o.satirlar || []).map(materyalSatiriniTemizle)
        }))
      );
      alert("Tüm dosyalardaki materyal alanları temizlendi.");
      return;
    }

    if (takipCokluOturumlar.length > 0 && takipCokluSecim) {
      setTakipCokluOturumlar((prev) =>
        prev.map((o) =>
          o.id === takipCokluSecim
            ? { ...o, satirlar: (o.satirlar || []).map(materyalSatiriniTemizle) }
            : o
        )
      );
    }

    setAktifSatirlar((prev) => prev.map(materyalSatiriniTemizle));
    alert("Materyal alanlarının tamamı temizlendi.");
  };
  const operasyonIstatistikExcelIndir = async (kapsam = "materyal") => {
    const cokluTumuExcel = takipCokluTumuGorunumu && takipCokluOturumlar.length > 1;
    const exceldeSatirVar = cokluTumuExcel
      ? takipCokluOturumlar.some((o) => (o.satirlar || []).length > 0)
      : operasyonSatirlariSirali.length > 0;
    if (!exceldeSatirVar) {
      alert(
        mahkemeDurumuSayfasi
          ? "Önce mahkeme takip verisi yükleyin."
          : "Önce operasyon verisi yükleyin."
      );
      return;
    }
    try {
      const ExcelJSImport = await import("exceljs");
      const ExcelJS = ExcelJSImport.default ?? ExcelJSImport;
      const wb = new ExcelJS.Workbook();
      const ws = wb.addWorksheet(mahkemeDurumuSayfasi ? "Mahkeme" : "Operasyon");
      ws.pageSetup = {
        paperSize: 9,
        orientation: "landscape",
        fitToPage: true,
        fitToWidth: 1,
        fitToHeight: 0,
        margins: { left: 0.3, right: 0.3, top: 0.4, bottom: 0.4, header: 0.2, footer: 0.2 }
      };

      const yakalanmaModu = kapsam === "yakalanma";
      const idToEkExcel = new Map(operasyonEkKolonlar.map((e) => [e.id, e]));

      const excelKolonBasligi = (kol) => {
        if (kol.kind === "ek") return kol.etiket || "SÜTUN";
        if (mahkemeDurumuSayfasi) {
          if (kol.key === "yakalamaDurumu") return "MAHKEME DURUMU";
          if (kol.key === "ilIciDisi") return "İFADE ALINMA YÖNTEMİ";
          if (kol.key === "il") return "SEGBİS İLİ";
          if (kol.key === "ilce") return "ÖZEL DURUM";
        }
        return kol.etiket;
      };

      const excelAdSoyadHucre = (satir, oturumId) => {
        const ad = metin(satir.adSoyad);
        if (!takipCokluOrtakAktif || !oturumId) return ad;
        const ortakEtiketler = cokluDosyaOrtakSupheliDigerEtiketler(
          satir.tckn,
          oturumId,
          takipOrtakSupheli
        );
        if (!ortakEtiketler.length) return ad;
        return `${ad}\n${ortakEtiketler.map((et) => `(Ortak Şüpheli ${et})`).join(" ")}`;
      };

      const excelHucreMetni = (satir, kol, satirIndex, baglam = {}) => {
        if (kol.kind === "ek") return metin(satir[`ek_${kol.id}`]);
        if (kol.key === "sn") return satirIndex + 1;
        if (kol.key === "adSoyad") return excelAdSoyadHucre(satir, baglam.oturumId);
        if (kol.key === "paraMiktari") return paraTrGoster(satir.paraMiktariTl || "");
        if (kol.key === "tck135UygulanmaDurumu") {
          return String(satir.tck135UygulanmaDurumu || "").toLocaleUpperCase("tr-TR") === "VAR" ? "VAR" : "";
        }
        if (mahkemeDurumuSayfasi && kol.key === "il") {
          return String(satir.ilIciDisi ?? "").toLocaleUpperCase("tr-TR") === "SEGBİS"
            ? metin(satir.il)
            : "";
        }
        if (mahkemeDurumuSayfasi && kol.key === "ilce") {
          return metin(satir.ilce);
        }
        return metin(satir[kol.key]);
      };

      const excelAdSoyadHucreStil = (cell, satir, oturumId) => {
        if (!takipCokluOrtakAktif || !oturumId) return;
        const ortakEtiketler = cokluDosyaOrtakSupheliDigerEtiketler(
          satir.tckn,
          oturumId,
          takipOrtakSupheli
        );
        if (!ortakEtiketler.length) return;
        const ad = metin(satir.adSoyad);
        const altSatir = ortakEtiketler.map((et) => `(Ortak Şüpheli ${et})`).join(" ");
        cell.value = {
          richText: [
            { text: ad, font: { bold: true, color: { argb: "FFEA580C" }, name: "Calibri", size: 11 } },
            {
              text: `\n${altSatir}`,
              font: { bold: false, color: { argb: "FFEA580C" }, name: "Calibri", size: 10 }
            }
          ]
        };
        cell.alignment = { vertical: "middle", horizontal: "left", wrapText: true };
      };

      const excelYakalanmaKolonlari = mahkemeDurumuSayfasi
        ? operasyonTabloKolonGorunur
        : operasyonTabloKolonGorunur.filter((k) => operasyonKolonBolgesi(k, idToEkExcel) === "yakalanma");

      const kimlikAnahtarlari = new Set(["sn", "tckn", "adSoyad"]);
      const excelMateryalDetayKolonlari = operasyonTabloKolonGorunur.filter(
        (k) =>
          (k.kind === "builtin" && kimlikAnahtarlari.has(k.key)) ||
          operasyonKolonBolgesi(k, idToEkExcel) === "materyal"
      );

      const excelDetayKolonlari = (yakalanmaModu ? excelYakalanmaKolonlari : excelMateryalDetayKolonlari).filter(
        (k) => !(k.kind === "builtin" && k.key === "tck135UygulanmaDurumu")
      );
      const detayBaslik = excelDetayKolonlari.map(excelKolonBasligi);

      const materyalOzetEkSatirlari = operasyonMateryalEkKolonlari.map((k) => [
        String(k.etiket || "SÜTUN").toLocaleUpperCase("tr-TR"),
        operasyonIstatistik.materyalEk[k.id] ?? 0
      ]);

      const ozetSatirlar = yakalanmaModu
        ? mahkemeDurumuSayfasi
          ? [
              ["MAHKEME DURUMU ÖZETİ", ""],
              ["MAHKEME DURUMU", "TOPLAM ŞAHIS"],
              ...MAHKEME_DURUMU_SIRASI.flatMap((durum) => {
                if (durum !== "İŞLEM YAPILMADI") {
                  return [[durum, mahkemeDurumuIstatistik.durum[durum] || 0]];
                }
                const ozelListe = mahkemeDurumuIstatistik.islemYapilmadiOzel || [];
                if (ozelListe.length === 0) {
                  return [[`İŞLEM YAPILMADI`, mahkemeDurumuIstatistik.durum[durum] || 0]];
                }
                return ozelListe.map((oz) => [
                  `İŞLEM YAPILMADI · ${oz.etiket}`,
                  oz.sayi
                ]);
              }),
              [
                "TOPLAM ŞAHIS",
                cokluTumuExcel && takipOrtakSupheli.ortakTekrarSayisi > 0
                  ? `${mahkemeDurumuIstatistik.toplam} (+ ${takipOrtakSupheli.ortakTekrarSayisi} ortak şüpheli)`
                  : mahkemeDurumuIstatistik.toplam
              ]
            ]
          : [
              ["YAKALANMA DURUMU ÖZETİ", ""],
              ["HEDEF DURUMU", "TOPLAM ŞAHIS"],
              ["ŞAHIS ELDE", operasyonIstatistik.durum.sahisElde],
              ["FİRAR", operasyonIstatistik.durum.firar],
              ["ASKERDE", operasyonIstatistik.durum.asker],
              ["YURTDIŞI", operasyonIstatistik.durum.yurtdisi],
              ["CEZAEVİNDE", operasyonIstatistik.durum.cezaevinde],
              [
                "TOPLAM ŞAHIS",
                cokluTumuExcel && takipOrtakSupheli.ortakTekrarSayisi > 0
                  ? `${operasyonIstatistik.toplam} (+ ${takipOrtakSupheli.ortakTekrarSayisi} ortak şüpheli)`
                  : operasyonIstatistik.toplam
              ]
            ]
        : [
            ["MATERYAL DURUMU ÖZETİ", ""],
            ["MATERYAL", "TOPLAM"],
            ["TELEFON", operasyonIstatistik.materyal.telefon],
            ["SİM KART", operasyonIstatistik.materyal.simKart],
            ["PC/LAPTOP", operasyonIstatistik.materyal.laptop],
            ["TABLET", operasyonIstatistik.materyal.tablet],
            ["HARD DİSK", operasyonIstatistik.materyal.hardDisk],
            ["FLASH BELLEK", operasyonIstatistik.materyal.flashBellek],
            ["HAFIZA KARTI", operasyonIstatistik.materyal.hafizaKarti],
            ["TÜFEK", operasyonIstatistik.materyal.tufek],
            ["TABANCA", operasyonIstatistik.materyal.tabanca],
            ["FİŞEK", operasyonIstatistik.materyal.fisek],
            ["PARA TL", operasyonIstatistik.materyal.paraMiktariTl],
            ...(operasyonDigerOzetMetni ? [["DİĞER", operasyonDigerOzetMetni]] : []),
            ...materyalOzetEkSatirlari
          ];

      const excelSatirPlani = [];
      if (cokluTumuExcel) {
        takipCokluOturumlar.forEach((o) => {
          const ayiriciMetin = `${metin(o.dosyaNo)}${
            o.ssmNo ? ` · ${ssmNoFormatla(o.ssmNo)}` : ""
          } · ${(o.satirlar || []).length} şahıs`;
          excelSatirPlani.push({ tip: "ayirici", metin: ayiriciMetin });
          takipSatirlariSirala(o.satirlar).forEach((satir, satirIndex) => {
            excelSatirPlani.push({ tip: "veri", satir, oturumId: o.id, satirIndex });
          });
        });
      } else {
        operasyonSatirlariSirali.forEach((satir, satirIndex) => {
          excelSatirPlani.push({ tip: "veri", satir, oturumId: null, satirIndex });
        });
      }

      const detaySatirlar = excelSatirPlani
        .filter((p) => p.tip === "veri")
        .map((p) =>
          excelDetayKolonlari.map((kol) =>
            excelHucreMetni(p.satir, kol, p.satirIndex, { oturumId: p.oturumId })
          )
        );

      const widths = excelDetayKolonlari.map((kol, idx) => {
        const baslik = excelKolonBasligi(kol);
        const ornekDegerler = detaySatirlar.map((satir) => satir[idx]);
        return excelSutunGenisligiBelirle(baslik, ornekDegerler);
      });

      const hexToArgb = (hex) => {
        const temiz = String(hex || "").trim();
        if (!temiz.startsWith("#") || temiz.length !== 7) return null;
        return `FF${temiz.slice(1).toUpperCase()}`;
      };
      const applyCellFill = (cell, hex) => {
        const argb = hexToArgb(hex);
        if (!argb) return;
        cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb } };
      };
      const setRowFill = (row, hex) => {
        row.eachCell({ includeEmpty: true }, (cell) => applyCellFill(cell, hex));
      };

      const detayBaslikSatiriNo = 1;
      const excelDosyaAdiGuvenli = (s) =>
        metin(s)
          .replace(/[\\/:*?"<>|]/g, " ")
          .replace(/\s+/g, "_")
          .trim();
      const dosyaNoBaslik = cokluTumuExcel
        ? takipCokluOturumlar
            .map((o) => metin(o.dosyaNo).trim())
            .filter(Boolean)
            .join(" ve ") || "TÜM DOSYALAR"
        : metin(aktifDosyaNo).trim() || "DOSYA NUMARASI YOK";
      const raporBaslikMetni = yakalanmaModu
        ? mahkemeDurumuSayfasi
          ? "MAHKEME DURUMU RAPORU"
          : "YAKALANMA DURUMU RAPORU"
        : "MATERYAL DURUMU RAPORU";
      ws.addRow([`${dosyaNoBaslik} - ${raporBaslikMetni}`]);
      ws.mergeCells(detayBaslikSatiriNo, 1, detayBaslikSatiriNo, detayBaslik.length);
      const detayBaslikHucresi = ws.getCell(detayBaslikSatiriNo, 1);
      detayBaslikHucresi.font = { bold: true, color: { argb: "FFFFFFFF" } };
      applyCellFill(detayBaslikHucresi, "#0f4c81");

      const excelSatirTipi = new Map();
      excelSatirTipi.set(detayBaslikSatiriNo, "raporBaslik");

      const excelKolonBaslikSatiriEkle = (hedefSatirNo) => {
        ws.addRow(detayBaslik);
        const kolonSatir = ws.getRow(hedefSatirNo);
        kolonSatir.font = { bold: true, color: { argb: "FF0F172A" }, name: "Calibri", size: 11 };
        setRowFill(kolonSatir, "#e2f0f7");
        const maxKolonBaslikSatir = detayBaslik.reduce(
          (m, baslik, idx) => Math.max(m, excelHucreSarmaSatirSayisi(baslik, widths[idx])),
          1
        );
        kolonSatir.height = Math.min(54, Math.max(28, maxKolonBaslikSatir * 15));
        detayBaslik.forEach((baslik, idx) => {
          const cell = ws.getCell(hedefSatirNo, idx + 1);
          cell.alignment = { vertical: "middle", horizontal: "center", wrapText: true };
          cell.value = baslik;
        });
        excelSatirTipi.set(hedefSatirNo, "kolonBaslik");
      };

      const adSoyadKolonIdx = excelDetayKolonlari.findIndex((k) => k.key === "adSoyad");
      let satirNo = detayBaslikSatiriNo + 1;
      let ilkKolonBaslikSatiriNo = null;

      if (!cokluTumuExcel) {
        ilkKolonBaslikSatiriNo = satirNo;
        excelKolonBaslikSatiriEkle(satirNo);
        satirNo += 1;
      }

      excelSatirPlani.forEach((plan) => {
        if (plan.tip === "ayirici") {
          ws.addRow([plan.metin]);
          ws.mergeCells(satirNo, 1, satirNo, detayBaslik.length);
          const ayiriciRow = ws.getRow(satirNo);
          ayiriciRow.font = { bold: true, color: { argb: "FF1E40AF" }, name: "Calibri", size: 11 };
          setRowFill(ayiriciRow, "#dbeafe");
          ws.getCell(satirNo, 1).alignment = { vertical: "middle", horizontal: "left", wrapText: true };
          excelSatirTipi.set(satirNo, "ayirici");
          satirNo += 1;
          if (cokluTumuExcel) {
            if (ilkKolonBaslikSatiriNo == null) ilkKolonBaslikSatiriNo = satirNo;
            excelKolonBaslikSatiriEkle(satirNo);
            satirNo += 1;
          }
          return;
        }
        const rowData = excelDetayKolonlari.map((kol) =>
          excelHucreMetni(plan.satir, kol, plan.satirIndex, { oturumId: plan.oturumId })
        );
        ws.addRow(rowData);
        const row = ws.getRow(satirNo);
        if (yakalanmaModu && plan.satir) {
          const durumStili = operasyonDurumRenkStili(plan.satir.yakalamaDurumu);
          if (durumStili?.backgroundColor) setRowFill(row, durumStili.backgroundColor);
        }
        if (adSoyadKolonIdx >= 0) {
          excelAdSoyadHucreStil(ws.getCell(satirNo, adSoyadKolonIdx + 1), plan.satir, plan.oturumId);
        }
        excelSatirTipi.set(satirNo, "veri");
        satirNo += 1;
      });

      ws.columns = widths.map((w) => ({ width: w }));

      const kolonBaslikSatiriNo = ilkKolonBaslikSatiriNo ?? detayBaslikSatiriNo + 1;
      const sonVeriSatiri = satirNo - 1;

      const ozetBaslangicSatiri = sonVeriSatiri + 2;
      ozetSatirlar.forEach((satir, idx) => {
        const satirNo = ozetBaslangicSatiri + idx;
        ws.getCell(satirNo, 3).value = satir[0];
        ws.getCell(satirNo, 4).value = satir[1];
      });
      ws.mergeCells(ozetBaslangicSatiri, 3, ozetBaslangicSatiri, 4);
      ws.getCell(ozetBaslangicSatiri, 3).font = { bold: true, size: 12, color: { argb: "FF0F172A" } };
      applyCellFill(ws.getCell(ozetBaslangicSatiri, 3), "#dbeafe");
      ws.getCell(ozetBaslangicSatiri, 3).alignment = {
        vertical: "middle",
        horizontal: "center",
        wrapText: true
      };

      const ozetBaslikSatiri = ws.getRow(ozetBaslangicSatiri + 1);
      ozetBaslikSatiri.font = { bold: true };
      ozetBaslikSatiri.height = Math.min(
        48,
        Math.max(
          24,
          Math.max(
            excelHucreSarmaSatirSayisi(ws.getCell(ozetBaslangicSatiri + 1, 3).value, 18),
            excelHucreSarmaSatirSayisi(ws.getCell(ozetBaslangicSatiri + 1, 4).value, 18)
          ) * 15
        )
      );
      applyCellFill(ws.getCell(ozetBaslangicSatiri + 1, 3), "#e2e8f0");
      applyCellFill(ws.getCell(ozetBaslangicSatiri + 1, 4), "#e2e8f0");
      ws.getCell(ozetBaslangicSatiri + 1, 3).alignment = {
        vertical: "middle",
        horizontal: "center",
        wrapText: true
      };
      ws.getCell(ozetBaslangicSatiri + 1, 4).alignment = {
        vertical: "middle",
        horizontal: "center",
        wrapText: true
      };
      for (let i = 2; i < ozetSatirlar.length - 1; i += 1) {
        const satirNo = ozetBaslangicSatiri + i;
        const durumMetni = String(ws.getCell(satirNo, 3).value ?? "").trim();
        const durumStili = operasyonDurumRenkStili(durumMetni);
        if (durumStili?.backgroundColor) {
          applyCellFill(ws.getCell(satirNo, 3), durumStili.backgroundColor);
          applyCellFill(ws.getCell(satirNo, 4), durumStili.backgroundColor);
        }
      }

      const detaySonKolon = detayBaslik.length;
      for (let r = detayBaslikSatiriNo; r <= sonVeriSatiri; r += 1) {
        const tip = excelSatirTipi.get(r);
        const ayiriciSatiriMi = tip === "ayirici";
        const kolonBaslikSatiriMi = tip === "kolonBaslik";
        const detayVeriSatiriMi = tip === "veri";
        const satirYukseklik = kolonBaslikSatiriMi
          ? Math.min(
              54,
              Math.max(
                28,
                detayBaslik.reduce(
                  (m, baslik, idx) =>
                    Math.max(m, excelHucreSarmaSatirSayisi(baslik, widths[idx])),
                  1
                ) * 15
              )
            )
          : 20;
        ws.getRow(r).height = satirYukseklik;
        for (let c = 1; c <= detaySonKolon; c += 1) {
          const cell = ws.getCell(r, c);
          cell.border = {
            top: { style: "thin", color: { argb: "FF000000" } },
            left: { style: "thin", color: { argb: "FF000000" } },
            bottom: { style: "thin", color: { argb: "FF000000" } },
            right: { style: "thin", color: { argb: "FF000000" } }
          };
          cell.alignment = {
            vertical: "middle",
            horizontal:
              kolonBaslikSatiriMi || ayiriciSatiriMi || tip === "raporBaslik"
                ? "center"
                : detayVeriSatiriMi
                  ? "left"
                  : "center",
            wrapText:
              kolonBaslikSatiriMi ||
              ayiriciSatiriMi ||
              tip === "raporBaslik" ||
              (detayVeriSatiriMi && c === adSoyadKolonIdx + 1)
          };
          if (!cell.value?.richText && tip !== "kolonBaslik" && tip !== "raporBaslik") {
            cell.font = { ...(cell.font || {}), name: "Calibri", size: 11 };
          }
        }
      }
      for (let r = ozetBaslangicSatiri; r <= ozetBaslangicSatiri + ozetSatirlar.length - 1; r += 1) {
        ws.getRow(r).height = 20;
        for (let c = 3; c <= 4; c += 1) {
          const cell = ws.getCell(r, c);
          cell.border = {
            top: { style: "thin", color: { argb: "FF000000" } },
            left: { style: "thin", color: { argb: "FF000000" } },
            bottom: { style: "thin", color: { argb: "FF000000" } },
            right: { style: "thin", color: { argb: "FF000000" } }
          };
          cell.alignment = { vertical: "middle", horizontal: "center", wrapText: r === ozetBaslangicSatiri + 1 };
          cell.font = { ...(cell.font || {}), name: "Calibri", size: 11 };
        }
      }

      const ozetToplamSatiriNo = ozetBaslangicSatiri + ozetSatirlar.length - 1;
      ws.getCell(ozetToplamSatiriNo, 3).font = { name: "Calibri", size: 13, bold: true };
      ws.getCell(ozetToplamSatiriNo, 4).font = { name: "Calibri", size: 13, bold: true };

      ws.views = [{ state: "frozen", ySplit: kolonBaslikSatiriNo }];

      const raporEk = yakalanmaModu
        ? mahkemeDurumuSayfasi
          ? "Mahkeme Durumu Raporu"
          : "Yakalama Durumu Raporu"
        : "Materyal Durumu Raporu";
      const cokluEk =
        cokluTumuExcel && takipCokluOturumlar.length > 0
          ? `${raporEk} — Tüm Dosyalar`
          : raporEk;
      const dosyaAdi = takipIndirmeDosyaAdi(cokluEk, ".xlsx");

      const buffer = await wb.xlsx.writeBuffer();
      const blob = new Blob([buffer], {
        type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
      });
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = dosyaAdi;
      document.body.appendChild(a);
      a.click();
      a.remove();
      URL.revokeObjectURL(url);
    } catch (err) {
      console.error(err);
      alert("Excel raporu oluşturulurken bir hata oluştu.");
    }
  };

  const yakalamaDurumuEkle = () => {
    const ham = metin(yeniDurumMetni).toLocaleUpperCase("tr-TR");
    if (!ham) return;
    if (ham === "BELİRSİZ" || ham === "BELIRSIZ") {
      alert("Belirsiz seçenei eklenemez.");
      return;
    }
    if (aktifMenu === "mahkeme_durumu_takip") {
      setMahkemeDurumuSecenekleri((prev) => mahkemeDurumlariniSirala([...prev, ham]));
    } else {
      setYakalamaDurumuSecenekleri((prev) => {
        if (prev.includes(ham)) return prev;
        return [...prev, ham];
      });
    }
    setYeniDurumMetni("");
  };

  /** Ad bölümü: her kelime ilk harf büyük (tr-TR), diğerleri küçük */
  const adKelimeyiTrBasBel = (s) => {
    const t = metin(s);
    if (!t) return "";
    return t
      .split(/\s+/)
      .filter(Boolean)
      .map((kelime) => {
        const lower = kelime.toLocaleLowerCase("tr-TR");
        return lower.charAt(0).toLocaleUpperCase("tr-TR") + lower.slice(1);
      })
      .join(" ");
  };

  const soyadBuyukTr = (s) => {
    const t = metin(s);
    if (!t) return "";
    return t.toLocaleUpperCase("tr-TR");
  };

  const matbuuAdParcalari = (kayit) => {
    const adH = kayitAlani(kayit, "ad") || kayitAlani(kayit, "adi");
    const soyH = kayitAlani(kayit, "soyad") || kayitAlani(kayit, "soyadi");
    if (adH || soyH) {
      return { adG: adKelimeyiTrBasBel(adH), soyG: soyadBuyukTr(soyH) };
    }
    const birlesik = metin(kayitAlani(kayit, "ad_soyad"));
    if (!birlesik) return { adG: "", soyG: "" };
    const p = birlesik.split(/\s+/).filter(Boolean);
    if (p.length === 0) return { adG: "", soyG: "" };
    if (p.length === 1) return { adG: adKelimeyiTrBasBel(p[0]), soyG: "" };
    return {
      adG: p.slice(0, -1).map((x) => adKelimeyiTrBasBel(x)).join(" "),
      soyG: soyadBuyukTr(p[p.length - 1])
    };
  };

  const matbuuAdSoyad = (kayit) => {
    const { adG, soyG } = matbuuAdParcalari(kayit);
    return [adG, soyG].filter(Boolean).join(" ");
  };

  /** Tek metin alanındaki tam ad (ör. karar şüphelisi) — son kelime soyad */
  const matbuuKisiAdiMetni = (ham) => {
    const t = metin(ham);
    if (!t) return "";
    const p = t.split(/\s+/).filter(Boolean);
    if (p.length <= 1) return adKelimeyiTrBasBel(t);
    return `${p.slice(0, -1).map((x) => adKelimeyiTrBasBel(x)).join(" ")} ${soyadBuyukTr(
      p[p.length - 1]
    )}`.trim();
  };

  const guvenliDosya = (deger) =>
    metin(deger)
      .replace(/[\\/:*?"<>|]/g, " ")
      .replace(/\s+/g, " ")
      .trim();

  /** İndirme dosya adı parçası: TURHAL_2026-1374 */
  const matbuuSavcilikDosyaDosyaAdi = (kayit) => {
    const ham = metin(kayitAlani(kayit, "savcilik_dosya_numarasi"));
    if (!ham) return "";
    const { yer, dosya } = savcilikDosyaTekKolonParcala(ham);
    const dosyaNorm = metin(dosya).replace(/\//g, "-").replace(/\\/g, "-");
    const yerNorm = metin(yer).toLocaleUpperCase("tr-TR").replace(/\s+/g, "_");
    if (yerNorm && dosyaNorm) {
      return guvenliDosya(`${yerNorm} ${dosyaNorm}`).replace(/\s+/g, "_");
    }
    return guvenliDosya(ham.replace(/\//g, "-")).replace(/\s+/g, "_");
  };

  const a4Html = (baslik, govdeHtml, sayfaEkSinif = "") => `<!doctype html>
<html lang="tr">
<head>
  <meta charset="UTF-8" />
  <style>
    @page { size: A4 portrait; margin: 16mm; }
    html, body { width: 210mm; min-height: 297mm; margin: 0; padding: 0; }
    body { font-family: "Times New Roman", serif; color: #111; font-size: 12pt; line-height: 1.5; }
    body, div, span, p, h1, h2, h3, strong, td, li { font-family: "Times New Roman", serif; font-size: 12pt; }
    p { text-align: justify; text-justify: inter-word; }
    .sayfa { width: 210mm; min-height: 297mm; margin: 0 auto; padding: 16mm; box-sizing: border-box; overflow: visible; background: #fff; position: relative; }
    h1 { text-align: center; margin: 0 0 12px; font-size: 12pt; font-weight: bold; }
    .satir { margin: 5px 0; line-height: 1.5; }
    .etiket { font-weight: bold; display: inline-block; width: 82mm; }
    .kutu { border: 1px solid #444; min-height: 90px; margin-top: 10px; padding: 8px; }
    .imza { margin-top: 18px; display: flex; justify-content: space-between; gap: 8mm; }
    .imza span { flex: 1; text-align: center; }
    .metin { margin-top: 14px; line-height: 1.58; text-align: justify; }
    .ustAramaForm { min-height: 246mm; display: flex; flex-direction: column; }
    /* Üst arama: kimlik satırları sıkı — eşya listesi yukarı kayar */
    .ustAramaForm .satir { margin: 2px 0; line-height: 1.28; }
    .ustAramaForm h2 { margin: 8px 0 5px !important; }
    .ustAramaForm .esyaBosluk { min-height: 115px; }
    .esyaBosluk { min-height: 140px; }
    .ustAramaAlt { margin-top: auto; }
    /* Üst arama tam sayfa: eşya alanı esner, paragraf ve imzalar sayfa altına */
    .sayfa.ustAramaSayfa {
      display: flex;
      flex-direction: column;
      min-height: 297mm;
    }
    .sayfa.ustAramaSayfa > h1 { flex-shrink: 0; }
    .sayfa.ustAramaSayfa .ustAramaForm {
      flex: 1 1 auto;
      min-height: 0;
      display: flex;
      flex-direction: column;
    }
    .sayfa.ustAramaSayfa .ustAramaForm .esyaBosluk {
      flex: 1 1 auto;
      /* Eşya yazımı için ekstra 2–3 satır boşluk (12pt × ~1.5 satır aralığı) */
      min-height: 118px;
    }
    .sayfa.ustAramaSayfa .ustAramaAlt {
      margin-top: 0;
      flex-shrink: 0;
    }
    .sayfa.ustAramaSayfa .ustAramaAlt .metin {
      margin-top: 6px;
    }
  </style>
</head>
<body>
  <div class="sayfa${sayfaEkSinif ? ` ${sayfaEkSinif}` : ""}">
    <h1>${baslik}</h1>
    ${govdeHtml}
  </div>
</body>
</html>`;

  const form1 = (k) =>
    a4Html(
      "ÜST ARAMA TUTANAĞI",
      `
      <div class="ustAramaForm">
        <div class="satir"><span class="etiket">Tutanağın Yapıldığı Yer</span>:</div>
        <div class="satir"><span class="etiket">Tutanağın Yapıldığı Tarih ve Saat</span>: ${tarihAlani(k, "olay_tarihi") || ""} ${kayitAlani(k, "olay_saati") || ""}</div>
        <h2 style="text-align:center; font-size:12pt; font-weight:bold;">YAKALANAN ŞÜPHELİNİN KİMLİK BİLGİLERİ</h2>
        <div class="satir"><span class="etiket">Kimlik Beyan Tipi</span>: ${kayitAlani(k, "kimlik_beyan_tipi") || ""}</div>
        <div class="satir"><span class="etiket">T.C. Kimlik No</span>: ${kayitAlani(k, "tc_no") || ""}</div>
        <div class="satir"><span class="etiket">Adı ve Soyadı</span>: ${matbuuAdSoyad(k) || ""}</div>
        <div class="satir"><span class="etiket">Baba ve Anne Adı</span>: ${[kayitAlani(k, "baba_adi"), kayitAlani(k, "anne_adi")].filter(Boolean).join(" / ")}</div>
        <div class="satir"><span class="etiket">Doğum Yeri ve Tarihi</span>: ${birlesikDogumYeriTarihi(k) === "-" ? "" : birlesikDogumYeriTarihi(k)}</div>
        <div class="satir"><span class="etiket">Cilt No - Aile Sıra No - Sıra No</span>: ${[kayitAlani(k, "cilt_no"), kayitAlani(k, "aile_sira_no"), kayitAlani(k, "sira_no")].filter(Boolean).join(" - ")}</div>
        <div class="satir"><span class="etiket">Nüfusa Kayıtlı Olduğu İl - İlçe</span>: ${birlesikNufusIlIlce(k) === "-" ? "" : birlesikNufusIlIlce(k)}</div>
        <div class="satir"><span class="etiket">Nüfusa Kayıtlı Olduğu Mahalle / Köy</span>: ${matbuuMahalleKoyBirlesikGoster(k)}</div>
        <div class="satir" style="display: flex;"><span class="etiket" style="flex: 0 0 82mm;">İkamet Adresi</span><span>:&nbsp;</span><span style="flex: 1;">${matbuuIkametAdresiGoster(k)}</span></div>
        <div class="satir"><span class="etiket">Mesleği ve Aylık Geliri / İş Adresi</span>: ${matbuuMeslekGelirIsAdresi(k)}</div>
        <div class="satir"><span class="etiket">Telefonu (ev-iş-cep-irtibat)</span>: ${kayitAlani(k, "telefon") || ""}</div>
        <div class="satir"><span class="etiket">Elektronik Posta Adresi</span>: ${kayitAlani(k, "eposta") || ""}</div>
        <div class="satir"><span class="etiket">Eğitim Durumu</span>: ${kayitAlani(k, "egitim_durumu") || ""}</div>
        <div class="satir"><span class="etiket">Medeni Hali - Cinsiyeti</span>: ${[kayitAlani(k, "medeni_hal"), kayitAlani(k, "cinsiyet")].filter(Boolean).join(" - ")}</div>
        <div class="satir"><span class="etiket">Olay No</span>: ${kayitAlani(k, "olay_no") || ""}</div>
        <div class="satir"><span class="etiket">Olay Tarihi ve Saati</span>: ${tarihAlani(k, "olay_tarihi") || ""} ${kayitAlani(k, "olay_saati") || ""}</div>
        <div class="satir"><span class="etiket">Olay Türü</span>: ${kayitAlani(k, "olay_turu") || ""}</div>
        <div class="satir"><span class="etiket">ÜST ARAMA NEDENİ</span>: ${kayitAlani(k, "ust_arama_nedeni") || ""}</div>
        <div class="satir"><span class="etiket"><strong>EŞYA LİSTESİ</strong></span>:</div>
        <div class="esyaBosluk">${kayitAlani(k, "esya_listesi") || ""}</div>
        <div class="ustAramaAlt">
          <p class="metin">İşbu üst arama tutanağı tarafımızca düzenlenerek elde edilen eşyalardan zapt ve müsadereye tabi olmayanlar iade edildikten sonra tutanak hazır bulunanlara okutulup doğruluğu anlaşıldıktan sonra taraflarca imza altına alındı. Bu tutanağın bir sureti şüpheli/sanık/yakalanan kişiye verilmiştir. ${tarihAlani(k, "olay_tarihi") || "....../....../........"}</p>
          <div class="imza"><span><strong>ÜST ARAMASINI YAPAN</strong><br/><br/>Polis Memuru</span><span><strong>HAZIR BULUNAN</strong><br/><br/>Polis Memuru</span><span><strong>YAKALANAN VE ÜST ARANAN</strong><br/><br/>${matbuuAdSoyad(k) || "Şüpheli"}<br/>Şüpheli</span></div>
        </div>
      </div>
      `,
      "ustAramaSayfa"
    );

  const form2 = (k) => {
    const ap = matbuuAdParcalari(k);
    return a4Html(
      "",
      `
      <div style="text-align:right; font-weight:bold; margin-bottom:2px;">EK-A</div>
      <div style="text-align:center; line-height:1.15; font-weight:bold; margin-bottom:6px;">
        <div>T.C.</div>
        <div>İÇİŞLERİ BAKANLIĞI</div>
        <div>Yakalama ve Gözaltına Alma Tutanağı</div>
        <div>Şüpheli ve Sanık Hakları Formu*</div>
      </div>
      <div style="padding:2px 0; margin-bottom:4px;">
        <div style="font-weight:bold; margin-bottom:2px;">Şahsın Kimlik Bilgileri</div>
        <table style="width:100%; border-collapse:collapse;">
          <tr>
            <td style="width:24%; font-weight:bold; vertical-align:top;">Soyadı</td><td style="width:26%; vertical-align:top;">: ${ap.soyG}</td>
            <td style="width:24%; font-weight:bold; vertical-align:top;">Doğum Tarihi</td><td style="width:26%; vertical-align:top;">: ${tarihAlani(k, "dogum_tarihi") || ""}</td>
          </tr>
          <tr>
            <td style="font-weight:bold; vertical-align:top;">Adı</td><td style="vertical-align:top;">: ${ap.adG}</td>
            <td style="font-weight:bold; vertical-align:top;">Doğum Yeri</td><td style="vertical-align:top;">: ${kayitAlani(k, "dogum_yeri") || ""}</td>
          </tr>
          <tr>
            <td style="font-weight:bold; vertical-align:top;">Ana Adı</td><td style="vertical-align:top;">: ${kayitAlani(k, "anne_adi") || ""}</td>
            <td style="font-weight:bold; vertical-align:top;">Cinsiyeti</td><td style="vertical-align:top;">: ${kayitAlani(k, "cinsiyet") || ""}</td>
          </tr>
          <tr>
            <td style="font-weight:bold; vertical-align:top;">Baba Adı</td><td style="vertical-align:top;">: ${kayitAlani(k, "baba_adi") || ""}</td>
            <td style="font-weight:bold; vertical-align:top;">Nüf.Kay.Old.Yer (İl/İlçe/Köy)</td><td style="vertical-align:top;">: ${nufusKayitliYerIlIlceMahalleKoy(k)}</td>
          </tr>
          <tr>
            <td style="font-weight:bold; vertical-align:top;">T.C. Kimlik Numarası</td><td style="vertical-align:top;">: ${kayitAlani(k, "tc_no") || ""}</td>
            <td></td><td></td>
          </tr>
        </table>
      </div>
      <div style="margin-bottom:6px;">
        <div class="satir" style="margin:1px 0;"><span style="display:inline-block; width:78mm; font-weight:bold;">Şahsın Yakalandığı Tarih/Saat</span>: ${kayitAlani(k, "olay_tarihi") || ""} ${kayitAlani(k, "olay_saati") || ""}</div>
        <div class="satir" style="margin:1px 0;"><span style="display:inline-block; width:78mm; font-weight:bold;">Yer (Cadde, Sokak vs.)</span>:</div>
        <div class="satir" style="margin:1px 0;"><span style="display:inline-block; width:78mm; font-weight:bold;">Yakalamanın Hangi Koşullarda Yapıldığı</span>: ${kayitAlani(k, "yakalama_kosullari") || ""}</div>
        <div class="satir" style="margin:1px 0;"><span style="display:inline-block; width:78mm; font-weight:bold;">Yakalamaya Neden Olan Suç</span>: </div>
        <div class="satir" style="margin:1px 0;"><span style="display:inline-block; width:78mm; font-weight:bold;">Yakalamayı Yapan Görevli Kişiler</span>: ${kayitAlani(k, "yakalamayi_yapan") || ""}</div>
        <div class="satir" style="margin:1px 0;"><span style="display:inline-block; width:78mm; font-weight:bold;">Yakalamayı Tespit Eden Kolluk Görevlileri</span>: ${kayitAlani(k, "tespit_eden") || ""}</div>
        <div class="satir" style="margin:1px 0;"><span style="display:inline-block; width:78mm; font-weight:bold;">Yakalamanın Haber Verildiği Cumhuriyet Savcısı</span>:</div>
        <div class="satir" style="margin:1px 0;"><span style="display:inline-block; width:78mm; font-weight:bold;">Gözaltına Alma Emrini Veren Cumhuriyet Savcısı</span>: ${kayitAlani(k, "gozalti_emri") || ""}</div>
        <div class="satir" style="margin:1px 0;"><span style="display:inline-block; width:78mm; font-weight:bold;">Gözaltına Alınmanın Tarih ve Saati</span>: ${kayitAlani(k, "gozalti_tarih_saat") || `${tarihAlani(k, "olay_tarihi") || ""} ${kayitAlani(k, "olay_saati") || ""}`}</div>
      </div>
      <p class="metin" style="margin-top:4px;">
        ${seciliSucMaddesiMetni() || "Suç maddesi seçilmemiştir"} ile ilgili olarak Cumhuriyet savcısının talimatı ile yakalandınız/gözaltına alındınız. Başka suçlarla ilgili olma ihtimaliniz de aynı zamanda soruşturma kapsamındadır.
      </p>
      <p class="metin" style="margin-top:2px;">Yürürlükteki mevzuata göre, aşağıdaki belirtilen haklarınız bulunmaktadır:</p>
      <ol style="margin:2px 0 4px 20px;">
        <li>Kimliğinizle ilgili sorulara doğru cevap vermek zorundasınız. Kimliğinizle ilgili bilgiler vermemeniz veya yanlış bilgi vermeniz suç teşkil edecektir.</li>
        <li>İsnat edilen suç hakkında açıklamada bulunmama, yani susma hakkına sahipsiniz.</li>
        <li>Yakalandığınızı (ve/veya gözaltına alındığınızı) yakınlarınıza haber verme hakkınız vardır. Haber vermek istediğiniz yakınınıza veya belirlediğiniz bir kişiye veya yazılı olarak karşı çıkmadığınız takdirde Büyükelçiliğinize / konsolosluğunuza durum derhal bildirilecektir.</li>
        <li>Aleyhinize var olan şüpheleri ortadan kaldırmak için lehinize olan hususları öne sürebilirsiniz.</li>
        <li>Müdafi tayin hakkınız vardır. Müdafi tayin edebilecek durumunuz yoksa, baro tarafından tayin edilecek bir müdafinin hukuki yardımından yararlanabilirsiniz. Müdafi ile görüşme ve konuşma hakkınız vardır. Müdafiniz, ifade alma esnasında hazır bulunabilir.</li>
        <li>Yakalama, gözaltına alma işlemine veya gözaltı süresinin uzatılması ilişkin Cumhuriyet savcısının yazılı emrine karşı, hemen serbest bırakılmanız istemine veya gözaltı süresinin kaldırılmasına sulh ceza hakimliğine başvurabilirsiniz.</li>
      </ol>
      <p class="metin" style="margin-top:1px;">
        İsnat edilen suçla ilgili olarak tarafıma okunan ve form olarak bir nüshası verilen haklarımın neler olduğunu anladım.
      </p>
      <div style="width:50%; margin-left:auto; text-align:center;">
        <div style="margin:4px 0 1px; font-weight:bold;">${matbuuAdSoyad(k) || ""}</div>
        <div style="margin:0 0 4px; color:#777;">İmza</div>
      </div>
      <p class="metin" style="margin-top:0;">
        Yukarıda adı ve açık kimliği yazılı şüpheli/sanığa olunan suçla ilgili haklarını açıkladım ve kendisi tam anlamıyla anlayarak imzaladı/imzadan imtina etti, formun bir nüshası kendisine verildi.
      </p>
      <div style="width:50%; margin-left:auto;">
        <div class="satir" style="margin:0;"><span style="display:inline-block; width:28mm; text-decoration:underline;">Görevlinin</span></div>
        <div class="satir" style="margin:0;"><span style="display:inline-block; width:28mm;">Sicili</span>: </div>
        <div class="satir" style="margin:0;"><span style="display:inline-block; width:28mm;">Birimi</span>: </div>
        <div class="satir" style="margin:0;"><span style="display:inline-block; width:28mm;">İmzası</span>: </div>
      </div>
      <p class="metin" style="margin-top:4px; font-weight:bold;">(*) YAKALAMA, GÖZALTINA ALMA VE İFADE ALMA YÖNETMELİĞİNİN EKİ OLDUĞUNU GÖSTERİR.</p>
      <p class="metin" style="margin-top:1px;"><strong>1-</strong>Bu form tüm suçlardan dolayı yakalanan ve/veya gözaltına alınan şüpheli/sanıklara verilecektir.</p>
      <p class="metin" style="margin-top:1px;"><strong>2-</strong>Bu form, gözaltına alınan her şahıs için üç nüsha doldurulacak, bir nüshası şahsın kendisine, bir nüshası Cumhuriyet başsavcılığına verilecek, diğer nüshası ise dosyasına konulacaktır.</p>
      `
    );
  };

  const form3 = (k) =>
    a4Html(
      "YAKINLARINA HABER VERME TUTANAĞI",
      `
      <div style="border:1px solid #555; padding:2px 4px; margin-bottom:8px;">
        <div class="satir" style="margin:0; font-size:12pt;"><span style="display:inline-block; width:58mm; font-weight:bold;">Olay Yeri</span>:</div>
        <div class="satir" style="margin:0; font-size:12pt;"><span style="display:inline-block; width:58mm; font-weight:bold;">Olayın Tarih ve Saati</span>: ${tarihAlani(k, "olay_tarihi") || ""} ${kayitAlani(k, "olay_saati") || ""}</div>
      </div>
      <div style="border:1px solid #555; padding:2px 4px; margin-bottom:8px;">
        <div class="satir" style="margin:0; font-size:12pt;"><span style="display:inline-block; width:58mm; font-weight:bold;">Olayın Konusu</span>: ${kayitAlani(k, "olay_konusu") || ""}</div>
      </div>
      <div style="border:1px solid #555; text-align:center; font-weight:bold; font-size:12pt; margin-bottom:0; padding:1px 0;">
        YAKINLARINA HABER VERİLEN KİŞİ
      </div>
      <div style="border:1px solid #555; border-top:none; padding:3px 4px; margin-bottom:10px;">
        <div class="satir" style="margin:0; font-size:12pt;"><span style="display:inline-block; width:58mm; font-weight:bold;">T.C. Kimlik No</span>: ${kayitAlani(k, "tc_no") || ""}</div>
        <div class="satir" style="margin:0; font-size:12pt;"><span style="display:inline-block; width:58mm; font-weight:bold;">Adı ve Soyadı</span>: ${matbuuAdSoyad(k) || ""}</div>
        <div class="satir" style="margin:0; font-size:12pt;"><span style="display:inline-block; width:58mm; font-weight:bold;">Baba ve Anne Adı</span>: ${[kayitAlani(k, "baba_adi"), kayitAlani(k, "anne_adi")].filter(Boolean).join(" / ")}</div>
        <div class="satir" style="margin:0; font-size:12pt;"><span style="display:inline-block; width:58mm; font-weight:bold;">Doğum Yeri ve Tarihi</span>: ${birlesikDogumYeriTarihi(k) === "-" ? "" : birlesikDogumYeriTarihi(k)}</div>
        <div class="satir" style="margin:0; font-size:12pt;"><span style="display:inline-block; width:58mm; font-weight:bold;">Nüfusa Kayıtlı Olduğu İl - İlçe</span>: ${birlesikNufusIlIlce(k) === "-" ? "" : birlesikNufusIlIlce(k)}</div>
        <div class="satir" style="margin:0; font-size:12pt;"><span style="display:inline-block; width:58mm; font-weight:bold;">Haber Verme Şekli</span>: ${kayitAlani(k, "gorusme_durumu") || ""}</div>
        <div class="satir" style="margin:0; font-size:12pt;"><span style="display:inline-block; width:58mm; font-weight:bold;">Haber Verilen Kişi</span>: ${kayitAlani(k, "haber_verilen_kisi") || ""}</div>
        <div class="satir" style="margin:0; font-size:12pt;"><span style="display:inline-block; width:58mm; font-weight:bold;">Yakınlık Derecesi</span>: ${kayitAlani(k, "yakinlik_derecesi") || ""}</div>
        <div class="satir" style="margin:0; font-size:12pt;"><span style="display:inline-block; width:58mm; font-weight:bold;">Aranan Telefon No</span>: ${kayitAlani(k, "telefon") || ""}</div>
        <div class="satir" style="margin:0; font-size:12pt;"><span style="display:inline-block; width:58mm; font-weight:bold;">Tlf. Haber Ver. Tarih-Saat</span>: ${tarihAlani(k, "olay_tarihi") || ""} ${kayitAlani(k, "olay_saati") || ""}</div>
      </div>
      <p class="metin" style="font-weight:bold; text-align:justify; text-justify:inter-word; margin-top:4px;">
        Yakalama, Gözaltına Alma ve İfade Alma Yönetmeliğinin 8 inci maddesi gereğiyle yakalanan yukarıda açık kimlik bilgileri yazılı bulunan şahsın yakınlarına haber verildiğine dair işbu tutanak tarafımızdan tanzim ile imza altına alınmıştır.
      </p>
      <div class="imza" style="margin-top:16px;">
        <span><strong>YAKINLARINA HABER<br/>VEREN GÖREVLİ</strong><br/><br/>Polis Memuru</span>
        <span><strong>TUTANAĞI YAZAN<br/>GÖREVLİ</strong><br/><br/>Polis Memuru</span>
        <span><strong>YAKALANAN</strong><br/><br/>${matbuuAdSoyad(k) || ""}</span>
      </div>
      `
    );

  const form4 = (k) => {
    const arananAdresHam = kayitAlani(k, "aranan_yerin_adresi") || kayitAlani(k, "adres") || "";
    const arananAdres = matbuuYerTutucuMu(arananAdresHam) ? "" : metin(arananAdresHam);
    const arananAracHam = kayitAlani(k, "arac");
    const arananArac = matbuuAracGosterimMetni(arananAracHam);
    const arananAracSatiri = arananArac
      ? `
        <tr>
          <td style="border:1px solid #222; padding:4px 6px; font-weight:bold; vertical-align:top;">
            ARANAN ARAÇ/ARAÇLAR
          </td>
          <td style="border:1px solid #222; padding:4px 6px; vertical-align:top;">
            ${arananArac.replace(/\n/g, "<br/>")}
          </td>
        </tr>`
      : "";
    const aramaTrh = tarihAlani(k, "arama_tarihi") || tarihAlani(k, "olay_tarihi") || "";
    const tc = kayitAlani(k, "tc_no");
    const adVeSoyad = matbuuAdSoyad(k) || "";
    const supheliTc =
      adVeSoyad && tc ? `${adVeSoyad} (TCKN: ${tc})` : adVeSoyad || (tc ? `(TCKN: ${tc})` : "");
    const bos = (deger, yerTutucu) => (metin(deger) ? metin(deger) : yerTutucu);
    const sdParca = savcilikDosyaTekKolonParcala(kayitAlani(k, "savcilik_dosya_numarasi"));
    const savcilikYazi = kayitAlani(k, "bassavcilik_yeri") || sdParca.yer;
    const savcilik = metin(savcilikYazi) ? adKelimeyiTrBasBel(savcilikYazi) : ".......";
    const sorusturma = bos(kayitAlani(k, "sorusturma_sayisi") || sdParca.dosya, ".......");
    const hakimlikYazi = kayitAlani(k, "sulh_ceza_hakimligi");
    const hakimlik = metin(hakimlikYazi)
      ? adKelimeyiTrBasBel(hakimlikYazi)
      : "................................................";
    const karNo = bos(kayitAlani(k, "arama_karari_no"), "............");
    const kararSahis = bos(
      kayitAlani(k, "karar_konusu_sahis")
        ? matbuuKisiAdiMetni(kayitAlani(k, "karar_konusu_sahis"))
        : adVeSoyad,
      "............................................................"
    );
    const gelisFmt = tarihAlani(k, "gelis_tarihi") || tarihAlani(k, "olay_tarihi") || "";
    const { gun, ay, yil } = tarihParcalaGunAyYil(gelisFmt);
    const gelisYilGoster = yil || "2026";
    const gelisSaatHam = kayitAlani(k, "gelis_saati") || kayitAlani(k, "olay_saati") || "";
    const gPar = saatParcala(gelisSaatHam);
    const kapiya = bos(kayitAlani(k, "kapiyi_acan"), ".....................................................................");
    const aramaBasla = bos(kayitAlani(k, "arama_baslama_saati"), "...... : ......");
    const kilavuzSatirlarHtml = Array.from({ length: 20 }, (_, i) => {
      if (i === 0) {
        return `<div style="height:7.5mm; display:flex; box-sizing:border-box;"><div style="width:10mm; flex:0 0 10mm;"></div><div style="flex:1; border-bottom:0.7pt solid rgba(0,0,0,0.12);"></div></div>`;
      }
      return `<div style="height:7.5mm; box-sizing:border-box; border-bottom:0.7pt solid rgba(0,0,0,0.12);"></div>`;
    }).join("");

    return a4Html(
      "ARAMA, YAKALAMA VE EL KOYMA TUTANAĞI",
      `
      <div style="width:100%; box-sizing:border-box;">
        <table style="width:100%; border-collapse:collapse; margin-bottom:8px;">
        <tr>
          <td style="border:1px solid #222; padding:4px 6px; width:38%; font-weight:bold; vertical-align:top;">
            ŞÜPHELİNİN ADI-SOYADI-TC
          </td>
          <td style="border:1px solid #222; padding:4px 6px; vertical-align:top;">
            ${supheliTc}
          </td>
        </tr>
        <tr>
          <td style="border:1px solid #222; padding:4px 6px; font-weight:bold; vertical-align:top;">
            ARANAN YERİN ADRESİ
          </td>
          <td style="border:1px solid #222; padding:4px 6px; vertical-align:top;">
            ${arananAdres}
          </td>
        </tr>
        ${arananAracSatiri}
        <tr>
          <td style="border:1px solid #222; padding:4px 6px; font-weight:bold; vertical-align:top;">
            ARAMANIN TARİHİ
          </td>
          <td style="border:1px solid #222; padding:4px 6px; vertical-align:top;">
            ${aramaTrh}
          </td>
        </tr>
      </table>
        <div>
          <p class="metin" style="margin:0 0 4px 0; padding:0; font-size:12pt; line-height:1.58; text-align:justify; text-indent:10mm;">
          ${savcilik} Cumhuriyet Başsavcılığının ${sorusturma} soruşturma sayılı dosya kapsamında talep edilen,
          ${hakimlik} Sulh Ceza Hakimliğinin 2026/${karNo} D. İş. sayılı arama kararına istinaden, yukarıda açık
          kimlik bilgileri yazılı bulunan ${kararSahis} isimli şahsın hakimlik kararında belirtilen ikamet adresine
          ${gun || "..."} / ${ay || "..."} / ${gelisYilGoster} tarihi saat: ${gPar.saat || "......"} : ${gPar.dakika || "......"}
          gelinmiş, kapı usulüne uygun olarak çalınmış, kapıyı açan ${kapiya} isimli şahsa polis tanıtma kartı ve
          mahkeme kararı kendisine gösterilmiş, arama nedeni hakkında kendisine kısaca bilgi verilmiş; şahıs ve
          tutanakta isimleri bulunan hazır bulunanlar refakatında ikamet yerinde saat: ${aramaBasla} sıralarında aranmaya
          başlanmıştır;
        </p>
        <div
      <div
          class="elleTutanakYazim"
          aria-hidden="true"
          style="
            margin-top: 0;
            padding: 0;
            position: relative;
            background-color: #fff;
            line-height: 7.5mm;
            font-size: 12pt;
            overflow: hidden;
          "
        >
          ${kilavuzSatirlarHtml}
        </div>
      </div>
      </div>
      <div style="position:absolute; left:16mm; right:16mm; bottom:6mm; text-align:right; font-size:12pt;">
        Sayfa: .........
      </div>
      `
    );
  };

  const sadeceCizgiliSayfa = () => {
    const satirlar = Array.from({ length: 32 }, (_, i) => {
      if (i === 0) {
        return `<div style="height:7.5mm; display:flex; box-sizing:border-box;"><div style="width:10mm; flex:0 0 10mm;"></div><div style="flex:1; border-bottom:0.7pt solid rgba(0,0,0,0.12);"></div></div>`;
      }
      return `<div style="height:7.5mm; box-sizing:border-box; border-bottom:0.7pt solid rgba(0,0,0,0.12);"></div>`;
    }).join("");
    return a4Html(
      "",
      `
      <div style="min-height:248mm; overflow:hidden;">
        ${satirlar}
      </div>
      <div style="position:absolute; left:16mm; right:16mm; bottom:10mm; text-align:right; font-size:12pt;">
        Sayfa: .........
      </div>
      `
    );
  };

  const kayitFormHtmlListesi = (kayit) => {
    const liste = [form1(kayit), form2(kayit), form3(kayit), form4(kayit)];
    if (!ayeSadeceIlkSayfa) {
      liste.push(sadeceCizgiliSayfa(), sadeceCizgiliSayfa());
    }
    return liste;
  };

  const kayitSeciliFormHtmlListesi = (kayit) => {
    const uret = {
      form1: () => form1(kayit),
      form2: () => form2(kayit),
      form3: () => form3(kayit),
      form4: () => form4(kayit)
    };
    return MATBUU_FORM_ANAHTARLARI_SIRASI.filter((k) => seciliOnizlemeFormlari.includes(k)).map((k) =>
      uret[k]()
    );
  };

  const kayitIndirmeHtmlListesi = (kayit) =>
    pdfFormKapsami === "tek_form" ? kayitSeciliFormHtmlListesi(kayit) : kayitFormHtmlListesi(kayit);

  const aktifFormEtiketi = () =>
    MATBUU_FORM_ANAHTARLARI_SIRASI.filter((k) => seciliOnizlemeFormlari.includes(k))
      .map((k) => MATBUU_FORM_DOSYA_ETIKETI[k])
      .join("_");

  const matbuuOnizlemeFormToggle = (anahtar) => {
    setSeciliOnizlemeFormlari((onceki) => {
      const sirali = MATBUU_FORM_ANAHTARLARI_SIRASI.filter((k) => onceki.includes(k));
      const varMi = sirali.includes(anahtar);
      if (varMi && sirali.length === 1) return sirali;
      if (varMi) return sirali.filter((k) => k !== anahtar);
      return MATBUU_FORM_ANAHTARLARI_SIRASI.filter((k) => sirali.includes(k) || k === anahtar);
    });
  };

  const sahisBaslikMetni = (kayit, sira) =>
    (matbuuAdSoyad(kayit) || kayitAlani(kayit, "ad_soyad") || `Kayıt ${sira}`).trim();

  /* ------- Word (DOC) Olarak İndirme Sistemi (Tamamen Düzenlenebilir) ------- */
  const htmlWordIcerigiOlustur = (htmlDizisi) => {
    // Word'de sayfa atlaması için br clear=all kullanımı
    const ayirici = '<br clear="all" style="page-break-before:always" />';
    const birlesmisIcerik = htmlDizisi.map((h) => {
      // <body> etiketinin içini al, yoksa tamamını al
      const m = h.match(/<body[^>]*>([\s\S]*?)<\/body>/i);
      return m ? m[1].trim() : h;
    }).join(ayirici);

    // MSO (Microsoft Office) XML alanları: A4 ve sayfa kenar boşlukları tanımları
    const tamHtml = `<html xmlns:o="urn:schemas-microsoft-com:office:office"
xmlns:w="urn:schemas-microsoft-com:office:word"
xmlns="http://www.w3.org/TR/REC-html40">
<head>
<meta charset="utf-8">
<title>Matbuu Form</title>
<!--[if gte mso 9]>
<xml>
  <w:WordDocument>
    <w:View>Print</w:View>
    <w:Zoom>100</w:Zoom>
    <w:DoNotOptimizeForBrowser/>
  </w:WordDocument>
</xml>
<![endif]-->
<style>
  @page {
    size: 21cm 29.7cm;
    margin: 1.6cm;
    mso-page-orientation: portrait;
  }
  @page Section1 {
    size: 21cm 29.7cm;
    margin: 1.6cm;
    mso-page-orientation: portrait;
  }
  div.Section1 { page: Section1; }
  body {
    font-family: "Times New Roman", serif;
    font-size: 12pt;
    line-height: 1.5;
  }
  .sayfa { width: 100%; box-sizing: border-box; }
  table { width: 100%; border-collapse: collapse; }
  td { padding: 4px; vertical-align: top; }
  h1 { text-align: center; margin: 0 0 12px; font-size: 12pt; font-weight: bold; }
  .satir { margin: 5px 0; line-height: 1.5; }
  .etiket { font-weight: bold; display: inline-block; width: 82mm; }
  .kutu { border: 1px solid #444; min-height: 90px; margin-top: 10px; padding: 8px; }
  .imza { margin-top: 18px; display: flex; justify-content: space-between; gap: 8mm; }
  .imza span { flex: 1; text-align: center; }
  .metin { margin-top: 14px; line-height: 1.58; text-align: justify; }
</style>
</head>
<body>
<div class="Section1">
${birlesmisIcerik}
</div>
</body>
</html>`;
    return tamHtml;
  };

  const paketiWordIndir = () => {
    if (!seciliKayit) {
      alert("Önce Excel yükleyip bir kayıt seçin.");
      return;
    }
    if (!sucMaddesiSecimKontrolu()) return;
    setIndiriliyor(true);
    try {
      const adSoyad =
        guvenliDosya(matbuuAdSoyad(seciliKayit) || kayitAlani(seciliKayit, "ad_soyad")) || "Kayıt";
      const dosyaAdi = matbuuIndirmeDosyaAdi(
        seciliKayit,
        pdfFormKapsami === "tek_form"
          ? `${adSoyad} — ${aktifFormEtiketi()} Matbuu Form`
          : `${adSoyad} — Matbuu Formlar`,
        ".doc"
      );

      const htmlIcerik = htmlWordIcerigiOlustur(kayitIndirmeHtmlListesi(seciliKayit));
      const blob = new Blob(['\ufeff', htmlIcerik], { type: "application/msword" });
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = dosyaAdi;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
    } catch (error) {
      alert(`Paket oluşturulurken hata: ${error.message}`);
    } finally {
      setIndiriliyor(false);
    }
  };

  const tumSahislarTekWordIndir = () => {
    if (rows.length === 0) {
      alert("Önce Excel yükleyin.");
      return;
    }
    if (!sucMaddesiSecimKontrolu()) return;
    const siraliDahil = dahilIndeksler.slice().sort((a, b) => a - b);
    if (siraliDahil.length === 0) {
      alert("Toplu İndirme için en az bir kaydı işaretleyin.");
      return;
    }
    setIndiriliyor(true);
    try {
      const tumHtmller = [];
      for (let i = 0; i < siraliDahil.length; i += 1) {
        const kayit = rows[siraliDahil[i]];
        kayitIndirmeHtmlListesi(kayit).forEach((h) => tumHtmller.push(h));
      }

      const dosyaAdi = matbuuIndirmeDosyaAdi(
        rows[siraliDahil[0]],
        pdfFormKapsami === "tek_form"
          ? `Tüm Şahıslar — ${aktifFormEtiketi()} Tek Dosya`
          : "Tüm Şahıslar — Matbuu Formlar Tek Dosya",
        ".doc"
      );

      const htmlIcerik = htmlWordIcerigiOlustur(tumHtmller);
      const blob = new Blob(['\ufeff', htmlIcerik], { type: "application/msword" });
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = dosyaAdi;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
    } catch (error) {
      alert(`Toplu İndirme hatası: ${error.message}`);
    } finally {
      setIndiriliyor(false);
    }
  };

  const tumunuArsivleWordIndir = async () => {
    try {
      if (rows.length === 0) {
        alert("Önce Excel yükleyin.");
        return;
      }
      if (!sucMaddesiSecimKontrolu()) return;
      const siraliDahil = dahilIndeksler.slice().sort((a, b) => a - b);
      if (siraliDahil.length === 0) {
        alert("Arşiv için en az bir kaydı işaretleyin.");
        return;
      }
      setIndiriliyor(true);
      const zip = new JSZip();
      for (let i = 0; i < siraliDahil.length; i += 1) {
        const kayit = rows[siraliDahil[i]];
        const adSoyad =
          guvenliDosya(matbuuAdSoyad(kayit) || kayitAlani(kayit, "ad_soyad")) || `Kayıt_${i + 1}`;
        const dosyaAdi = matbuuIndirmeDosyaAdi(kayit, `${adSoyad} — Matbuu Formlar`, ".doc");

        const htmlIcerik = htmlWordIcerigiOlustur(kayitIndirmeHtmlListesi(kayit));
        const blob = new Blob(['\ufeff', htmlIcerik], { type: "application/msword" });
        zip.file(dosyaAdi, blob);
      }
      const arsivBlob = await zip.generateAsync({ type: "blob", compression: "DEFLATE" });
      const arsivUrl = URL.createObjectURL(arsivBlob);
      const a = document.createElement("a");
      a.href = arsivUrl;
      a.download = matbuuIndirmeDosyaAdi(
        rows[siraliDahil[0]],
        "Tüm Şahıslar — Matbuu Formlar WORD",
        ".zip"
      );
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(arsivUrl);
    } catch (error) {
      alert(`Toplu indirme hatası: ${error.message}`);
    } finally {
      setIndiriliyor(false);
    }
  };

  /* ------- Kararlı (Resim Tabanlı) PDF Motoru - iframe izolasyonu ------- */
  /* html2canvas'ın ana document üzerindeki scroll-reset / overflow:hidden
     yan etkisini tamamen engellemek için her form sayfası ayrı bir gizli
     <iframe> içinde render edilir. html2canvas, iframe'in kendi document'ini
     hedef alır — ana sayfa düzenine sıfır dokunuş. */
  const htmlSayfalariPdfyeCevir = async (pdf, htmlDizisi, oncekiSayfaVarMi = false) => {
    let onceki = oncekiSayfaVarMi;

    for (const h of htmlDizisi) {
      if (onceki) pdf.addPage();

      // Gizli iframe oluştur — ana document'ten tamamen izole
      const iframe = document.createElement("iframe");
      iframe.setAttribute("aria-hidden", "true");
      iframe.style.cssText =
        "position:fixed;top:0;left:0;width:794px;height:1123px;" +
        "border:none;visibility:hidden;pointer-events:none;z-index:-9999;";
      document.body.appendChild(iframe);

      try {
        // iframe'in document'ini doldur
        const iDoc = iframe.contentDocument || iframe.contentWindow.document;
        iDoc.open();
        iDoc.write(h);
        iDoc.close();

        // Render tamamlanması için bekle
        await new Promise((resolve) => setTimeout(resolve, 200));

        // html2canvas'ı iframe'in body'sine yönelt
        const canvas = await html2canvas(iDoc.body, {
          scale: 2,
          useCORS: true,
          logging: false,
          scrollX: 0,
          scrollY: 0,
          windowWidth: 794,
          windowHeight: 1123
        });

        const imgData = canvas.toDataURL("image/jpeg", 0.95);
        pdf.addImage(imgData, "JPEG", 0, 0, 210, 297);
      } finally {
        // Her durumda iframe'i kaldır
        document.body.removeChild(iframe);
      }

      onceki = true;
    }
  };

  const paketiPdfIndir = async () => {
    if (!seciliKayit) {
      alert("Önce Excel yükleyip bir kayıt seçin.");
      return;
    }
    if (!sucMaddesiSecimKontrolu()) return;
    setIndiriliyor(true);
    try {
      const pdf = new jsPDF({ orientation: "portrait", unit: "mm", format: "a4" });
      await htmlSayfalariPdfyeCevir(pdf, kayitIndirmeHtmlListesi(seciliKayit));

      const adSoyad = guvenliDosya(matbuuAdSoyad(seciliKayit) || kayitAlani(seciliKayit, "ad_soyad")) || "Kayıt";
      pdf.save(
        matbuuIndirmeDosyaAdi(
          seciliKayit,
          pdfFormKapsami === "tek_form"
            ? `${adSoyad} — ${aktifFormEtiketi()} Matbuu Form`
            : `${adSoyad} — Matbuu Formlar`,
          ".pdf"
        )
      );
    } catch (error) {
      alert(`PDF oluşturulurken hata: ${error.message}`);
    } finally {
      setIndiriliyor(false);
    }
  };

  const tumSahislarTekPdfIndir = async () => {
    if (rows.length === 0) {
      alert("Önce Excel yükleyin.");
      return;
    }
    if (!sucMaddesiSecimKontrolu()) return;
    const siraliDahil = dahilIndeksler.slice().sort((a, b) => a - b);
    if (siraliDahil.length === 0) {
      alert("Toplu PDF için en az bir kaydı işaretleyin.");
      return;
    }
    setIndiriliyor(true);
    try {
      const pdf = new jsPDF({ orientation: "portrait", unit: "mm", format: "a4" });
      let oncekiSayfaVar = false;
      for (let i = 0; i < siraliDahil.length; i += 1) {
        const kayit = rows[siraliDahil[i]];
        await htmlSayfalariPdfyeCevir(pdf, kayitIndirmeHtmlListesi(kayit), oncekiSayfaVar);
        oncekiSayfaVar = true;
      }

      pdf.save(
        matbuuIndirmeDosyaAdi(
          rows[siraliDahil[0]],
          pdfFormKapsami === "tek_form"
            ? `Tüm Şahıslar — ${aktifFormEtiketi()} Tek Dosya`
            : "Tüm Şahıslar — Matbuu Formlar Tek Dosya",
          ".pdf"
        )
      );
    } catch (error) {
      alert(`Toplu PDF hatası: ${error.message}`);
    } finally {
      setIndiriliyor(false);
    }
  };

  const tumunuArsivlePdfIndir = async () => {
    try {
      if (rows.length === 0) {
        alert("Önce Excel yükleyin.");
        return;
      }
      if (!sucMaddesiSecimKontrolu()) return;
      const siraliDahil = dahilIndeksler.slice().sort((a, b) => a - b);
      if (siraliDahil.length === 0) {
        alert("Arşiv için en az bir kaydı işaretleyin.");
        return;
      }
      setIndiriliyor(true);
      const zip = new JSZip();
      for (let i = 0; i < siraliDahil.length; i += 1) {
        const kayit = rows[siraliDahil[i]];
        const kayitPdf = new jsPDF({ orientation: "portrait", unit: "mm", format: "a4" });
        await htmlSayfalariPdfyeCevir(kayitPdf, kayitIndirmeHtmlListesi(kayit), false);
        const adSoyad =
          guvenliDosya(matbuuAdSoyad(kayit) || kayitAlani(kayit, "ad_soyad")) || `Kayıt_${i + 1}`;
        const pdfAdi = matbuuIndirmeDosyaAdi(kayit, `${adSoyad} — Matbuu Formlar`, ".pdf");
        zip.file(pdfAdi, kayitPdf.output("blob"));
      }
      const arsivBlob = await zip.generateAsync({ type: "blob", compression: "DEFLATE" });
      const arsivUrl = URL.createObjectURL(arsivBlob);
      const a = document.createElement("a");
      a.href = arsivUrl;
      a.download = matbuuIndirmeDosyaAdi(
        rows[siraliDahil[0]],
        "Tüm Şahıslar — Matbuu Formlar PDF",
        ".zip"
      );
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(arsivUrl);
    } catch (error) {
      alert(`Toplu PDF indirme hatası: ${error.message}`);
    } finally {
      setIndiriliyor(false);
    }
  };

  const formHtmlMap = seciliKayit
    ? {
        form1: form1(seciliKayit),
        form2: form2(seciliKayit),
        form3: form3(seciliKayit),
        form4: form4(seciliKayit)
      }
    : null;

  const birlestirilmisOnizlemeHtml =
    formHtmlMap && seciliOnizlemeFormlari.length > 0
      ? matbuuHtmlBelgeleriniBirlestir(
          MATBUU_FORM_ANAHTARLARI_SIRASI.filter((k) => seciliOnizlemeFormlari.includes(k)).map(
            (k) => formHtmlMap[k]
          )
        )
      : null;

  const ESLESTIRME_ALANLARI = [
    ["tc_no", "T.C. Kimlik No"],
    ["ad_soyad", "Adı ve Soyadı"],
    ["baba_adi", "Baba Adı"],
    ["anne_adi", "Anne Adı"],
    ["dogum_yeri", "Doğum Yeri"],
    ["dogum_tarihi", "Doğum Tarihi"],
    ["nufus_il_ilce", "Nüfusa Kayıtlı Olduğu İl - İlçe (tek kolon, örn. NKO İLÇE/İL)"],
    ["mahalle", "Nüfusa Kayıtlı Olduğu Mahalle / Köy"],
    ["adres", "İkamet Adresi"],
    ["telefon", "Telefon"],
    ["meslek", "Meslek"],
    ["ssm_operasyon_no", "Operasyon Adı-Kodu"],
    ["savcilik_dosya_numarasi", "SAVCILIK-DOSYA NUMARASI (örn. TURHAL-2025/1462)"]
  ];

  const GELISMIS_ESLESTIRME_ALANLARI = [
    ...ESLESTIRME_ALANLARI,
    ["il", "İl (ayrı kolon — çoğu matbuu alanı tek kolon kullanır)"],
    ["ilce", "İlçe (ayrı kolon)"],
    ["olay_yeri", "Olay Yeri"],
    ["olay_tarihi", "Olay Tarihi"],
    ["olay_saati", "Olay Saati"],
    ["yakalama_nedeni", "Yakalama Nedeni"],
    ["esya_listesi", "Eşya Listesi"],
    ["kimlik_beyan_tipi", "Kimlik Beyan Tipi"],
    ["cilt_no", "Cilt No"],
    ["aile_sira_no", "Aile Sıra No"],
    ["sira_no", "Sıra No"],
    ["koy", "Köy"],
    ["aylik_gelir", "Aylık Gelir"],
    ["is_adresi", "İş Adresi"],
    ["eposta", "E-Posta"],
    ["egitim_durumu", "Eğitim Durumu"],
    ["medeni_hal", "Medeni Hal"],
    ["cinsiyet", "Cinsiyet"],
    ["olay_no", "Olay No"],
    ["olay_turu", "Olay Türü"],
    ["ust_arama_nedeni", "Üst Arama Nedeni"],
    ["gorusme_durumu", "Görüşme Durumu"],
    ["olay_konusu", "Olayın Konusu"],
    ["aranan_yerin_adresi", "Aranan Yerin Adresi (A.Y.E.)"],
    ["arac", "Araç / Araçlar (A.Y.E. — aracı, plaka vb. kolonlar)"],
    ["arama_tarihi", "Aramanın Tarihi (A.Y.E.)"],
    ["bassavcilik_yeri", "Cumhuriyet Başsavcılığı (yer)"],
    ["sorusturma_sayisi", "Soruşturma Sayısı"],
    ["sulh_ceza_hakimligi", "Sulh Ceza Hakimliği (yer)"],
    ["arama_karari_yili", "Arama Kararı Yılı (D.İ)"],
    ["arama_karari_no", "Arama Kararı No (D.İ)"],
    ["karar_konusu_sahis", "Kararda Geçen Şahıs Adı"],
    ["gelis_tarihi", "Adrese Geliş Tarihi"],
    ["gelis_saati", "Adrese Geliş Saati"],
    ["kapiyi_acan", "Kapıyı Açan"],
    ["arama_baslama_saati", "Aramaya Başlama Saati"]
  ];
  const aktifDurumSecenekleri = mahkemeDurumuSayfasi
    ? mahkemeDurumlariniSirala(mahkemeDurumuSecenekleri)
    : yakalamaDurumuSecenekleri;

  const operasyonThEtiketGoster = (kol) => {
    if (kol.kind === "ek") return kol.etiket;
    if (mahkemeDurumuSayfasi && kol.key === "yakalamaDurumu") return "MAHKEME DURUMU";
    if (mahkemeDurumuSayfasi && kol.key === "ilIciDisi") return "İFADE ALINMA YÖNTEMİ";
    if (mahkemeDurumuSayfasi && kol.key === "il") return "SEGBİS İLİ";
    if (mahkemeDurumuSayfasi && kol.key === "ilce") return "ÖZEL DURUM";
    return kol.etiket;
  };

  const operasyonTabloHucre = (kol, satir, index, hucreBaglam = {}) => {
    const gKey = operasyonKolonGenislikAnahtari(kol);
    if (kol.kind === "ek") {
      const alan = `ek_${kol.id}`;
      return (
        <td key={gKey}>
          <input
            type="text"
            value={satir[alan] ?? ""}
            onChange={(e) => operasyonSatiriGuncelle(satir.id, alan, e.target.value)}
            spellCheck={false}
          />
        </td>
      );
    }
    const key = kol.key;
    if (key === "sn") return <td key={gKey}>{index + 1}</td>;
    if (key === "tckn") {
      return (
        <td key={gKey}>
          <input
            type="text"
            value={satir.tckn || ""}
            readOnly
            disabled
            title="TCKN/YKN düzenlenemez"
            aria-label="TCKN/YKN (salt okunur)"
          />
        </td>
      );
    }
    if (key === "adSoyad") {
      const ortakEtiketler =
        takipCokluOrtakAktif && hucreBaglam.oturumId
          ? cokluDosyaOrtakSupheliDigerEtiketler(satir.tckn, hucreBaglam.oturumId, takipOrtakSupheli)
          : [];
      const ortakMi = ortakEtiketler.length > 0;
      return (
        <td key={gKey}>
          <div className="opAdSoyadHucre">
            <input
              type="text"
              className={`opAdSoyadInput${ortakMi ? " is-ortak" : ""}`}
              value={satir.adSoyad || ""}
              readOnly
              disabled
              title="Ad soyad düzenlenemez"
              aria-label="Ad soyad (salt okunur)"
              spellCheck={false}
            />
            {ortakMi ? (
              <span className="opOrtakSupheliEtiket">
                {ortakEtiketler.map((et) => `(Ortak Şüpheli ${et})`).join(" ")}
              </span>
            ) : null}
          </div>
        </td>
      );
    }
    if (key === "yakalamaDurumu") {
      const seciliDurum = satir.yakalamaDurumu || "";
      const seciliDurumStili = seciliDurum
        ? operasyonDurumRenkStili(seciliDurum)
        : MAHKEME_DURUM_BOS_SECIM_STILI;
      return (
        <td key={gKey}>
          <select
            className={mahkemeDurumuSayfasi ? "opMahkemeDurumSelect" : undefined}
            value={seciliDurum}
            style={seciliDurumStili}
            onChange={(e) => operasyonSatiriGuncelle(satir.id, "yakalamaDurumu", e.target.value)}
          >
            <option
              value=""
              className={mahkemeDurumuSayfasi ? "opMahkemeOpt-bos" : undefined}
              style={MAHKEME_DURUM_BOS_SECIM_STILI}
            />
            {aktifDurumSecenekleri.map((durum) => (
              <option
                key={`durum-${durum}`}
                className={
                  mahkemeDurumuSayfasi
                    ? mahkemeDurumOptionSinifi(durum)
                    : undefined
                }
                value={durum}
                style={operasyonDurumRenkStili(durum)}
              >
                {durum}
              </option>
            ))}
          </select>
        </td>
      );
    }
    if (key === "ilIciDisi") {
      return (
        <td key={gKey}>
          <select
            value={satir.ilIciDisi}
            onChange={(e) => operasyonSatiriGuncelle(satir.id, "ilIciDisi", e.target.value)}
          >
            {mahkemeDurumuSayfasi ? (
              <>
                <option value=""></option>
                <option value="SEGBİS">SEGBİS</option>
              </>
            ) : (
              <>
                <option value=""></option>
                <option value="İL İÇİ">İL İÇİ</option>
                <option value="İL DIŞI">İL DIŞI</option>
              </>
            )}
          </select>
        </td>
      );
    }
    if (key === "il") {
      return (
        <td key={gKey}>
          <input
            type="text"
            value={
              mahkemeDurumuSayfasi ? (satir.ilIciDisi === "SEGBİS" ? satir.il : "") : satir.il
            }
            disabled={mahkemeDurumuSayfasi && satir.ilIciDisi !== "SEGBİS"}
            onChange={(e) => operasyonSatiriGuncelle(satir.id, "il", e.target.value)}
          />
        </td>
      );
    }
    if (key === "ilce") {
      return (
        <td key={gKey}>
          {mahkemeDurumuSayfasi ? (
            <input type="text" value={satir.ilce || ""} readOnly disabled />
          ) : (
            <input
              type="text"
              value={satir.ilce}
              onChange={(e) => operasyonSatiriGuncelle(satir.id, "ilce", e.target.value)}
            />
          )}
        </td>
      );
    }
    if (key === "tck135UygulanmaDurumu") {
      return (
        <td key={gKey}>
          <input
            type="checkbox"
            checked={String(satir.tck135UygulanmaDurumu || "").toLocaleUpperCase("tr-TR") === "VAR"}
            onChange={(e) =>
              operasyonSatiriGuncelle(satir.id, "tck135UygulanmaDurumu", e.target.checked ? "VAR" : "")
            }
            style={{ width: "auto", margin: 0, padding: 0 }}
          />
        </td>
      );
    }
    if (key === "paraMiktari") {
      return (
        <td key={gKey}>
          <input
            type="text"
            value={paraTrGoster(satir.paraMiktariTl || "")}
            onChange={(e) =>
              operasyonSatiriGuncelle(satir.id, "paraMiktariTl", paraRakamlariniAyikla(e.target.value))
            }
            placeholder="TL"
            title="TL tutarı"
          />
        </td>
      );
    }
    return (
      <td key={gKey}>
        <input
          type="text"
          value={satir[key] ?? ""}
          onChange={(e) => operasyonSatiriGuncelle(satir.id, key, e.target.value)}
        />
      </td>
    );
  };

  return (
    <div className="sayfa">
      {yeniSurum && !guncellemeBannerGizli && (
        <div className="guncellemeBanner" role="alert">
          <span className="guncellemeBannerIkon">🔔</span>
          <span className="guncellemeBannerMetin">
            Yeni sürüm mevcut: <strong>{yeniSurum}</strong> — Ana bilgisayarda güncelleme yapıldı. Lütfen "Guncelle-Ve-Baslat.bat" ile güncelleyin.
          </span>
          <button
            type="button"
            className="guncellemeBannerSurumBtn"
            onClick={() => setSurumNotuAcik(true)}
          >
            Sürüm notları
          </button>
          <button
            type="button"
            className="guncellemeBannerKapatBtn"
            title="Bildirimi kapat"
            onClick={() => setGuncellemeBannerGizli(true)}
          >
            ×
          </button>
        </div>
      )}
      <header className="ustBar">
        <div className="logoAlan">
          <div className="logoDaire">TO</div>
          <div>
            <p className="kurum">TOKAT SİBER SUÇLARLA MÜCADELE</p>
            <h1>S3 BÜRO ANALİZ VE RAPORLAMA</h1>
          </div>
        </div>
        <nav className="menuAlan">
          {MENULER.map((menu) => (
            <button
              key={menu.id}
              type="button"
              className={aktifMenu === menu.id ? "menuButon aktif" : "menuButon"}
              onClick={() => setAktifMenu(menu.id)}
            >
              {menu.ad}
            </button>
          ))}
        </nav>
        <div className="ustBarSagAlan">
          <div className="surumSatiri">
            <button
              type="button"
              className="surumEtiketi"
              title="Sürüm notlarını göster"
              onClick={() => setSurumNotuAcik(true)}
            >
              Sürüm {UYGULAMA_SURUMU}
            </button>
            <button
              type="button"
              id="surumGuncelleBtn"
              className={`surumGuncelleButon${surumKontrolYukleniyor ? " surumGuncelleButon--yukleniyor" : ""}`}
              title="Ana bilgisayardan sürüm sorgula"
              onClick={() => {
                setSurumKontrolAcik(true);
                setSunucuSurumu(null);
                setSurumKontrolYukleniyor(true);
                const gonderildi = syncSurumSorgula();
                if (!gonderildi) {
                  setSunucuSurumu("bagli_degil");
                  setSurumKontrolYukleniyor(false);
                }
              }}
            >
              {surumKontrolYukleniyor ? (
                <span className="surumGuncelleButonSpinner" aria-hidden="true" />
              ) : (
                <svg viewBox="0 0 16 16" aria-hidden="true">
                  <path d="M13.65 2.35A8 8 0 1 0 15 8h-2a6 6 0 1 1-1.06-3.39L10 6h5V1l-1.35 1.35z"/>
                </svg>
              )}
              <span>Sorgula</span>
            </button>
          </div>
          <button
            type="button"
            className="diskDepoUstButon"
            title="Kalıcı Disk Deposu ve Yedekleme Durumunu Gör"
            onClick={() => {
              setDiskDepoModalAcik(true);
              diskDepoDurumuGetir();
            }}
          >
            💾 Disk Deposu
          </button>
          <div className="durumKutusu">SİSTEM AKTİF</div>
        </div>
      </header>

      <main className="icerik">
        {aktifMenu === "ana_sayfa" && (
          <section className="kart anaSayfaKart">
            <div className="anaSayfaHero">
              <p className="anaSayfaKurum">Tokat Siber Suçlarla Mücadele</p>
              <h2>Operasyon Hazırlık ve Takip Paneli</h2>
              <p className="anaSayfaAciklama">
                Excel kaydını yükleyin, şahıs bazlı formları önizleyin ve tekil/toplu PDF üretimini buradan
                yönetin.
              </p>
            </div>
            <div className="anaSayfaOzetGrid">
              <div className="anaOzetKutu">
                <strong>Form üretimi</strong>
                <span>4 resmi form, tek ekrandan A4 uyumlu hazırlanır.</span>
              </div>
              <div className="anaOzetKutu">
                <strong>Akıllı eşleştirme</strong>
                <span>Kolonları otomatik algılar, gerektiğinde manuel eşleştirme sunar.</span>
              </div>
              <div className="anaOzetKutu">
                <strong>Toplu çıktı</strong>
                <span>Her şahıs için 4 sayfalık PDF üretip arşiv halinde indirir.</span>
              </div>
            </div>
          </section>
        )}

        {aktifMenu === "karar_talebi_savci" && (() => {
          /* ── Karar Talebi: Bağımsız Excel oturumlarından şahıs listesi ── */
          const kararTalebiTumSahisler = (() => {
            if (kararTalebiCokluOturumlar.length === 0) return [];
            if (kararTalebiCokluSecim === KT_COKLU_DOSYA_TUMU) {
              const seen = new Set();
              const liste = [];
              kararTalebiCokluOturumlar.forEach((o) => {
                o.satirlar.forEach((s) => {
                  if (s.tckn) {
                    if (seen.has(s.tckn)) return;
                    seen.add(s.tckn);
                  }
                  liste.push(s);
                });
              });
              return liste.map((s, idx) => ({ ...s, anahtar: `kt-${idx}` }));
            }
            const o = kararTalebiCokluOturumlar.find((x) => x.id === kararTalebiCokluSecim);
            if (!o) return [];
            return o.satirlar.map((s, idx) => ({ ...s, anahtar: `kt-${idx}` }));
          })();

          const kararTalebiSeciliSet = new Set(kararTalebiSeciliAnahtarlar);

          const kararTalebiBelgeSatirlari = kararTalebiTumSahisler.filter(
            s => kararTalebiSeciliSet.has(s.anahtar)
          );

          const aktifKtOturum = kararTalebiCokluOturumlar.find(x => x.id === kararTalebiCokluSecim);
          const ktDosyaNo = aktifKtOturum ? aktifKtOturum.dosyaNo : (kararTalebiCokluOturumlar[0]?.dosyaNo || "");

          /* Suç maddesi metni — seçili kutucuklardan üret */
          const kararTalebiSucMaddesiMetni = (() => {
            const secilenler = TUM_SUC_MADDELERI.filter(m => kararTalebiSucMaddeleri.includes(m.id));
            const digerleri  = secilenler.filter(m => m.id !== "tck_282");
            const ikiSekizIki = secilenler.find(m => m.id === "tck_282");
            const sirali     = [...digerleri, ...(ikiSekizIki ? [ikiSekizIki] : [])];
            const metinler   = sirali.map(m => m.metin);
            if (!metinler.length) return "";
            if (metinler.length === 1) return metinler[0];
            if (metinler.length === 2) return `${metinler[0]} ve ${metinler[1]}`;
            return `${metinler.slice(0, -1).join(", ")} ve ${metinler[metinler.length - 1]}`;
          })();

          const kararTalebiVeri = kararTalebiVeriOlustur({
            dosyaNo        : ktDosyaNo,
            sorusturmaNo   : kararTalebiSorusturmaNo || (aktifKtOturum?.sorusturmaNo || kararTalebiCokluOturumlar[0]?.sorusturmaNo || ""),
            belgeTarihi    : kararTalebiBelgeTarihi,
            evrakSayiNo    : kararTalebiEvrakNo,
            satirlar       : kararTalebiBelgeSatirlari,
            imza           : kararTalebiImza,
            sucMaddesi     : kararTalebiSucMaddesiMetni
          });

          const kararTalebiOnizlemeDoc = kararTalebiOnizlemeHtml(kararTalebiVeri);

          const kararTalebiTumunuSec = () =>
            setKararTalebiSeciliAnahtarlar(kararTalebiTumSahisler.map(s => s.anahtar));
          const kararTalebiSecimKaldir = () =>
            setKararTalebiSeciliAnahtarlar([]);
          const kararTalebiSecimDegistir = (anahtar, secili) =>
            setKararTalebiSeciliAnahtarlar(prev =>
              secili ? [...prev, anahtar] : prev.filter(a => a !== anahtar)
            );

          return (
            <section className="kart">
              <h2>Karar Talebi</h2>

              <div style={{ display: "flex", alignItems: "center", gap: 12, flexWrap: "wrap", marginBottom: 12 }}>
                <label className="etiket" htmlFor="kt-excel" style={{ margin: 0 }}>
                  Excel dosyası yükle
                </label>
                <input
                  id="kt-excel"
                  type="file"
                  accept=".xlsx,.xls"
                  multiple
                  onChange={handleKararTalebiExcelUpload}
                />
                {kararTalebiExcelDosyaAdi && (
                  <p className="bilgi operasyonTakipDosyaBilgi" style={{ margin: 0 }}>
                    Yüklenen excel dosyası: {kararTalebiExcelDosyaAdi}
                  </p>
                )}
              </div>

              {kararTalebiCokluOturumlar.length > 0 && (
                <div className="cokluDosyaCubugu" role="tablist" aria-label="Savcılık dosya numaraları" style={{ marginBottom: 12 }}>
                  <span className="cokluDosyaCubuguEtiket">Dosya:</span>
                  <button
                    type="button"
                    role="tab"
                    aria-selected={kararTalebiCokluSecim === KT_COKLU_DOSYA_TUMU}
                    className={`cokluDosyaSekme${kararTalebiCokluSecim === KT_COKLU_DOSYA_TUMU ? " is-aktif" : ""}`}
                    onClick={() => setKararTalebiCokluSecim(KT_COKLU_DOSYA_TUMU)}
                  >
                    Tümü ({kararTalebiCokluOturumlar.reduce((t, o) => t + o.satirlar.length, 0)} şahıs)
                  </button>
                  {kararTalebiCokluOturumlar.map((o) => (
                    <button
                      key={o.id}
                      type="button"
                      role="tab"
                      aria-selected={kararTalebiCokluSecim === o.id}
                      className={`cokluDosyaSekme${kararTalebiCokluSecim === o.id ? " is-aktif" : ""}`}
                      onClick={() => setKararTalebiCokluSecim(o.id)}
                      title={o.excelFileName || undefined}
                    >
                      {o.dosyaNo}
                      <span className="cokluDosyaSekmeSayi">{o.satirlar.length}</span>
                    </button>
                  ))}
                  <button
                    type="button"
                    className="cokluDosyaTemizleBtn"
                    onClick={() => {
                      if (window.confirm("Yüklenen tüm Karar Talebi Excel oturumları temizlensin mi?")) {
                        setKararTalebiCokluOturumlar([]);
                        setKararTalebiCokluSecim("");
                        setKararTalebiExcelDosyaAdi("");
                        setKararTalebiSeciliAnahtarlar([]);
                      }
                    }}
                  >
                    Tüm dosyaları kaldır
                  </button>
                </div>
              )}

              {/* Excel yüklü değilse uyarı */}
              {kararTalebiCokluOturumlar.length === 0 && (
                <p className="bilgi" style={{ color: "#b45309", margin: "0 0 12px", fontWeight: 600 }}>
                  ⚠ Henüz Excel yüklenmedi. Bu sekmeye ait Excel dosyasını yukarıdan yükleyin.
                </p>
              )}

              <div className="ekGozaltiIkiKolon" style={{ gap: 18, alignItems: "flex-start" }}>
                {/* Sol panel — şahıs seçimi + meta */}
                <div className="ekGozaltiKolon" style={{ minWidth: 0 }}>

                  {/* Şahıs listesi + Suç Maddeleri yan yana */}
                  <div style={{ display: "flex", gap: 14, alignItems: "flex-start" }}>

                    {/* Şahıs seçim listesi */}
                    <div className="ekGozaltiSahisSecim" style={{ flex: 1, minWidth: 0 }}>
                      <div className="ekGozaltiSahisSecimBaslik">
                        <strong>Belgede yer alacak şahıslar</strong>
                        <span className="ekGozaltiSahisSecimOzet">
                          {kararTalebiBelgeSatirlari.length} / {kararTalebiTumSahisler.length} seçili
                        </span>
                        <div className="ekGozaltiSahisSecimArac">
                          <button type="button" onClick={kararTalebiTumunuSec}>Tümünü seç</button>
                          <button type="button" onClick={kararTalebiSecimKaldir}>Seçimi kaldır</button>
                        </div>
                      </div>
                      {kararTalebiTumSahisler.length === 0 ? (
                        <p className="bilgi" style={{ margin: 0 }}>
                          Excel'de şahıs verisi bulunamadı. Ad-Soyad ve TCKN kolonlarını kontrol edin.
                        </p>
                      ) : (
                        <ul className="ekGozaltiSahisSecimListe">
                          {kararTalebiTumSahisler.map(s => (
                            <li key={s.anahtar}>
                              <label className="ekGozaltiSahisSecimSatir">
                                <input
                                  type="checkbox"
                                  checked={kararTalebiSeciliSet.has(s.anahtar)}
                                  onChange={e => kararTalebiSecimDegistir(s.anahtar, e.target.checked)}
                                />
                                <span className="ekGozaltiSahisSecimMetin">
                                  {s.adSoyad || "—"}
                                  {s.tckn ? ` · TCKN: ${s.tckn}` : ""}
                                  {s.adres ? ` · Adres: ${s.adres}` : ""}
                                  {s.arac ? ` · Araç: ${s.arac}` : ""}
                                </span>
                              </label>
                            </li>
                          ))}
                        </ul>
                      )}
                    </div>

                    {/* Suç Maddeleri seçimi — şahıs listesinin sağında */}
                    <div style={{ width: 200, flexShrink: 0 }}>
                      <h4 style={{ margin: "0 0 6px", fontSize: "0.95rem" }}>Suç Maddeleri</h4>
                      <div className="eslestirmeGrid" style={{ gridTemplateColumns: "1fr", marginTop: 4 }}>
                        {TUM_SUC_MADDELERI.map((madde) => (
                          <label key={madde.id} className="eslestirmeSatir" style={{ display: "flex", gap: 8 }}>
                            <input
                              type="checkbox"
                              checked={kararTalebiSucMaddeleri.includes(madde.id)}
                              onChange={(e) =>
                                setKararTalebiSucMaddeleri((prev) => {
                                  if (e.target.checked) return [...prev, madde.id];
                                  return prev.filter((id) => id !== madde.id);
                                })
                              }
                              style={{ width: 16 }}
                            />
                            <span>{madde.etiket}</span>
                          </label>
                        ))}
                      </div>
                      {kararTalebiSucMaddeleri.length === 0 && (
                        <p className="uyari" style={{ marginTop: 6 }}>
                          Uyarı: Belgeye eklemek için en az bir suç maddesi seçin.
                        </p>
                      )}
                      {kararTalebiSucMaddeleri.length > 0 && (
                        <p style={{ marginTop: 6, fontSize: "0.82rem", color: "#374151", background: "#f1f5f9", borderRadius: 4, padding: "4px 8px" }}>
                          <strong>Belgede:</strong> {kararTalebiSucMaddesiMetni}
                        </p>
                      )}
                    </div>

                  </div>

                  {/* Meta & İmza alanları */}
                  <div className="ekGozaltiImzaGrid" style={{ marginTop: 14 }}>
                    <label>
                      <span>Soruşturma No (İlgi)</span>
                      <input
                        type="text"
                        placeholder="örn. 2026/1374"
                        value={kararTalebiSorusturmaNo}
                        onChange={e => setKararTalebiSorusturmaNo(e.target.value)}
                      />
                    </label>
                    <label>
                      <span>Belge Tarihi</span>
                      <input
                        type="text"
                        placeholder="örn. 14.05.2026"
                        value={kararTalebiBelgeTarihi}
                        onChange={e => setKararTalebiBelgeTarihi(e.target.value)}
                      />
                    </label>
                    <label>
                      <span>Evrak Sayı No</span>
                      <input
                        type="text"
                        placeholder="örn. E-13281368-62395-2026/207"
                        value={kararTalebiEvrakNo}
                        onChange={e => setKararTalebiEvrakNo(e.target.value)}
                      />
                    </label>
                    <label>
                      <span>Arama Saati Başlangıç</span>
                      <input
                        type="text"
                        value={kararTalebiImza.aramaSaatBaslangic}
                        onChange={e => setKararTalebiImza(p => ({ ...p, aramaSaatBaslangic: e.target.value }))}
                      />
                    </label>
                    <label>
                      <span>Arama Saati Bitiş</span>
                      <input
                        type="text"
                        value={kararTalebiImza.aramaSaatBitis}
                        onChange={e => setKararTalebiImza(p => ({ ...p, aramaSaatBitis: e.target.value }))}
                      />
                    </label>
                    <label>
                      <span>Düzenleyen Ad Soyad</span>
                      <input
                        type="text"
                        value={kararTalebiImza.duzenleyenAdSoyad}
                        onChange={e => setKararTalebiImza(p => ({ ...p, duzenleyenAdSoyad: e.target.value }))}
                      />
                    </label>
                    <label>
                      <span>Düzenleyen Unvan</span>
                      <input
                        type="text"
                        value={kararTalebiImza.duzenleyenUnvan}
                        onChange={e => setKararTalebiImza(p => ({ ...p, duzenleyenUnvan: e.target.value }))}
                      />
                    </label>
                    <label>
                      <span>Rütbe</span>
                      <input
                        type="text"
                        value={kararTalebiImza.duzenleyenRutbe}
                        onChange={e => setKararTalebiImza(p => ({ ...p, duzenleyenRutbe: e.target.value }))}
                      />
                    </label>
                    <label>
                      <span>Savcı Satırı</span>
                      <input
                        type="text"
                        value={kararTalebiImza.savciSatir}
                        onChange={e => setKararTalebiImza(p => ({ ...p, savciSatir: e.target.value }))}
                      />
                    </label>
                    <label>
                      <span>Savcı Unvanı</span>
                      <input
                        type="text"
                        value={kararTalebiImza.savciUnvan}
                        onChange={e => setKararTalebiImza(p => ({ ...p, savciUnvan: e.target.value }))}
                      />
                    </label>
                    <label>
                      <span>Büro Memuru</span>
                      <input
                        type="text"
                        value={kararTalebiImza.buroMemuru}
                        onChange={e => setKararTalebiImza(p => ({ ...p, buroMemuru: e.target.value }))}
                      />
                    </label>
                  </div>

                  <button
                    type="button"
                    style={{ fontWeight: 700, marginTop: 14 }}
                    onClick={() => kararTalebiWordIndir(kararTalebiVeri)}
                  >
                    Word İndir (.docx)
                  </button>
                </div>

                {/* Sağ panel — önizleme */}
                <div className="ekGozaltiKolon">
                  <h4 className="ekGozaltiKolonBaslik">Belge Önizleme</h4>
                  <iframe
                    title="Karar Talebi önizleme"
                    className="ekGozaltiOnizlemeIframe ekGozaltiOnizlemeIframeKolon"
                    srcDoc={kararTalebiOnizlemeDoc}
                  />
                </div>
              </div>
            </section>
          );
        })()}
        {aktifMenu === "savci_ilk_gozalti" && (() => {
          /* ── Savcı İlk Gözaltı İşlemleri: Bağımsız Excel oturumlarından şahıs listesi ── */
          const sigTumSahisler = (() => {
            if (sigCokluOturumlar.length === 0) return [];
            if (sigCokluSecim === SIG_COKLU_DOSYA_TUMU) {
              const seen = new Set();
              const liste = [];
              sigCokluOturumlar.forEach((o) => {
                o.satirlar.forEach((s) => {
                  if (s.tckn) {
                    if (seen.has(s.tckn)) return;
                    seen.add(s.tckn);
                  }
                  liste.push(s);
                });
              });
              return liste.map((s, idx) => ({ ...s, anahtar: `sig-${idx}` }));
            }
            const o = sigCokluOturumlar.find((x) => x.id === sigCokluSecim);
            if (!o) return [];
            return o.satirlar.map((s, idx) => ({ ...s, anahtar: `sig-${idx}` }));
          })();

          const sigSeciliSet = new Set(sigSeciliAnahtarlar);

          const sigBelgeSatirlari = sigTumSahisler.filter(
            s => sigSeciliSet.has(s.anahtar)
          );

          const aktifSigOturum = sigCokluOturumlar.find(x => x.id === sigCokluSecim);
          const sigDosyaNo = aktifSigOturum ? aktifSigOturum.dosyaNo : (sigCokluOturumlar[0]?.dosyaNo || "");

          /* Suç maddesi metni — seçili kutucuklardan üret */
          const sigSucMaddesiMetni = (() => {
            const secilenler = TUM_SUC_MADDELERI.filter(m => sigSucMaddeleri.includes(m.id));
            const digerleri  = secilenler.filter(m => m.id !== "tck_282");
            const ikiSekizIki = secilenler.find(m => m.id === "tck_282");
            const sirali     = [...digerleri, ...(ikiSekizIki ? [ikiSekizIki] : [])];
            const metinler   = sirali.map(m => m.metin);
            if (!metinler.length) return "";
            if (metinler.length === 1) return metinler[0];
            if (metinler.length === 2) return `${metinler[0]} ve ${metinler[1]}`;
            return `${metinler.slice(0, -1).join(", ")} ve ${metinler[metinler.length - 1]}`;
          })();

          const sigVeri = sigVeriOlustur({
            dosyaNo        : sigDosyaNo,
            sorusturmaNo   : sigSorusturmaNo || (aktifSigOturum?.sorusturmaNo || sigCokluOturumlar[0]?.sorusturmaNo || ""),
            belgeTarihi    : sigBelgeTarihi,
            evrakSayiNo    : sigEvrakNo,
            satirlar       : sigBelgeSatirlari,
            imza           : sigImza,
            sucMaddesi     : sigSucMaddesiMetni
          });

          const sigOnizlemeDoc = sigOnizlemeHtml(sigVeri);

          const sigTumunuSec = () =>
            setSigSeciliAnahtarlar(sigTumSahisler.map(s => s.anahtar));
          const sigSecimKaldir = () =>
            setSigSeciliAnahtarlar([]);
          const sigSecimDegistir = (anahtar, secili) =>
            setSigSeciliAnahtarlar(prev =>
              secili ? [...prev, anahtar] : prev.filter(a => a !== anahtar)
            );

          return (
            <section className="kart">
              <h2>Savcı İlk Gözaltı İşlemleri</h2>

              <div style={{ display: "flex", alignItems: "center", gap: 12, flexWrap: "wrap", marginBottom: 12 }}>
                <label className="etiket" htmlFor="sig-excel" style={{ margin: 0 }}>
                  Excel dosyası yükle
                </label>
                <input
                  id="sig-excel"
                  type="file"
                  accept=".xlsx,.xls"
                  multiple
                  onChange={handleSigExcelUpload}
                />
                {sigExcelDosyaAdi && (
                  <p className="bilgi operasyonTakipDosyaBilgi" style={{ margin: 0 }}>
                    Yüklenen excel dosyası: {sigExcelDosyaAdi}
                  </p>
                )}
              </div>

              {sigCokluOturumlar.length > 0 && (
                <div className="cokluDosyaCubugu" role="tablist" aria-label="Savcılık dosya numaraları" style={{ marginBottom: 12 }}>
                  <span className="cokluDosyaCubuguEtiket">Dosya:</span>
                  <button
                    type="button"
                    role="tab"
                    aria-selected={sigCokluSecim === SIG_COKLU_DOSYA_TUMU}
                    className={`cokluDosyaSekme${sigCokluSecim === SIG_COKLU_DOSYA_TUMU ? " is-aktif" : ""}`}
                    onClick={() => setSigCokluSecim(SIG_COKLU_DOSYA_TUMU)}
                  >
                    Tümü ({sigCokluOturumlar.reduce((t, o) => t + o.satirlar.length, 0)} şahıs)
                  </button>
                  {sigCokluOturumlar.map((o) => (
                    <button
                      key={o.id}
                      type="button"
                      role="tab"
                      aria-selected={sigCokluSecim === o.id}
                      className={`cokluDosyaSekme${sigCokluSecim === o.id ? " is-aktif" : ""}`}
                      onClick={() => setSigCokluSecim(o.id)}
                      title={o.excelFileName || undefined}
                    >
                      {o.dosyaNo}
                      <span className="cokluDosyaSekmeSayi">{o.satirlar.length}</span>
                    </button>
                  ))}
                  <button
                    type="button"
                    className="cokluDosyaTemizleBtn"
                    onClick={() => {
                      if (window.confirm("Yüklenen tüm Savcı İlk Gözaltı Excel oturumları temizlensin mi?")) {
                        setSigCokluOturumlar([]);
                        setSigCokluSecim("");
                        setSigExcelDosyaAdi("");
                        setSigSeciliAnahtarlar([]);
                      }
                    }}
                  >
                    Tüm dosyaları kaldır
                  </button>
                </div>
              )}

              {/* Excel yüklü değilse uyarı */}
              {sigCokluOturumlar.length === 0 && (
                <p className="bilgi" style={{ color: "#b45309", margin: "0 0 12px", fontWeight: 600 }}>
                  ⚠ Henüz Excel yüklenmedi. Bu sekmeye ait Excel dosyasını yukarıdan yükleyin.
                </p>
              )}

              <div className="ekGozaltiIkiKolon" style={{ gap: 18, alignItems: "flex-start" }}>
                {/* Sol panel — şahıs seçimi + meta */}
                <div className="ekGozaltiKolon" style={{ minWidth: 0 }}>

                  {/* Şahıs listesi + Suç Maddeleri yan yana */}
                  <div style={{ display: "flex", gap: 14, alignItems: "flex-start" }}>

                    {/* Şahıs seçim listesi */}
                    <div className="ekGozaltiSahisSecim" style={{ flex: 1, minWidth: 0 }}>
                      <div className="ekGozaltiSahisSecimBaslik">
                        <strong>Belgede yer alacak şahıslar</strong>
                        <span className="ekGozaltiSahisSecimOzet">
                          {sigBelgeSatirlari.length} / {sigTumSahisler.length} seçili
                        </span>
                        <div className="ekGozaltiSahisSecimArac">
                          <button type="button" onClick={sigTumunuSec}>Tümünü seç</button>
                          <button type="button" onClick={sigSecimKaldir}>Seçimi kaldır</button>
                        </div>
                      </div>
                      {sigTumSahisler.length === 0 ? (
                        <p className="bilgi" style={{ margin: 0 }}>
                          Excel'de şahıs verisi bulunamadı. Ad-Soyad ve TCKN kolonlarını kontrol edin.
                        </p>
                      ) : (
                        <ul className="ekGozaltiSahisSecimListe">
                          {sigTumSahisler.map(s => (
                            <li key={s.anahtar}>
                              <label className="ekGozaltiSahisSecimSatir">
                                <input
                                  type="checkbox"
                                  checked={sigSeciliSet.has(s.anahtar)}
                                  onChange={e => sigSecimDegistir(s.anahtar, e.target.checked)}
                                />
                                <span className="ekGozaltiSahisSecimMetin">
                                  {s.adSoyad || "—"}
                                  {s.tckn ? ` · TCKN: ${s.tckn}` : ""}
                                  {s.adres ? ` · Adres: ${s.adres}` : ""}
                                  {s.arac ? ` · Araç: ${s.arac}` : ""}
                                </span>
                              </label>
                            </li>
                          ))}
                        </ul>
                      )}
                    </div>

                    {/* Suç Maddeleri seçimi — şahıs listesinin sağında */}
                    <div style={{ width: 200, flexShrink: 0 }}>
                      <h4 style={{ margin: "0 0 6px", fontSize: "0.95rem" }}>Suç Maddeleri</h4>
                      <div className="eslestirmeGrid" style={{ gridTemplateColumns: "1fr", marginTop: 4 }}>
                        {TUM_SUC_MADDELERI.map((madde) => (
                          <label key={madde.id} className="eslestirmeSatir" style={{ display: "flex", gap: 8 }}>
                            <input
                              type="checkbox"
                              checked={sigSucMaddeleri.includes(madde.id)}
                              onChange={(e) =>
                                setSigSucMaddeleri((prev) => {
                                  if (e.target.checked) return [...prev, madde.id];
                                  return prev.filter((id) => id !== madde.id);
                                })
                              }
                              style={{ width: 16 }}
                            />
                            <span>{madde.etiket}</span>
                          </label>
                        ))}
                      </div>
                      {sigSucMaddeleri.length === 0 && (
                        <p className="uyari" style={{ marginTop: 6 }}>
                          Uyarı: Belgeye eklemek için en az bir suç maddesi seçin.
                        </p>
                      )}
                      {sigSucMaddeleri.length > 0 && (
                        <p style={{ marginTop: 6, fontSize: "0.82rem", color: "#374151", background: "#f1f5f9", borderRadius: 4, padding: "4px 8px" }}>
                          <strong>Belgede:</strong> {sigSucMaddesiMetni}
                        </p>
                      )}
                    </div>

                  </div>

                  {/* Meta & İmza alanları */}
                  <div className="ekGozaltiImzaGrid" style={{ marginTop: 14 }}>
                    <label>
                      <span>Savcı Satırı</span>
                      <input
                        type="text"
                        value={sigImza.savciSatir}
                        onChange={e => setSigImza(p => ({ ...p, savciSatir: e.target.value }))}
                      />
                    </label>
                    <label>
                      <span>Savcı Unvanı</span>
                      <input
                        type="text"
                        value={sigImza.savciUnvan}
                        onChange={e => setSigImza(p => ({ ...p, savciUnvan: e.target.value }))}
                      />
                    </label>
                    <label>
                      <span>Büro Memuru</span>
                      <input
                        type="text"
                        value={sigImza.buroMemuru}
                        onChange={e => setSigImza(p => ({ ...p, buroMemuru: e.target.value }))}
                      />
                    </label>
                  </div>

                  <button
                    type="button"
                    style={{ fontWeight: 700, marginTop: 14 }}
                    onClick={() => sigWordIndir(sigVeri)}
                  >
                    Word İndir (.docx)
                  </button>
                </div>

                {/* Sağ panel — önizleme */}
                <div className="ekGozaltiKolon">
                  <h4 className="ekGozaltiKolonBaslik">Belge Önizleme</h4>
                  <iframe
                    title="Savcı İlk Gözaltı İşlemleri önizleme"
                    className="ekGozaltiOnizlemeIframe ekGozaltiOnizlemeIframeKolon"
                    srcDoc={sigOnizlemeDoc}
                  />
                </div>
              </div>
            </section>
          );
        })()}

        {aktifMenu === "op_matbuu_form" && (
          <section className="kart">
            <h2 style={{ margin: "0 0 6px 0" }}>Op. Matbuu Form</h2>
            <p style={{ margin: "0 0 12px", color: "#475569", fontSize: 13 }}>Excel verisinden 4 matbuu formu doldur, önizle ve tek pakette indir.</p>

            {/* TOPLU BOŞ KLASÖR OLUŞTURMA ALANI */}
            <div style={{ marginBottom: "12px", padding: "10px 12px", background: "var(--ikincil-arkaplan)", borderRadius: "8px", border: "1px solid var(--kenarlik-rengi)" }}>
              <h4 style={{ margin: "0 0 8px 0", fontSize: 13 }}>📂 Toplu Boş Klasörler Oluştur</h4>
              <div style={{ display: "flex", gap: "8px", alignItems: "center" }}>
                <input
                  type="text"
                  placeholder="Ana Klasör Adı (Örn: SİBER-DOSYA)"
                  value={topluKlasorAnaAd}
                  onChange={(e) => setTopluKlasorAnaAd(e.target.value)}
                  style={{ flex: 1, padding: "7px", borderRadius: "4px", border: "1px solid var(--kenarlik-rengi)", backgroundColor: "var(--arkaplan)" }}
                />
                <button onClick={topluKlasorOlustur} className="vurgulu" title="Hedef klasör yapılarını .zip dosyası olarak indirir">
                  İndir (.zip olarak)
                </button>
              </div>
            </div>

            {/* Excel yükleme */}
            <div style={{ display: "flex", flexWrap: "wrap", gap: 8, alignItems: "center", marginBottom: 4 }}>
              <label className="etiket" htmlFor="excel-op" style={{ margin: 0 }}>Excel dosyası yükle</label>
              <input
                id="excel-op"
                type="file"
                accept=".xlsx,.xls"
                onChange={handleExcelUpload}
                disabled={!yetkiVarMi("excelYukle")}
                className={!yetkiVarMi("excelYukle") ? "adminGereklidir" : undefined}
                title={!yetkiVarMi("excelYukle") ? "Bu işlem için yetki gereklidir" : undefined}
              />
              <button
                type="button"
                id="kisi-listesi-evrak-kontrol-btn"
                onClick={() => setKisiListesiEvrakModalAcik(true)}
                disabled={!excelBellekteVar || rows.length === 0}
                title={!excelBellekteVar || rows.length === 0 ? "Önce Excel dosyası yükleyin" : "Yüklenen Excel'deki kişilerden evrak kontrol listesi oluştur ve indir"}
                style={{
                  background: "linear-gradient(135deg, #1e3a5f 0%, #2d6a4f 100%)",
                  color: "#fff",
                  border: "none",
                  borderRadius: 6,
                  padding: "7px 14px",
                  fontWeight: 700,
                  fontSize: 13,
                  cursor: (!excelBellekteVar || rows.length === 0) ? "not-allowed" : "pointer",
                  opacity: (!excelBellekteVar || rows.length === 0) ? 0.5 : 1,
                  whiteSpace: "nowrap",
                  boxShadow: "0 2px 6px rgba(0,0,0,0.18)"
                }}
              >
                📋 KİŞİ LİSTESİ evrak kontrol listesi oluştur
              </button>
              <button
                type="button"
                id="il-disi-evrak-kontrol-btn"
                onClick={ilDisiEvrakKontrolWordIndir}
                disabled={!excelBellekteVar || rows.length === 0}
                title={!excelBellekteVar || rows.length === 0 ? "Önce Excel dosyası yükleyin" : "Yüklenen Excel'deki il dışı (Tokat hariç) kişilerden evrak kontrol listesi oluştur ve indir"}
                style={{
                  background: "linear-gradient(135deg, #4f46e5 0%, #312e81 100%)",
                  color: "#fff",
                  border: "none",
                  borderRadius: 6,
                  padding: "7px 14px",
                  fontWeight: 700,
                  fontSize: 13,
                  cursor: (!excelBellekteVar || rows.length === 0) ? "not-allowed" : "pointer",
                  opacity: (!excelBellekteVar || rows.length === 0) ? 0.5 : 1,
                  whiteSpace: "nowrap",
                  boxShadow: "0 2px 6px rgba(0,0,0,0.18)"
                }}
              >
                📄 il dışı evrak kontrol
              </button>
              <button
                type="button"
                id="dis-ilce-evrak-kontrol-btn"
                onClick={disIlceEvrakModalAc}
                disabled={!excelBellekteVar || rows.length === 0}
                title={!excelBellekteVar || rows.length === 0 ? "Önce Excel dosyası yükleyin" : "Tokat merkez dışındaki ilçelerdeki kişilerden evrak kontrol listesi oluştur"}
                style={{
                  background: "linear-gradient(135deg, #b45309 0%, #92400e 100%)",
                  color: "#fff",
                  border: "none",
                  borderRadius: 6,
                  padding: "7px 14px",
                  fontWeight: 700,
                  fontSize: 13,
                  cursor: (!excelBellekteVar || rows.length === 0) ? "not-allowed" : "pointer",
                  opacity: (!excelBellekteVar || rows.length === 0) ? 0.5 : 1,
                  whiteSpace: "nowrap",
                  boxShadow: "0 2px 6px rgba(0,0,0,0.18)"
                }}
              >
                🏘️ dış ilçe evrak kontrol
              </button>
            </div>
            {excelFileName && <p className="bilgi" style={{ marginBottom: 4 }}>Yüklenen dosya: {excelFileName}</p>}

            {/* KİŞİ LİSTESİ evrak kontrol MODAL */}
            {kisiListesiEvrakModalAcik && (
              <div
                id="kisi-listesi-evrak-modal-overlay"
                style={{
                  position: "fixed",
                  inset: 0,
                  background: "rgba(0,0,0,0.55)",
                  zIndex: 9999,
                  display: "flex",
                  alignItems: "center",
                  justifyContent: "center"
                }}
                onClick={(e) => { if (e.target === e.currentTarget) setKisiListesiEvrakModalAcik(false); }}
              >
                <div
                  id="kisi-listesi-evrak-modal"
                  style={{
                    background: "var(--arkaplan, #fff)",
                    borderRadius: 12,
                    boxShadow: "0 8px 40px rgba(0,0,0,0.35)",
                    padding: "28px 32px",
                    minWidth: 360,
                    maxWidth: 700,
                    width: "90vw",
                    maxHeight: "85vh",
                    overflowY: "auto",
                    position: "relative"
                  }}
                >
                  <button
                    type="button"
                    onClick={() => setKisiListesiEvrakModalAcik(false)}
                    aria-label="Kapat"
                    style={{
                      position: "absolute",
                      top: 12,
                      right: 16,
                      background: "none",
                      border: "none",
                      fontSize: 22,
                      cursor: "pointer",
                      color: "var(--metin-rengi, #333)",
                      lineHeight: 1
                    }}
                  >✕</button>
                  <h3 style={{ margin: "0 0 8px 0", fontSize: 18, fontWeight: 700 }}>📋 KİŞİ LİSTESİ evrak kontrol listesi</h3>
                  <p style={{ margin: "0 0 16px 0", fontSize: 13, color: "var(--ikincil-metin, #666)" }}>
                    Yüklenen Excel'deki {rows.length} kişi için SIRA NO, ADI SOYADI ve T.C.KNO kolonlarını içeren;
                    Arama Tutanağı, Yakınlarına Haber Verme, Sanık Hakları, Üst Arama, Doktor Raporu, Kimlik Kontrol ve
                    Materyal Kontrol sütunlarının boş bırakıldığı evrak kontrol listesi oluşturulur.
                  </p>
                  <div style={{ overflowX: "auto", marginBottom: 20, border: "1px solid var(--kenarlik-rengi, #ddd)", borderRadius: 6 }}>
                    <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 12, minWidth: 520 }}>
                      <thead>
                        <tr style={{ background: "#d9e1f2" }}>
                          {[
                            "SIRA NO", "ADI SOYADI", "T.C.KNO",
                            "Arama Tutanağı", "Yakınlarına Haber Verme",
                            "Sanık Hakları", "Üst Arama",
                            "Doktor Raporu", "Kimlik Kontrol", "Materyal Kontrol"
                          ].map((baslik) => (
                            <th
                              key={baslik}
                              style={{
                                border: "1px solid #b0b8cc",
                                padding: "6px 8px",
                                fontWeight: 700,
                                fontSize: 11,
                                textAlign: "center",
                                whiteSpace: "nowrap"
                              }}
                            >{baslik}</th>
                          ))}
                        </tr>
                      </thead>
                      <tbody>
                        {rows.map((row, idx) => (
                          <tr key={idx} style={{ background: idx % 2 === 0 ? "transparent" : "rgba(0,0,0,0.03)" }}>
                            <td style={{ border: "1px solid #ccc", padding: "5px 8px", textAlign: "center", fontWeight: 600 }}>{idx + 1}</td>
                            <td style={{ border: "1px solid #ccc", padding: "5px 8px" }}>{kayitAlani(row, "ad_soyad") || <em style={{ color: "#aaa" }}>—</em>}</td>
                            <td style={{ border: "1px solid #ccc", padding: "5px 8px" }}>{kayitAlani(row, "tc_no") || <em style={{ color: "#aaa" }}>—</em>}</td>
                            {[0,1,2,3,4,5,6].map((i) => (
                              <td key={i} style={{ border: "1px solid #ccc", padding: "5px 8px", minWidth: 60 }}></td>
                            ))}
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                  <div style={{ display: "flex", gap: 10, justifyContent: "flex-end" }}>
                    <button
                      type="button"
                      onClick={() => setKisiListesiEvrakModalAcik(false)}
                      style={{ padding: "8px 18px", borderRadius: 6, border: "1px solid var(--kenarlik-rengi, #ccc)", background: "transparent", cursor: "pointer", fontWeight: 600 }}
                    >İptal</button>
                    <button
                      type="button"
                      id="kisi-listesi-evrak-excel-indir-btn"
                      onClick={kisiListesiEvrakExcelIndir}
                      style={{
                        padding: "8px 20px",
                        borderRadius: 6,
                        border: "none",
                        background: "linear-gradient(135deg, #1e3a5f 0%, #2d6a4f 100%)",
                        color: "#fff",
                        fontWeight: 700,
                        cursor: "pointer",
                        boxShadow: "0 2px 8px rgba(0,0,0,0.18)",
                        fontSize: 13
                      }}
                    >
                      ⬇️ Excel olarak indir
                    </button>
                  </div>
                </div>
              </div>
            )}

            {/* DIŞ İLÇE EVRAK KONTROL MODAL */}
            {disIlceEvrakModalAcik && (
              <div
                id="dis-ilce-evrak-modal-overlay"
                style={{
                  position: "fixed",
                  inset: 0,
                  background: "rgba(0,0,0,0.55)",
                  zIndex: 9999,
                  display: "flex",
                  alignItems: "center",
                  justifyContent: "center"
                }}
                onClick={(e) => { if (e.target === e.currentTarget) setDisIlceEvrakModalAcik(false); }}
              >
                <div
                  id="dis-ilce-evrak-modal"
                  style={{
                    background: "var(--arkaplan, #fff)",
                    borderRadius: 12,
                    boxShadow: "0 8px 40px rgba(0,0,0,0.35)",
                    padding: "28px 32px",
                    minWidth: 340,
                    maxWidth: 560,
                    width: "90vw",
                    maxHeight: "85vh",
                    overflowY: "auto",
                    position: "relative"
                  }}
                >
                  <button
                    type="button"
                    onClick={() => setDisIlceEvrakModalAcik(false)}
                    aria-label="Kapat"
                    style={{
                      position: "absolute",
                      top: 12,
                      right: 16,
                      background: "none",
                      border: "none",
                      fontSize: 22,
                      cursor: "pointer",
                      color: "var(--metin-rengi, #333)",
                      lineHeight: 1
                    }}
                  >✕</button>
                  <h3 style={{ margin: "0 0 6px 0", fontSize: 18, fontWeight: 700 }}>🏘️ Dış İlçe Evrak Kontrol</h3>
                  <p style={{ margin: "0 0 14px 0", fontSize: 13, color: "var(--ikincil-metin, #666)" }}>
                    Tokat iline bağlı merkez dışındaki ilçelerde ikamet eden şahıslar için evrak kontrol listesi oluşturulur.
                    İlçeleri aşağıdan seçin (varsayılan: hepsi seçili).
                  </p>
                  {/* Tümünü seç / kaldır */}
                  <div style={{ display: "flex", gap: 8, marginBottom: 12 }}>
                    <button
                      type="button"
                      onClick={() => setSeciliDisIlceler([...mevcutDisIlceler])}
                      style={{
                        fontSize: 12, padding: "4px 12px", borderRadius: 5,
                        border: "1px solid #b45309", background: "#fef3c7",
                        color: "#92400e", cursor: "pointer", fontWeight: 600
                      }}
                    >Tümünü Seç</button>
                    <button
                      type="button"
                      onClick={() => setSeciliDisIlceler([])}
                      style={{
                        fontSize: 12, padding: "4px 12px", borderRadius: 5,
                        border: "1px solid #ccc", background: "transparent",
                        cursor: "pointer", fontWeight: 600
                      }}
                    >Tümünü Kaldır</button>
                  </div>
                  {/* İlçe listesi */}
                  <div style={{
                    display: "grid",
                    gridTemplateColumns: "repeat(auto-fill, minmax(140px, 1fr))",
                    gap: 8,
                    marginBottom: 20,
                    padding: 12,
                    background: "var(--hover-arkaplan, rgba(0,0,0,0.04))",
                    borderRadius: 8,
                    border: "1px solid var(--kenarlik-rengi, #ddd)"
                  }}>
                    {mevcutDisIlceler.map((ilce) => {
                      const secili = seciliDisIlceler.includes(ilce);
                      return (
                        <label
                          key={ilce}
                          style={{
                            display: "flex",
                            alignItems: "center",
                            gap: 7,
                            cursor: "pointer",
                            padding: "5px 8px",
                            borderRadius: 6,
                            background: secili ? "#fef3c7" : "transparent",
                            border: secili ? "1px solid #f59e0b" : "1px solid transparent",
                            fontWeight: secili ? 700 : 400,
                            fontSize: 13,
                            transition: "background 0.15s, border 0.15s"
                          }}
                        >
                          <input
                            type="checkbox"
                            checked={secili}
                            onChange={() => {
                              setSeciliDisIlceler(prev =>
                                prev.includes(ilce)
                                  ? prev.filter(x => x !== ilce)
                                  : [...prev, ilce]
                              );
                            }}
                            style={{ accentColor: "#b45309", width: 16, height: 16 }}
                          />
                          {ilce.charAt(0) + ilce.slice(1).toLocaleLowerCase("tr-TR")}
                        </label>
                      );
                    })}
                  </div>
                  <div style={{ fontSize: 12, color: "var(--ikincil-metin, #888)", marginBottom: 16 }}>
                    {seciliDisIlceler.length} / {mevcutDisIlceler.length} ilçe seçili
                  </div>
                  <div style={{ display: "flex", gap: 10, justifyContent: "flex-end" }}>
                    <button
                      type="button"
                      onClick={() => setDisIlceEvrakModalAcik(false)}
                      style={{ padding: "8px 18px", borderRadius: 6, border: "1px solid var(--kenarlik-rengi, #ccc)", background: "transparent", cursor: "pointer", fontWeight: 600 }}
                    >İptal</button>
                    <button
                      type="button"
                      id="dis-ilce-evrak-word-indir-btn"
                      onClick={disIlceEvrakKontrolWordIndir}
                      disabled={seciliDisIlceler.length === 0}
                      style={{
                        padding: "8px 20px",
                        borderRadius: 6,
                        border: "none",
                        background: seciliDisIlceler.length === 0
                          ? "#ccc"
                          : "linear-gradient(135deg, #b45309 0%, #92400e 100%)",
                        color: "#fff",
                        fontWeight: 700,
                        cursor: seciliDisIlceler.length === 0 ? "not-allowed" : "pointer",
                        boxShadow: seciliDisIlceler.length === 0 ? "none" : "0 2px 8px rgba(0,0,0,0.18)",
                        fontSize: 13
                      }}
                    >
                      ⬇️ Word olarak indir
                    </button>
                  </div>
                </div>
              </div>
            )}

            {/* Yardımcı butonlar */}
            <div style={{ display: "flex", flexWrap: "wrap", gap: 8, alignItems: "center", marginBottom: 6 }}>
              <button
                type="button"
                onClick={handleExcelYenidenTara}
                disabled={!excelBellekteVar || !yetkiVarMi("excelYukle")}
                className={!yetkiVarMi("excelYukle") ? "adminGereklidir" : undefined}
                title={!yetkiVarMi("excelYukle") ? "Bu işlem için yetki gereklidir" : undefined}
              >
                Kolonları yeniden tara (bellekteki Excel)
              </button>
              <button
                type="button"
                onClick={ornekCalismaExceliIndir}
                title={
                  excelBellekteVar
                    ? "Yüklü Excel dosyasının bir kopyasını indirir"
                    : "Hazır örnek şablon Excel indirir (yüklenmiş dosya yoksa)"
                }
                style={{
                  background: "#ede9fe",
                  border: "1px solid #c4b5fd",
                  color: "#4c1d95",
                  fontWeight: 700
                }}
              >
                Örnek çalışma Exceli indir
              </button>
              {!excelOtomatikTarama ? (
                <button
                  type="button"
                  onClick={handleExcelIzlemeBaslat}
                  disabled={!yetkiVarMi("excelYukle")}
                  className={!yetkiVarMi("excelYukle") ? "adminGereklidir" : undefined}
                  title={!yetkiVarMi("excelYukle") ? "Bu işlem için yetki gereklidir" : undefined}
                >
                  Dosyayı izle (5 saniyede bir, Chrome/Edge)
                </button>
              ) : (
                <button
                  type="button"
                  onClick={handleExcelIzlemeDurdur}
                  disabled={!yetkiVarMi("excelYukle")}
                  className={!yetkiVarMi("excelYukle") ? "adminGereklidir" : undefined}
                  title={!yetkiVarMi("excelYukle") ? "Bu işlem için yetki gereklidir" : undefined}
                >
                  Dosya izlemeyi durdur
                </button>
              )}
            </div>
            <p className="bilgi" style={{ marginBottom: 8, fontSize: 12 }}>
              Yeni kolon eklediğinizde: Exceli kaydedin. Chrome/Edge&apos;de Dosyayı izle açıksa liste 5 saniyede bir
              güncellenir. Diğer tarayıcılarda veya aynı klasördeki güncel dosya için Exceli tekrar yükleyin veya
              Kolonları yeniden tara ile son yüklenen dosyayı işleyin.{" "}
              <strong>Örnek çalışma Exceli indir:</strong> önce dosya yüklediyseniz onun kopyasını; yüklemediyseniz
              hazır örnek şablonu indirir.
            </p>

            <div className="alanlar">
              {ZORUNLU_ALANLAR.map((alanAdi) => (
                <span
                  key={alanAdi}
                  className={
                    (ALAN_ESLESMELERI[alanAdi] || [alanAdi]).some((a) =>
                      normalizeHeaders.has(normalizeKey(a))
                    )
                      ? "etiketAlan tamam"
                      : "etiketAlan eksik"
                  }
                >
                  {alanAdi}
                </span>
              ))}
            </div>
            {eksikAlanlar.length > 0 && (
              <p className="uyari" style={{ marginTop: 4 }}>Eksik kolonlar: {eksikAlanlar.join(", ")}</p>
            )}

            {/* Manuel eşleştirme — açılır kapanır */}
            <details className="manuelEslestirmeDetails">
              <summary>Manuel eşleştirme (tek seferlik)</summary>
              <div className="manuelEslestirmeIcerik">
                <div className="eslestirmeGrid">
                  {ESLESTIRME_ALANLARI.map(([kod, etiket]) => (
                    <label key={kod} className="eslestirmeSatir">
                      <span>{etiket}</span>
                      <select
                        value={manuelEslestirme[kod] || ""}
                        onChange={(e) => {
                          const secim = e.target.value;
                          setManuelEslestirme((prev) => {
                            const guncel = {
                              ...prev,
                              [kod]: secim
                            };
                            eslestirmeKaydet(guncel);
                            return guncel;
                          });
                        }}
                      >
                        <option value="">Otomatik Algıla</option>
                        {headers.map((h) => (
                          <option key={`${kod}-${h}`} value={h}>
                            {h}
                          </option>
                        ))}
                      </select>
                    </label>
                  ))}
                </div>
                <label className="eslestirmeSatir" style={{ marginTop: 10, display: "block" }}>
                  <input
                    type="checkbox"
                    checked={gelismisEslestirmeAcik}
                    onChange={(e) => setGelismisEslestirmeAcik(e.target.checked)}
                    style={{ marginRight: 8 }}
                  />
                  Farklı format Excel için gelişmiş eşleştirme seçeneklerini göster
                </label>
                {gelismisEslestirmeAcik && (
                  <>
                    <h3 style={{ marginTop: 10 }}>Gelişmiş eşleştirme (tüm alanlar)</h3>
                    <div className="eslestirmeGrid">
                      {GELISMIS_ESLESTIRME_ALANLARI.map(([kod, etiket]) => (
                        <label key={`gelismis-${kod}`} className="eslestirmeSatir">
                          <span>{etiket}</span>
                          <select
                            value={manuelEslestirme[kod] || ""}
                            onChange={(e) => {
                              const secim = e.target.value;
                              setManuelEslestirme((prev) => {
                                const guncel = {
                                  ...prev,
                                  [kod]: secim
                                };
                                eslestirmeKaydet(guncel);
                                return guncel;
                              });
                            }}
                          >
                            <option value="">Otomatik Algıla</option>
                            {headers.map((h) => (
                              <option key={`gelismis-${kod}-${h}`} value={h}>
                                {h}
                              </option>
                            ))}
                          </select>
                        </label>
                      ))}
                    </div>
                  </>
                )}
              </div>
            </details>

            {/* Suç Maddeleri */}
            <h3 style={{ marginTop: 10, marginBottom: 6 }}>Yakalama Formu Suç Maddeleri</h3>
            <div className="eslestirmeGrid" style={{ display: "flex", flexWrap: "wrap", gap: "12px", marginTop: 0, alignItems: "center" }}>
              {TUM_SUC_MADDELERI.map((madde) =>
                editingSucId === madde.id ? (
                  <div key={madde.id} style={{ display: "flex", gap: "6px", alignItems: "center", background: "#fffbeb", border: "1px solid #fbbf24", borderRadius: "6px", padding: "4px 8px" }}>
                    <input
                      type="text"
                      value={editSucKisaAd}
                      onChange={(e) => setEditSucKisaAd(e.target.value)}
                      style={{ padding: "3px 6px", border: "1px solid #fbbf24", borderRadius: "4px", fontSize: "12px", width: "110px" }}
                      placeholder="Kısa Ad"
                    />
                    <input
                      type="text"
                      value={editSucTamAd}
                      onChange={(e) => setEditSucTamAd(e.target.value)}
                      style={{ padding: "3px 6px", border: "1px solid #fbbf24", borderRadius: "4px", fontSize: "12px", width: "220px" }}
                      placeholder="Tam Ad"
                    />
                    <button
                      type="button"
                      onClick={() => handleSaveEditSuc(madde.id)}
                      title="Kaydet"
                      style={{ padding: "3px 8px", background: "#16a34a", color: "white", border: "none", borderRadius: "4px", cursor: "pointer", fontSize: "12px", fontWeight: "bold" }}
                    >
                      ✓
                    </button>
                    <button
                      type="button"
                      onClick={() => setEditingSucId(null)}
                      title="İptal"
                      style={{ padding: "3px 8px", background: "#6b7280", color: "white", border: "none", borderRadius: "4px", cursor: "pointer", fontSize: "12px" }}
                    >
                      ✕
                    </button>
                  </div>
                ) : (
                  <div key={madde.id} style={{ display: "flex", gap: 4, alignItems: "center", background: "#f8fafc", border: "1px solid #e2e8f0", borderRadius: "6px", padding: "3px 6px" }}>
                    <label style={{ display: "flex", gap: 6, margin: 0, cursor: "pointer", alignItems: "center" }}>
                      <input
                        type="checkbox"
                        checked={seciliSucMaddeleri.includes(madde.id)}
                        onChange={(e) =>
                          setSeciliSucMaddeleri((prev) => {
                            if (e.target.checked) return [...prev, madde.id];
                            return prev.filter((id) => id !== madde.id);
                          })
                        }
                        style={{ width: 15, cursor: "pointer" }}
                      />
                      <span title={madde.metin} style={{ fontSize: "13px", fontWeight: 500 }}>{madde.etiket}</span>
                    </label>
                    <button
                      type="button"
                      onClick={() => handleStartEditSuc(madde)}
                      title="Düzenle"
                      style={{ marginLeft: 2, padding: "2px 5px", background: "transparent", border: "1px solid #94a3b8", borderRadius: "4px", cursor: "pointer", fontSize: "11px", color: "#475569", lineHeight: 1 }}
                    >
                      ✏️
                    </button>
                    <button
                      type="button"
                      onClick={() => handleDeleteSuc(madde.id)}
                      title="Sil"
                      style={{ padding: "2px 5px", background: "transparent", border: "1px solid #fca5a5", borderRadius: "4px", cursor: "pointer", fontSize: "11px", color: "#dc2626", lineHeight: 1 }}
                    >
                      🗑️
                    </button>
                  </div>
                )
              )}
              <div style={{ display: "flex", gap: "8px", alignItems: "center", borderLeft: "2px solid #e5e7eb", paddingLeft: "12px", marginLeft: "4px" }}>
                <input
                  type="text"
                  placeholder="Kısa Adı (Örn: TCK 282)"
                  value={yeniSucKisaAd}
                  onChange={(e) => setYeniSucKisaAd(e.target.value)}
                  style={{ padding: "4px 8px", border: "1px solid #ccc", borderRadius: "4px", fontSize: "13px", width: "150px" }}
                />
                <input
                  type="text"
                  placeholder="Tam Adı (Word'de çıkacak uzun ad)"
                  value={yeniSucTamAd}
                  onChange={(e) => setYeniSucTamAd(e.target.value)}
                  style={{ padding: "4px 8px", border: "1px solid #ccc", borderRadius: "4px", fontSize: "13px", width: "250px" }}
                />
                <button
                  onClick={handleAddCustomSuc}
                  type="button"
                  style={{ padding: "5px 12px", background: "#3b82f6", color: "white", border: "none", borderRadius: "4px", cursor: "pointer", fontSize: "13px", fontWeight: "bold" }}
                >
                  + Ekle
                </button>
              </div>
            </div>
            {seciliSucMaddeleri.length === 0 && (
              <p className="uyari" style={{ marginTop: 6 }}>
                Uyarı: PDF oluşturmadan önce en az bir suç maddesi seçin.
              </p>
            )}

            {/* === İKİ SÜTUN: Sol=Kayıtlar+Kontroller / Sağ=Önizleme === */}
            <div className="matbuuLayout">

              {/* SOL PANEL */}
              <div className="matbuuKontrolPanel">
                <h3 style={{ margin: "10px 0 4px" }}>
                  Kayıtlar ({rows.length})
                  {rows.length > 0 ? `  ${dahilIndeksler.length} seçili (toplu indirme)` : ""}
                </h3>
                <p className="bilgi" style={{ marginTop: 0, marginBottom: 6, fontSize: 12 }}>
                  Tüm kayıtlar varsayılan olarak seçilidir; kutudan çıkarın. İsme tıklayınca önizleme satırı
                  değişir. Tekil PDF yalnızca önizlenen satıra aittir.
                </p>
                <div className="kayitlar">
                  {rows.length === 0 && <p className="bilgi">Önce Excel yükleyin.</p>}
                  {rows.map((row, index) => (
                    <div key={index} className="kayitSatiri">
                      <input
                        type="checkbox"
                        title="Toplu PDF ve ZIP için dahil et"
                        checked={dahilIndeksler.includes(index)}
                        onChange={() => dahilSatirToggle(index)}
                        onClick={(e) => e.stopPropagation()}
                      />
                      <button
                        type="button"
                        className={onizlemeGuvenliIndeks === index ? "kayit aktif" : "kayit"}
                        onClick={() => setOnizlemeIndeks(index)}
                      >
                        {index + 1}. {matbuuAdSoyad(row) || kayitAlani(row, "ad_soyad") || "Adsız Kayıt"}
                      </button>
                    </div>
                  ))}
                </div>

                {/* Form sekmeleri */}
                <div className="onizlemeButonlari" style={{ marginTop: 10 }}>
                  <button
                    type="button"
                    className={seciliOnizlemeFormlari.includes("form1") ? "sekme aktif" : "sekme"}
                    onClick={() => matbuuOnizlemeFormToggle("form1")}
                    title="Çoklu seçim: tekrar tıklayarak ekleyip çıkarın"
                  >
                    Üst arama
                  </button>
                  <button
                    type="button"
                    className={seciliOnizlemeFormlari.includes("form2") ? "sekme aktif" : "sekme"}
                    onClick={() => matbuuOnizlemeFormToggle("form2")}
                    title="Çoklu seçim: tekrar tıklayarak ekleyip çıkarın"
                  >
                    Yakalama
                  </button>
                  <button
                    type="button"
                    className={seciliOnizlemeFormlari.includes("form3") ? "sekme aktif" : "sekme"}
                    onClick={() => matbuuOnizlemeFormToggle("form3")}
                    title="Çoklu seçim: tekrar tıklayarak ekleyip çıkarın"
                  >
                    Haber Verme
                  </button>
                  <button
                    type="button"
                    className={seciliOnizlemeFormlari.includes("form4") ? "sekme aktif" : "sekme"}
                    onClick={() => matbuuOnizlemeFormToggle("form4")}
                    title="Çoklu seçim: tekrar tıklayarak ekleyip çıkarın"
                  >
                    A.Y.E. tutanağı
                  </button>
                </div>
                <p className="bilgi" style={{ marginTop: 4, marginBottom: 0, fontSize: 12 }}>
                  Birden fazla forma tıklayarak seçip çıkarabilirsiniz; en az bir form her zaman seçili
                  kalır (sonuncuyu kapatmak için önce başka birini seçin).
                </p>

                {/* PDF Kapsamı + AYE seçenekleri */}
                <div style={{ marginTop: 10, padding: "10px 12px", background: "#f8fafc", borderRadius: 8, border: "1px solid #e2e8f0" }}>
                  <strong style={{ display: "block", marginBottom: 6 }}>PDF Kapsamı</strong>
                  <div style={{ display: "flex", flexWrap: "wrap", gap: "10px", alignItems: "center", marginTop: 4 }}>
                    <label style={{ display: "flex", alignItems: "center", gap: 6 }}>
                      <input
                        type="radio"
                        name="pdf-kapsam"
                        checked={pdfFormKapsami === "tek_form"}
                        onChange={() => setPdfFormKapsami("tek_form")}
                        style={{ width: 15 }}
                      />
                      Sadece seçili formları indir
                    </label>
                    <label style={{ display: "flex", alignItems: "center", gap: 6 }}>
                      <input
                        type="radio"
                        name="pdf-kapsam"
                        checked={pdfFormKapsami === "tum_formlar"}
                        onChange={() => setPdfFormKapsami("tum_formlar")}
                        style={{ width: 15 }}
                      />
                      Tüm formları indir
                    </label>
                    <label style={{ display: "flex", alignItems: "center", gap: 6 }}>
                      <input
                        type="checkbox"
                        checked={ayeSadeceIlkSayfa}
                        onChange={(e) => setAyeSadeceIlkSayfa(e.target.checked)}
                        style={{ width: 15 }}
                      />
                      A.Y.E. tutanağında sadece ilk sayfa
                    </label>
                  </div>

                  <div style={{ marginTop: 12 }}>
                    <strong style={{ display: "block", marginBottom: 4 }}>A.Y.E. Tutanağı Başlığı</strong>
                    <p style={{ margin: "2px 0 6px", fontSize: "0.82em", color: "#64748b" }}>
                      Birden fazla seçilirse başlıklar birleştirilerek tek sayfada üretilir (Örn: ARAMA VE YAKALAMA).
                    </p>
                    <div style={{ display: "flex", flexWrap: "wrap", gap: "10px" }}>
                      {[
                        { deger: "hepsi",    etiket: "ARAMA, YAKALAMA VE EL KOYMA" },
                        { deger: "arama",    etiket: "ARAMA" },
                        { deger: "yakalama", etiket: "YAKALAMA" },
                        { deger: "el_koyma", etiket: "EL KOYMA" },
                        { deger: "basliksiz",etiket: "Başlıksız" },
                      ].map(({ deger, etiket }) => (
                        <label key={deger} style={{ display: "flex", alignItems: "center", gap: 4, fontSize: 13 }}>
                          <input
                            type="checkbox"
                            checked={ayeBaslikSecimi.includes(deger)}
                            onChange={() => {
                              setAyeBaslikSecimi((onceki) => {
                                const varMi = onceki.includes(deger);
                                if (varMi && onceki.length === 1) return onceki;
                                if (varMi) return onceki.filter((b) => b !== deger);
                                return [...onceki, deger];
                              });
                            }}
                            style={{ width: 14 }}
                          />
                          {etiket}
                        </label>
                      ))}
                    </div>
                  </div>
                </div>

                {/* İndirme butonları */}
                <div className="indiButonGrid">
                  <button type="button" onClick={paketiPdfIndir} disabled={!seciliKayit || indiriliyor} style={{ backgroundColor: "#b91c1c" }}>
                    {indiriliyor ? "Hazırlanıyor..." : "Tekil Şahıs PDF İndir"}
                  </button>
                  <button type="button" onClick={paketiWordIndir} disabled={!seciliKayit || indiriliyor} style={{ backgroundColor: "#1d4ed8" }}>
                    {indiriliyor ? "Hazırlanıyor..." : "Tekil Şahıs Word İndir"}
                  </button>
                  <button
                    type="button"
                    onClick={tumSahislarTekPdfIndir}
                    disabled={rows.length === 0 || dahilIndeksler.length === 0 || indiriliyor}
                    style={{ backgroundColor: "#b91c1c" }}
                  >
                    {indiriliyor ? "Hazırlanıyor..." : "Tüm Şahıslar Tek PDF İndir"}
                  </button>
                  <button
                    type="button"
                    onClick={tumSahislarTekWordIndir}
                    disabled={rows.length === 0 || dahilIndeksler.length === 0 || indiriliyor}
                    style={{ backgroundColor: "#1d4ed8" }}
                  >
                    {indiriliyor ? "Hazırlanıyor..." : "Tüm Şahıslar Tek Word İndir"}
                  </button>
                  <button
                    type="button"
                    onClick={tumunuArsivlePdfIndir}
                    disabled={rows.length === 0 || dahilIndeksler.length === 0 || indiriliyor}
                    style={{ backgroundColor: "#b91c1c" }}
                  >
                    {indiriliyor ? "Arşivleniyor..." : "Tüm Şahısları ZIP(PDF) İndir"}
                  </button>
                  <button
                    type="button"
                    onClick={tumunuArsivleWordIndir}
                    disabled={rows.length === 0 || dahilIndeksler.length === 0 || indiriliyor}
                    style={{ backgroundColor: "#1d4ed8" }}
                  >
                    {indiriliyor ? "Arşivleniyor..." : "Tüm Şahısları ZIP(Word) İndir"}
                  </button>
                </div>
              </div>{/* /SOL PANEL */}

              {/* SAĞ PANEL — Önizleme */}
              <div>
                <h3 style={{ margin: "10px 0 6px" }}>Canlı önizleme (A4 dikey)</h3>
                {!formHtmlMap && <p className="bilgi">Önizleme için bir kayıt seçin.</p>}
                {formHtmlMap && birlestirilmisOnizlemeHtml && (
                  <iframe
                    title="Matbuu form önizleme"
                    className="formOnizlemeIframe"
                    srcDoc={birlestirilmisOnizlemeHtml}
                  />
                )}
              </div>{/* /SAĞ PANEL */}

            </div>{/* /matbuuLayout */}
          </section>
        )}

        {(aktifMenu === "bankacilik_nakit" || aktifMenu === "mahkeme_durumu_takip") && (
          <section
            className={`kart operasyonTakipKart${mahkemeDurumuSayfasi ? " is-mahkeme" : ""}`}
          >
            <div className="operasyonTakipBaslik">
              <h2>{mahkemeDurumuSayfasi ? "Mahkeme Durumu Takip" : "Operasyon ve Materyal Takip"}</h2>
              <p className="operasyonTakipGirisMetni">
                Yazılar üstü çizili görünmez.{" "}
                {mahkemeDurumuSayfasi
                  ? "Mahkeme durumu varsayılan olarak FIRAR gelir."
                  : "Yakalama durumu varsayılan olarak FIRAR gelir."}
              </p>
              <label className="etiket" htmlFor="op-excel">
                Operasyon Excel yükle
              </label>
              <input
                id="op-excel"
                type="file"
                accept=".xlsx,.xls"
                multiple
                onChange={handleOperasyonExcelUpload}
              />
              {aktifExcelDosyaAdi && (
                <p className="bilgi operasyonTakipDosyaBilgi">
                  {mahkemeDurumuSayfasi ? "Yüklenen mahkeme dosyası: " : "Yüklenen operasyon dosyası: "}
                  {aktifExcelDosyaAdi}
                </p>
              )}
            </div>
            {takipCokluOturumlar.length > 0 && (
              <div className="cokluDosyaCubugu" role="tablist" aria-label="Savcılık dosya numaraları">
                <span className="cokluDosyaCubuguEtiket">Dosya:</span>
                <button
                  type="button"
                  role="tab"
                  aria-selected={takipCokluSecim === COKLU_DOSYA_TUMU}
                  className={`cokluDosyaSekme${takipCokluSecim === COKLU_DOSYA_TUMU ? " is-aktif" : ""}`}
                  onClick={() => cokluDosyaSec(COKLU_DOSYA_TUMU)}
                >
                  Tümü ({takipCokluOturumlar.reduce((t, o) => t + o.satirlar.length, 0)} şahıs)
                </button>
                {takipCokluOturumlar.map((o) => (
                  <button
                    key={o.id}
                    type="button"
                    role="tab"
                    aria-selected={takipCokluSecim === o.id}
                    className={`cokluDosyaSekme${takipCokluSecim === o.id ? " is-aktif" : ""}`}
                    onClick={() => cokluDosyaSec(o.id)}
                    title={o.excelFileName || undefined}
                  >
                    {o.dosyaNo}
                    <span className="cokluDosyaSekmeSayi">{o.satirlar.length}</span>
                  </button>
                ))}
                <button type="button" className="cokluDosyaTemizleBtn" onClick={cokluDosyaTumunuTemizle}>
                  Tüm dosyaları kaldır
                </button>
              </div>
            )}
            <div className={`operasyonTakipUstGrid${operasyonTakipUstPanelAcik ? "" : " is-ustKapali"}`}>
            <div className={`operasyonTakipAltIcerik${operasyonTakipUstPanelAcik ? "" : " is-formGizli"}`}>
            {!operasyonTakipUstPanelAcik && (
              <div className="operasyonTakipUstGosterHucre">
                <button
                  type="button"
                  className="operasyonTakipDetayAcilBtn"
                  onClick={() => setOperasyonTakipUstPanelAcik(true)}
                >
                  ▼ FORM VE DETAYLARI GÖSTER
                </button>
              </div>
            )}
            <div className="opIstatistikBloklar">
              <div className="opIstatistikBlok">
                <h4>
                  {mahkemeDurumuSayfasi ? "MAHKEME DURUMU İSTATİSTİĞİ" : "YAKALANMA DURUMU İSTATİSTİĞİ"}
                  {takipCokluTumuGorunumu ? (
                    <span className="opIstatistikBaslikEk"> (tüm dosyalar)</span>
                  ) : null}
                </h4>
                <div className="opIstatistikTablo">
                  {mahkemeDurumuSayfasi
                    ? MAHKEME_DURUMU_SIRASI.flatMap((durum) => {
                        if (durum !== "İŞLEM YAPILMADI") {
                          return [
                            <div
                              key={durum}
                              role="button"
                              tabIndex={0}
                              className={istatistikKartSinifi("opIstatistikSatir", "durum", durum)}
                              style={operasyonDurumRenkStili(durum)}
                              onClick={() => istatistikKartTikla("durum", durum)}
                              onKeyDown={(e) => {
                                if (e.key === "Enter" || e.key === " ") {
                                  e.preventDefault();
                                  istatistikKartTikla("durum", durum);
                                }
                              }}
                            >
                              <span>{durum}</span>
                              <strong>{mahkemeDurumuIstatistik.durum[durum] || 0}</strong>
                            </div>
                          ];
                        }
                        const ozelListe = mahkemeDurumuIstatistik.islemYapilmadiOzel || [];
                        if (ozelListe.length === 0) {
                          return [
                            <div
                              key={durum}
                              role="button"
                              tabIndex={0}
                              className={istatistikKartSinifi("opIstatistikSatir", "durum", durum)}
                              style={operasyonDurumRenkStili(durum)}
                              onClick={() => istatistikKartTikla("durum", durum)}
                              onKeyDown={(e) => {
                                if (e.key === "Enter" || e.key === " ") {
                                  e.preventDefault();
                                  istatistikKartTikla("durum", durum);
                                }
                              }}
                            >
                              <span>{durum}</span>
                              <strong>{mahkemeDurumuIstatistik.durum[durum] || 0}</strong>
                            </div>
                          ];
                        }
                        return ozelListe.map((oz) => (
                          <div
                            key={`islem-ozel-${oz.ozelDurum || "bos"}`}
                            role="button"
                            tabIndex={0}
                            className={istatistikKartSinifi(
                              "opIstatistikSatir is-islem-ozel",
                              "durum",
                              `islem-ozel:${(oz.ozelDurum || "").toLocaleUpperCase("tr-TR").trim()}`
                            )}
                            style={{
                              ...operasyonDurumRenkStili("İŞLEM YAPILMADI"),
                              ...operasyonDurumRenkStili(oz.ozelDurum || oz.etiket)
                            }}
                            onClick={() =>
                              istatistikKartTikla(
                                "durum",
                                `islem-ozel:${(oz.ozelDurum || "").toLocaleUpperCase("tr-TR").trim()}`
                              )
                            }
                            onKeyDown={(e) => {
                              if (e.key === "Enter" || e.key === " ") {
                                e.preventDefault();
                                istatistikKartTikla(
                                  "durum",
                                  `islem-ozel:${(oz.ozelDurum || "").toLocaleUpperCase("tr-TR").trim()}`
                                );
                              }
                            }}
                          >
                            <span className="opIstatistikIslemOzel">
                              <span className="opIstatistikIslemOzelUst">İŞLEM YAPILMADI</span>
                              <span className="opIstatistikIslemOzelAlt">{oz.etiket}</span>
                            </span>
                            <strong>{oz.sayi}</strong>
                          </div>
                        ));
                      })
                    : operasyonIstatistik.durum.sahisElde > 0 && (
                    <div
                      className={istatistikKartSinifi("opIstatistikSatir is-sahis-elde", "durum", "sahisElde")}
                      onClick={() => istatistikKartTikla("durum", "sahisElde")}
                    >
                      <span>ŞAHIS ELDE</span>
                      <strong>{operasyonIstatistik.durum.sahisElde}</strong>
                    </div>
                  )}
                  {!mahkemeDurumuSayfasi && operasyonIstatistik.durum.firar > 0 && (
                    <div
                      className={istatistikKartSinifi("opIstatistikSatir is-firar", "durum", "firar")}
                      onClick={() => istatistikKartTikla("durum", "firar")}
                    >
                      <span>FİRAR</span>
                      <strong>{operasyonIstatistik.durum.firar}</strong>
                    </div>
                  )}
                  {!mahkemeDurumuSayfasi && operasyonIstatistik.durum.asker > 0 && (
                    <div
                      className={istatistikKartSinifi("opIstatistikSatir is-asker", "durum", "asker")}
                      onClick={() => istatistikKartTikla("durum", "asker")}
                    >
                      <span>ASKER</span>
                      <strong>{operasyonIstatistik.durum.asker}</strong>
                    </div>
                  )}
                  {!mahkemeDurumuSayfasi && operasyonIstatistik.durum.yurtdisi > 0 && (
                    <div
                      className={istatistikKartSinifi("opIstatistikSatir is-yurtdisi", "durum", "yurtdisi")}
                      onClick={() => istatistikKartTikla("durum", "yurtdisi")}
                    >
                      <span>YURTDIŞI</span>
                      <strong>{operasyonIstatistik.durum.yurtdisi}</strong>
                    </div>
                  )}
                  {!mahkemeDurumuSayfasi && operasyonIstatistik.durum.cezaevinde > 0 && (
                    <div
                      className={istatistikKartSinifi("opIstatistikSatir is-cezaevi", "durum", "cezaevinde")}
                      onClick={() => istatistikKartTikla("durum", "cezaevinde")}
                    >
                      <span>CEZAEVİNDE</span>
                      <strong>{operasyonIstatistik.durum.cezaevinde}</strong>
                    </div>
                  )}
                  <div
                    className={istatistikKartSinifi("opIstatistikSatir is-toplam", "durum", "toplam")}
                    onClick={() => istatistikKartTikla("durum", "toplam")}
                  >
                    <span className="opIstatistikToplamEtiket">TOPLAM ŞAHIS</span>
                    <div className="opIstatistikToplamDeger">
                      <strong>
                        {mahkemeDurumuSayfasi
                          ? mahkemeDurumuIstatistik.toplam
                          : operasyonIstatistik.toplam}
                      </strong>
                      {takipCokluTumuGorunumu && takipOrtakSupheli.ortakTekrarSayisi > 0 ? (
                        <span className="opIstatistikOrtakEk">
                          (+ {takipOrtakSupheli.ortakTekrarSayisi} ortak şüpheli)
                        </span>
                      ) : null}
                    </div>
                  </div>
                </div>
              </div>
              {!mahkemeDurumuSayfasi && (
                <div className="opIstatistikBlok">
                  <h4>
                    MATERYAL DURUMU İSTATİSTİĞİ
                    {takipCokluTumuGorunumu ? (
                      <span className="opIstatistikBaslikEk"> (tüm dosyalar)</span>
                    ) : null}
                  </h4>
                  <div className="opIstatistikTablo">
                    {operasyonIstatistik.materyal.telefon > 0 && (
                      <div
                        className={istatistikKartSinifi("opIstatistikSatir is-materyal", "materyal", "telefon")}
                        onClick={() => istatistikKartTikla("materyal", "telefon")}
                      >
                        <span>TELEFON ADEDİ</span>
                        <strong>{operasyonIstatistik.materyal.telefon}</strong>
                      </div>
                    )}
                    {operasyonIstatistik.materyal.simKart > 0 && (
                      <div
                        className={istatistikKartSinifi("opIstatistikSatir is-materyal", "materyal", "simKart")}
                        onClick={() => istatistikKartTikla("materyal", "simKart")}
                      >
                        <span>SİM KART ADEDİ</span>
                        <strong>{operasyonIstatistik.materyal.simKart}</strong>
                      </div>
                    )}
                    {operasyonIstatistik.materyal.laptop > 0 && (
                      <div
                        className={istatistikKartSinifi("opIstatistikSatir is-materyal", "materyal", "laptop")}
                        onClick={() => istatistikKartTikla("materyal", "laptop")}
                      >
                        <span>PC/LAPTOP ADEDİ</span>
                        <strong>{operasyonIstatistik.materyal.laptop}</strong>
                      </div>
                    )}
                    {operasyonIstatistik.materyal.tablet > 0 && (
                      <div
                        className={istatistikKartSinifi("opIstatistikSatir is-materyal", "materyal", "tablet")}
                        onClick={() => istatistikKartTikla("materyal", "tablet")}
                      >
                        <span>TABLET ADEDİ</span>
                        <strong>{operasyonIstatistik.materyal.tablet}</strong>
                      </div>
                    )}
                    {operasyonIstatistik.materyal.hardDisk > 0 && (
                      <div
                        className={istatistikKartSinifi("opIstatistikSatir is-materyal", "materyal", "hardDisk")}
                        onClick={() => istatistikKartTikla("materyal", "hardDisk")}
                      >
                        <span>HARD DİSK ADEDİ</span>
                        <strong>{operasyonIstatistik.materyal.hardDisk}</strong>
                      </div>
                    )}
                    {operasyonIstatistik.materyal.flashBellek > 0 && (
                      <div
                        className={istatistikKartSinifi("opIstatistikSatir is-materyal", "materyal", "flashBellek")}
                        onClick={() => istatistikKartTikla("materyal", "flashBellek")}
                      >
                        <span>FLASH BELLEK ADEDİ</span>
                        <strong>{operasyonIstatistik.materyal.flashBellek}</strong>
                      </div>
                    )}
                    {operasyonIstatistik.materyal.hafizaKarti > 0 && (
                      <div
                        className={istatistikKartSinifi("opIstatistikSatir is-materyal", "materyal", "hafizaKarti")}
                        onClick={() => istatistikKartTikla("materyal", "hafizaKarti")}
                      >
                        <span>HAFIZA KARTI ADEDİ</span>
                        <strong>{operasyonIstatistik.materyal.hafizaKarti}</strong>
                      </div>
                    )}
                    {operasyonIstatistik.materyal.tufek > 0 && (
                      <div
                        className={istatistikKartSinifi("opIstatistikSatir is-materyal", "materyal", "tufek")}
                        onClick={() => istatistikKartTikla("materyal", "tufek")}
                      >
                        <span>TÜFEK</span>
                        <strong>{operasyonIstatistik.materyal.tufek}</strong>
                      </div>
                    )}
                    {operasyonIstatistik.materyal.tabanca > 0 && (
                      <div
                        className={istatistikKartSinifi("opIstatistikSatir is-materyal", "materyal", "tabanca")}
                        onClick={() => istatistikKartTikla("materyal", "tabanca")}
                      >
                        <span>TABANCA</span>
                        <strong>{operasyonIstatistik.materyal.tabanca}</strong>
                      </div>
                    )}
                    {operasyonIstatistik.materyal.fisek > 0 && (
                      <div
                        className={istatistikKartSinifi("opIstatistikSatir is-materyal", "materyal", "fisek")}
                        onClick={() => istatistikKartTikla("materyal", "fisek")}
                      >
                        <span>FİŞEK</span>
                        <strong>{operasyonIstatistik.materyal.fisek}</strong>
                      </div>
                    )}
                    {operasyonIstatistik.materyal.paraMiktariTl > 0 && (
                      <div
                        className={istatistikKartSinifi("opIstatistikSatir is-materyal", "materyal", "paraTl")}
                        onClick={() => istatistikKartTikla("materyal", "paraTl")}
                      >
                        <span>PARA TL</span>
                        <strong>{paraTrGoster(operasyonIstatistik.materyal.paraMiktariTl)}</strong>
                      </div>
                    )}
                    {operasyonMateryalEkKolonlari.map((ekKol) => {
                      const miktar = operasyonIstatistik.materyalEk[ekKol.id] ?? 0;
                      if (miktar <= 0) return null;
                      const kod = `ek:${ekKol.id}`;
                      return (
                        <div
                          key={ekKol.id}
                          className={istatistikKartSinifi("opIstatistikSatir is-materyal", "materyal", kod)}
                          onClick={() => istatistikKartTikla("materyal", kod)}
                        >
                          <span>{String(ekKol.etiket || "").toLocaleUpperCase("tr-TR")}</span>
                          <strong>{miktar.toLocaleString("tr-TR")}</strong>
                        </div>
                      );
                    })}
                    {operasyonDigerOzetBloklari.length > 0 && (
                      <div
                        className={istatistikKartSinifi(
                          "opIstatistikSatir is-materyal opIstatistikDigerTek",
                          "materyal",
                          "diger"
                        )}
                        onClick={() => istatistikKartTikla("materyal", "diger")}
                        title={operasyonDigerOzetMetni}
                      >
                        <span className="opIstatistikDigerTekBaslik">DİĞER</span>
                        <p className="opIstatistikDigerTekMetin">{operasyonDigerOzetMetni}</p>
                      </div>
                    )}
                  </div>
                </div>
              )}
            </div>
            {operasyonTakipUstPanelAcik && (
            <div className="operasyonTakipFormWrap">
              {mahkemeDurumuSayfasi && (
                <div
                  style={{
                    background: "linear-gradient(135deg, #eef2ff 0%, #dbeafe 50%, #e0f2fe 100%)",
                    border: "2px solid #60a5fa",
                    borderRadius: 14,
                    padding: "16px 20px",
                    marginBottom: 12,
                    display: "flex",
                    flexDirection: "column",
                    gap: 14,
                    boxShadow: "0 4px 16px rgba(59, 130, 246, 0.12)"
                  }}
                >
                  <div style={{ display: "flex", alignItems: "center", gap: 12, flexWrap: "wrap" }}>
                    <span style={{
                      fontWeight: 800,
                      color: "#1e40af",
                      whiteSpace: "nowrap",
                      fontSize: 15,
                      letterSpacing: "0.02em"
                    }}>
                      📂 Operasyon Dosyasından Doldur:
                    </span>
                    <button
                      type="button"
                      className="esZamanliAcBtn"
                      disabled={mahkemeOperasyonKutuphaneKayitlari.length === 0}
                      onClick={() => cokluDosyaDialogAc("operasyon")}
                    >
                      🔀 Çoklu Dosya (Operasyon)
                    </button>
                  </div>
                  <p style={{ margin: 0, fontSize: 13, color: "#475569", lineHeight: 1.45 }}>
                    Birden fazla dosya için <strong>Çoklu Dosya (Operasyon)</strong> düğmesine tıklayın;
                    seçim penceresinde dosyalar farklı renklerle listelenir. Tek dosya için Dosya No +
                    «Verileri yükle» yeterlidir.
                  </p>
                  <div
                    style={{
                      display: "grid",
                      gridTemplateColumns: "90px 1fr 80px 1fr",
                      gap: "8px 14px",
                      alignItems: "center"
                    }}
                  >
                    <label style={{ fontWeight: 700, fontSize: 14, color: "#1e293b" }}>Dosya No</label>
                    <input
                      type="text"
                      value={mahkemeDosyaNo}
                      onChange={(e) => {
                        const yeniDeger = e.target.value;
                        setMahkemeDosyaNo(yeniDeger);
                        if (yeniDeger.trim().length >= 4) {
                          const eslesen = operasyonKutuphane.find(
                            (k) => (k.kayitEtiketi === "OPERASYON" || !k.kayitEtiketi) &&
                              String(k.dosyaNo || "").trim().toLocaleLowerCase("tr-TR") ===
                              yeniDeger.trim().toLocaleLowerCase("tr-TR")
                          );
                          if (eslesen) {
                            setMahkemeSucNo(eslesen.sucNo || "");
                            setMahkemeOperasyonTarihi(eslesen.operasyonTarihi || "");
                            setMahkemeOperasyonSsmNo(eslesen.ssmOperasyonNo || "");
                            setMahkemeOperasyonSekli(eslesen.operasyonSekli || "");
                            setMahkemeSucMaddesi(cokluSecimDegeriniDiziyeCevir(eslesen.sucMaddesi));
                            setMahkemeSucSubeBurosu(cokluSecimDegeriniDiziyeCevir(eslesen.sucSubeBurosu));
                            setMahkemeIstatistigeDahilEdilenBurosu(cokluSecimDegeriniDiziyeCevir(eslesen.istatistigeDahilEdilenBurosu));
                            setMahkemeGenelIstatistikteDahil(!!eslesen.genelIstatistikteDahil);
                          }
                        }
                      }}
                      placeholder="Dosya numarası"
                      style={{
                        borderRadius: 8,
                        border: "1.5px solid #94a3b8",
                        padding: "7px 10px",
                        fontSize: 14,
                        fontWeight: 500,
                        background: "#fff"
                      }}
                    />
                    <label style={{ fontWeight: 700, fontSize: 14, color: "#1e293b" }}>Suç No</label>
                    <input
                      type="text"
                      value={mahkemeSucNo}
                      onChange={(e) => setMahkemeSucNo(e.target.value)}
                      placeholder="Suç numarası"
                      style={{
                        borderRadius: 8,
                        border: "1.5px solid #94a3b8",
                        padding: "7px 10px",
                        fontSize: 14,
                        fontWeight: 500,
                        background: "#fff"
                      }}
                    />
                  </div>
                  <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", flexWrap: "wrap", gap: 10 }}>
                    <div style={{ display: "flex", gap: 8, flexWrap: "wrap" }}>
                      <button
                        type="button"
                        onClick={() => {
                          const dosyaNo = metin(mahkemeDosyaNo);
                          if (!dosyaNo) {
                            alert(
                              "Dosya No girin veya «Çoklu Dosya (Operasyon)» ile seçim penceresinden dosya seçin."
                            );
                            return;
                          }
                          const eslesen = operasyonKutuphane.find(
                            (k) => (k.kayitEtiketi === "OPERASYON" || !k.kayitEtiketi) &&
                              String(k.dosyaNo || "").trim().toLocaleLowerCase("tr-TR") ===
                              dosyaNo.trim().toLocaleLowerCase("tr-TR")
                          );
                          if (!eslesen) {
                            alert("Eşleşen operasyon bulunamadı.");
                            return;
                          }
                          mahkemeOperasyonlariYukle([eslesen]);
                        }}
                        style={{
                          background: "linear-gradient(135deg, #2563eb 0%, #1d4ed8 100%)",
                          color: "#fff",
                          border: "none",
                          borderRadius: 8,
                          padding: "8px 18px",
                          fontSize: 13,
                          fontWeight: 700,
                          cursor: "pointer",
                          boxShadow: "0 2px 8px rgba(37, 99, 235, 0.25)",
                          letterSpacing: "0.03em"
                        }}
                      >
                        📥 VERİLERİ YÜKLE
                      </button>
                      <button
                        type="button"
                        onClick={operasyonKutuphaneKaydet}
                        disabled={!seciliKutuphaneId || !yetkiVarMi("kutuphaneKaydet")}
                        className={!yetkiVarMi("kutuphaneKaydet") ? "adminGereklidir" : undefined}
                        title={
                          !yetkiVarMi("kutuphaneKaydet")
                            ? "Bu işlem için yetki gereklidir"
                            : seciliKutuphaneId
                            ? "Seçili kütüphane kaydının üzerine kaydet (Word/Excel Kaydet)"
                            : "Kaydetmek için kütüphaneden kayıt seçin"
                        }
                        style={{
                          background: (seciliKutuphaneId && yetkiVarMi("kutuphaneKaydet"))
                            ? "linear-gradient(135deg, #059669 0%, #047857 100%)"
                            : "linear-gradient(135deg, #94a3b8 0%, #64748b 100%)",
                          color: "#fff",
                          border: "none",
                          borderRadius: 8,
                          padding: "8px 18px",
                          fontSize: 13,
                          fontWeight: 700,
                          cursor: (seciliKutuphaneId && yetkiVarMi("kutuphaneKaydet")) ? "pointer" : "not-allowed",
                          boxShadow: "0 2px 8px rgba(5, 150, 105, 0.25)",
                          letterSpacing: "0.03em"
                        }}
                      >
                        💾 KAYDET
                      </button>
                      <button
                        type="button"
                        onClick={operasyonKutuphaneFarkliKaydet}
                        disabled={!yetkiVarMi("kutuphaneKaydet")}
                        className={!yetkiVarMi("kutuphaneKaydet") ? "adminGereklidir" : undefined}
                        title={!yetkiVarMi("kutuphaneKaydet") ? "Bu işlem için yetki gereklidir" : "Yeni kütüphane kaydı oluştur (Word/Excel Farklı Kaydet)"}
                        style={{
                          background: yetkiVarMi("kutuphaneKaydet")
                            ? "linear-gradient(135deg, #2563eb 0%, #1d4ed8 100%)"
                            : "linear-gradient(135deg, #94a3b8 0%, #64748b 100%)",
                          color: "#fff",
                          border: "none",
                          borderRadius: 8,
                          padding: "8px 18px",
                          fontSize: 13,
                          fontWeight: 700,
                          cursor: yetkiVarMi("kutuphaneKaydet") ? "pointer" : "not-allowed",
                          boxShadow: "0 2px 8px rgba(37, 99, 235, 0.25)",
                          letterSpacing: "0.03em"
                        }}
                      >
                        📄 FARKLI KAYDET
                      </button>
                    </div>
                  </div>
                </div>
              )}
              {!mahkemeDurumuSayfasi && (<>
              <div className="opFormSatir">
                <label className="opFormEtiket" style={{ fontWeight: 700 }}>Dosya No</label>
                <input
                  type="text"
                  value={aktifDosyaNo}
                  onChange={(e) => setAktifDosyaNo(e.target.value)}
                  placeholder="Excelden otomatik gelir"
                />
                <label className="opFormEtiket" style={{ fontWeight: 700 }}>Operasyon Tarihi</label>
                <input
                  type="text"
                  value={aktifOperasyonTarihi}
                  onChange={(e) => setAktifOperasyonTarihi(e.target.value)}
                  placeholder="GG.AA.YYYY veya GG.AA.YYYY SS:DD:SS"
                />
              </div>
              <div className="opFormSatir">
                <label className="opFormEtiket" style={{ fontWeight: 700 }}>Suç No</label>
                <input
                  type="text"
                  value={aktifSucNo}
                  onChange={(e) => setAktifSucNo(e.target.value)}
                  placeholder="Excelden otomatik gelir"
                />
                <label className="opFormEtiket" style={{ fontWeight: 700 }}>Operasyon Adı-Kodu</label>
                <div className="operasyonAdiKoduGiris" style={{ display: "inline-flex", alignItems: "center", width: "100%" }}>
                  <span className="operasyonAdiKoduOnEk">SİBER-{OPERASYON_ADI_KODU_SABIT_PARCALARI.join("-")}-</span>
                  <input
                    type="text"
                    inputMode="numeric"
                    value={operasyonAdiKoduSonParca(aktifSsmNo)}
                    onChange={(e) => setAktifSsmNo(operasyonAdiKoduSonParcaGirildi(e.target.value))}
                    placeholder="03"
                    style={{ width: "100%", borderRadius: "0 8px 8px 0" }}
                  />
                </div>
              </div>
              <div className="opFormSatir opFormSatir--start">
                <label className="opFormEtiket" style={{ fontWeight: 700, paddingTop: 3 }}>Suç Maddesi</label>
                <div>
                  <div
                    style={{
                      border: "1px solid #cbd5e1",
                      borderRadius: 8,
                      background: "#fff",
                      padding: "6px 8px",
                      display: "flex",
                      flexWrap: "wrap",
                      gap: 20,
                      alignItems: "center",
                      minHeight: 44
                    }}
                  >
                    {TUM_SUC_MADDELERI.map((madde) => (
                      <label
                        key={`suc-maddesi-${madde.id}`}
                        style={{
                          display: "flex",
                          alignItems: "center",
                          justifyContent: "flex-start",
                          gap: 6,
                          cursor: "pointer",
                          minWidth: "fit-content",
                          textAlign: "left"
                        }}
                      >
                        <input
                          type="checkbox"
                          checked={(Array.isArray(aktifSucMaddesi) ? aktifSucMaddesi : []).includes(madde.etiket)}
                          onChange={() => sucMaddesiSeceneginiDegistir(madde.etiket)}
                          style={{ width: "auto", padding: 0, margin: 0 }}
                        />
                        <span style={{ whiteSpace: "nowrap", lineHeight: 1.2, textAlign: "left" }} title={madde.metin}>{madde.etiket}</span>
                      </label>
                    ))}
                  </div>
                  <span style={{ fontSize: 12, color: "#475569" }}>İlk seçilen madde öncül suçtur.</span>
                </div>
                <label className="opFormEtiket" style={{ fontWeight: 700, paddingTop: 3 }}>Operasyon Şekli</label>
                <div className="operasyonSekliGrup">
                  <label>
                    <input
                      type="radio"
                      name={mahkemeDurumuSayfasi ? "op-sekli-mahkeme" : "op-sekli-operasyon"}
                      value="Planlı"
                      checked={aktifOperasyonSekli === "Planlı"}
                      onChange={(e) => setAktifOperasyonSekli(e.target.value)}
                      style={{ width: "auto", padding: 0, margin: 0 }}
                    />
                    <span>Planlı</span>
                  </label>
                  <label>
                    <input
                      type="radio"
                      name={mahkemeDurumuSayfasi ? "op-sekli-mahkeme" : "op-sekli-operasyon"}
                      value="Ani Gelişen"
                      checked={aktifOperasyonSekli === "Ani Gelişen"}
                      onChange={(e) => setAktifOperasyonSekli(e.target.value)}
                      style={{ width: "auto", padding: 0, margin: 0 }}
                    />
                    <span>Ani Gelişen</span>
                  </label>
                </div>
              </div>
              <div className="opFormSatir">
                <label className="opFormEtiket" style={{ fontWeight: 700 }}>Suç Şube Bürosu</label>
                <div style={{ position: "relative" }}>
                  <button
                    type="button"
                    onClick={() => setSucSubeSecimAcik((v) => !v)}
                    style={{
                      width: "100%",
                      textAlign: "left",
                      border: "1px solid #cbd5e1",
                      borderRadius: 8,
                      background: "#fff",
                      padding: "6px 10px",
                      minHeight: 34
                    }}
                    title={aktifSucSubeBurosuOzeti}
                  >
                    {aktifSucSubeBurosuOzeti}
                  </button>
                  {sucSubeSecimAcik && (
                    <div
                      style={{
                        position: "absolute",
                        zIndex: 40,
                        left: 0,
                        right: 0,
                        top: "calc(100% + 4px)",
                        border: "1px solid #cbd5e1",
                        borderRadius: 8,
                        background: "#fff",
                        padding: "8px",
                        maxHeight: 220,
                        overflowY: "auto",
                        overflowX: "hidden",
                        boxShadow: "0 10px 24px rgba(15, 23, 42, 0.16)",
                        display: "grid",
                        gap: 6
                      }}
                    >
                      {SUC_SUBE_BUROSU_SECENEKLERI.map((secenek) => (
                        <label
                          key={`suc-sube-${secenek}`}
                          style={{
                            display: "flex",
                            alignItems: "flex-start",
                            justifyContent: "flex-start",
                            gap: 6,
                            cursor: "pointer",
                            textAlign: "left"
                          }}
                        >
                          <input
                            type="checkbox"
                            checked={(Array.isArray(aktifSucSubeBurosu) ? aktifSucSubeBurosu : []).includes(secenek)}
                            onChange={() => sucSubeBurosuSeceneginiDegistir(secenek)}
                            style={{ width: "auto", padding: 0, margin: "2px 0 0", flexShrink: 0 }}
                          />
                          <span
                            style={{
                              lineHeight: 1.3,
                              whiteSpace: "normal",
                              wordBreak: "break-word"
                            }}
                            title={secenek}
                          >
                            {secenek}
                          </span>
                        </label>
                      ))}
                      <div style={{ display: "flex", justifyContent: "flex-end", marginTop: 4 }}>
                        <button type="button" onClick={() => setSucSubeSecimAcik(false)}>
                          Tamam
                        </button>
                      </div>
                    </div>
                  )}
                </div>
                <label className="opFormEtiket" style={{ fontWeight: 700 }}>İstatistiğe Dahil Edilen Bürosu</label>
                <div style={{ position: "relative" }}>
                  <button
                    type="button"
                    onClick={() => setIstatistikBurosuSecimAcik((v) => !v)}
                    style={{
                      width: "100%",
                      textAlign: "left",
                      border: "1px solid #cbd5e1",
                      borderRadius: 8,
                      background: "#fff",
                      padding: "6px 10px",
                      minHeight: 34
                    }}
                    title={aktifIstatistikBurosuOzeti}
                  >
                    {aktifIstatistikBurosuOzeti}
                  </button>
                  {istatistikBurosuSecimAcik && (
                    <div
                      style={{
                        position: "absolute",
                        zIndex: 40,
                        left: 0,
                        right: 0,
                        top: "calc(100% + 4px)",
                        border: "1px solid #cbd5e1",
                        borderRadius: 8,
                        background: "#fff",
                        padding: "8px",
                        maxHeight: 220,
                        overflowY: "auto",
                        overflowX: "hidden",
                        boxShadow: "0 10px 24px rgba(15, 23, 42, 0.16)",
                        display: "grid",
                        gap: 6
                      }}
                    >
                      {SUC_SUBE_BUROSU_SECENEKLERI.map((secenek) => (
                        <label
                          key={`istatistik-buro-${secenek}`}
                          style={{
                            display: "flex",
                            alignItems: "flex-start",
                            justifyContent: "flex-start",
                            gap: 6,
                            cursor: "pointer",
                            textAlign: "left"
                          }}
                        >
                          <input
                            type="checkbox"
                            checked={(Array.isArray(aktifIstatistigeDahilEdilenBurosu) ? aktifIstatistigeDahilEdilenBurosu : []).includes(secenek)}
                            onChange={() => istatistikBurosuSeceneginiDegistir(secenek)}
                            style={{ width: "auto", padding: 0, margin: "2px 0 0", flexShrink: 0 }}
                          />
                          <span
                            style={{
                              lineHeight: 1.3,
                              whiteSpace: "normal",
                              wordBreak: "break-word"
                            }}
                            title={secenek}
                          >
                            {secenek}
                          </span>
                        </label>
                      ))}
                      <div style={{ display: "flex", justifyContent: "flex-end", marginTop: 4 }}>
                        <button type="button" onClick={() => setIstatistikBurosuSecimAcik(false)}>
                          Tamam
                        </button>
                      </div>
                    </div>
                  )}
                </div>
              </div>
              <div className="opFormSatir">
                <span />
                <span />
                <span />
                <label style={{ display: "flex", alignItems: "center", gap: 6, cursor: "pointer", fontWeight: 600 }}>
                  <input
                    type="checkbox"
                    checked={!!aktifGenelIstatistikteDahil}
                    onChange={(e) => setAktifGenelIstatistikteDahil(e.target.checked)}
                    style={{ width: "auto", padding: 0, margin: 0 }}
                  />
                  İstatistiğe dahil edilsin mi?
                </label>
              </div>
              <div style={{ display: "flex", gap: 8, justifyContent: "flex-end" }}>
                <button
                  type="button"
                  onClick={operasyonKutuphaneKaydet}
                  disabled={!seciliKutuphaneId}
                  title="Seçili kütüphane kaydının üzerine kaydet"
                >
                  KAYDET
                </button>
                <button
                  type="button"
                  onClick={operasyonKutuphaneFarkliKaydet}
                  title="Yeni kütüphane kaydı oluştur"
                >
                  FARKLI KAYDET
                </button>
              </div>
              </>)}
            </div>
            )}
            </div>
            </div>
            {operasyonTakipUstPanelAcik && (
            <div className="operasyonTakipUstSolYarim">
            <div className="operasyonTakipOnemBandi">
              <span className="operasyonTakipOnemEtiket">OPERASYON TARİHİ:</span>
              <span className="operasyonTakipOnemDeger">
                {formatTarihVeSaat(aktifOperasyonTarihi) || metin(aktifOperasyonTarihi) || "TARİH GİRİLMEDİ"}
              </span>
              <span className="operasyonTakipOnemAyraç">|</span>
              <span className="operasyonTakipOnemEtiket">OPERASYON ADI-KODU:</span>
              <span className="operasyonTakipOnemDeger">{ssmNoFormatla(aktifSsmNo) || "GİRİLMEDİ"}</span>
              <button
                type="button"
                className="operasyonTakipGizleAnaBtn"
                onClick={() => setOperasyonTakipUstPanelAcik(false)}
                title="Form ve detayları gizle (istatistikler kalır)"
              >
                ▲ Gizle
              </button>
            </div>
            <div className="operasyonTakipSolMeta">
            <div className="operasyonTakipAracCubugu">
              <input
                ref={kutuphaneIceAktarInputRef}
                type="file"
                accept=".json,application/json"
                style={{ display: "none" }}
                aria-hidden
                onChange={(e) => {
                  const dosya = e.target.files?.[0];
                  e.target.value = "";
                  if (dosya) operasyonKutuphaneIceAktar(dosya);
                }}
              />
              <label style={{ fontWeight: 700, minWidth: 88 }}>Kütüphane</label>
              <KutuphaneSavcilikSelect
                kayitlar={aktifKutuphane}
                value={seciliKutuphaneId}
                onChange={(e) => setSeciliKutuphaneId(e.target.value)}
                secenekMetni={(k) =>
                  `[${k.kayitEtiketi || (mahkemeDurumuSayfasi ? "MAHKEME" : "OPERASYON")}] ${k.dosyaNo}${k.kaydeden ? ` (${k.kaydeden})` : ""} - ${tarihSaatSaniyeGoster(k.kayitTarihi)}`
                }
              />
              <button type="button" onClick={operasyonKutuphaneYukle}>
                Seçileni Yükle
              </button>
              <button
                type="button"
                onClick={operasyonKutuphaneKayitSil}
                disabled={!yetkiVarMi("kutuphaneSil")}
                className={!yetkiVarMi("kutuphaneSil") ? "adminGereklidir" : undefined}
                title={!yetkiVarMi("kutuphaneSil") ? "Bu işlem için yetki gereklidir" : undefined}
              >
                Seçileni Sil
              </button>
              <button
                type="button"
                title="Kütüphaneyi JSON dosyası olarak indir (USB, e-posta veya ağ klasörü ile başka bilgisayara taşıyın)"
                onClick={operasyonKutuphaneDisaAktar}
              >
                Dışa Aktar
              </button>
              <button
                type="button"
                disabled={!yetkiVarMi("kutuphaneIceAktar")}
                className={!yetkiVarMi("kutuphaneIceAktar") ? "adminGereklidir" : undefined}
                title={!yetkiVarMi("kutuphaneIceAktar") ? "Bu işlem için yetki gereklidir" : "Başka bilgisayardan veya yedekten JSON kütüphane dosyası yükle"}
                onClick={() => kutuphaneIceAktarInputRef.current?.click()}
              >
                İçe Aktar
              </button>
              <button
                type="button"
                className="esZamanliAcBtn"
                title="Kütüphaneden birden fazla dosyayı aynı sayfada veya ayrı pencerede aç"
                onClick={() => cokluDosyaDialogAc("kutuphane")}
              >
                🔀 Çoklu Dosya
              </button>
            </div>
            {!syncBagliDurum && (
              <p className="operasyonTakipKutuphaneYardim">
                Kütüphane varsayılan olarak yalnızca bu tarayıcıda saklanır. Başka bilgisayarda:{" "}
                <strong>Dışa Aktar</strong> → dosyayı taşıyın → <strong>İçe Aktar</strong>. Aynı ağda otomatik paylaşım
                için ana bilgisayarda <strong>Programi-Baslat.bat</strong> çalışsın; diğer PC’de adres çubuğunda{" "}
                <strong>http://{typeof window !== "undefined" ? window.location.hostname : "…"}:5181</strong> kullanın
                (localhost değil) ve sağ alttan senkron bağlantısını doğrulayın.
              </p>
            )}
            <div className="operasyonTakipOzetGrid">
              <div>
                <strong>Kaynak:</strong> {aktifCalismaOzeti.kaynak}
              </div>
              <div>
                <strong>Dosya No:</strong> {aktifCalismaOzeti.dosyaNo}
              </div>
              <div>
                <strong>Kayıt ID:</strong> {aktifCalismaOzeti.kayitId}
              </div>
              <div>
                <strong>Son Güncelleme:</strong> {aktifCalismaOzeti.sonGuncelleme}
              </div>
            </div>
            <div style={{ display: "flex", gap: 8, alignItems: "center", marginBottom: 10, flexWrap: "wrap" }}>
              <label style={{ fontWeight: 700, minWidth: 88 }}>Evrak Kayıt</label>
              <KutuphaneSavcilikSelect
                className="operasyonTakipEvrakSec"
                kayitlar={sayfaEvrakKayitlari}
                value={seciliEvrakKaydi}
                onChange={(e) => setSeciliEvrakKaydi(e.target.value)}
                bosSecenek="Evrak seçin"
                valueAl={(k) => `${k.kaynak}::${k.id}`}
                anahtarAl={(k) => `${k.kaynak}-${k.id}`}
                secenekMetni={(k) =>
                  `[${k.kaynak}] ${k.dosyaNo}${k.kaydeden ? ` (${k.kaydeden})` : ""} - ${tarihSaatSaniyeGoster(k.kayitTarihi)}`
                }
              />
              <button type="button" onClick={evrakKaydiAc}>
                Evrakı Aç
              </button>
            </div>
            </div>
            </div>
            )}
            <div className="operasyonTakipAltBolge">
            <div style={{ display: "flex", gap: 8, alignItems: "center", marginBottom: 10 }}>
              <input
                type="text"
                placeholder={mahkemeDurumuSayfasi ? "Yeni mahkeme durumu ekle" : "Yeni yakalama durumu ekle"}
                value={yeniDurumMetni}
                onChange={(e) => setYeniDurumMetni(e.target.value)}
                style={{ maxWidth: 300 }}
                disabled={!yetkiVarMi("kutuphaneKaydet")}
                className={!yetkiVarMi("kutuphaneKaydet") ? "adminGereklidir" : undefined}
                title={!yetkiVarMi("kutuphaneKaydet") ? "Bu işlem için yetki gereklidir" : undefined}
              />
              <button
                type="button"
                onClick={yakalamaDurumuEkle}
                disabled={!yetkiVarMi("kutuphaneKaydet")}
                className={!yetkiVarMi("kutuphaneKaydet") ? "adminGereklidir" : undefined}
                title={!yetkiVarMi("kutuphaneKaydet") ? "Bu işlem için yetki gereklidir" : undefined}
              >
                Durum Ekle
              </button>
              <button
                type="button"
                onClick={operasyonSatiriEkle}
                disabled={!yetkiVarMi("kutuphaneKaydet")}
                className={!yetkiVarMi("kutuphaneKaydet") ? "adminGereklidir" : undefined}
                title={!yetkiVarMi("kutuphaneKaydet") ? "Bu işlem için yetki gereklidir" : undefined}
              >
                Satır Ekle
              </button>
              <button
                type="button"
                onClick={operasyonTabloVerileriniKaydet}
                disabled={!yetkiVarMi("kutuphaneKaydet")}
                className={!yetkiVarMi("kutuphaneKaydet") ? "adminGereklidir" : undefined}
                style={{
                  fontWeight: 700,
                  background: yetkiVarMi("kutuphaneKaydet") ? "#dcfce7" : "#e2e8f0",
                  border: yetkiVarMi("kutuphaneKaydet") ? "1px solid #16a34a" : "1px solid #cbd5e1",
                  color: yetkiVarMi("kutuphaneKaydet") ? "#14532d" : "#64748b"
                }}
                title={
                  !yetkiVarMi("kutuphaneKaydet")
                    ? "Bu işlem için yetki gereklidir"
                    : takipCokluTumuGorunumu
                    ? "Tüm dosyaların tablo verilerini dosya numarasına göre kütüphanede kaydeder/günceller"
                    : "Tablo verilerini dosya numarasına göre kütüphanede kaydeder/günceller"
                }
              >
                {takipCokluTumuGorunumu ? "KAYDET (TÜM DOSYALAR)" : "KAYDET (TABLO)"}
              </button>
              <button type="button" onClick={() => operasyonIstatistikExcelIndir("yakalanma")}>
                {mahkemeDurumuSayfasi ? "MAHKEME DURUMU İNDİR" : "YAKALANMA İNDİR"}
              </button>
              {!mahkemeDurumuSayfasi && (
                <button type="button" onClick={() => operasyonIstatistikExcelIndir("materyal")}>
                  MATERYAL İNDİR
                </button>
              )}
              {!mahkemeDurumuSayfasi && (
                <button
                  type="button"
                  onClick={operasyonMateryalAlanlariniTemizle}
                  style={{ background: "#fee2e2", border: "1px solid #fca5a5", color: "#991b1b" }}
                >
                  MATERYALİ TEMİZLE
                </button>
              )}
              {!mahkemeDurumuSayfasi && (
                <>
                  <button
                    type="button"
                    onClick={() => ekGozaltiUzatmaAc(1)}
                    style={{
                      fontWeight: 700,
                      background: ekGozaltiAcikSira === 1 ? "#ddd6fe" : "#ede9fe",
                      border: "1px solid #8b5cf6",
                      color: "#4c1d95"
                    }}
                    title="Ek gözaltı 1. uzatma işlemleri"
                  >
                    Ek Gözaltı 1. Uzatma
                  </button>
                  <button
                    type="button"
                    onClick={() => ekGozaltiUzatmaAc(2)}
                    style={{
                      fontWeight: 700,
                      background: ekGozaltiAcikSira === 2 ? "#ddd6fe" : "#ede9fe",
                      border: "1px solid #8b5cf6",
                      color: "#4c1d95"
                    }}
                    title="Ek gözaltı 2. uzatma işlemleri"
                  >
                    Ek Gözaltı 2. Uzatma
                  </button>
                  <button
                    type="button"
                    onClick={() => ekGozaltiUzatmaAc(3)}
                    style={{
                      fontWeight: 700,
                      background: ekGozaltiAcikSira === 3 ? "#ddd6fe" : "#ede9fe",
                      border: "1px solid #8b5cf6",
                      color: "#4c1d95"
                    }}
                    title="Ek gözaltı 3. uzatma işlemleri"
                  >
                    Ek Gözaltı 3. Uzatma
                  </button>
                </>
              )}
              <button
                type="button"
                onClick={() => setBilgiNotuAcik((v) => !v)}
                style={{ fontWeight: 700 }}
              >
                BİLGİ NOTU OLUŞTUR
              </button>
            </div>
            {bilgiNotuAcik && (
              <div className="bilgiNotuPanel">
                <p className="bilgi" style={{ margin: "0 0 8px" }}>
                  Metin, tablodaki <strong>ŞAHIS ELDE</strong> satırlarındaki miktarların toplamı ve DİĞER
                  alanlarından üretilir. DİĞER içinde aynı ürün (ör. &quot;60 adet kart&quot; ve &quot;40
                  kart&quot;) tek satırda toplanır; birim yazılmadıysa <strong>adet</strong> eklenir. Panoya
                  kopyalayıp mesaj olarak gönderebilirsiniz.
                </p>
                <textarea
                  ref={bilgiNotuMetinRef}
                  readOnly
                  className="bilgiNotuMetin"
                  value={bilgiNotuMetni}
                  spellCheck={false}
                  rows={20}
                />
                <div style={{ display: "flex", gap: 8, marginTop: 8, flexWrap: "wrap" }}>
                  <button type="button" onClick={bilgiNotuPanoyaKopyala}>
                    Panoya kopyala
                  </button>
                  <button type="button" onClick={() => setBilgiNotuAcik(false)}>
                    Kapat
                  </button>
                </div>
              </div>
            )}
            {ekGozaltiAcikSira && !mahkemeDurumuSayfasi && ekGozaltiVeri && (
              <div className="ekGozaltiPanel">
                <h3 className="ekGozaltiPanelBaslik">{ekGozaltiVeri.uzatmaBaslik}</h3>
                <p className="bilgi" style={{ margin: "0 0 8px" }}>
                  Yalnızca tabloda <strong>ŞAHIS ELDE</strong> olan şahıslar listelenir; işaretledikleriniz belgeye
                  girer (panel açılınca hepsi seçilidir). Dosya no, operasyon tarihi ve imza alanları üst formdan
                  alınır.
                </p>
                <div className="ekGozaltiSahisSecim">
                  <div className="ekGozaltiSahisSecimBaslik">
                    <strong>Belgede yer alacak şahıslar</strong>
                    <span className="ekGozaltiSahisSecimOzet">
                      {ekGozaltiBelgeSatirlari.length} / {operasyonSahisEldeSatirlari.length} seçili
                    </span>
                    <div className="ekGozaltiSahisSecimArac">
                      <button type="button" onClick={ekGozaltiTumSahisEldeSec}>
                        Tümünü seç
                      </button>
                      <button type="button" onClick={ekGozaltiTumSahisSeciminiKaldir}>
                        Seçimi kaldır
                      </button>
                    </div>
                  </div>
                  {operasyonSahisEldeSatirlari.length === 0 ? (
                    <p className="bilgi" style={{ margin: 0 }}>
                      ŞAHIS ELDE durumunda şahıs yok. Operasyon tablosunda yakalama durumunu güncelleyin.
                    </p>
                  ) : (
                    <ul className="ekGozaltiSahisSecimListe">
                      {operasyonSahisEldeSatirlari.map(({ anahtar, satir }) => (
                        <li key={anahtar}>
                          <label className="ekGozaltiSahisSecimSatir">
                            <input
                              type="checkbox"
                              checked={ekGozaltiSeciliSahisSet.has(anahtar)}
                              onChange={(e) => ekGozaltiSahisSecimDegistir(anahtar, e.target.checked)}
                            />
                            <span className="ekGozaltiSahisSecimMetin">
                              {metin(satir.adSoyad) || "—"}
                              {metin(satir.tckn) ? ` · TCKN: ${metin(satir.tckn)}` : ""}
                            </span>
                          </label>
                        </li>
                      ))}
                    </ul>
                  )}
                </div>
                <div className="ekGozaltiImzaGrid">
                  <label>
                    <span>Düzenleyen ad soyad</span>
                    <input
                      type="text"
                      value={ekGozaltiImza.duzenleyenAdSoyad}
                      onChange={(e) =>
                        setEkGozaltiImza((p) => ({ ...p, duzenleyenAdSoyad: e.target.value }))
                      }
                    />
                  </label>
                  <label>
                    <span>Düzenleyen unvan</span>
                    <input
                      type="text"
                      value={ekGozaltiImza.duzenleyenUnvan}
                      onChange={(e) =>
                        setEkGozaltiImza((p) => ({ ...p, duzenleyenUnvan: e.target.value }))
                      }
                    />
                  </label>
                  <label>
                    <span>Rütbe</span>
                    <input
                      type="text"
                      value={ekGozaltiImza.duzenleyenRutbe}
                      onChange={(e) =>
                        setEkGozaltiImza((p) => ({ ...p, duzenleyenRutbe: e.target.value }))
                      }
                    />
                  </label>
                  <label>
                    <span>Savcı satırı</span>
                    <input
                      type="text"
                      value={ekGozaltiImza.savciSatir}
                      onChange={(e) => setEkGozaltiImza((p) => ({ ...p, savciSatir: e.target.value }))}
                    />
                  </label>
                  <label>
                    <span>Savcı unvanı</span>
                    <input
                      type="text"
                      value={ekGozaltiImza.savciUnvan}
                      onChange={(e) => setEkGozaltiImza((p) => ({ ...p, savciUnvan: e.target.value }))}
                    />
                  </label>
                  <label>
                    <span>Büro memuru</span>
                    <input
                      type="text"
                      value={ekGozaltiImza.buroMemuru}
                      onChange={(e) => setEkGozaltiImza((p) => ({ ...p, buroMemuru: e.target.value }))}
                    />
                  </label>
                </div>
                <p className="bilgi" style={{ margin: "0 0 6px", fontSize: 13 }}>
                  Dosya: <strong>{metin(aktifDosyaNo) || "—"}</strong> · Operasyon tarihi:{" "}
                  <strong>{metin(aktifOperasyonTarihi) || "—"}</strong> ·{" "}
                  {ekGozaltiBelgeSatirlari.length} şahıs belgede · {operasyonSahisEldeSatirlari.length}{" "}
                  ŞAHIS ELDE · {ekGozaltiVeri.kezTalep} · Uzatma aralığı:{" "}
                  <strong>{ekGozaltiVeri.uzatmaAralik}</strong>
                </p>
                <div className="ekGozaltiIkiKolon">
                  <div className="ekGozaltiKolon">
                    <h4 className="ekGozaltiKolonBaslik">Uzatma</h4>
                    <iframe
                      title={`${ekGozaltiVeri.uzatmaBaslik} önizleme`}
                      className="ekGozaltiOnizlemeIframe ekGozaltiOnizlemeIframeKolon"
                      srcDoc={ekGozaltiOnizlemeHtmlBelge}
                    />
                    <button type="button" onClick={ekGozaltiWordIndirTikla} style={{ fontWeight: 700, marginTop: 8 }}>
                      Word indir (Uzatma)
                    </button>
                  </div>
                  <div className="ekGozaltiKolon">
                    <h4 className="ekGozaltiKolonBaslik">Uzatma Tebliğ</h4>
                    <iframe
                      title={`${ekGozaltiVeri.uzatmaTebligBaslik} önizleme`}
                      className="ekGozaltiOnizlemeIframe ekGozaltiOnizlemeIframeKolon"
                      srcDoc={ekGozaltiTebligOnizlemeHtmlBelge}
                    />
                    <button type="button" onClick={ekGozaltiTebligWordIndirTikla} style={{ fontWeight: 700, marginTop: 8 }}>
                      Word indir (Tebliğ)
                    </button>
                  </div>
                </div>
                <div style={{ display: "flex", gap: 8, marginTop: 8, flexWrap: "wrap" }}>
                  <button type="button" onClick={() => setEkGozaltiAcikSira(null)}>
                    Kapat
                  </button>
                </div>
              </div>
            )}
            <div style={{ display: "flex", flexWrap: "wrap", gap: 8, alignItems: "center", marginBottom: 8 }}>
              <details className="operasyonKolonDetay">
                <summary>Kolon genişlikleri (px)</summary>
                <div className="operasyonKolonManuelGrid">
                  {operasyonTabloKolonSatiri.map((kol) => {
                    const gKey = operasyonKolonGenislikAnahtari(kol);
                    return (
                      <label key={gKey} className="operasyonKolonManuelSatir">
                        <span>{operasyonThEtiketGoster(kol)}</span>
                        <input
                          type="number"
                          min={36}
                          max={1200}
                          value={operasyonKolonPx[gKey]}
                          onChange={(e) => operasyonKolonGenislikManuel(gKey, e.target.value)}
                        />
                      </label>
                    );
                  })}
                </div>
                {operasyonGizliKolonKayitlari.length > 0 && (
                  <div className="operasyonGizliKolonlar">
                    <span className="bilgi">Gizli sütunlar:</span>
                    {operasyonGizliKolonKayitlari.map((kol) => {
                      const gKey = operasyonKolonGenislikAnahtari(kol);
                      return (
                        <button
                          key={gKey}
                          type="button"
                          onClick={() => operasyonKolonGizlemeyiKaldir(kol)}
                        >
                          {operasyonThEtiketGoster(kol)} — göster
                        </button>
                      );
                    })}
                  </div>
                )}
              </details>
              <button type="button" onClick={operasyonKolonGenislikleriVarsayilanaSifirla}>
                Varsayılan genişlikler
              </button>
              <button type="button" onClick={operasyonTabloKapsayiciGenisligiVarsayilanaSifirla}>
                Tablo tam genişlik
              </button>
              <span className="bilgi" style={{ fontSize: 12 }}>
                Kolonlar ekran genişliğine göre orantılı sığar; başlıktan sürükleyerek göreli ağırlığı
                değiştirebilirsiniz. Tablonun sağ kenarından tutarak tüm tablo genişliğini ayarlayabilirsiniz.
              </span>
            </div>
            <div
              ref={operasyonTabloKapsayiciRef}
              className={`operasyonTabloKapsayici${
                aktifTabloKapsayiciGenisligiPx != null ? " is-ozelGenislik" : ""
              }`}
              style={
                aktifTabloKapsayiciGenisligiPx != null
                  ? { width: `${aktifTabloKapsayiciGenisligiPx}px` }
                  : undefined
              }
            >
            <div className="operasyonTabloSarmal">
              <table
                className="operasyonTablo"
                style={{
                  tableLayout: "fixed",
                  width: "100%"
                }}
              >
                <colgroup>
                  {operasyonTabloKolonGorunur.map((kol) => {
                    const gKey = operasyonKolonGenislikAnahtari(kol);
                    return (
                      <col
                        key={gKey}
                        style={{
                          width:
                            operasyonKolonGenislikYuzde[gKey] != null
                              ? `${operasyonKolonGenislikYuzde[gKey]}%`
                              : undefined
                        }}
                      />
                    );
                  })}
                </colgroup>
                <thead>
                  <tr>
                    {operasyonUstGrupBasliklari.map((gr) => (
                      <th key={gr.anahtar} colSpan={gr.colSpan}>
                        {gr.metin}
                      </th>
                    ))}
                  </tr>
                  <tr>
                    {operasyonTabloKolonGorunur.map((kol) => {
                      const gKey = operasyonKolonGenislikAnahtari(kol);
                      return (
                        <th key={gKey} className="operasyonThBoyutlanabilir">
                          <span className="operasyonThMetin">{operasyonThEtiketGoster(kol)}</span>
                          <span className="operasyonThSurukleKutusu">
                            <span
                              className="operasyonKolonEkleSurukleYan"
                              onMouseEnter={() => setOperasyonKolonEkleHoverAnahtar(gKey)}
                              onMouseLeave={() =>
                                setOperasyonKolonEkleHoverAnahtar((h) => (h === gKey ? null : h))
                              }
                            >
                              {operasyonKolonEkleHoverAnahtar === gKey && (
                                <span
                                  className="operasyonKolonEklePopover"
                                  onMouseDown={(e) => e.preventDefault()}
                                  role="presentation"
                                >
                                  <button
                                    type="button"
                                    className="operasyonKolonEklePopoverBtn"
                                    onClick={() => operasyonKolonSaginaEkle(gKey)}
                                  >
                                    Sağına sütun ekle
                                  </button>
                                  <button
                                    type="button"
                                    className="operasyonKolonEklePopoverBtn is-ekKaldir"
                                    onClick={() => operasyonTabloKolonunuKaldir(kol)}
                                  >
                                    Sütunu kaldır
                                  </button>
                                </span>
                              )}
                            </span>
                            <span
                              className="kolonBoyutSurukleyici"
                              onMouseDown={(e) => operasyonKolonSurukleBaslat(gKey, e)}
                              role="separator"
                              aria-hidden="true"
                            />
                          </span>
                        </th>
                      );
                    })}
                  </tr>
                </thead>
                <tbody>
                  {takipTabloOgeleri.map((oge) => {
                    if (oge.tip === "ayirici") {
                      return (
                        <tr key={oge.anahtar} className="cokluDosyaAyiriciSatiri">
                          <td colSpan={operasyonTabloKolonGorunur.length}>
                            <strong>{oge.dosyaNo}</strong>
                            {oge.ssmNo ? (
                              <span className="cokluDosyaAyiriciMeta"> · {ssmNoFormatla(oge.ssmNo)}</span>
                            ) : null}
                            <span className="cokluDosyaAyiriciMeta"> · {oge.satirSayisi} şahıs</span>
                          </td>
                        </tr>
                      );
                    }
                    const satir = oge.satir;
                    const index = oge.satirIdx;
                    const sonukSatir =
                      !!aktifIstatistikFiltresi && !satirFiltreyeUyuyor(satir, aktifIstatistikFiltresi);
                    const satirDurumSinifi = mahkemeDurumuSayfasi
                      ? mahkemeSatirDurumSinifi(satir)
                      : operasyonDurumSinifi(satir.yakalamaDurumu);
                    return (
                      <tr
                        key={oge.anahtar}
                        className={`${satirDurumSinifi}${sonukSatir ? " op-satir-sonuk" : ""}`}
                      >
                        {operasyonTabloKolonGorunur.map((kol) =>
                          operasyonTabloHucre(kol, satir, index, { oturumId: oge.oturumId })
                        )}
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
            <span
              className={`operasyonTabloKenarSurukleyici${
                operasyonTabloKenarSurukleniyor ? " is-surukleniyor" : ""
              }`}
              onMouseDown={operasyonTabloKapsayiciSurukleBaslat}
              role="separator"
              aria-orientation="vertical"
              aria-label="Tablo genişliğini ayarla"
            />
            </div>
            </div>
          </section>
        )}

        {aktifMenu === "daire_o_ve_s_formlari" && (
          <section className="kart sFormuSayfa">
            <div className="sFormuSayfaUstGovde">
            <div className="sFormuUstBar sFormuSayfaSolUst">
              <h2>Daire O ve S Formları</h2>
              <div className="sFormuUstSecim">
                {sFormuOrnekFormuMu(seciliSFormuId) && (
                  <p className="sFormuOrnekBilgi">
                    <strong>ÖRNEK FORM</strong> görüntüleniyor (referans). Düzenleyip{" "}
                    <strong>FARKLI KAYDET</strong> ile kendi kaydınızı oluşturabilirsiniz; örnek form silinmez.
                  </p>
                )}
                <div className="sFormuKutuphaneSatir">
                  <button type="button" onClick={sFormuYeni}>YENİ FORM</button>
                  <button
                    type="button"
                    className={sFormuOrnekFormuMu(seciliSFormuId) ? "sFormuOrnekButonAktif" : ""}
                    onClick={sFormuOrnegiYukle}
                    title="Kayıtlı örnek formu aç (2026/1779)"
                  >
                    ÖRNEK FORM
                  </button>
                  <button
                    type="button"
                    onClick={sFormuDisVeriSablonExcelIndir}
                    title="Operasyon ve Mahkeme sayfalarından gelmeyen S formu alanları (Manuel + Sabit)"
                  >
                    S FORMU DIŞ VERİ ŞABLONU (EXCEL)
                  </button>
                  <button
                    type="button"
                    onClick={sFormuKaydet}
                    disabled={!seciliSFormuId || sFormuOrnekFormuMu(seciliSFormuId) || !yetkiVarMi("sFormuKaydet")}
                    className={!yetkiVarMi("sFormuKaydet") ? "adminGereklidir" : undefined}
                    title={!yetkiVarMi("sFormuKaydet") ? "Bu işlem için yetki gereklidir" : "Seçili arşiv kaydının üzerine kaydet"}
                  >
                    KAYDET
                  </button>
                  <button
                    type="button"
                    onClick={sFormuFarkliKaydet}
                    disabled={!yetkiVarMi("sFormuKaydet")}
                    className={!yetkiVarMi("sFormuKaydet") ? "adminGereklidir" : undefined}
                    title={!yetkiVarMi("sFormuKaydet") ? "Bu işlem için yetki gereklidir" : "Yeni arşiv kaydı oluştur"}
                  >
                    FARKLI KAYDET
                  </button>
                  <button type="button" onClick={sFormuWordIndir}>WORD İNDİR</button>
                  <button type="button" onClick={sFormuPdfIndir}>PDF İNDİR</button>
                  <button
                    type="button"
                    onClick={sFormuGenelIstatistigeAktar}
                    disabled={!yetkiVarMi("sFormuKaydet")}
                    className={!yetkiVarMi("sFormuKaydet") ? "adminGereklidir" : undefined}
                    title={!yetkiVarMi("sFormuKaydet") ? "Bu işlem için yetki gereklidir" : "Aktif S formunu Genel İstatistik tablosuna ekler; aynı soruşturma numarası varsa satırı günceller"}
                  >
                    GENEL İSTATİSTİĞE AKTAR
                  </button>
                </div>

                <p className="bilgi" style={{ marginTop: 8, marginBottom: 0 }}>
                  <strong>S formu dış veri şablonu:</strong> Operasyon Takip ve Mahkeme Durumu sayfalarından aktarılan
                  alanlar bu Excelde yoktur; yalnızca Manuel ve Sabit kaynaklı alanlar yer alır. Olay intikal için
                  seçenekleri formdaki metinlerle birebir yazıp <code>|</code> ile ayırın.
                </p>

                <div className="sFormuKutuphaneSatir">
                  <label className="etiket" htmlFor="sformuKaynakOp" style={{ margin: 0 }}>
                    Operasyon Takip'ten veri çek:
                  </label>
                  <KutuphaneSavcilikSelect
                    id="sformuKaynakOp"
                    kayitlar={operasyonKutuphane}
                    value={sFormuKaynakOperasyonSecimi}
                    onChange={(e) => {
                      const id = e.target.value;
                      setSFormuKaynakOperasyonSecimi(id);
                      if (!id) return;
                      const opKayit = operasyonKutuphane.find((k) => k.id === id);
                      if (!opKayit) return;
                      if (sFormuAlanKaynagi("operasyonYapanBuroAmirligi") === "OPERASYON") {
                        setAktifSFormu((prev) => ({
                          ...prev,
                          kaynakOperasyonId: id,
                          ...sFormuOperasyonBuroOperasyonKaydindan(opKayit)
                        }));
                      }
                    }}
                    bosSecenek="— Operasyon seçin —"
                    secenekMetni={(k) =>
                      `${k.dosyaNo || "dosyasız"}${k.kaydeden ? ` (${k.kaydeden})` : ""} — ${formatTarihVeSaat(k.operasyonTarihi) || "tarihsiz"} — ${operasyonAdiKoduFormatla(k.ssmOperasyonNo || "")} — ${k.kayitTarihi ? tarihSaatSaniyeGoster(k.kayitTarihi) : ""}`
                    }
                  />
                  <button
                    type="button"
                    onClick={sFormuKaynakOperasyondanDoldur}
                    disabled={!sFormuKaynakOperasyonSecimi}
                  >
                    OPERASYON VERİSİNİ AKTAR
                  </button>
                </div>

                <div className="sFormuKutuphaneSatir">
                  <label className="etiket" htmlFor="sformuKaynakMahkeme" style={{ margin: 0 }}>
                    Mahkeme Durumu Takip'ten veri çek:
                  </label>
                  <KutuphaneSavcilikSelect
                    id="sformuKaynakMahkeme"
                    kayitlar={mahkemeKutuphane}
                    value={sFormuKaynakMahkemeSecimi}
                    onChange={(e) => setSFormuKaynakMahkemeSecimi(e.target.value)}
                    bosSecenek="— Mahkeme kaydı seçin —"
                    secenekMetni={(k) =>
                      `${k.dosyaNo || "dosyasız"}${k.kaydeden ? ` (${k.kaydeden})` : ""} — ${formatTarihVeSaat(k.operasyonTarihi) || "tarihsiz"} — ${operasyonAdiKoduFormatla(k.ssmOperasyonNo || "")} — ${k.kayitTarihi ? tarihSaatSaniyeGoster(k.kayitTarihi) : ""}`
                    }
                  />
                  <button
                    type="button"
                    onClick={sFormuKaynakMahkemedenDoldur}
                    disabled={!sFormuKaynakMahkemeSecimi}
                  >
                    MAHKEME VERİSİNİ AKTAR
                  </button>
                </div>

                <div className="sFormuKutuphaneSatir">
                  <button
                    type="button"
                    onClick={() => setSFormuEslemePaneliAcik((v) => !v)}
                    title="Her alanın hangi kaynaktan dolacağını burada işaretleyin"
                  >
                    {sFormuEslemePaneliAcik ? "VERİ KAYNAK EŞLEMELERİNİ GİZLE" : "VERİ KAYNAK EŞLEMELERİNİ GÖSTER"}
                  </button>
                  <span className="sFormuEslemeIpucu">
                    Operasyon = Operasyon Takip'ten · Mahkeme = Mahkeme Durumu Takip'ten · Sabit = her yeni formda otomatik aynı değer · Manuel = elle doldurulur
                  </span>
                </div>

                {sFormuEslemePaneliAcik && (
                  <div className="sFormuEslemePaneli">
                    <table className="sFormuEslemeTbl">
                      <thead>
                        <tr>
                          <th style={{ width: "3%" }}>#</th>
                          <th style={{ width: "32%" }}>Alan</th>
                          <th style={{ width: "10%" }}>Operasyon</th>
                          <th style={{ width: "10%" }}>Mahkeme</th>
                          <th style={{ width: "10%" }}>Sabit</th>
                          <th style={{ width: "10%" }}>Manuel</th>
                          <th style={{ width: "25%" }}>Sabit Değer (Sabit seçiliyse)</th>
                        </tr>
                      </thead>
                      <tbody>
                        {S_FORMU_ALAN_LISTESI.map((alan, idx) => {
                          const mevcut = sFormuEslemeleri[alan.id] || { kaynak: alan.varsayilan, sabitDeger: "" };
                          const radioName = `sformu-esleme-${alan.id}`;
                          return (
                            <tr key={alan.id}>
                              <td>{idx + 1}</td>
                              <td className="sFormuEslemeAd">{alan.etiket}</td>
                              {S_FORMU_KAYNAK_SECENEKLERI.map((sc) => (
                                <td key={sc.id} className="sFormuEslemeRadio">
                                  <label>
                                    <input
                                      type="radio"
                                      name={radioName}
                                      checked={mevcut.kaynak === sc.id}
                                      onChange={() => sFormuEslemeKaynakDegistir(alan.id, sc.id)}
                                    />
                                  </label>
                                </td>
                              ))}
                              <td>
                                {mevcut.kaynak === "SABIT" ? (
                                  <input
                                    type="text"
                                    value={mevcut.sabitDeger || ""}
                                    onChange={(e) => sFormuEslemeSabitDegerDegistir(alan.id, e.target.value)}
                                    placeholder="Her yeni formda otomatik gelecek değer"
                                  />
                                ) : (
                                  <span className="sFormuEslemeDevredisi">—</span>
                                )}
                              </td>
                            </tr>
                          );
                        })}
                      </tbody>
                    </table>
                    <div className="sFormuEslemeAlt">
                      <button
                        type="button"
                        className="sFormuEslemeAna"
                        onClick={sFormuAktifFormdanSabitleriYaz}
                        title="Şu an formda görünen değerleri, 'Sabit' işaretli alanların sabit değeri olarak kaydeder"
                      >
                        ŞU ANKİ FORM DEĞERLERİNİ SABİT OLARAK KAYDET
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          setAktifSFormu((prev) => sFormuSabitDegerleriUygula(prev));
                          alert("Sabit değerler aktif forma uygulandı.");
                        }}
                        title="Kayıtlı SABIT değerleri aktif forma yazar"
                      >
                        Sabit değerleri aktif forma uygula
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          if (window.confirm("Tüm eşlemeler varsayılana sıfırlansın mı?")) {
                            setSFormuEslemeleri(sFormuVarsayilanEslemeler());
                          }
                        }}
                      >
                        Varsayılana sıfırla
                      </button>
                    </div>
                  </div>
                )}

                <div className="sFormuPdfArsivPanel">
                  <div className="sFormuPdfArsivBaslik">
                    <h3>S Formu PDF Arşivi</h3>
                    <p className="bilgi">
                      S formu PDF dosyasını yükleyin. Önce PDF metin katmanı okunur; taranmış sayfalarda alanları
                      önizlemeden elle tamamlayın. Onayladığınız satır Genel İstatistik tablosuna yansır.
                    </p>
                  </div>
                  <div className="sFormuKutuphaneSatir">
                    <input
                      ref={sFormuPdfArsivInputRef}
                      type="file"
                      accept="application/pdf,.pdf"
                      multiple
                      className="sFormuPdfArsivDosyaInput"
                      onChange={sFormuPdfArsiveYukle}
                      disabled={sFormuPdfArsivYukleniyor}
                    />
                    <button
                      type="button"
                      onClick={() => sFormuPdfArsivInputRef.current?.click()}
                      disabled={sFormuPdfArsivYukleniyor}
                    >
                      {sFormuPdfArsivYukleniyor ? "PDF İŞLENİYOR…" : "PDF YÜKLE"}
                    </button>
                    <span className="sFormuPdfArsivOzet">
                      {sFormuPdfArsivi.length} kayıt ·{" "}
                      {sFormuPdfArsivIstatistikSatirlari.length} satır Genel İstatistikte
                    </span>
                  </div>
                  {sFormuBelgeArsivDurum && <p className="bilgi sFormuBelgeArsivDurum">{sFormuBelgeArsivDurum}</p>}

                  {sFormuPdfArsivi.length > 0 && (
                    <div className="sFormuPdfArsivListe">
                      <table className="sFormuPdfArsivTbl">
                        <thead>
                          <tr>
                            <th>Tür</th>
                            <th>Dosya</th>
                            <th>Yükleme</th>
                            <th>Soruşturma No</th>
                            <th>Operasyon Adı-Kodu</th>
                            <th>Operasyon Tarihi</th>
                            <th>İşlem</th>
                          </tr>
                        </thead>
                        <tbody>
                          {sFormuPdfArsivi.map((kayit) => {
                            const satir = kayit.istatistikSatir || {};
                            const yukleme = kayit.yuklemeTarihi
                              ? tarihSaatSaniyeGoster(kayit.yuklemeTarihi)
                              : "—";
                            return (
                              <tr key={kayit.id}>
                                <td>{kayit.belgeTuru === "gorsel" ? "Görüntü" : "PDF"}</td>
                                <td className="sFormuPdfArsivDosya">{kayit.dosyaAdi || "s-formu.pdf"}</td>
                                <td>{yukleme}</td>
                                <td>{metin(satir.sorusturmaNo) || "—"}</td>
                                <td>{operasyonAdiKoduFormatla(satir.operasyonAdiKodu) || "—"}</td>
                                <td>{formatTarihVeSaat(satir.operasyonTarihi) || "—"}</td>
                                <td className="sFormuPdfArsivIslem">
                                  <button type="button" onClick={() => sFormuPdfArsivIndir(kayit)}>
                                    İNDİR
                                  </button>
                                  <button type="button" onClick={() => belgeArsivIstatistikDuzenle(kayit)}>
                                    {metin(satir.sorusturmaNo) ? "DÜZENLE" : "İSTATİSTİK DOLDUR"}
                                  </button>
                                  <button
                                    type="button"
                                    onClick={() => sFormuPdfArsivFormaAktar(kayit)}
                                    disabled={!kayit.cikarilanForm}
                                  >
                                    FORMA AKTAR
                                  </button>
                                  <button type="button" onClick={() => sFormuPdfArsivKaydiSil(kayit.id)}>
                                    SİL
                                  </button>
                                </td>
                              </tr>
                            );
                          })}
                        </tbody>
                      </table>
                    </div>
                  )}
                </div>
              </div>
            </div>

            <aside className="sFormuArsivPanel" aria-label="S Formları Arşivi">
              <h3>S Formları Arşivi</h3>
              <p className="sFormuArsivIpucu">
                Kayıtlı formlar yerel depoda saklanır. Listeden seçip <strong>Seçileni Yükle</strong> ile forma
                aktarın. <strong>Kaydet</strong> seçili kaydın üzerine yazar; yeni kayıt için{" "}
                <strong>Farklı Kaydet</strong> kullanın (Word/Excel gibi).
              </p>
              <div className="sFormuArsivAracCubugu">
                <label className="etiket" htmlFor="sformuArsivSec">
                  Kütüphane
                </label>
                <KutuphaneSavcilikSelect
                  id="sformuArsivSec"
                  kayitlar={sFormuArsivKayitlari}
                  value={seciliSFormuId && !sFormuOrnekFormuMu(seciliSFormuId) ? seciliSFormuId : ""}
                  onChange={(e) => setSeciliSFormuId(e.target.value)}
                  secenekMetni={(k) => {
                    const dosyaNo = metin(k.savcilikHazirlikNo) || metin(k.formAdi) || "S formu";
                    const kayitTarihi = k.kayitTarihi || k.guncellemeTarihi || k.olusturmaTarihi;
                    return `[${k.kayitEtiketi || "S FORM"}${k.ekForm ? " EK" : ""}] ${dosyaNo}${k.kaydeden ? ` (${k.kaydeden})` : ""} — ${tarihSaatSaniyeGoster(kayitTarihi)}`;
                  }}
                />
                <button type="button" onClick={sFormuKutuphaneYukle}>
                  Seçileni Yükle
                </button>
                <button
                  type="button"
                  onClick={sFormuKaydet}
                  disabled={!seciliSFormuId || sFormuOrnekFormuMu(seciliSFormuId)}
                  title="Seçili kaydın üzerine kaydet"
                >
                  Kaydet
                </button>
                <button type="button" onClick={sFormuFarkliKaydet} title="Yeni arşiv kaydı">
                  Farklı Kaydet
                </button>
                <button
                  type="button"
                  onClick={sFormuSil}
                  disabled={!seciliSFormuId || sFormuOrnekFormuMu(seciliSFormuId)}
                >
                  Seçileni Sil
                </button>
              </div>
              <div className="sFormuArsivOzet">
                <div>
                  <strong>Aktif form:</strong>{" "}
                  {aktifSFormu.ekForm ? (
                    <span className="sFormuArsivEkFormEtiket">EK — </span>
                  ) : null}
                  {metin(aktifSFormu.savcilikHazirlikNo) ||
                    metin(aktifSFormu.formAdi) ||
                    (seciliSFormuId ? "—" : "Yeni boş form")}
                </div>
                <div>
                  <strong>Formun Düzenlenme Tarihi:</strong>{" "}
                  {tarihNoktayaCevir(aktifSFormu.duzenlemeTarihi) ||
                    formatTarihVeSaat(aktifSFormu.duzenlemeTarihi) ||
                    "—"}
                </div>
                <div>
                  <strong>Arşiv:</strong> {sFormuArsivKayitlari.length} kayıt
                </div>
              </div>
            </aside>
            </div>

            <div className="sFormuAlan" ref={sFormuYazdirAlaniRef}>
              <header className="sFormuGizliHeader">GİZLİ</header>
              {/* ---- ÜST META TABLOSU (4 sütunlu) ---- */}
              <table className="sFormuTbl sFormuMetaTbl">
                <colgroup>
                  <col style={{ width: "21%" }} />
                  <col style={{ width: "29%" }} />
                  <col style={{ width: "25%" }} />
                  <col style={{ width: "25%" }} />
                </colgroup>
                <tbody>
                  <tr>
                    <td colSpan={4} className="sFormuBaslik">
                      SİBER SUÇLARLA MÜCADELE DAİRE BAŞKANLIĞI
                      <br />
                      {aktifSFormu.ekForm ? (
                        <>
                          OPERASYON SONUÇ FORMU <span className="sFormuEkEtiket">EK</span> (S)
                        </>
                      ) : (
                        "OPERASYON SONUÇ FORMU (S)"
                      )}
                    </td>
                  </tr>
                  <tr>
                    <td colSpan={2} className="sFormuOrta sFormuPlanli">
                      <label className="sFormuKutuLabel">
                        <span>PLANLI</span>
                        <input
                          type="checkbox"
                          checked={aktifSFormu.operasyonSekli === "Planlı"}
                          onChange={(e) =>
                            sFormuAlaniGuncelle("operasyonSekli", e.target.checked ? "Planlı" : "")
                          }
                        />
                      </label>
                    </td>
                    <td colSpan={2} className="sFormuOrta sFormuPlanli">
                      <label className="sFormuKutuLabel">
                        <span>ANİ GELİŞEN</span>
                        <input
                          type="checkbox"
                          checked={aktifSFormu.operasyonSekli === "Ani Gelişen"}
                          onChange={(e) =>
                            sFormuAlaniGuncelle("operasyonSekli", e.target.checked ? "Ani Gelişen" : "")
                          }
                        />
                      </label>
                    </td>
                  </tr>
                  <tr>
                    <td className="sFormuEt sFormuOrta">İl Birimi</td>
                    <td className="sFormuOrta">
                      <input
                        type="text"
                        value={aktifSFormu.ilBirimi}
                        onChange={(e) => sFormuAlaniGuncelle("ilBirimi", e.target.value)}
                      />
                    </td>
                    <td className="sFormuEt sFormuOrta">Formun Düzenlenme Tarihi</td>
                    <td className="sFormuOrta">
                      <input
                        type="text"
                        value={tarihNoktayaCevir(aktifSFormu.duzenlemeTarihi)}
                        placeholder="GG/AA/YYYY"
                        onChange={(e) => sFormuAlaniGuncelle("duzenlemeTarihi", tarihNoktayaCevir(e.target.value))}
                        className="sFormuSayiGiris"
                      />
                    </td>
                  </tr>
                  <tr>
                    <td className="sFormuEt sFormuOrta">Operasyon Yapan Büro Amirliği</td>
                    <td className="sFormuOrta">
                      <textarea
                        value={aktifSFormu.operasyonYapanBuroAmirligi}
                        readOnly
                        rows={2}
                        className="sFormuTeknikWrap sFormuBuroAmirligiSaltOkunur"
                        spellCheck={false}
                        title="Operasyon Takip sayfasındaki Suç Şube Bürosu seçiminden otomatik gelir"
                        aria-readonly="true"
                      />
                    </td>
                    <td className="sFormuEt sFormuOrta">Savcılık Hazırlık Numarası</td>
                    <td className="sFormuOrta">
                      <input
                        type="text"
                        value={aktifSFormu.savcilikHazirlikNo}
                        onChange={(e) => sFormuAlaniGuncelle("savcilikHazirlikNo", e.target.value)}
                        className="sFormuSayiGiris"
                      />
                    </td>
                  </tr>
                  <tr>
                    <td className="sFormuEt sFormuOrta">Operasyon Adı-Kodu</td>
                    <td className="sFormuOrta">
                      <div className="sFormuOpKoduGiris" style={{ display: "inline-flex", alignItems: "center", width: "100%" }}>
                        <span className="sFormuOpKoduOnEk">SİBER-{OPERASYON_ADI_KODU_SABIT_PARCALARI.join("-")}-</span>
                        <input
                          type="text"
                          inputMode="numeric"
                          value={operasyonAdiKoduSonParca(aktifSFormu.operasyonAdiKodu)}
                          placeholder="03"
                          onChange={(e) =>
                            sFormuAlaniGuncelle(
                              "operasyonAdiKodu",
                              operasyonAdiKoduFormatla(e.target.value)
                            )
                          }
                          className="sFormuKirmizi"
                        />
                      </div>
                    </td>
                    <td className="sFormuEt sFormuOrta">Olay Numarası</td>
                    <td className="sFormuOrta">
                      <input
                        type="text"
                        value={aktifSFormu.olayNumarasi}
                        onChange={(e) => sFormuAlaniGuncelle("olayNumarasi", e.target.value)}
                        className="sFormuSayiGiris"
                      />
                    </td>
                  </tr>
                  <tr>
                    <td className="sFormuEt sFormuOrta">Operasyon Tarihi</td>
                    <td className="sFormuOrta">
                      <input
                        type="text"
                        value={tarihNoktayaCevir(aktifSFormu.operasyonTarihi)}
                        placeholder="GG/AA/YYYY"
                        onChange={(e) => sFormuAlaniGuncelle("operasyonTarihi", tarihNoktayaCevir(e.target.value))}
                        className="sFormuSayiGiris"
                      />
                    </td>
                    <td className="sFormuOrta"></td>
                    <td className="sFormuOrta"></td>
                  </tr>
                </tbody>
              </table>

              {/* ---- OLAY İNTİKAL ŞEKLİ TABLOSU ---- */}
              <table className="sFormuTbl sFormuIntikalTbl" style={{ marginTop: 10 }}>
                <colgroup>
                  <col style={{ width: "30%" }} />
                  <col style={{ width: "30%" }} />
                  <col style={{ width: "20%" }} />
                  <col style={{ width: "20%" }} />
                </colgroup>
                <tbody>
                  <tr>
                    <td colSpan={4} className="sFormuBolBas">OLAY İNTİKAL ŞEKLİ</td>
                  </tr>
                  <tr>
                    <td colSpan={2} className="sFormuIntikal">
                      <label className="sFormuKutuLabel">
                        SSMDB EVRAK / ARAŞTIRMA RAPORUNA İSTİNADEN
                        <input
                          type="checkbox"
                          checked={(aktifSFormu.olayIntikalSekli || []).includes("SSMDB EVRAK / ARAŞTIRMA RAPORUNA İSTİNADEN")}
                          onChange={() => sFormuIntikalSekliDegistir("SSMDB EVRAK / ARAŞTIRMA RAPORUNA İSTİNADEN")}
                        />
                      </label>
                    </td>
                    <td className="sFormuEt sFormuOrta sFormuIntikalEbysEtiket">EBYS NO</td>
                    <td className="sFormuOrta sFormuIntikalEbysDeger">
                      <input
                        type="text"
                        value={aktifSFormu.ebysNo}
                        onChange={(e) => sFormuAlaniGuncelle("ebysNo", e.target.value)}
                      />
                    </td>
                  </tr>
                  <tr>
                    <td className="sFormuIntikal">
                      <label className="sFormuKutuLabel">
                        İhbar
                        <input
                          type="checkbox"
                          checked={(aktifSFormu.olayIntikalSekli || []).includes("İhbar")}
                          onChange={() => sFormuIntikalSekliDegistir("İhbar")}
                        />
                      </label>
                    </td>
                    <td className="sFormuIntikal">
                      <label className="sFormuKutuLabel">
                        Müşteki / Mağdur Müracaatı
                        <input
                          type="checkbox"
                          checked={(aktifSFormu.olayIntikalSekli || []).includes("Müşteki / Mağdur Müracaatı")}
                          onChange={() => sFormuIntikalSekliDegistir("Müşteki / Mağdur Müracaatı")}
                        />
                      </label>
                    </td>
                    <td className="sFormuIntikal">
                      <label className="sFormuKutuLabel">
                        Resen
                        <input
                          type="checkbox"
                          checked={(aktifSFormu.olayIntikalSekli || []).includes("Resen")}
                          onChange={() => sFormuIntikalSekliDegistir("Resen")}
                        />
                      </label>
                    </td>
                    <td className="sFormuIntikal">
                      <label className="sFormuKutuLabel">
                        Savcılık
                        <input
                          type="checkbox"
                          checked={(aktifSFormu.olayIntikalSekli || []).includes("Savcılık")}
                          onChange={() => sFormuIntikalSekliDegistir("Savcılık")}
                        />
                      </label>
                    </td>
                  </tr>
                  <tr>
                    <td colSpan={3} className="sFormuIntikal">
                      <label className="sFormuKutuLabel">
                        Kurum/Kuruluşlardan Alınan Raporlar
                        <input
                          type="checkbox"
                          checked={(aktifSFormu.olayIntikalSekli || []).includes("Kurum/Kuruluşlardan Alınan Raporlar")}
                          onChange={() => sFormuIntikalSekliDegistir("Kurum/Kuruluşlardan Alınan Raporlar")}
                        />
                      </label>
                    </td>
                    <td className="sFormuIntikal">
                      <label className="sFormuKutuLabel">
                        Diğer
                        <input
                          type="checkbox"
                          checked={(aktifSFormu.olayIntikalSekli || []).includes("Diğer")}
                          onChange={() => sFormuIntikalSekliDegistir("Diğer")}
                        />
                      </label>
                    </td>
                  </tr>
                </tbody>
              </table>

              {/* ---- TCK SUÇ MADDELERİ — S1-S5 SÜTUNLU ---- */}
              <table className="sFormuTbl sFormuTckTbl" style={{ marginTop: 10 }}>
                <colgroup>
                  <col style={{ width: "20%" }} />
                  <col style={{ width: "20%" }} />
                  <col style={{ width: "20%" }} />
                  <col style={{ width: "20%" }} />
                  <col style={{ width: "20%" }} />
                </colgroup>
                <thead>
                  <tr>
                    {["S1", "S2", "S3", "S4", "S5"].map((sut) => (
                      <th key={`sformu-sut-${sut}`} className="sFormuOrta">{sut}</th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {(() => {
                    const sutunlar = ["S1", "S2", "S3", "S4", "S5"];
                    const maxSatir = Math.max(...sutunlar.map((s) => S_FORMU_TCK_SUTUNLARI[s].length));
                    return Array.from({ length: maxSatir }).map((_, satirIdx) => (
                      <tr key={`sformu-tck-r-${satirIdx}`}>
                        {sutunlar.map((s) => {
                          const k = S_FORMU_TCK_SUTUNLARI[s][satirIdx];
                          return (
                            <td key={`sformu-tck-${s}-${satirIdx}`} className="sFormuTck">
                              {k ? (
                                <label className="sFormuKutuLabel sFormuTckLabel">
                                  <span>{k}</span>
                                  <input
                                    type="checkbox"
                                    checked={(aktifSFormu.sucMaddeleri || []).includes(k)}
                                    onChange={() => sFormuTckDegistir(k)}
                                  />
                                </label>
                              ) : null}
                            </td>
                          );
                        })}
                      </tr>
                    ));
                  })()}
                  {/* TCK 220 + Örgüt kategorileri + Örgüt İsmi */}
                  <tr>
                    <td className="sFormuTck">
                      <label className="sFormuKutuLabel sFormuTckLabel">
                        <span>{S_FORMU_TCK_AYRIK}</span>
                        <input
                          type="checkbox"
                          checked={(aktifSFormu.sucMaddeleri || []).includes(S_FORMU_TCK_AYRIK)}
                          onChange={() => sFormuTckDegistir(S_FORMU_TCK_AYRIK)}
                        />
                      </label>
                    </td>
                    <td className="sFormuTck">
                      <label className="sFormuKutuLabel sFormuTckLabel">
                        <span>Ulusal</span>
                        <input
                          type="checkbox"
                          checked={aktifSFormu.orgutKategorisi === "Ulusal"}
                          onChange={(e) =>
                            sFormuAlaniGuncelle("orgutKategorisi", e.target.checked ? "Ulusal" : "")
                          }
                        />
                      </label>
                    </td>
                    <td className="sFormuTck">
                      <label className="sFormuKutuLabel sFormuTckLabel">
                        <span>Bölgesel</span>
                        <input
                          type="checkbox"
                          checked={aktifSFormu.orgutKategorisi === "Bölgesel"}
                          onChange={(e) =>
                            sFormuAlaniGuncelle("orgutKategorisi", e.target.checked ? "Bölgesel" : "")
                          }
                        />
                      </label>
                    </td>
                    <td className="sFormuTck">
                      <label className="sFormuKutuLabel sFormuTckLabel">
                        <span>Uluslar Arası</span>
                        <input
                          type="checkbox"
                          checked={aktifSFormu.orgutKategorisi === "Uluslar Arası"}
                          onChange={(e) =>
                            sFormuAlaniGuncelle("orgutKategorisi", e.target.checked ? "Uluslar Arası" : "")
                          }
                        />
                      </label>
                    </td>
                    <td className="sFormuTck">
                      <div style={{ display: "flex", flexDirection: "column", gap: 2 }}>
                        <span style={{ fontSize: "10pt" }}>Örgüt İsmi / Lideri</span>
                        <input
                          type="text"
                          value={aktifSFormu.orgutAdi}
                          onChange={(e) => sFormuAlaniGuncelle("orgutAdi", e.target.value)}
                        />
                      </div>
                    </td>
                  </tr>
                  <tr>
                    <td className="sFormuTck">
                      <label className="sFormuKutuLabel sFormuTckLabel">
                        <span>Diğer</span>
                        <input
                          type="checkbox"
                          checked={aktifSFormu.orgutKategorisi === "Diğer"}
                          onChange={(e) =>
                            sFormuAlaniGuncelle("orgutKategorisi", e.target.checked ? "Diğer" : "")
                          }
                        />
                      </label>
                    </td>
                    <td colSpan={4} className="sFormuTck">
                      <input
                        type="text"
                        value={aktifSFormu.orgutDigerAciklama || ""}
                        onChange={(e) => sFormuAlaniGuncelle("orgutDigerAciklama", e.target.value)}
                      />
                    </td>
                  </tr>
                </tbody>
              </table>

              {/* ---- UYGULANAN TEDBİR KARARLARI ---- */}
              <table className="sFormuTbl sFormuTedbirTbl" style={{ marginTop: 10 }}>
                <colgroup>
                  <col style={{ width: "16%" }} />
                  <col style={{ width: "14%" }} />
                  <col style={{ width: "5%" }} />
                  <col style={{ width: "14%" }} />
                  <col style={{ width: "13%" }} />
                  <col style={{ width: "20%" }} />
                  <col style={{ width: "18%" }} />
                </colgroup>
                <tbody>
                  <tr>
                    <td colSpan={7} className="sFormuBolBas">UYGULANAN TEDBİR KARARLARI</td>
                  </tr>
                  {["CMK 135", "CMK 139", "CMK 140"].map((cmkAd) => {
                    const v = aktifSFormu.cmkTedbirleri?.[cmkAd] || {};
                    return (
                      <tr key={`sformu-cmk-full-${cmkAd}`}>
                        <td className="sFormuEt">
                          <label className="sFormuKutuLabel">
                            <span>{cmkAd}</span>
                            <input
                              type="checkbox"
                              checked={!!v.uygulandi}
                              onChange={(e) => sFormuCmkAlaniGuncelle(cmkAd, "uygulandi", e.target.checked)}
                            />
                          </label>
                        </td>
                        <td className="sFormuOrta">Uygulanan şüpheli sayısı</td>
                        <td className="sFormuOrta">
                          <input
                            type="text"
                            value={v.supheliSayisi || ""}
                            onChange={(e) => sFormuCmkAlaniGuncelle(cmkAd, "supheliSayisi", e.target.value)}
                            style={{ textAlign: "center" }}
                          />
                        </td>
                        <td className="sFormuOrta">Karar Tarihi:</td>
                        <td className="sFormuOrta">
                          <input
                            type="text"
                            value={tarihNoktayaCevir(v.kararTarihi || "")}
                            placeholder="GG.AA.YYYY"
                            onChange={(e) => sFormuCmkAlaniGuncelle(cmkAd, "kararTarihi", tarihNoktayaCevir(e.target.value))}
                            style={{ textAlign: "center" }}
                          />
                        </td>
                        <td className="sFormuOrta">Sonlandırma Tarihi:</td>
                        <td className="sFormuOrta">
                          <input
                            type="text"
                            value={tarihNoktayaCevir(v.sonlandirmaTarihi || "")}
                            placeholder="GG.AA.YYYY"
                            onChange={(e) => sFormuCmkAlaniGuncelle(cmkAd, "sonlandirmaTarihi", tarihNoktayaCevir(e.target.value))}
                            style={{ textAlign: "center" }}
                          />
                        </td>
                      </tr>
                    );
                  })}
                  {["CMK 128", "CMK 140"].map((cmkAd, idx) => {
                    const key = idx === 0 ? "CMK 128" : "CMK 140";
                    const v = aktifSFormu.cmkTedbirleri?.[key] || {};
                    return (
                      <tr key={`sformu-cmk-mini-${cmkAd}-${idx}`}>
                        <td className="sFormuEt">
                          <label className="sFormuKutuLabel">
                            <span>{cmkAd}</span>
                            <input
                              type="checkbox"
                              checked={!!v.uygulandi}
                              onChange={(e) => sFormuCmkAlaniGuncelle(key, "uygulandi", e.target.checked)}
                            />
                          </label>
                        </td>
                        <td colSpan={6}></td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>

              {/* ---- ELKONULAN MATERYALLER (etiket | metin) ---- */}
              <table className="sFormuTbl sFormuMatTbl" style={{ marginTop: 6 }}>
                <colgroup>
                  <col style={{ width: "32%" }} />
                  <col style={{ width: "68%" }} />
                </colgroup>
                <tbody>
                  <tr>
                    <td className="sFormuEt sFormuOrta">
                      ELKONULAN DİJİTAL MATERYALLER VE DİĞER UNSURLAR
                    </td>
                    <td>
                      <textarea
                        value={aktifSFormu.elkonulanMateryaller}
                        onChange={(e) => sFormuAlaniGuncelle("elkonulanMateryaller", e.target.value)}
                        rows={2}
                        placeholder="Örn: Yapılan aramalarda; 5 adet telefon, 2 adet sim kart, 1 Av Tüfeği ve 16 fişek ele geçirilmiştir."
                      />
                    </td>
                  </tr>
                </tbody>
              </table>

              {/* ---- SAYI SATIRLARI (üst 6 / alt 8 sütun) ---- */}
              <table className="sFormuTbl sFormuSayiTbl" style={{ marginTop: 0 }}>
                <colgroup>
                  <col style={{ width: "26%" }} />
                  <col style={{ width: "12%" }} />
                  <col style={{ width: "19%" }} />
                  <col style={{ width: "12%" }} />
                  <col style={{ width: "15%" }} />
                  <col style={{ width: "16%" }} />
                </colgroup>
                <tbody>
                  <tr>
                    <td className="sFormuEt sFormuOrta">ŞÜPHELİ SAYISI</td>
                    <td className="sFormuOrta">
                      <input
                        type="text"
                        className="sFormuSayiGiris"
                        value={sFormuSayiGosterim(aktifSFormu.supheliSayisi)}
                        onChange={(e) => {
                          if (e.target.value === "-") return;
                          sFormuAlaniGuncelle("supheliSayisi", e.target.value);
                        }}
                        onFocus={(e) => {
                          if (e.target.value === "-") sFormuAlaniGuncelle("supheliSayisi", "");
                        }}
                        onBlur={(e) => {
                          if (!String(e.target.value ?? "").trim()) sFormuAlaniGuncelle("supheliSayisi", "");
                        }}
                        style={{ textAlign: "center" }}
                      />
                    </td>
                    <td className="sFormuEt sFormuOrta">YAKALANAN</td>
                    <td className="sFormuOrta">
                      <input
                        type="text"
                        className="sFormuSayiGiris"
                        value={sFormuSayiGosterim(aktifSFormu.yakalanan)}
                        onChange={(e) => {
                          if (e.target.value === "-") return;
                          sFormuAlaniGuncelle("yakalanan", e.target.value);
                        }}
                        onFocus={(e) => {
                          if (e.target.value === "-") sFormuAlaniGuncelle("yakalanan", "");
                        }}
                        onBlur={(e) => {
                          if (!String(e.target.value ?? "").trim()) sFormuAlaniGuncelle("yakalanan", "");
                        }}
                        style={{ textAlign: "center" }}
                      />
                    </td>
                    <td className="sFormuEt sFormuOrta">FİRAR</td>
                    <td className="sFormuOrta">
                      <input
                        type="text"
                        className="sFormuSayiGiris"
                        value={sFormuSayiGosterim(aktifSFormu.firar)}
                        onChange={(e) => {
                          if (e.target.value === "-") return;
                          sFormuAlaniGuncelle("firar", e.target.value);
                        }}
                        onFocus={(e) => {
                          if (e.target.value === "-") sFormuAlaniGuncelle("firar", "");
                        }}
                        onBlur={(e) => {
                          if (!String(e.target.value ?? "").trim()) sFormuAlaniGuncelle("firar", "");
                        }}
                        style={{ textAlign: "center" }}
                      />
                    </td>
                  </tr>
                </tbody>
              </table>
              <table className="sFormuTbl sFormuSayiTbl sFormuSayiTblAlt" style={{ marginTop: 0 }}>
                <colgroup>
                  <col style={{ width: "17%" }} />
                  <col style={{ width: "8%" }} />
                  <col style={{ width: "17%" }} />
                  <col style={{ width: "8%" }} />
                  <col style={{ width: "14%" }} />
                  <col style={{ width: "8%" }} />
                  <col style={{ width: "20%" }} />
                  <col style={{ width: "8%" }} />
                </colgroup>
                <tbody>
                  <tr>
                    <td className="sFormuEt sFormuOrta">TUTUKLU</td>
                    <td className="sFormuOrta">
                      <input
                        type="text"
                        className="sFormuSayiGiris"
                        value={sFormuSayiGosterim(aktifSFormu.tutuklu)}
                        onChange={(e) => {
                          if (e.target.value === "-") return;
                          sFormuAlaniGuncelle("tutuklu", e.target.value);
                        }}
                        onFocus={(e) => {
                          if (e.target.value === "-") sFormuAlaniGuncelle("tutuklu", "");
                        }}
                        onBlur={(e) => {
                          if (!String(e.target.value ?? "").trim()) sFormuAlaniGuncelle("tutuklu", "");
                        }}
                        style={{ textAlign: "center" }}
                      />
                    </td>
                    <td className="sFormuEt sFormuOrta">ADLİ KONTROL</td>
                    <td className="sFormuOrta">
                      <input
                        type="text"
                        className="sFormuSayiGiris"
                        value={sFormuSayiGosterim(aktifSFormu.adliKontrol)}
                        onChange={(e) => {
                          if (e.target.value === "-") return;
                          sFormuAlaniGuncelle("adliKontrol", e.target.value);
                        }}
                        onFocus={(e) => {
                          if (e.target.value === "-") sFormuAlaniGuncelle("adliKontrol", "");
                        }}
                        onBlur={(e) => {
                          if (!String(e.target.value ?? "").trim()) sFormuAlaniGuncelle("adliKontrol", "");
                        }}
                        style={{ textAlign: "center" }}
                      />
                    </td>
                    <td className="sFormuEt sFormuOrta">SERBEST</td>
                    <td className="sFormuOrta">
                      <input
                        type="text"
                        className="sFormuSayiGiris"
                        value={sFormuSayiGosterim(aktifSFormu.serbest)}
                        onChange={(e) => {
                          if (e.target.value === "-") return;
                          sFormuAlaniGuncelle("serbest", e.target.value);
                        }}
                        onFocus={(e) => {
                          if (e.target.value === "-") sFormuAlaniGuncelle("serbest", "");
                        }}
                        onBlur={(e) => {
                          if (!String(e.target.value ?? "").trim()) sFormuAlaniGuncelle("serbest", "");
                        }}
                        style={{ textAlign: "center" }}
                      />
                    </td>
                    <td className="sFormuEt sFormuOrta">HALEN GÖZALTI</td>
                    <td className="sFormuOrta">
                      <input
                        type="text"
                        className="sFormuSayiGiris"
                        value={sFormuSayiGosterim(aktifSFormu.halenGozalti)}
                        onChange={(e) => {
                          if (e.target.value === "-") return;
                          sFormuAlaniGuncelle("halenGozalti", e.target.value);
                        }}
                        onFocus={(e) => {
                          if (e.target.value === "-") sFormuAlaniGuncelle("halenGozalti", "");
                        }}
                        onBlur={(e) => {
                          if (!String(e.target.value ?? "").trim()) sFormuAlaniGuncelle("halenGozalti", "");
                        }}
                        style={{ textAlign: "center" }}
                      />
                    </td>
                  </tr>
                </tbody>
              </table>

              <table className="sFormuTbl sFormuSahisTbl">
                <colgroup>
                  {S_FORMU_SAHIS_KOLON_YUZDE.map((y, kolIdx) => (
                    <col key={`sformu-sahis-kol-${kolIdx}`} style={{ width: `${y}%` }} />
                  ))}
                </colgroup>
                <thead>
                  <tr>
                    <th>S.N</th>
                    <th>KİMLİK NUMARASI</th>
                    <th>UYRUK</th>
                    <th>AD SOYAD</th>
                    <th>DOĞUM TARİHİ</th>
                    <th>YAKALAMA YAPILAN İL</th>
                    <th>MESLEK</th>
                    <th>DURUM</th>
                  </tr>
                </thead>
                <tbody>
                  {sFormuSahisGorunenListe.length === 0 && (
                    <tr>
                      <td colSpan={8} className="sFormuOrta bilgi">Henüz şahıs eklenmedi. Operasyondan veri aktarın veya elle ekleyin.</td>
                    </tr>
                  )}
                  {sFormuSahisGorunenListe.map((s, idx) => {
                    const tckn = sFormuTcknNormalize(s.kimlikNo);
                    const ortakKayitlar = tckn ? sFormuTcknDigerDosyalarIndeksi.get(tckn) || [] : [];
                    return (
                    <tr key={`sformu-sahis-${idx}`}>
                      <td className="sFormuOrta sFormuSayiHucresi">{s.sira || idx + 1}</td>
                      <td className="sFormuSayiHucresi">
                        <div className="sFormuSahisKimlikHucre">
                          <input
                            type="text"
                            value={s.kimlikNo || ""}
                            onChange={(e) => sFormuSahisGuncelle(idx, "kimlikNo", e.target.value)}
                            className="sFormuSayiGiris"
                          />
                          {ortakKayitlar.length > 0 && (
                            <button
                              type="button"
                              className="sFormuSahisOrtakUyari"
                              aria-label="Bu şahıs başka S formu dosyalarında da kayıtlı"
                              title="Başka dosyalardaki adli durumu göster"
                              onClick={() =>
                                setSFormuOrtakSahisDetay({
                                  tckn,
                                  adSoyad: s.adSoyad || "",
                                  kayitlar: ortakKayitlar
                                })
                              }
                            >
                              !
                            </button>
                          )}
                        </div>
                      </td>
                      <td>
                        <input
                          type="text"
                          value={s.uyruk || ""}
                          onChange={(e) => sFormuSahisGuncelle(idx, "uyruk", e.target.value)}
                          style={{ textAlign: "center" }}
                        />
                      </td>
                      <td>
                        <textarea
                          value={s.adSoyad || ""}
                          onChange={(e) => sFormuSahisGuncelle(idx, "adSoyad", e.target.value)}
                          rows={2}
                          style={{ textAlign: "left", resize: "none" }}
                        />
                      </td>
                      <td className="sFormuSayiHucresi">
                        <input
                          type="text"
                          value={tarihNoktayaCevir(s.dogumTarihi || "")}
                          placeholder="GG.AA.YYYY"
                          onChange={(e) => sFormuSahisGuncelle(idx, "dogumTarihi", tarihNoktayaCevir(e.target.value))}
                          className="sFormuSayiGiris"
                        />
                      </td>
                      <td>
                        <input
                          type="text"
                          value={s.yakalamaYapilanIl || ""}
                          onChange={(e) => sFormuSahisGuncelle(idx, "yakalamaYapilanIl", e.target.value)}
                        />
                      </td>
                      <td>
                        <textarea
                          value={s.meslek || ""}
                          onChange={(e) => sFormuSahisGuncelle(idx, "meslek", e.target.value)}
                          rows={2}
                          style={{ textAlign: "center", resize: "none" }}
                          spellCheck={false}
                        />
                      </td>
                      <td>
                        <textarea
                          value={s.durum || ""}
                          onChange={(e) => sFormuSahisGuncelle(idx, "durum", e.target.value)}
                          rows={2}
                          style={{ textAlign: "center", resize: "none" }}
                          spellCheck={false}
                        />
                      </td>
                    </tr>
                    );
                  })}
                </tbody>
              </table>

              <div className="sFormuOzetWordPaketi">
                <div className="sFormuOzetWordKutu">
                    <div
                      id="sFormuOzetMetni"
                      ref={sFormuOzetEditorRef}
                      className="sFormuOzetEditorWord"
                      contentEditable
                      role="textbox"
                      aria-multiline="true"
                      aria-label="Soruşturma özeti metni"
                      data-placeholder="Soruşturma özeti metni. Word'den yapıştırınca kalın ve italik korunur. «Arz ederim.» aşağıda sabit gösterilir."
                      spellCheck={false}
                      onInput={(e) => {
                        const html = sFormuOzetHtmlTemizle(e.currentTarget.innerHTML);
                        sFormuOzetSonKayitliRef.current = html;
                        sFormuAlaniGuncelle("ozetMetni", html);
                      }}
                      onPaste={(e) => {
                        e.preventDefault();
                        const clipHtml = e.clipboardData.getData("text/html");
                        const clipPlain = e.clipboardData.getData("text/plain");
                        const eklenecek = clipHtml?.trim()
                          ? sFormuOzetWordHtmldenTemizle(clipHtml)
                          : sFormuOzetDuzMetindenHtml(clipPlain);
                        sFormuOzetPasteIcerikEkle(e.currentTarget, eklenecek);
                        const html = sFormuOzetHtmlTemizle(e.currentTarget.innerHTML);
                        sFormuOzetSonKayitliRef.current = html;
                        sFormuAlaniGuncelle("ozetMetni", html);
                      }}
                    />
                    <p className="sFormuArzWord">Arz ederim.</p>
                  <div className="sFormuDuzenleyenWord">
                    <div className="sFormuImzaSade">
                      <input
                        id="sFormuDuzenleyenAd"
                        type="text"
                        aria-label="Düzenleyen ad soyad"
                        value={aktifSFormu.duzenleyenAdSoyad}
                        onChange={(e) => sFormuAlaniGuncelle("duzenleyenAdSoyad", e.target.value)}
                      />
                      <input
                        id="sFormuDuzenleyenUnvan"
                        type="text"
                        aria-label="Düzenleyen unvan"
                        value={aktifSFormu.duzenleyenUnvani}
                        placeholder="Örn: Siber Suçlarla Mücadele Şube Müdür V."
                        onChange={(e) => sFormuAlaniGuncelle("duzenleyenUnvani", e.target.value)}
                      />
                      <input
                        id="sFormuDuzenleyenRutbe"
                        type="text"
                        aria-label="Düzenleyen rütbe"
                        value={aktifSFormu.duzenleyenBirim}
                        placeholder="Örn: Başkomiser"
                        onChange={(e) => sFormuAlaniGuncelle("duzenleyenBirim", e.target.value)}
                      />
                    </div>
                  </div>
                </div>

                <div className="sFormuOnayWordDis">
                  <div className="sFormuOnayTekCizgi sFormuOnayTekCizgiSol">
                    <input
                      id="sFormuOnayTarih"
                      type="text"
                      readOnly
                      tabIndex={-1}
                      aria-label="Onay tarihi (matbuu)"
                      title="Matbuu sabit metin"
                      value={S_FORMU_ONAY_TARIH_MATBUU}
                      className="sFormuOnayTarihMatbuu"
                    />
                    <input
                      id="sFormuOnayUnvan"
                      type="text"
                      aria-label="Onay unvanı"
                      value={aktifSFormu.onaylayanUnvani}
                      placeholder="P.M."
                      onChange={(e) => sFormuAlaniGuncelle("onaylayanUnvani", e.target.value)}
                    />
                    <input
                      id="sFormuOnayAd"
                      type="text"
                      aria-label="Onay ad soyad"
                      value={aktifSFormu.onaylayanAdSoyad}
                      placeholder="Ad Soyad"
                      onChange={(e) => sFormuAlaniGuncelle("onaylayanAdSoyad", e.target.value)}
                    />
                  </div>
                </div>
              </div>

              <div className="sFormuAltAksiyon">
                <button
                  type="button"
                  onClick={sFormuKaydet}
                  disabled={!seciliSFormuId || sFormuOrnekFormuMu(seciliSFormuId)}
                >
                  KAYDET
                </button>
                <button type="button" onClick={sFormuFarkliKaydet}>
                  FARKLI KAYDET
                </button>
                <button type="button" onClick={sFormuWordIndir}>WORD İNDİR</button>
                <button type="button" onClick={sFormuPdfIndir}>PDF İNDİR</button>
              </div>
            </div>
          </section>
        )}

        {aktifMenu === "sema_olustur" && (
          <section className="kart ikiKolon">
            <div>
              <h2>Şema Oluştur</h2>
              <p>Excel yükleyerek kayıt bazlı form üretim akıını buradan yönetin.</p>
              <label className="etiket" htmlFor="excel">
                Excel dosyası yükle
              </label>
              <input id="excel" type="file" accept=".xlsx,.xls" onChange={handleExcelUpload} />
              {excelFileName && <p className="bilgi">Yüklenen dosya: {excelFileName}</p>}
              <div className="alanlar">
                {ZORUNLU_ALANLAR.map((alan) => (
                  <span key={alan} className={headers.includes(alan) ? "etiketAlan tamam" : "etiketAlan eksik"}>
                    {alan}
                  </span>
                ))}
              </div>
              {eksikAlanlar.length > 0 && <p className="uyari">Eksik kolonlar: {eksikAlanlar.join(", ")}</p>}
            </div>
            <div>
              <h3>Kayıtlar ({rows.length})</h3>
              <div className="kayitlar">
                {rows.length === 0 && <p className="bilgi">Kayıt listesi için Excel yükleyin.</p>}
                {rows.map((row, index) => (
                  <button
                    key={index}
                    type="button"
                    className={onizlemeGuvenliIndeks === index ? "kayit aktif" : "kayit"}
                    onClick={() => setOnizlemeIndeks(index)}
                  >
                    {index + 1}. {matbuuAdSoyad(row) || row.ad_soyad || "Adsız Kayıt"}
                  </button>
                ))}
              </div>
              {seciliKayit && (
                <pre className="onizleme">{JSON.stringify(seciliKayit, null, 2)}</pre>
              )}
            </div>
          </section>
        )}

        {aktifMenu === "destek" && (
          <Suspense fallback={<ModulYukleniyor modulAdi="Otel Birlikteliği Analizi" />}>
            <OtelBirliktelikAnalizi />
          </Suspense>
        )}

        {aktifMenu === "word_excel_aktarim" && (
          <Suspense fallback={<ModulYukleniyor modulAdi="Word'den Excel'e Aktarım Modülü" />}>
            <WordExcelAktarim />
          </Suspense>
        )}

        {aktifMenu === "pdf_kisi_karti" && (
          <div className="pdfKisiKartiSayfasi">
            <Suspense fallback={<ModulYukleniyor modulAdi="PDF'den Kişi Kartı Oluşturucu" />}>
              <PdfKisiKartiModal />
            </Suspense>
          </div>
        )}

        {aktifMenu === "ncmec_rapor" && (
          <Suspense fallback={<ModulYukleniyor modulAdi="NCMEC Rapor Analiz Modülü" />}>
            <NcmecRaporAnaliz />
          </Suspense>
        )}



        {aktifMenu === "baglanti_analizi" && (
          <section className="kart genelIstatistikKart">
            <h2>Genel İstatistik</h2>
            <p className="bilgi genelIstatistikExcelBilgi">
              Excel başlıkları şablondaki adlarla birebir olmasa da yakın yazımlar otomatik eşlenir.
              Aynı soruşturma numarası varsa satır güncellenir; ilçe önekli soruşturma numaraları olduğu gibi korunur.
              Yüklenen Excel satırları bu tarayıcıda saklanır; sayfayı yenilediğinizde tablo aynı kalır.
              Kalıcı birleştirme için YÜKLENEN EXCELİ KAYDET DİĞER VERİLERE DAHİL ET düğmesine basın.
            </p>
            <div className="genelIstatistikKutu genelIstatistikKutuIzgarasi">
              <section className="genelIstatistikAramaPaneli" aria-labelledby="genelIstatistikAramaBaslik">
                <div className="genelIstatistikAramaPaneliBaslik">
                  <div className="genelIstatistikAramaPaneliBaslikSol">
                    <h3 id="genelIstatistikAramaBaslik">ARAMA</h3>
                    <p className="genelIstatistikAramaOzet">
                      {genelIstatistikTabloSatirlari.length} / {genelIstatistikGosterimSatirlari.length} satır
                      {genelIstatistikAktifFiltreSayisi > 0
                        ? ` · ${genelIstatistikAktifFiltreSayisi} kolon filtresi`
                        : ""}
                    </p>
                  </div>
                  <button
                    type="button"
                    className="genelIstatistikAramaTemizleDugmesi"
                    onClick={genelIstatistikAramaFiltresiniTemizle}
                    disabled={!genelIstatistikAramaFiltresiAktif}
                  >
                    Temizle
                  </button>
                </div>
                <div className="genelIstatistikAramaFormIzgarasi">
                  <label className="genelIstatistikAramaEtiket">
                    <span>BAŞLANGIÇ</span>
                    <input
                      type="date"
                      value={genelIstatistikAramaFiltresi.tarihBaslangic}
                      onChange={(olay) =>
                        genelIstatistikAramaAlaniniGuncelle("tarihBaslangic", olay.target.value)
                      }
                    />
                  </label>
                  <label className="genelIstatistikAramaEtiket">
                    <span>BİTİŞ</span>
                    <input
                      type="date"
                      value={genelIstatistikAramaFiltresi.tarihBitis}
                      onChange={(olay) =>
                        genelIstatistikAramaAlaniniGuncelle("tarihBitis", olay.target.value)
                      }
                    />
                  </label>
                  <label className="genelIstatistikAramaEtiket">
                    <span>YIL</span>
                    <select
                      value={genelIstatistikAramaFiltresi.yil}
                      onChange={(olay) => genelIstatistikAramaAlaniniGuncelle("yil", olay.target.value)}
                    >
                      <option value="">Tümü</option>
                      {genelIstatistikAramaYilSecenekleri.map((yil) => (
                        <option key={yil} value={String(yil)}>
                          {yil}
                        </option>
                      ))}
                    </select>
                  </label>
                  <label className="genelIstatistikAramaEtiket">
                    <span>SORUŞTURMA NO</span>
                    <input
                      type="search"
                      value={genelIstatistikAramaFiltresi.sorusturmaNo}
                      onChange={(olay) =>
                        genelIstatistikAramaAlaniniGuncelle("sorusturmaNo", olay.target.value)
                      }
                      placeholder="Numara"
                    />
                  </label>
                  <label className="genelIstatistikAramaEtiket genelIstatistikAramaEtiket--genis">
                    <span>İSTATİSTİĞE DAHİL BÜRO</span>
                    <select
                      value={genelIstatistikAramaFiltresi.istatistigeDahilBuro}
                      onChange={(olay) =>
                        genelIstatistikAramaAlaniniGuncelle("istatistigeDahilBuro", olay.target.value)
                      }
                    >
                      <option value="">Tümü</option>
                      {genelIstatistikAramaBuroSecenekleri.map((buro) => (
                        <option key={buro} value={buro}>
                          {buro}
                        </option>
                      ))}
                    </select>
                  </label>
                  <label className="genelIstatistikAramaEtiket">
                    <span>SUÇ NO</span>
                    <input
                      type="search"
                      value={genelIstatistikAramaFiltresi.sucNo}
                      onChange={(olay) => genelIstatistikAramaAlaniniGuncelle("sucNo", olay.target.value)}
                      placeholder="Numara"
                    />
                  </label>
                  <label className="genelIstatistikAramaEtiket">
                    <span>TCK 135 UYGULANMA DURUMU</span>
                    <select
                      value={genelIstatistikAramaFiltresi.tck135UygulanmaDurumu}
                      onChange={(olay) =>
                        genelIstatistikAramaAlaniniGuncelle("tck135UygulanmaDurumu", olay.target.value)
                      }
                    >
                      <option value="">Tümü</option>
                      <option value="evet">Evet</option>
                      <option value="hayir">Hayır</option>
                    </select>
                  </label>
                </div>
              </section>
              <section className="genelIstatistikOzetPaneli" aria-labelledby="genelIstatistikOzetBaslik">
                <div className="genelIstatistikOzetPaneliBaslik">
                  <h3 id="genelIstatistikOzetBaslik">İSTATİSTİK ÖZETİ</h3>
                  <span className="genelIstatistikOzetPaneliRozet">
                    GERÇEKLEŞEN OPERASYON SAYISI:
                    <strong style={{ marginLeft: "6px", fontSize: "16px", color: "#fff", textShadow: "0 2px 4px rgba(0,0,0,0.3)" }}>
                      {genelIstatistikTabloSatirlari.length}
                    </strong>
                  </span>
                </div>
                <p className="genelIstatistikOzetAciklama">
                  Tablodaki eşleşen satırların toplamıdır.
                </p>
                <div className="genelIstatistikOzetDurumKartlari">
                  {GENEL_ISTATISTIK_OZET_METRIKLERI.map((metrik) => (
                    <article
                      key={metrik.anahtar}
                      className="genelIstatistikOzetDurumKart"
                      style={genelIstatistikOzetMetrikStili(metrik.anahtar)}
                    >
                      <span className="genelIstatistikOzetDurumKartEtiket">
                        {metrik.satirlar.map((satir) => (
                          <span key={satir}>{satir}</span>
                        ))}
                      </span>
                      <strong>
                        {genelIstatistikOzetSayilari[metrik.anahtar].toLocaleString("tr-TR")}
                      </strong>
                    </article>
                  ))}
                </div>
              </section>
            </div>

            <div className="genelIstatistikUstBar genelIstatistikTabloAracCubugu">
              <button type="button" onClick={genelIstatistikTabloExcelIndirTikla}>
                TABLOYU EXCEL İNDİR
              </button>
              <button type="button" onClick={genelIstatistikExcelSablonIndir}>
                EXCEL ŞABLON İNDİR
              </button>
              <button
                type="button"
                onClick={() => genelIstatistikExcelInputRef.current?.click()}
                disabled={!yetkiVarMi("genelIstatistikDuzenle")}
                className={!yetkiVarMi("genelIstatistikDuzenle") ? "adminGereklidir" : undefined}
                title={!yetkiVarMi("genelIstatistikDuzenle") ? "Bu işlem için yetki gereklidir" : undefined}
              >
                EXCEL YÜKLE
              </button>
              <button
                type="button"
                onClick={genelIstatistikExceliDigerVerilereKaydet}
                disabled={genelIstatistikExcelSatirlari.length === 0 || !yetkiVarMi("genelIstatistikDuzenle")}
                className={!yetkiVarMi("genelIstatistikDuzenle") ? "adminGereklidir" : undefined}
                title={!yetkiVarMi("genelIstatistikDuzenle") ? "Bu işlem için yetki gereklidir" : undefined}
              >
                YÜKLENEN EXCELİ KAYDET DİĞER VERİLERE DAHİL ET
              </button>
              <button
                type="button"
                onClick={genelIstatistikOnbellegiTemizle}
                title="Sadece bu tarayıcının önbelleğini temizler ve sunucudan en güncel halini yeniden çeker."
                style={{ background: "#fef2f2", color: "#b91c1c", borderColor: "#fecaca" }}
              >
                ÖNBELLEĞİ TEMİZLE
              </button>
              <button
                type="button"
                onClick={() => genelIstatistikPdfInputRef.current?.click()}
                disabled={sFormuPdfArsivYukleniyor || !yetkiVarMi("genelIstatistikDuzenle")}
                className={!yetkiVarMi("genelIstatistikDuzenle") ? "adminGereklidir" : undefined}
                title={!yetkiVarMi("genelIstatistikDuzenle") ? "Bu işlem için yetki gereklidir" : undefined}
              >
                {sFormuPdfArsivYukleniyor ? "PDF İŞLENİYOR…" : "PDF YÜKLE"}
              </button>
              <button
                type="button"
                onClick={genelIstatistikYeniTekilKayitAc}
                disabled={!yetkiVarMi("genelIstatistikDuzenle")}
                className={!yetkiVarMi("genelIstatistikDuzenle") ? "adminGereklidir" : undefined}
                title={!yetkiVarMi("genelIstatistikDuzenle") ? "Bu işlem için yetki gereklidir" : undefined}
              >
                YENİ TEKİL KAYIT EKLE
              </button>
              {genelIstatistikExcelSatirlari.length > 0 && (
                <button
                  type="button"
                  onClick={genelIstatistikExcelVerisiniTemizle}
                  disabled={!yetkiVarMi("genelIstatistikDuzenle")}
                  className={!yetkiVarMi("genelIstatistikDuzenle") ? "adminGereklidir" : undefined}
                  title={!yetkiVarMi("genelIstatistikDuzenle") ? "Bu işlem için yetki gereklidir" : undefined}
                >
                  EXCEL VERİSİNİ TEMİZLE
                </button>
              )}
              {((genelIstatistikTabloSiralama && (genelIstatistikTabloSiralama.kolon !== "OPERASYON TARİHİ" || genelIstatistikTabloSiralama.yon !== "desc")) ||
                genelIstatistikAktifFiltreSayisi > 0 ||
                genelIstatistikAramaFiltresiAktif) && (
                <button type="button" onClick={genelIstatistikTabloSiralamaVeFiltreyiSifirla}>
                  SIRALAMA VE FİLTREYİ SIFIRLA
                </button>
              )}
              <input
                ref={genelIstatistikExcelInputRef}
                type="file"
                accept=".xlsx,.xls"
                onChange={handleGenelIstatistikExcelYukle}
                style={{ display: "none" }}
              />
              <input
                ref={genelIstatistikPdfInputRef}
                type="file"
                accept="application/pdf,.pdf"
                multiple
                onChange={sFormuPdfArsiveYukle}
                style={{ display: "none" }}
              />
              {sFormuBelgeArsivDurum && <span className="bilgi">{sFormuBelgeArsivDurum}</span>}
            </div>

            <div className="genelIstatistikTabloDis">
              <table className="genelIstatistikTablo">
                <colgroup>
                  <col data-kolon={GENEL_ISTATISTIK_TABLO_ISLEM_KOLONU} />
                  {GENEL_ISTATISTIK_KOLONLARI.map((kolon) => (
                    <col key={kolon} data-kolon={kolon} />
                  ))}
                </colgroup>
                <thead>
                  <tr>
                    <th data-kolon={GENEL_ISTATISTIK_TABLO_ISLEM_KOLONU} className="genelIstatistikTabloIslemBaslik">
                      İŞLEM
                    </th>
                    {GENEL_ISTATISTIK_KOLONLARI.map((kolon) => {
                      const siralamaAktif = genelIstatistikTabloSiralama?.kolon === kolon;
                      const filtreAktif = genelIstatistikKolonFiltreAktifMi(
                        kolon,
                        genelIstatistikKolonFiltreleri,
                        genelIstatistikKolonBenzersizDegerHaritasi[kolon] || []
                      );
                      return (
                        <th
                          key={kolon}
                          data-kolon={kolon}
                          className={genelIstatistikTabloBaslikSinifi(
                            kolon,
                            genelIstatistikTabloSiralama,
                            filtreAktif
                          )}
                          aria-sort={
                            siralamaAktif
                              ? genelIstatistikTabloSiralama?.yon === "desc"
                                ? "descending"
                                : "ascending"
                              : "none"
                          }
                        >
                          <button
                            type="button"
                            className="genelIstatistikTabloBaslikDugmesi"
                            data-genel-istatistik-filtre-baslik={kolon}
                            onClick={() => genelIstatistikKolonBaslikSirala(kolon)}
                            onContextMenu={(olay) => {
                              olay.preventDefault();
                              genelIstatistikFiltreMenuAc(kolon, olay);
                            }}
                            aria-label={`${genelIstatistikTabloBaslikMetni(kolon)} — sıralamak için tıklayın, filtre için sağ tıklayın`}
                            title={`${genelIstatistikTabloBaslikMetni(kolon)} — sıralamak için tıklayın, filtre için sağ tıklayın`}
                          >
                            {genelIstatistikTabloBaslikIcerigi(kolon)}
                          </button>
                        </th>
                      );
                    })}
                  </tr>
                </thead>
                <tbody>
                  {genelIstatistikGosterimSatirlari.length === 0 ? (
                    <tr>
                      <td colSpan={GENEL_ISTATISTIK_KOLONLARI.length + 1} className="genelIstatistikTabloBos">
                        Kayıt yok
                      </td>
                    </tr>
                  ) : genelIstatistikTabloSatirlari.length === 0 ? (
                    <tr>
                      <td colSpan={GENEL_ISTATISTIK_KOLONLARI.length + 1} className="genelIstatistikTabloBos">
                        Filtreye uyan kayıt yok
                      </td>
                    </tr>
                  ) : (
                    genelIstatistikTabloSatirlari.map(({ satir }, satirIdx) => {
                      const silinemez = genelIstatistikSatirSilinemezMi(satir);
                      return (
                      <tr
                        key={`${satir.id}-${satirIdx}`}
                        className={satirIdx % 2 === 1 ? "genelIstatistikTabloSatir--cift" : undefined}
                      >
                        <td
                          data-kolon={GENEL_ISTATISTIK_TABLO_ISLEM_KOLONU}
                          className="genelIstatistikTabloIslemHucre"
                        >
                          <div className="genelIstatistikTabloIslemDugmeleri">
                            <button
                              type="button"
                              className="genelIstatistikTabloIslemDugmesi genelIstatistikTabloIslemDugmesi--duzenle"
                              onClick={() => genelIstatistikTabloSatirDuzenlemeyiAc(satir)}
                              aria-label="Düzenle"
                            >
                              <svg viewBox="0 0 16 16" aria-hidden="true" focusable="false">
                                <path d="M11.3 2.3a1.1 1.1 0 0 1 1.6 0l.8.8a1.1 1.1 0 0 1 0 1.6l-6.4 6.4-2.2.4.4-2.2 6.4-6.4Z" />
                                <path d="M2.5 12.5h11" />
                              </svg>
                              <span className="genelIstatistikTabloIslemIpuclugu">Düzenle</span>
                            </button>
                            <button
                              type="button"
                              className="genelIstatistikTabloIslemDugmesi genelIstatistikTabloIslemDugmesi--sil"
                              onClick={() => genelIstatistikTabloSatirSil(satir)}
                              title={
                                silinemez
                                  ? "Korumalı satır — (onay istenir)"
                                  : "Satırı sil"
                              }
                              aria-label="Sil"
                            >
                              <svg viewBox="0 0 16 16" aria-hidden="true" focusable="false">
                                <path d="M3.5 4.5h9" />
                                <path d="M6.2 4.5V3.4a.9.9 0 0 1 .9-.9h1.8a.9.9 0 0 1 .9.9v1.1" />
                                <path d="M5.3 4.5l.4 8.1a.9.9 0 0 0 .9.9h3.8a.9.9 0 0 0 .9-.9l.4-8.1" />
                              </svg>
                              <span className="genelIstatistikTabloIslemIpuclugu">Sil</span>
                            </button>
                          </div>
                        </td>
                        {GENEL_ISTATISTIK_KOLONLARI.map((kolon) => {
                          const deger = genelIstatistikTabloHucreDegeri(kolon, satir, satirIdx);
                          const metinDeger = deger == null ? "" : String(deger);
                          const hucreIcerigi =
                            kolon === "SUÇ MADDESİ"
                              ? genelIstatistikSucMaddesiTabloIcerigi(satir.sucMaddesi ?? "")
                              : deger;
                          return (
                            <td
                              key={kolon}
                              data-kolon={kolon}
                              className={genelIstatistikTabloHucreSinifi(kolon)}
                              title={metinDeger}
                            >
                              {hucreIcerigi}
                            </td>
                          );
                        })}
                      </tr>
                      );
                    })
                  )}
                </tbody>
              </table>
            </div>
            {genelIstatistikAcikFiltreKolon &&
              genelIstatistikFiltreMenuTaslak &&
              genelIstatistikFiltreMenuKonum && (
                <div
                  className="genelIstatistikTabloFiltreMenu"
                  data-genel-istatistik-filtre-menu="1"
                  role="dialog"
                  aria-label={`${genelIstatistikTabloBaslikMetni(genelIstatistikAcikFiltreKolon)} filtre menüsü`}
                  style={{
                    top: genelIstatistikFiltreMenuKonum.top,
                    left: genelIstatistikFiltreMenuKonum.left,
                    minWidth: genelIstatistikFiltreMenuKonum.minWidth
                  }}
                >
                  <div className="genelIstatistikTabloFiltreMenuBaslik">
                    {genelIstatistikTabloBaslikMetni(genelIstatistikAcikFiltreKolon)}
                  </div>
                  <div className="genelIstatistikTabloFiltreMenuSirala">
                    <button
                      type="button"
                      onClick={() =>
                        genelIstatistikKolonSiralaVeMenuKapat(genelIstatistikAcikFiltreKolon, "asc")
                      }
                    >
                      {genelIstatistikSiralamaArtanMetin(genelIstatistikAcikFiltreKolon)}
                    </button>
                    <button
                      type="button"
                      onClick={() =>
                        genelIstatistikKolonSiralaVeMenuKapat(genelIstatistikAcikFiltreKolon, "desc")
                      }
                    >
                      {genelIstatistikSiralamaAzalanMetin(genelIstatistikAcikFiltreKolon)}
                    </button>
                  </div>
                  <div className="genelIstatistikTabloFiltreMenuGovde">
                    <input
                    type="search"
                    className="genelIstatistikTabloFiltreMenuArama"
                    value={genelIstatistikFiltreMenuTaslak.arama}
                    onChange={(olay) => genelIstatistikFiltreMenuAramaDegistir(olay.target.value)}
                    placeholder="Ara"
                    aria-label={`${genelIstatistikTabloBaslikMetni(genelIstatistikAcikFiltreKolon)} değerlerinde ara`}
                  />
                  <label className="genelIstatistikTabloFiltreMenuTumunuSec">
                    <input
                      type="checkbox"
                      checked={genelIstatistikAcikFiltreTumunuSecili}
                      ref={(girdi) => {
                        if (girdi) {
                          girdi.indeterminate =
                            !genelIstatistikAcikFiltreTumunuSecili && !genelIstatistikAcikFiltreHicbiriSecili;
                        }
                      }}
                      onChange={(olay) => genelIstatistikFiltreMenuTumunuSec(olay.target.checked)}
                    />
                    <span>Tümünü seç</span>
                  </label>
                  <div className="genelIstatistikTabloFiltreMenuListe">
                    {genelIstatistikAcikFiltreMenuGorunenDegerler.length === 0 ? (
                      <p className="genelIstatistikTabloFiltreMenuBos">Eşleşen değer yok</p>
                    ) : (
                      genelIstatistikAcikFiltreMenuGorunenDegerler.map((deger) => (
                        <label key={deger} className="genelIstatistikTabloFiltreMenuSecenek">
                          <input
                            type="checkbox"
                            checked={genelIstatistikAcikFiltreSecimSet.has(deger)}
                            onChange={(olay) =>
                              genelIstatistikFiltreMenuSecimDegistir(deger, olay.target.checked)
                            }
                          />
                          <span title={deger}>{deger}</span>
                        </label>
                      ))
                    )}
                  </div>
                  </div>
                  <div className="genelIstatistikTabloFiltreMenuAlt">
                    <button type="button" onClick={genelIstatistikFiltreMenuTemizle}>
                      Filtreyi temizle
                    </button>
                    <button type="button" onClick={genelIstatistikFiltreMenuUygula}>
                      Tamam
                    </button>
                  </div>
                </div>
              )}
          </section>
        )}
      </main>

      {surumNotuAcik && (
        <div
          className="belgeArsivModalArka"
          role="presentation"
          onClick={() => setSurumNotuAcik(false)}
        >
          <div
            className="belgeArsivModal surumNotuModal"
            role="dialog"
            aria-modal="true"
            aria-labelledby="surumNotuBaslik"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="belgeArsivModalBaslik">
              <h3 id="surumNotuBaslik">Sürüm {UYGULAMA_SURUM_NOTLARI.surum}</h3>
              <p className="bilgi">Son güncellemeler · {UYGULAMA_SURUM_NOTLARI.tarih}</p>
            </div>
            <div className="belgeArsivModalGovde surumNotuGovde">
              <ul className="surumNotuListe">
                {UYGULAMA_SURUM_NOTLARI.maddeler.map((madde) => (
                  <li key={madde}>{madde}</li>
                ))}
              </ul>
            </div>
            <div className="belgeArsivModalAlt">
              <button type="button" onClick={() => setSurumNotuAcik(false)}>
                Kapat
              </button>
            </div>
          </div>
        </div>
      )}

      {/* ── Disk Deposu ve Yedekleme Durumu Modalı ──────────────────── */}
      {diskDepoModalAcik && (
        <div
          className="belgeArsivModalArka"
          role="presentation"
          onClick={() => setDiskDepoModalAcik(false)}
        >
          <div
            className="belgeArsivModal"
            style={{ maxWidth: 680, width: "95%" }}
            role="dialog"
            aria-modal="true"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="belgeArsivModalBaslik">
              <h3>💾 Kalıcı Disk Deposu ve Veri Güvenliği</h3>
              <p className="bilgi">
                Tüm kayıtlarınız tarayıcı hafızasına bağımlı kalmadan bilgisayarınızın sabit diskinde (data/veritabani.json) saklanır.
              </p>
            </div>
            <div className="belgeArsivModalGovde" style={{ padding: "16px 20px" }}>
              <div style={{ background: "#f0fdf4", border: "1px solid #bbf7d0", borderRadius: 8, padding: "12px 16px", marginBottom: 16 }}>
                <div style={{ display: "flex", alignItems: "center", gap: 8, color: "#166534", fontWeight: 700, fontSize: 14 }}>
                  <span>🛡️ Veri Kaybı Riski Önlenmiştir</span>
                </div>
                <p style={{ margin: "6px 0 0 0", fontSize: 12.5, color: "#15803d", lineHeight: 1.5 }}>
                  Tarayıcınızın geçmişi, çerezleri veya önbelleği temizlense dahi verileriniz bilgisayar diskinde güvendedir.
                  Ayrıca tarayıcıların 5MB olan yerel hafıza sınırı (Quota Limit) bellek ve IndexedDB destekli sınırsız depolama katmanıyla tamamen aşılmıştır.
                </p>
              </div>

              {diskDepoYukleniyor && <p style={{ color: "#0284c7" }}>Disk durumu kontrol ediliyor...</p>}

              {diskDepoDurum && (
                <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 10, marginBottom: 16 }}>
                  <div style={{ background: "#f8fafc", padding: "10px 12px", borderRadius: 6, border: "1px solid #e2e8f0" }}>
                    <div style={{ fontSize: 11, color: "#64748b", textTransform: "uppercase", fontWeight: 700 }}>Disk Veritabanı Dosyası</div>
                    <div style={{ fontSize: 13, fontWeight: 700, color: "#1e293b", marginTop: 2, wordBreak: "break-all" }}>
                      data/veritabani.json
                    </div>
                    <div style={{ fontSize: 11, color: "#059669", marginTop: 4 }}>
                      Boyut: {diskDepoDurum.veritabaniBoyutKb || 0} KB · {diskDepoDurum.anahtarSayisi || 0} Anahtar Modülü
                    </div>
                  </div>

                  <div style={{ background: "#f8fafc", padding: "10px 12px", borderRadius: 6, border: "1px solid #e2e8f0" }}>
                    <div style={{ fontSize: 11, color: "#64748b", textTransform: "uppercase", fontWeight: 700 }}>Otomatik Dönen Yedekler</div>
                    <div style={{ fontSize: 13, fontWeight: 700, color: "#1e293b", marginTop: 2 }}>
                      {diskDepoDurum.yedekSayisi || 0} adet yedek dosyası mevcut
                    </div>
                    <div style={{ fontSize: 11, color: "#64748b", marginTop: 4 }}>
                      Konum: data/yedekler/
                    </div>
                  </div>
                </div>
              )}

              <div style={{ borderTop: "1px solid #e2e8f0", paddingTop: 14, display: "flex", flexWrap: "wrap", gap: 10, alignItems: "center" }}>
                <a
                  href="/api/yedek-indir"
                  className="vurgulu"
                  style={{ display: "inline-flex", alignItems: "center", gap: 6, textDecoration: "none", padding: "8px 14px", borderRadius: 6, fontSize: 13, fontWeight: 700 }}
                  download
                >
                  📥 Tam Disk Yedeğini İndir (.json)
                </a>

                <input
                  ref={diskYedekInputRef}
                  type="file"
                  accept=".json"
                  style={{ display: "none" }}
                  onChange={diskYedekYukle}
                />
                <button
                  type="button"
                  style={{ background: "#475569", color: "#fff", border: "none", padding: "8px 14px", borderRadius: 6, fontSize: 13, fontWeight: 700, cursor: "pointer" }}
                  onClick={() => diskYedekInputRef.current?.click()}
                >
                  📤 Yedekten Geri Yükle
                </button>

                <button
                  type="button"
                  style={{ background: "#0284c7", color: "#fff", border: "none", padding: "8px 14px", borderRadius: 6, fontSize: 13, fontWeight: 700, cursor: "pointer", marginLeft: "auto" }}
                  onClick={diskDepoDurumuGetir}
                >
                  🔄 Yenile
                </button>
              </div>
            </div>
            <div className="belgeArsivModalAlt">
              <button type="button" onClick={() => setDiskDepoModalAcik(false)}>
                Kapat
              </button>
            </div>
          </div>
        </div>
      )}

      {surumKontrolAcik && (
        <div
          className="belgeArsivModalArka"
          role="presentation"
          onClick={() => setSurumKontrolAcik(false)}
        >
          <div
            className="belgeArsivModal surumGuncellemeModal"
            role="dialog"
            aria-modal="true"
            aria-labelledby="surumGuncellemeBaslik"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="belgeArsivModalBaslik">
              <h3 id="surumGuncellemeBaslik">Sürüm Güncelleme Paneli</h3>
              <p className="bilgi">
                Ana bilgisayar (sunucu) ile sürüm durumunun kontrolü ve güncellemesi.
              </p>
            </div>
            <div className="belgeArsivModalGovde surumGuncellemeGovde">
              <div className="surumGuncellemeKartlari">
                <div className="surumGuncellemeKart">
                  <div className="surumGuncellemeKartBaslik">Mevcut Sürümünüz</div>
                  <div className="surumGuncellemeKartDeger">{UYGULAMA_SURUMU}</div>
                </div>
                <div className="surumGuncellemeKart">
                  <div className="surumGuncellemeKartBaslik">Sunucu Sürümü</div>
                  <div className="surumGuncellemeKartDeger">
                    {surumKontrolYukleniyor ? (
                      <span className="surumYaziYukleniyor">Sorgulanıyor...</span>
                    ) : sunucuSurumu === "bagli_degil" || !sunucuSurumu ? (
                      <span className="surumYaziHata">Bağlantı Yok</span>
                    ) : (
                      sunucuSurumu
                    )}
                  </div>
                </div>
              </div>

              {/* Manuel sunucu adresi — iki modlu */}
              <div className="surumManuelAdresAlani">
                <div className="surumManuelAdresBaslik">🔗 Sunucu Adresi</div>

                {!surumAdresDuzenle ? (
                  !manuelSunucuAdresi5181.trim() ? (
                    /* MOD 1-Boş: Adres Tanımlanmamış */
                    <div className="surumManuelAdresBosGosterim">
                      <span className="surumManuelAdresBosMetin">⚠️ Sürüm güncelleme sunucu adresi tanımlanmadı.</span>
                      <button
                        type="button"
                        className="surumAdresTanimlaBtn"
                        onClick={() => {
                          setSurumAdresGecici("");
                          setSurumAdresDuzenle(true);
                        }}
                      >
                        ➕ Adres Tanımla
                      </button>
                    </div>
                  ) : (
                    /* MOD 1-Dolu: Göster + Değiştir butonu */
                    <div className="surumManuelAdresGosterSatir">
                      <code className="surumManuelAdresGosterKod">
                        {(() => {
                          const ham = manuelSunucuAdresi5181.trim();
                          const base = ham.includes(":") ? ham.split(":")[0] : ham;
                          return `http://${base}:5181`;
                        })()}
                      </code>
                      <button
                        type="button"
                        className="surumAdresDegistirBtn"
                        onClick={() => {
                          setSurumAdresGecici(manuelSunucuAdresi5181);
                          setSurumAdresDuzenle(true);
                        }}
                      >
                        ✏️ Değiştir
                      </button>
                    </div>
                  )
                ) : (
                  /* MOD 2: Input + Kaydet / İptal */
                  <div className="surumManuelAdresDuzenleWrap">
                    <input
                      id="surum-manuel-sunucu-adresi"
                      type="text"
                      className="surumManuelAdresInput"
                      placeholder="Örn: 192.168.1.100  veya  192.168.1.100:5181"
                      value={surumAdresGecici}
                      onChange={(e) => setSurumAdresGecici(e.target.value)}
                      onKeyDown={(e) => {
                        if (e.key === "Enter") {
                          const deger = surumAdresGecici.trim();
                          setManuelSunucuAdresi5181(deger);
                          if (deger) localStorage.setItem("tokat_manuel_sunucu_5181", deger);
                          else localStorage.removeItem("tokat_manuel_sunucu_5181");
                          setSurumAdresDuzenle(false);

                          // Senkronizasyonu yeni adres ile yeniden başlat
                          const ad = localStorage.getItem("tokat_sync_kullanici_adi") || "";
                          if (ad.trim()) {
                            syncDurdur();
                            syncBaslatWrapper(ad);
                          }
                        }
                        if (e.key === "Escape") setSurumAdresDuzenle(false);
                      }}
                      autoFocus
                      spellCheck={false}
                      autoComplete="off"
                    />
                    <div className="surumAdresDuzenleButonlar">
                      <button
                        type="button"
                        className="surumAdresKaydetBtn"
                        onClick={() => {
                          const deger = surumAdresGecici.trim();
                          setManuelSunucuAdresi5181(deger);
                          if (deger) localStorage.setItem("tokat_manuel_sunucu_5181", deger);
                          else localStorage.removeItem("tokat_manuel_sunucu_5181");
                          setSurumAdresDuzenle(false);

                          // Senkronizasyonu yeni adres ile yeniden başlat
                          const ad = localStorage.getItem("tokat_sync_kullanici_adi") || "";
                          if (ad.trim()) {
                            syncDurdur();
                            syncBaslatWrapper(ad);
                          }
                        }}
                      >
                        ✅ Kaydet
                      </button>
                      <button
                        type="button"
                        className="surumAdresIptalBtn"
                        onClick={() => setSurumAdresDuzenle(false)}
                      >
                        İptal
                      </button>
                    </div>
                  </div>
                )}
              </div>

              <div className="surumGuncellemeDurumAlani">
                {surumKontrolYukleniyor ? (
                  <div className="surumDurumBilgi surumDurumYukleniyor">
                    <span className="surumSpinner inlineSpinner"></span>
                    <span>Ana bilgisayardan güncel sürüm bilgisi alınıyor...</span>
                  </div>
                ) : sunucuSurumu === "bagli_degil" || !sunucuSurumu ? (
                  <div className="surumDurumBilgi surumDurumHata">
                    <strong>⚠️ Bağlantı Başarısız:</strong> Ana bilgisayardaki senkronizasyon sunucusuna ulaşılamadı.
                    Lütfen ana bilgisayarda <code>Programi-Baslat.bat</code> dosyasının çalıştığından ve ağ bağlantınızın aktif olduğundan emin olun.
                  </div>
                ) : sunucuSurumu === UYGULAMA_SURUMU ? (
                  <div className="surumDurumBilgi surumDurumGuncel">
                    <strong>✅ Uygulamanız Güncel:</strong> En son sürümü ({UYGULAMA_SURUMU}) kullanıyorsunuz. Herhangi bir güncelleme gerekmemektedir.
                  </div>
                ) : (
                  <div className="surumDurumBilgi surumDurumYeni">
                    <strong>🔔 Yeni Sürüm Tespit Edildi:</strong> Sunucuda daha yeni bir sürüm (<code>{sunucuSurumu}</code>) mevcut!
                    <div className="surumGuncellemeDetayAciklama">
                      Güncelleme işlemini tamamlamak için aşağıdaki <strong>"Şimdi Güncelle ve Yenile"</strong> butonuna tıklayabilirsiniz.
                    </div>
                  </div>
                )}
              </div>

              <div className="surumGuncellemeYardimNotu">
                <strong>💡 İstemci Bilgisayarlar İçin Not:</strong> Eğer bu bilgisayar bir istemci (client) ise ve kod/dosya değişikliklerini yerel diskinize kalıcı olarak kopyalamak istiyorsanız, uygulama klasöründeki <code>Guncelle-Ve-Baslat.bat</code> dosyasını çalıştırın.
              </div>

              {/* ── Kısmi Güncelleme Bölümü ── */}
              <div className="surumKismiGuncellemeAlani">
                <div className="surumKismiGuncellemeBaslik">
                  📦 Kısmi Güncelleme — Yalnızca Kaynak Kod
                </div>
                <div className="surumKismiGuncellemeAciklama">
                  Tüm proje yerine yalnızca kaynak kod dosyaları (<code>src/</code>, <code>server/</code>,{" "}
                  <code>public/</code>, <code>package.json</code> vb.) paketlenir.{" "}
                  Kullanıcı verisi (<code>data/</code>) ve bağımlılıklar (<code>node_modules/</code>){" "}
                  dahil <strong>edilmez</strong>. Diğer bilgisayarlara güvenli ve hızlı aktarım için kullanın.
                </div>
                <div className="surumKismiGuncellemeButonlar">
                  <button
                    id="kaynak-kodu-indir-btn"
                    type="button"
                    className="surumKismiIndirBtn"
                    disabled={kaynaKoduYukleniyor}
                    onClick={async () => {
                      setKaynaKoduYukleniyor(true);
                      try {
                        const yanit = await fetch(`${window.location.origin}/kaynak-kodu-paketi`);
                        if (!yanit.ok) throw new Error(`Sunucu hatası: ${yanit.status}`);
                        const blob = await yanit.blob();
                        const url = URL.createObjectURL(blob);
                        const a = document.createElement("a");
                        a.href = url;
                        a.download = `S3BURO-KaynakKod-v${UYGULAMA_SURUMU}.zip`;
                        document.body.appendChild(a);
                        a.click();
                        document.body.removeChild(a);
                        URL.revokeObjectURL(url);
                      } catch (hata) {
                        alert(
                          "Kaynak kod paketi indirilemedi.\n\n" +
                          "Lütfen sunucunun çalıştığından emin olun.\n\n" +
                          "Hata: " + hata.message
                        );
                      } finally {
                        setKaynaKoduYukleniyor(false);
                      }
                    }}
                  >
                    {kaynaKoduYukleniyor ? "Hazırlanıyor..." : "⬇️ Kaynak Kodunu İndir (ZIP)"}
                  </button>

                  <input
                    type="file"
                    accept=".zip"
                    id="kaynaKoduGuncellemeInput"
                    style={{ display: "none" }}
                    onChange={async (e) => {
                      const dosya = e.target.files[0];
                      if (!dosya) return;
                      if (!confirm(
                        `"${dosya.name}" dosyası yüklenecek ve kaynak kod güncellenecektir.\n` +
                        `Yalnızca ZIP içindeki dosyalar uygulanır; diğer dosyalar değiştirilmez.\n\n` +
                        `Onaylıyor musunuz?`
                      )) {
                        e.target.value = "";
                        return;
                      }
                      try {
                        setKaynaKoduYukleniyor(true);
                        const response = await fetch(`${window.location.origin}/manuel-guncelle`, {
                          method: "POST",
                          body: dosya,
                          headers: { "Content-Type": "application/zip" }
                        });
                        const result = await response.json();
                        if (result.success) {
                          alert("Başarılı: " + result.mesaj);
                          window.location.reload(true);
                        } else {
                          alert("Güncelleme başarısız: " + result.mesaj);
                        }
                      } catch (err) {
                        alert("Ağ/Yükleme hatası: " + err.message);
                      } finally {
                        setKaynaKoduYukleniyor(false);
                        e.target.value = "";
                      }
                    }}
                  />
                  <button
                    id="kaynaKoduYukleBtn"
                    type="button"
                    className="surumKismiYukleBtn"
                    disabled={kaynaKoduYukleniyor}
                    onClick={() => document.getElementById("kaynaKoduGuncellemeInput").click()}
                  >
                    {kaynaKoduYukleniyor ? "Yükleniyor..." : "⬆️ Kaynak Kodunu Yükle (ZIP)"}
                  </button>
                </div>
              </div>
            </div>
            <div className="belgeArsivModalAlt">
              <button
                type="button"
                onClick={() => setSurumKontrolAcik(false)}
                className="surumGuncellemeIptalBtn"
              >
                Kapat
              </button>

              <button
                type="button"
                className="surumGuncellemeSorgulaBtn"
                disabled={surumKontrolYukleniyor}
                onClick={() => {
                  setSunucuSurumu(null);
                  setSurumKontrolYukleniyor(true);
                  const gonderildi = syncSurumSorgula();
                  if (!gonderildi) {
                    setSunucuSurumu("bagli_degil");
                    setSurumKontrolYukleniyor(false);
                  }
                }}
              >
                {surumKontrolYukleniyor ? "Sorgulanıyor..." : "Yeniden Sorgula"}
              </button>

              <button
                type="button"
                className={`surumGuncellemePaketIndirBtn ${!yetkiVarMi("surumGuncelle") ? "adminGereklidir" : ""}`}
                disabled={guncellemePaketiYukleniyor || !yetkiVarMi("surumGuncelle")}
                title={!yetkiVarMi("surumGuncelle") ? "Bu işlem için yetki gereklidir" : undefined}
                onClick={async () => {
                  setGuncellemePaketiYukleniyor(true);
                  try {
                    const ham = manuelSunucuAdresi5181.trim();
                    const base5182 = ham
                      ? "http://" + (ham.includes(":") ? ham : ham + ":5182")
                      : `http://${window.location.hostname}:5182`;
                    let yanit;
                    if (syncBagliDurum) {
                      try {
                        yanit = await fetch(base5182 + "/guncelleme-paketi");
                      } catch (fetchErr) {
                        console.warn("Port 5182 baglantisi basarisiz, origin uzerinden deneniyor:", fetchErr.message);
                        yanit = await fetch(window.location.origin + "/guncelleme-paketi");
                      }
                    } else {
                      // WS baglantisi kapaliysa direkt sayfanin acildigi origin'i dene (bekleme suresi 0 olur)
                      yanit = await fetch(window.location.origin + "/guncelleme-paketi");
                    }
                    if (!yanit.ok) {
                      const hataMetni = await yanit.text().catch(() => "");
                      throw new Error(hataMetni || `Sunucu hatası: ${yanit.status}`);
                    }
                    const blob = await yanit.blob();
                    const url = URL.createObjectURL(blob);
                    const a = document.createElement("a");
                    a.href = url;
                    a.download = `S3BURO-Guncelleme-v${UYGULAMA_SURUMU}.zip`;
                    document.body.appendChild(a);
                    a.click();
                    document.body.removeChild(a);
                    URL.revokeObjectURL(url);
                  } catch (hata) {
                    alert(
                      "Güncelleme paketi indirilemedi.\n\n" +
                      "Lütfen 'Programi-Baslat.bat' dosyasının açık ve çalışır durumda olduğundan emin olun.\n\n" +
                      "Hata: " + hata.message
                    );
                  } finally {
                    setGuncellemePaketiYukleniyor(false);
                  }
                }}
              >
                {guncellemePaketiYukleniyor ? "Paketleniyor..." : "Güncelleme Paketini İndir (ZIP)"}
              </button>

              <input
                type="file"
                accept=".zip"
                id="manuelGuncellemeInput"
                style={{ display: "none" }}
                onChange={async (e) => {
                  const dosya = e.target.files[0];
                  if (!dosya) return;
                  if (!confirm(`Dikkat: "${dosya.name}" dosyası sunucuya yüklenecek ve sistem güncellenecektir. Onaylıyor musunuz?`)) {
                    e.target.value = "";
                    return;
                  }

                  try {
                    setGuncellemePaketiYukleniyor(true);
                    // Proxy üzerinden istek: origin/manuel-guncelle → Vite (5181) → sunucu (5182)
                    const response = await fetch(`${window.location.origin}/manuel-guncelle`, {
                      method: "POST",
                      body: dosya,
                      headers: { "Content-Type": "application/zip" }
                    });
                    const result = await response.json();
                    if (result.success) {
                      alert("Başarılı: " + result.mesaj);
                      window.location.reload(true);
                    } else {
                      alert("Güncelleme başarısız: " + result.mesaj);
                    }
                  } catch (err) {
                    alert("Ağ/Yükleme hatası: " + err.message);
                  } finally {
                    setGuncellemePaketiYukleniyor(false);
                    e.target.value = "";
                  }
                }}
              />
              <button
                type="button"
                className={`surumGuncellemeYukleBtn ${!yetkiVarMi("surumGuncelle") ? "adminGereklidir" : ""}`}
                disabled={guncellemePaketiYukleniyor || !yetkiVarMi("surumGuncelle")}
                title={!yetkiVarMi("surumGuncelle") ? "Bu işlem için yetki gereklidir" : undefined}
                onClick={() => document.getElementById("manuelGuncellemeInput").click()}
              >
                {guncellemePaketiYukleniyor ? "Yükleniyor..." : "Güncelleme Yükle (ZIP)"}
              </button>
            </div>
          </div>
        </div>
      )}

      {sFormuYukleSecim && (
        <div
          className="belgeArsivModalArka"
          role="presentation"
          onClick={() => setSFormuYukleSecim(null)}
        >
          <div
            className="belgeArsivModal sFormuYukleSecimModal"
            role="dialog"
            aria-modal="true"
            aria-labelledby="sFormuYukleSecimBaslik"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="belgeArsivModalBaslik">
              <h3 id="sFormuYukleSecimBaslik">S formu yükleme</h3>
              <p className="bilgi">
                Seçili arşiv kaydını nasıl açmak istiyorsunuz?
              </p>
            </div>
            <div className="belgeArsivModalGovde sFormuYukleSecimGovde">
              <p>
                <strong>Ek form:</strong> Aynı operasyon için yeni bir ek S formu oluşturur; başlıkta{" "}
                <span className="sFormuEkEtiket">EK</span> görünür. Kaydettiğinizde arşive yeni kayıt eklenir.
              </p>
              <p>
                <strong>Aynı formu güncelle:</strong> Seçili kaydı forma yükler; düzenleyip <strong>Kaydet</strong>{" "}
                ile mevcut arşiv kaydının üzerine yazarsınız.
              </p>
            </div>
            <div className="belgeArsivModalAlt sFormuYukleSecimAlt">
              <button type="button" onClick={() => setSFormuYukleSecim(null)}>
                İptal
              </button>
              <button type="button" className="sFormuYukleSecimEkBtn" onClick={sFormuYukleSecimEkForm}>
                Ek form olarak aç
              </button>
              <button type="button" className="sFormuYukleSecimGuncelleBtn" onClick={sFormuYukleSecimGuncelle}>
                Aynı formu güncelle
              </button>
            </div>
          </div>
        </div>
      )}

      {sFormuOrtakSahisDetay && (
        <div
          className="belgeArsivModalArka"
          role="presentation"
          onClick={() => setSFormuOrtakSahisDetay(null)}
        >
          <div
            className="belgeArsivModal sFormuOrtakSahisModal"
            role="dialog"
            aria-modal="true"
            aria-labelledby="sFormuOrtakSahisModalBaslik"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="belgeArsivModalBaslik">
              <h3 id="sFormuOrtakSahisModalBaslik">Diğer dosyalardaki adli durum</h3>
              <p className="bilgi">
                TCKN: {sFormuOrtakSahisDetay.tckn}
                {sFormuOrtakSahisDetay.adSoyad ? ` — ${sFormuOrtakSahisDetay.adSoyad}` : ""}
              </p>
            </div>
            <div className="belgeArsivModalGovde sFormuOrtakSahisModalGovde">
              <ul className="sFormuOrtakSahisListe">
                {sFormuOrtakSahisDetay.kayitlar.map((kayit) => (
                  <li key={`${kayit.formId}-${kayit.sorusturmaNo}`} className="sFormuOrtakSahisKayit">
                    <strong>{kayit.sorusturmaNo}</strong>
                    {kayit.formAdi && kayit.formAdi !== kayit.sorusturmaNo ? (
                      <span className="sFormuOrtakSahisFormAdi"> ({kayit.formAdi})</span>
                    ) : null}
                    <span className="sFormuOrtakSahisDurum"> — {kayit.durum}</span>
                  </li>
                ))}
              </ul>
            </div>
            <div className="belgeArsivModalAlt">
              <button type="button" onClick={() => setSFormuOrtakSahisDetay(null)}>
                KAPAT
              </button>
            </div>
          </div>
        </div>
      )}

      {genelIstatistikTabloSatirDuzenleme && (
        <div
          className="belgeArsivModalArka"
          role="presentation"
          onClick={genelIstatistikTabloSatirDuzenlemeyiKapat}
        >
          <div
            className="belgeArsivModal genelIstatistikTabloDuzenlemeModal"
            role="dialog"
            aria-modal="true"
            aria-labelledby="genelIstatistikTabloDuzenlemeBaslik"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="belgeArsivModalBaslik">
              <h3 id="genelIstatistikTabloDuzenlemeBaslik">
                {genelIstatistikTabloSatirDuzenleme.yeniKayit
                  ? "Yeni Tekil Kayıt Ekle"
                  : "Genel İstatistik Satırını Düzenle"}
              </h3>
              <p className="bilgi">
                {genelIstatistikTabloSatirDuzenleme.yeniKayit
                  ? "Soruşturma No zorunludur; tabloda aynı numara varsa kayıt eklenmez (eski veri korunur)."
                  : "Değişiklikleri kaydetmeden önce onay istenir. Soruşturma No veya Operasyon Adı-Kodu zorunludur."}
              </p>
            </div>
            <div className="belgeArsivModalGovde genelIstatistikTabloDuzenlemeModalGovde">
              <div className="belgeArsivAlanlar genelIstatistikTabloDuzenlemeAlanlar">
                {GENEL_ISTATISTIK_TABLO_DUZENLEME_ALANLARI.map((alan) => (
                  <label key={alan.anahtar} className="belgeArsivAlan">
                    <span>{alan.kolon}</span>
                    <input
                      type="text"
                      value={genelIstatistikTabloSatirDuzenleme.taslakSatir?.[alan.anahtar] ?? ""}
                      onChange={(e) =>
                        genelIstatistikTabloTaslakAlaniGuncelle(alan.anahtar, e.target.value)
                      }
                    />
                  </label>
                ))}
              </div>
            </div>
            <div className="belgeArsivModalAlt">
              <button type="button" onClick={genelIstatistikTabloSatirDuzenlemeyiKapat}>
                İPTAL
              </button>
              <button
                type="button"
                onClick={genelIstatistikTabloSatirDuzenlemeyiKaydet}
                title={
                  genelIstatistikTabloSatirDuzenleme.yeniKayit
                    ? "Yeni satırı tabloya ekle"
                    : "Satırı tabloda üzerine kaydet"
                }
              >
                {genelIstatistikTabloSatirDuzenleme.yeniKayit ? "EKLE" : "KAYDET"}
              </button>
            </div>
          </div>
        </div>
      )}

      {belgeArsivDuzenleme && (
        <div className="belgeArsivModalArka" role="presentation" onClick={() => belgeArsivDuzenlemeKapat(false)}>
          <div
            className="belgeArsivModal"
            role="dialog"
            aria-modal="true"
            aria-labelledby="belgeArsivModalBaslik"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="belgeArsivModalBaslik">
              <h3 id="belgeArsivModalBaslik">Genel İstatistik Satırı</h3>
              <p className="bilgi">
                PDF’deki değerleri kontrol edin. Soruşturma No zorunludur; KONUSU boş kalır.
                {belgeArsivDuzenleme.taslakSatir &&
                !metin(belgeArsivDuzenleme.taslakSatir.sorusturmaNo) &&
                !metin(belgeArsivDuzenleme.taslakSatir.operasyonAdiKodu) ? (
                  <span className="belgeArsivUyari">
                    {" "}
                    Otomatik okuma alanları dolduramadı; değerleri PDF önizlemesine bakarak elle girin.
                  </span>
                ) : null}
              </p>
            </div>
            <div className="belgeArsivModalGovde">
              <div className="belgeArsivOnizleme">
                {belgeArsivDuzenleme.onizlemeUrl ? (
                  belgeArsivDuzenleme.kayit?.belgeTuru === "gorsel" ? (
                    <img src={belgeArsivDuzenleme.onizlemeUrl} alt="Yüklenen belge önizlemesi" />
                  ) : (
                    <iframe
                      className="belgeArsivPdfOnizleme"
                      src={belgeArsivDuzenleme.onizlemeUrl}
                      title="PDF önizleme"
                    />
                  )
                ) : (
                  <p className="bilgi">Önizleme yok.</p>
                )}
              </div>
              <div className="belgeArsivAlanlar">
                {GENEL_ISTATISTIK_SATIR_ALANLARI.map((alan) => (
                  <label key={alan.anahtar} className="belgeArsivAlan">
                    <span>{alan.kolon}</span>
                    <input
                      type="text"
                      value={belgeArsivDuzenleme.taslakSatir?.[alan.anahtar] ?? ""}
                      onChange={(e) => belgeArsivTaslakAlaniGuncelle(alan.anahtar, e.target.value)}
                    />
                  </label>
                ))}
              </div>
            </div>
            <div className="belgeArsivModalAlt">
              <button type="button" onClick={() => belgeArsivDuzenlemeKapat(false)}>
                İPTAL
              </button>
              <button type="button" onClick={belgeArsivIstatistikKaydet}>
                GENEL İSTATİSTİĞE KAYDET
              </button>
            </div>
          </div>
        </div>
      )}

      {/* ── Kullanıcı Adı Giriş Dialogu ───────────────────────────────── */}
      {false && (
        <div className="syncOverlay">
          <div className="syncDialog">
            <div className="syncDialogIkon">👤</div>
            <h2 className="syncDialogBaslik">Hoş Geldiniz</h2>
            <p className="syncDialogAciklama">
              Yalnızca kayıtlı kullanıcılar giriş yapabilir. Adınızı ve size verilen PIN'i girin.
            </p>
            <label className="syncDialogEtiket">
              Adınız
              <input
                id="sync-kullanici-adi-input"
                className="syncDialogInput"
                type="text"
                value={syncKullaniciAdiGiris}
                onChange={(e) => {
                  setSyncKullaniciAdiGiris(e.target.value);
                  setSyncKullaniciAdiGirisHata("");
                }}
                onKeyDown={(e) => e.key === "Enter" && syncKullaniciAdiOnayla()}
                placeholder="Kayıtlı kullanıcı adınız..."
                maxLength={32}
                autoFocus
              />
            </label>
            <label className="syncDialogEtiket" style={{ marginTop: 8 }}>
              Kullanıcı PIN
              <input
                id="sync-kullanici-pin-input"
                className="syncDialogInput"
                type="password"
                value={girisPin}
                onChange={(e) => {
                  setGirisPin(e.target.value);
                  setSyncKullaniciAdiGirisHata("");
                }}
                onKeyDown={(e) => e.key === "Enter" && syncKullaniciAdiOnayla()}
                placeholder="Yönetici tarafından verilen kişisel PIN"
                maxLength={32}
                autoComplete="off"
              />
            </label>
            {girisKayitliKullanici && (
              <p className="syncDialogPinBilgi">
                Kayıtlı kullanıcı — size atanan PIN ile giriş yapın (
                {girisKayitliKullanici.rol === "admin" ? "Admin" : "Kullanıcı"} rolü).
              </p>
            )}
            {!girisKayitliKullanici && syncKullaniciAdiGiris.trim().length >= 2 && (
              <p className="syncDialogPinBilgi">
                {syncBagliDurum
                  ? "Bu isim kayıtlı kullanıcı listesinde yok. Ad yazımını kontrol edin veya yöneticinize başvurun."
                  : "Kullanıcı listesi senkronize ediliyor… Ana bilgisayarın açık ve ağda olduğundan emin olun."}
              </p>
            )}
            {syncKullaniciAdiGirisHata && (
              <p className="syncDialogHata">{syncKullaniciAdiGirisHata}</p>
            )}
            <button
              id="sync-kullanici-adi-onayla"
              className="syncDialogButon"
              type="button"
              onClick={syncKullaniciAdiOnayla}
            >
              Devam Et →
            </button>
          </div>
        </div>
      )}

      {/* ── Çakışma Uyarı Dialogu ─────────────────────────────────────── */}
      {syncCakismaDialog && kaydetKaynakliCakismaDialog && (
        <div className="syncOverlay">
          <div className="syncDialog syncDialogCakisma">
            <div className="syncDialogIkon">⚠️</div>
            <h2 className="syncDialogBaslik">Veri Çakışması</h2>
            <p className="syncDialogAciklama">
              Bu veri az önce{" "}
              <strong>{syncCakismaDialog.mesaj.sonGuncelleyen || "başka bir kullanıcı"}</strong>{" "}
              tarafından güncellendi.
            </p>
            {syncCakismaDialog.mesaj.sonGuncellemeZamani && (
              <p className="syncDialogZaman">
                {tarihSaatSaniyeGoster(syncCakismaDialog.mesaj.sonGuncellemeZamani)}
              </p>
            )}
            <p className="syncDialogSoru">
              Yine de kendi değişikliğinizi kaydetmek istiyor musunuz?
            </p>
            <div className="syncDialogButonlar">
              <button
                id="sync-cakisma-iptal"
                className="syncDialogButonIkincil"
                type="button"
                onClick={() => syncCakismaYanit("iptal")}
              >
                Vazgeç (Yeni veriyi al)
              </button>
              <button
                id="sync-cakisma-kaydet"
                className="syncDialogButon"
                type="button"
                onClick={() => syncCakismaYanit("kaydet")}
              >
                Üzerine Yaz
              </button>
            </div>
          </div>
        </div>
      )}

      {/* ── Bağlı Kullanıcı Göstergesi (sağ alt köşe) ─────────────────── */}
      {!syncKullaniciAdiDialogAcik && (
        <div
          id="sync-durum-gostergesi"
          ref={kullaniciPopupRef}
          className={`syncDurumGostergesi ${syncBagliDurum ? "syncBagliDurum--bagli" : "syncBagliDurum--baglanmiyor"}${kullaniciPopupAcik ? " popup-acik" : ""}`}
          title={
            kullaniciPopupAcik
              ? undefined
              : syncBagliDurum
              ? `Bağlı — ${syncBagliKullanicilar.length} kullanıcı aktif`
              : "Senkron kapalı — kütüphane bu tarayıcıda kalır; başka PC için Dışa Aktar / İçe Aktar veya ana bilgisayarın http://IP:5181 adresi + Programi-Baslat.bat"
          }
          onClick={(e) => {
            // Popup içindeki butona tıklama göstergeyi kapatmasın
            if (e.target.closest(".syncKullaniciListesiPopup button")) return;
            setKullaniciPopupAcik(prev => !prev);
          }}
        >
          <span className="syncDurumNoktasi" />
          <span className="syncDurumMetin">
            {localStorage.getItem("tokat_sync_kullanici_adi") || "Kullanıcı"}
            {adminMi ? (
              <span className="adminRozeti">👑 Admin</span>
            ) : (
              <span className="kullaniciRozeti">👤 Kullanıcı</span>
            )}
          </span>
          <div className="syncKullaniciListesiPopup">
            <div style={{ fontWeight: 800, borderBottom: "1px solid #e2e8f0", paddingBottom: 6, marginBottom: 6, color: "#475569" }}>
              Aktif Kullanıcılar
            </div>
            {/* Kendimiz */}
            <div className="syncKullaniciSatiri" style={{ background: "#f8fafc", padding: "4px 6px", borderRadius: 6, border: "1px solid #e2e8f0" }}>
              <span className="syncKullaniciAvatar" style={{ background: adminMi ? "linear-gradient(135deg, #f59e0b, #d97706)" : undefined }}>
                {(localStorage.getItem("tokat_sync_kullanici_adi") || "?")[0].toLocaleUpperCase("tr-TR")}
              </span>
              <span style={{ fontWeight: 700 }}>
                {localStorage.getItem("tokat_sync_kullanici_adi")} (Siz)
              </span>
              {adminMi && <span style={{ fontSize: 10, marginLeft: "auto" }}>👑</span>}
            </div>
            {/* Diğerleri */}
            {syncBagliDurum && syncBagliKullanicilar.filter(k => k.kullaniciAdi !== localStorage.getItem("tokat_sync_kullanici_adi")).map((k) => (
              <div key={k.id} className="syncKullaniciSatiri" style={{ padding: "4px 6px" }}>
                <span className="syncKullaniciAvatar">
                  {(k.kullaniciAdi || "?")[0].toLocaleUpperCase("tr-TR")}
                </span>
                <span>{k.kullaniciAdi}</span>
              </div>
            ))}

            <div className="syncGostergeAltKisim">
              {(adminMi || yetkiVarMi("kullaniciEkle")) && (
                <button
                  type="button"
                  className="adminAyarlarAcBtn"
                  onClick={() => {
                    if (!adminMi) setAdminAyarlarSekme("kullanicilar");
                    setAdminAyarlarModalAcik(true);
                  }}
                  title="Admin Ayarları ve Kullanıcı Yönetimi"
                >
                  ⚙️ {adminMi ? "Ayarlar / Kullanıcı Yönetimi" : "Kullanıcı Yönetimi"}
                </button>
              )}
              <button
                type="button"
                className="syncOturumKapatBtn"
                onClick={oturumuKapat}
                title="Kullanıcı adını veya rolünü değiştir"
              >
                🚪 Çıkış Yap
              </button>
            </div>
          </div>
        </div>
      )}

      {/* ── Eş Zamanlı Operasyon Seçim Dialogu ────────────────────────── */}
      {esZamanliDialogAcik && (
        <div className="syncOverlay">
          <div className="esZamanliDialog">
            <div className="esZamanliDialogBaslik">
              <span>
                🔀 Çoklu dosya —{" "}
                {mahkemeDurumuSayfasi && esZamanliDialogKaynak === "operasyon"
                  ? "operasyon kütüphanesinden"
                  : "kütüphaneden"}{" "}
                seç
              </span>
              <button
                type="button"
                className="esZamanliDialogKapat"
                onClick={cokluDosyaDialogKapat}
                aria-label="Kapat"
              >×</button>
            </div>
            <p className="esZamanliDialogAciklama">
              {mahkemeDurumuSayfasi && esZamanliDialogKaynak === "operasyon" ? (
                <>
                  Operasyon kütüphanesinden dosyaları seçin (her dosya farklı renkte); mahkeme takibine
                  aktarılır. <strong>Aynı sayfada birleştir</strong> üstte dosya sekmelerini açar.
                </>
              ) : (
                <>
                  {mahkemeDurumuSayfasi ? "Mahkeme" : "Operasyon"} kütüphanesinden dosyaları seçin.{" "}
                  <strong>Aynı sayfada birleştir</strong> üstteki dosya sekmelerine ekler;{" "}
                  <strong>Ayrı pencerede aç</strong> her kaydı yeni sekmede açar.
                </>
              )}
            </p>
            <div className="esZamanliDialogListe">
              {cokluDosyaDialogKayitlari.length === 0 && (
                <p style={{ color: "#64748b", textAlign: "center", padding: "20px 0" }}>
                  Kütüphanede kayıtlı kayıt yok.
                </p>
              )}
              {cokluDosyaDialogKayitlari.map((k) => {
                const secili = esZamanliSecimler.has(k.id);
                const kutuStil = kutuphaneSavcilikSatirKutuStili(k, cokluDosyaSavcilikRenkHaritasi);
                return (
                  <label
                    key={k.id}
                    className={`esZamanliKayitSatiri${secili ? " is-secili" : ""} ${kutuStil.className}`}
                    style={{
                      backgroundColor: kutuStil.backgroundColor,
                      color: kutuStil.color,
                      borderLeft: kutuStil.borderLeft
                    }}
                  >
                    <input
                      type="checkbox"
                      checked={secili}
                      onChange={() => {
                        setEsZamanliSecimler((onceki) => {
                          const yeni = new Set(onceki);
                          if (yeni.has(k.id)) yeni.delete(k.id);
                          else yeni.add(k.id);
                          return yeni;
                        });
                      }}
                    />
                    <span className="esZamanliKayitBilgi">
                      <span className="esZamanliKayitDosya">
                        {k.dosyaNo || "Dosyasız"}
                        {k.kaydeden ? ` (${k.kaydeden})` : ""}
                      </span>
                      <span className="esZamanliKayitSsm">{operasyonAdiKoduFormatla(k.ssmOperasyonNo || "")}</span>
                      <span className="esZamanliKayitTarih">
                        {formatTarihVeSaat(k.operasyonTarihi) || "—"}
                        {k.kayitTarihi ? ` · ${tarihSaatSaniyeGoster(k.kayitTarihi)}` : ""}
                      </span>
                    </span>
                  </label>
                );
              })}
            </div>
            <div className="esZamanliDialogAlt">
              <span className="esZamanliSecimSayisi">
                {esZamanliSecimler.size > 0 ? `${esZamanliSecimler.size} operasyon seçildi` : "Seçim yapılmadı"}
              </span>
              <div style={{ display: "flex", gap: 8 }}>
                <button
                  type="button"
                  className="syncDialogButonIkincil"
                  style={{ width: "auto", minWidth: 80 }}
                  onClick={cokluDosyaDialogKapat}
                >
                  İptal
                </button>
                <button
                  type="button"
                  className="syncDialogButon"
                  style={{ width: "auto", minWidth: 180 }}
                  disabled={esZamanliSecimler.size === 0}
                  onClick={kutuphanedenCokluSayfayaEkle}
                >
                  Aynı Sayfada Birleştir
                </button>
                {!(mahkemeDurumuSayfasi && esZamanliDialogKaynak === "operasyon") && (
                <button
                  type="button"
                  className="syncDialogButonIkincil"
                  style={{ width: "auto", minWidth: 140 }}
                  disabled={esZamanliSecimler.size === 0}
                  onClick={esZamanliPencereleriAc}
                >
                  Ayrı Pencerede Aç →
                </button>
                )}
              </div>
            </div>
          </div>
        </div>
      )}

      {/* ── Admin Ayarları (Yetki Matrisi ve Kullanıcı Yönetimi) Dialogu ─ */}
      {adminAyarlarModalAcik && (
        <div className="syncOverlay">
          <div className="syncDialog" style={{ width: "min(760px, 96vw)", maxWidth: "none" }}>
            <div className="syncDialogIkon">⚙️</div>
            <h2 className="syncDialogBaslik" style={{ marginBottom: 6 }}>
              {adminMi ? "Admin Ayarları" : "Kullanıcı Yönetimi"}
            </h2>

            {/* Sekme Butonları */}
            <div style={{ display: "flex", gap: 10, width: "100%", borderBottom: "1px solid #cbd5e1", paddingBottom: 8, marginBottom: 8 }}>
              {adminMi && (
                <button
                  type="button"
                  style={{
                    background: adminAyarlarSekme === "yetkiler" ? "#4f46e5" : "transparent",
                    color: adminAyarlarSekme === "yetkiler" ? "#fff" : "#64748b",
                    border: "none",
                    padding: "8px 14px",
                    borderRadius: 8,
                    fontWeight: 700,
                    fontSize: 13,
                    cursor: "pointer"
                  }}
                  onClick={() => {
                    setAdminAyarlarSekme("yetkiler");
                    setAdminAyarlarHata("");
                    setAdminAyarlarBasari("");
                  }}
                >
                  🛡️ Yetki Matrisi
                </button>
              )}
              {(adminMi || yetkiVarMi("kullaniciEkle")) && (
                <button
                  type="button"
                  style={{
                    background: adminAyarlarSekme === "kullanicilar" ? "#4f46e5" : "transparent",
                    color: adminAyarlarSekme === "kullanicilar" ? "#fff" : "#64748b",
                    border: "none",
                    padding: "8px 14px",
                    borderRadius: 8,
                    fontWeight: 700,
                    fontSize: 13,
                    cursor: "pointer"
                  }}
                  onClick={() => {
                    setAdminAyarlarSekme("kullanicilar");
                    setAdminAyarlarHata("");
                    setAdminAyarlarBasari("");
                    setSeciliKullaniciDuzenle(null);
                    setKullaniciFormHata("");
                  }}
                >
                  👤 Kullanıcılar
                </button>
              )}
            </div>

            {adminAyarlarSekme === "yetkiler" && (
              <div style={{ width: "100%", maxHeight: 500, overflowY: "auto", padding: "4px 2px" }}>
                <p className="syncDialogAciklama" style={{ marginBottom: 12, fontSize: 13, textAlign: "left" }}>
                  Kullanıcı (giriş yapmayan) ve Admin yetki rollerini düzenleyin:
                </p>
                <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 13 }}>
                  <thead>
                    <tr style={{ borderBottom: "2px solid #cbd5e1", textAlign: "left" }}>
                      <th style={{ padding: "6px 4px", color: "#475569", fontWeight: 700 }}>Yetki Tanımı</th>
                      <th style={{ padding: "6px 4px", textAlign: "center", color: "#475569", fontWeight: 700, width: 80 }}>Kullanıcı</th>
                      <th style={{ padding: "6px 4px", textAlign: "center", color: "#475569", fontWeight: 700, width: 80 }}>Admin</th>
                    </tr>
                  </thead>
                  <tbody>
                    {[
                      { key: "excelYukle", label: "Excel Yükleme ve Kolon Tarama" },
                      { key: "kutuphaneKaydet", label: "Kütüphane Kaydet / Satır Ekle / Düzenle" },
                      { key: "kutuphaneSil", label: "Kütüphane Seçileni Sil" },
                      { key: "kutuphaneIceAktar", label: "Kütüphane İçe Aktar (JSON)" },
                      { key: "sFormuKaydet", label: "S Formu Kaydet / İstatistiğe Aktar" },
                      { key: "genelIstatistikDuzenle", label: "Genel İstatistik Düzenleme / Excel / PDF" },
                      { key: "surumGuncelle", label: "Sürüm Güncelleme Paket İşlemleri" },
                      { key: "kullaniciEkle", label: "Kullanıcı Yönetimi / Ekleme / Silme" }
                    ].map((y) => (
                      <tr key={y.key} style={{ borderBottom: "1px solid #e2e8f0" }}>
                        <td style={{ padding: "8px 4px", fontWeight: 500, color: "#1e293b", textAlign: "left" }}>{y.label}</td>
                        <td style={{ padding: "8px 4px", textAlign: "center" }}>
                          <input
                            type="checkbox"
                            style={{ width: 17, height: 17, cursor: "pointer" }}
                            checked={!!yetkiAyarlari.kullanici?.[y.key]}
                            onChange={(e) => yetkiGuncelle("kullanici", y.key, e.target.checked)}
                          />
                        </td>
                        <td style={{ padding: "8px 4px", textAlign: "center" }}>
                          <input
                            type="checkbox"
                            style={{ width: 17, height: 17, cursor: "pointer" }}
                            checked={!!yetkiAyarlari.admin?.[y.key]}
                            onChange={(e) => yetkiGuncelle("admin", y.key, e.target.checked)}
                          />
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            )}

            {adminAyarlarSekme === "kullanicilar" && (
              <div style={{ width: "100%", display: "flex", flexDirection: "column", gap: 10 }}>
                {seciliKullaniciDuzenle ? (
                  <div style={{ width: "100%", maxHeight: 340, overflowY: "auto", display: "flex", flexDirection: "column", gap: 10, padding: "4px 2px" }}>
                    <div style={{ fontWeight: 800, color: "#1e293b", borderBottom: "1px solid #e2e8f0", paddingBottom: 6 }}>
                      👤 Kullanıcı Düzenle: <span style={{ color: "#4f46e5" }}>{seciliKullaniciDuzenle.username}</span>
                    </div>

                    <label className="syncDialogEtiket">
                      Sicil No
                      <input
                        className="syncDialogInput"
                        type="text"
                        placeholder="Sicil numarasını girin..."
                        value={yeniKullaniciSicil}
                        onChange={(e) => setYeniKullaniciSicil(e.target.value)}
                        style={{ padding: 8, fontSize: 14 }}
                      />
                    </label>

                    <label className="syncDialogEtiket">
                      Ad Soyad
                      <input
                        className="syncDialogInput"
                        type="text"
                        placeholder="Ad ve soyadını girin..."
                        value={yeniKullaniciAdSoyad}
                        onChange={(e) => setYeniKullaniciAdSoyad(e.target.value)}
                        style={{ padding: 8, fontSize: 14 }}
                      />
                    </label>

                    <label className="syncDialogEtiket">
                      Yeni PIN Şifresi
                      <input
                        className="syncDialogInput"
                        type="password"
                        placeholder="Değiştirmek istemiyorsanız boş bırakın..."
                        value={duzenleKullaniciPin}
                        onChange={(e) => setDuzenleKullaniciPin(e.target.value)}
                        style={{ padding: 8, fontSize: 14 }}
                      />
                    </label>

                    <label className="syncDialogEtiket">
                      Rol Yetki Düzeyi
                      <select
                        className="syncDialogInput"
                        value={yeniKullaniciRol}
                        onChange={(e) => setYeniKullaniciRol(e.target.value)}
                        disabled={sabitKullaniciMi(seciliKullaniciDuzenle?.username)}
                        style={{ padding: 8, fontSize: 14, cursor: "pointer" }}
                      >
                        <option value="kullanici">👤 Standart Kullanıcı</option>
                        <option value="admin">👑 Sistem Yöneticisi (Admin)</option>
                      </select>
                    </label>
                    {sabitKullaniciMi(seciliKullaniciDuzenle?.username) && (
                      <p className="syncDialogPinBilgi">Sistem admin kaydı — rol değiştirilemez.</p>
                    )}

                    <div style={{ marginTop: 8 }}>
                      <div style={{ fontSize: 13, fontWeight: 700, color: "#334155", marginBottom: 6 }}>Bireysel İzin Protokolleri</div>
                      <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 13 }}>
                        <tbody>
                          {[
                            { key: "excelYukle", label: "Excel Yükleme ve Kolon Tarama" },
                            { key: "kutuphaneKaydet", label: "Kütüphane Kaydet / Satır Ekle / Düzenle" },
                            { key: "kutuphaneSil", label: "Kütüphane Seçileni Sil" },
                            { key: "kutuphaneIceAktar", label: "Kütüphane İçe Aktar (JSON)" },
                            { key: "sFormuKaydet", label: "S Formu Kaydet / İstatistiğe Aktar" },
                            { key: "genelIstatistikDuzenle", label: "Genel İstatistik Düzenleme / Excel / PDF" },
                            { key: "surumGuncelle", label: "Sürüm Güncelleme Paket İşlemleri" },
                            { key: "kullaniciEkle", label: "Kullanıcı Yönetimi / Ekleme / Silme" }
                          ].map((y) => (
                            <tr key={y.key} style={{ borderBottom: "1px solid #e2e8f0" }}>
                              <td style={{ padding: "6px 4px", fontWeight: 500, color: "#1e293b", textAlign: "left" }}>{y.label}</td>
                              <td style={{ padding: "6px 4px", textAlign: "center", width: 60 }}>
                                <input
                                  type="checkbox"
                                  style={{ width: 17, height: 17, cursor: "pointer" }}
                                  checked={!!seciliKullaniciDuzenle.yetkiler?.[y.key]}
                                  onChange={(e) => {
                                    const yenilenmis = {
                                      ...seciliKullaniciDuzenle,
                                      yetkiler: {
                                        ...seciliKullaniciDuzenle.yetkiler,
                                        [y.key]: e.target.checked
                                      }
                                    };
                                    setSeciliKullaniciDuzenle(yenilenmis);
                                  }}
                                />
                              </td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>

                    {kullaniciFormHata && <p className="syncDialogHata">{kullaniciFormHata}</p>}

                    <div style={{ display: "flex", gap: 10, marginTop: 8 }}>
                      <button
                        type="button"
                        className="syncDialogButonIkincil"
                        onClick={() => {
                          setSeciliKullaniciDuzenle(null);
                          setDuzenleKullaniciPin("");
                          setKullaniciFormHata("");
                        }}
                        style={{ padding: "8px 16px" }}
                      >
                        Vazgeç
                      </button>
                      <button
                        type="button"
                        className="syncDialogButon"
                        onClick={() => {
                          const guncelPin = duzenleKullaniciPin.trim();
                          if (guncelPin && guncelPin.length < 4) {
                            setKullaniciFormHata("PIN en az 4 karakter olmalıdır.");
                            return;
                          }
                          const sabitMi = sabitKullaniciMi(seciliKullaniciDuzenle.username);
                          const guncelListe = ozelKullanicilar.map((u) => {
                            if (
                              kullaniciAdiNorm(u?.username) ===
                              kullaniciAdiNorm(seciliKullaniciDuzenle.username)
                            ) {
                              return {
                                ...u,
                                rol: sabitMi ? "admin" : yeniKullaniciRol,
                                pin: guncelPin || u.pin,
                                sicil: yeniKullaniciSicil.trim(),
                                adSoyad: yeniKullaniciAdSoyad.trim(),
                                yetkiler: seciliKullaniciDuzenle.yetkiler
                              };
                            }
                            return u;
                          });
                          ozelKullanicilariKaydet(guncelListe);
                          setSeciliKullaniciDuzenle(null);
                          setDuzenleKullaniciPin("");
                          setYeniKullaniciSicil("");
                          setYeniKullaniciAdSoyad("");
                          setKullaniciFormHata("");
                          setAdminAyarlarBasari(`"${seciliKullaniciDuzenle.username}" kullanıcısı güncellendi.`);
                        }}
                        style={{ padding: "8px 16px" }}
                      >
                        ✓ Güncelle
                      </button>
                    </div>
                  </div>
                ) : (
                  <div style={{ width: "100%", display: "flex", flexDirection: "column", gap: 12 }}>
                    {/* Ekleme Formu */}
                    <div style={{ background: "#f1f5f9", padding: 12, borderRadius: 12, display: "flex", flexDirection: "column", gap: 8 }}>
                      <div style={{ fontSize: 13, fontWeight: 700, color: "#475569" }}>➕ YENİ KULLANICI EKLE</div>
                      {/* Satır 1: Sicil + Ad Soyad */}
                      <div style={{ display: "flex", gap: 6, flexWrap: "wrap" }}>
                        <input
                          type="text"
                          placeholder="Sicil No..."
                          value={yeniKullaniciSicil}
                          onChange={(e) => setYeniKullaniciSicil(e.target.value)}
                          style={{ flex: 1, minWidth: 90, padding: 8, borderRadius: 8, border: "1px solid #cbd5e1", fontSize: 13 }}
                        />
                        <input
                          type="text"
                          placeholder="Ad Soyad..."
                          value={yeniKullaniciAdSoyad}
                          onChange={(e) => setYeniKullaniciAdSoyad(e.target.value)}
                          style={{ flex: 2, minWidth: 130, padding: 8, borderRadius: 8, border: "1px solid #cbd5e1", fontSize: 13 }}
                        />
                      </div>
                      {/* Satır 2: Kullanıcı adı + PIN + Rol + Ekle */}
                      <div style={{ display: "flex", gap: 6, flexWrap: "wrap" }}>
                        <input
                          type="text"
                          placeholder="Kullanıcı Adı (giriş için)..."
                          value={yeniKullaniciAdi}
                          onChange={(e) => setYeniKullaniciAdi(e.target.value)}
                          style={{ flex: 2, minWidth: 120, padding: 8, borderRadius: 8, border: "1px solid #cbd5e1", fontSize: 13 }}
                        />
                        <input
                          type="password"
                          placeholder="PIN Şifre..."
                          value={yeniKullaniciPin}
                          onChange={(e) => setYeniKullaniciPin(e.target.value)}
                          maxLength={32}
                          style={{ flex: 1, minWidth: 80, padding: 8, borderRadius: 8, border: "1px solid #cbd5e1", fontSize: 13 }}
                        />
                        <select
                          value={yeniKullaniciRol}
                          onChange={(e) => setYeniKullaniciRol(e.target.value)}
                          style={{ flex: 1, minWidth: 90, padding: 8, borderRadius: 8, border: "1px solid #cbd5e1", fontSize: 13, cursor: "pointer" }}
                        >
                          <option value="kullanici">👤 Kullanıcı</option>
                          <option value="admin">👑 Admin</option>
                        </select>
                        <button
                          type="button"
                          onClick={kullaniciEkle}
                          style={{
                            background: "#10b981",
                            color: "#fff",
                            border: "none",
                            padding: "8px 14px",
                            borderRadius: 8,
                            fontWeight: 700,
                            fontSize: 13,
                            cursor: "pointer",
                            boxShadow: "0 2px 4px rgba(16, 185, 129, 0.2)"
                          }}
                        >
                          Ekle
                        </button>
                      </div>
                      {kullaniciFormHata && <p className="syncDialogHata" style={{ fontSize: 12, margin: 0 }}>{kullaniciFormHata}</p>}
                    </div>

                    {/* Kullanıcı Listesi */}
                    <div style={{ width: "100%", maxHeight: 220, overflowY: "auto", paddingRight: 4 }}>
                      <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 13 }}>
                        <thead>
                          <tr style={{ borderBottom: "2px solid #cbd5e1", textAlign: "left" }}>
                            <th style={{ padding: "6px 4px", color: "#475569", fontWeight: 700, width: 70 }}>Sicil</th>
                            <th style={{ padding: "6px 4px", color: "#475569", fontWeight: 700 }}>Ad Soyad / Kullanıcı</th>
                            <th style={{ padding: "6px 4px", color: "#475569", fontWeight: 700, width: 85 }}>Rol</th>
                            <th style={{ padding: "6px 4px", textAlign: "right", color: "#475569", fontWeight: 700, width: 140 }}>İşlem</th>
                          </tr>
                        </thead>
                        <tbody>
                          {ozelKullanicilar.length === 0 ? (
                            <tr>
                              <td colSpan={4} style={{ padding: "12px 4px", color: "#64748b", fontStyle: "italic", textAlign: "center" }}>
                                Kayıtlı özel kullanıcı bulunmuyor.
                              </td>
                            </tr>
                          ) : (
                            ozelKullanicilar.map((u) => (
                              <tr key={u.username} style={{ borderBottom: "1px solid #e2e8f0" }}>
                                <td style={{ padding: "8px 4px", color: "#64748b", fontSize: 12, textAlign: "left" }}>
                                  {u.sicil || <span style={{ color: "#cbd5e1" }}>—</span>}
                                </td>
                                <td style={{ padding: "8px 4px", textAlign: "left" }}>
                                  <div style={{ fontWeight: 600, color: "#1e293b", fontSize: 13 }}>
                                    {u.adSoyad || u.username}
                                  </div>
                                  {u.adSoyad && (
                                    <div style={{ fontSize: 11, color: "#94a3b8" }}>{u.username}</div>
                                  )}
                                </td>
                                <td style={{ padding: "8px 4px", textAlign: "left" }}>
                                  <span style={{
                                    fontSize: 11,
                                    padding: "2px 6px",
                                    borderRadius: 6,
                                    fontWeight: 700,
                                    background: u.rol === "admin" ? "#fef3c7" : "#e0f2fe",
                                    color: u.rol === "admin" ? "#b45309" : "#0369a1"
                                  }}>
                                    {u.rol === "admin" ? "👑 Admin" : "👤 Kullanıcı"}
                                    {u.sabit || sabitKullaniciMi(u.username) ? " · Sistem" : ""}
                                  </span>
                                </td>
                                <td style={{ padding: "8px 4px", textAlign: "right" }}>
                                  <button
                                    type="button"
                                    onClick={() => {
                                      setSeciliKullaniciDuzenle(u);
                                      setYeniKullaniciAdi(u.username);
                                      setYeniKullaniciRol(u.rol);
                                      setYeniKullaniciSicil(u.sicil || "");
                                      setYeniKullaniciAdSoyad(u.adSoyad || "");
                                      setDuzenleKullaniciPin("");
                                      setKullaniciFormHata("");
                                    }}
                                    style={{
                                      background: "#3b82f6",
                                      color: "#fff",
                                      border: "none",
                                      padding: "4px 8px",
                                      borderRadius: 6,
                                      fontSize: 11,
                                      fontWeight: 700,
                                      cursor: "pointer",
                                      marginRight: 6
                                    }}
                                  >
                                    ⚙️ Düzenle
                                  </button>
                                  {!sabitKullaniciMi(u.username) && (
                                  <button
                                    type="button"
                                    onClick={() => kullaniciSil(u.username)}
                                    style={{
                                      background: "#ef4444",
                                      color: "#fff",
                                      border: "none",
                                      padding: "4px 8px",
                                      borderRadius: 6,
                                      fontSize: 11,
                                      fontWeight: 700,
                                      cursor: "pointer"
                                    }}
                                  >
                                    🗑️ Sil
                                  </button>
                                  )}
                                </td>
                              </tr>
                            ))
                          )}
                        </tbody>
                      </table>
                    </div>
                  </div>
                )}
              </div>
            )}

            {adminAyarlarHata && (
              <p className="syncDialogHata">{adminAyarlarHata}</p>
            )}

            {adminAyarlarBasari && (
              <p style={{ margin: 0, fontSize: 13, color: "#16a34a", fontWeight: 600 }}>
                {adminAyarlarBasari}
              </p>
            )}

            <div className="syncDialogButonlar" style={{ marginTop: 12 }}>
              <button
                className="syncDialogButonIkincil"
                type="button"
                onClick={() => {
                  setAdminAyarlarModalAcik(false);
                  setAdminAyarlarHata("");
                  setAdminAyarlarBasari("");
                }}
              >
                Kapat
              </button>
            </div>
          </div>
        </div>
      )}

    </div>
  );
}

export default App;


