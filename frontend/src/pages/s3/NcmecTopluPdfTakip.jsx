import React, { useState, useEffect, useRef, useMemo, useCallback } from "react";
import {
  Button, Input, Select, Tag, Space, Tooltip, Checkbox,
  Modal, Progress, Alert, Popconfirm, Badge, Row, Col, Typography, Divider, Image, Radio, Pagination, message
} from "antd";
import {
  SearchOutlined, UploadOutlined, FilePdfOutlined, DeleteOutlined,
  FileExcelOutlined, FolderOpenOutlined, CloudUploadOutlined,
  ThunderboltOutlined, CheckCircleOutlined, ClockCircleOutlined,
  FolderOutlined, SafetyCertificateOutlined, EditOutlined, SyncOutlined,
  ClearOutlined, ExclamationCircleOutlined, InfoCircleOutlined, AppstoreOutlined,
  SortAscendingOutlined, EyeOutlined, ExportOutlined, FolderAddOutlined,
  WarningOutlined, CheckOutlined, FormOutlined
} from "@ant-design/icons";
import { pdfjsLib } from "./pdfHelper.js";
import { jsPDF } from "jspdf";
import * as XLSX from "xlsx";
import { s3Storage } from "./s3Storage.js";
import TablePageSizeControl from "../../components/common/TablePageSizeControl";

const { Text, Title } = Typography;

const STORAGE_KEY = "ncmec_toplu_raporlar_v1";

const AKIBET_SECENEKLERI = [
  "Savcılıktan Talimat Alındı",
  "Tahkikata Başlandı",
  "Evrak Gönderildi",
  "Fezleke Tanzim Edildi",
  "Yetkisizlik Verildi",
  "İşlem Yapılmadı / Red",
  "Devam Ediyor"
];

function platformBadge(platform) {
  const ortakStil = {
    fontWeight: 600,
    fontSize: 11,
    padding: "1px 6px",
    marginInlineEnd: 0,
    whiteSpace: "normal",
    wordBreak: "break-word",
    lineHeight: 1.25,
    maxWidth: "100%"
  };
  if (!platform) return <Tag color="default" style={ortakStil}>—</Tag>;
  const p = platform.toLowerCase();
  if (p.includes("instagram")) return <Tag color="magenta" style={ortakStil}>📸 Instagram</Tag>;
  if (p.includes("whatsapp")) return <Tag color="green" style={ortakStil}>💬 WhatsApp</Tag>;
  if (p.includes("tiktok")) return <Tag color="default" style={{ ...ortakStil, background: "#000", color: "#fff" }}>🎵 TikTok</Tag>;
  if (p.includes("google")) return <Tag color="blue" style={ortakStil}>🔍 Google</Tag>;
  if (p.includes("snapchat")) return <Tag color="gold" style={ortakStil}>👻 Snapchat</Tag>;
  if (p.includes("x corp") || p.includes("twitter")) return <Tag color="default" style={{ ...ortakStil, background: "#111", color: "#fff" }}>𝕏 X Corp</Tag>;
  return <Tag color="geekblue" style={ortakStil}>{platform}</Tag>;
}

function akibetBadge(akibet) {
  if (!akibet) return <span style={{ color: "var(--text-secondary)", fontStyle: "italic", fontSize: 12 }}>—</span>;
  const a = akibet.toLowerCase();
  let color = "default";
  if (a.includes("talimat")) color = "blue";
  else if (a.includes("tahkikat") || a.includes("başlandı")) color = "orange";
  else if (a.includes("fezleke")) color = "green";
  else if (a.includes("gönderildi")) color = "purple";
  else if (a.includes("red") || a.includes("yapılmadı")) color = "red";
  else if (a.includes("yetkisizlik")) color = "volcano";
  else color = "cyan";

  return (
    <Tag
      color={color}
      style={{
        fontWeight: 600,
        fontSize: 11,
        padding: "2px 6px",
        borderRadius: 4,
        marginInlineEnd: 0,
        whiteSpace: "normal",
        wordBreak: "break-word",
        lineHeight: 1.25,
        display: "inline-block",
        maxWidth: "100%"
      }}
    >
      {akibet}
    </Tag>
  );
}

// Tarih / Saat metnini sayısal zaman damgasına (timestamp) dönüştürme
function parseTarihSaatZamani(str) {
  if (!str) return 0;
  if (typeof str === "number") return str;
  const s = String(str).trim();
  if (!s) return 0;
  // ISO formatı veya YYYY-MM-DD ile başlayanlar
  if ((s.includes("-") || s.includes("T")) && /^\d{4}/.test(s)) {
    const isoTime = Date.parse(s);
    if (!isNaN(isoTime)) return isoTime;
  }
  // GG.AA.YYYY SS:DD[:SS] veya GG/AA/YYYY veya GG-AA-YYYY
  const m = s.match(/^(\d{1,2})[.\/-](\d{1,2})[.\/-](\d{2,4})(?:\s+(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?)?/);
  if (m) {
    const day = parseInt(m[1], 10);
    const month = parseInt(m[2], 10) - 1;
    let year = parseInt(m[3], 10);
    if (year < 100) year += 2000;
    const hour = m[4] ? parseInt(m[4], 10) : 0;
    const min = m[5] ? parseInt(m[5], 10) : 0;
    const sec = m[6] ? parseInt(m[6], 10) : 0;
    return new Date(year, month, day, hour, min, sec).getTime();
  }
  const t = Date.parse(s);
  return isNaN(t) ? 0 : t;
}

// Tek bir PDF sayfasındaki metin öğelerini satır düzenini koruyarak çıkarır
async function extractSinglePageText(page) {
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
  let sayfaMetni = "";
  for (const y of sortedY) {
    const row = lines[y].sort((a, b) => a.x - b.x).map(i => i.str).join(" ");
    sayfaMetni += row + "\n";
  }
  return sayfaMetni;
}

// ── KATMAN 1: Dosya Adı Ön Elemesi (PDF'i hiç açmadan 0 ms içinde NCMEC dışı evrakları atlar) ──
function dosyaAdiRaporNoMu(fileName = "") {
  const clean = String(fileName || "").replace(/\.pdf$/i, "").trim();
  if (!clean || /^[eE][-._]\d{6,}/.test(clean)) return false;
  const m = clean.match(/^(?:\d{1,4}\s*[-_]\s*)?(?:(?:ncmec|cybertipline|tipline|cyber[_\s-]*tip|ct|report|rapor)[_\s-#]*)?(\d{7,12})(?:[_\s-]*(?:ncmec|cybertipline|report))?(?:\s*(?:\(\d+\)|\[\d+\]|[-_]\s*\d+|copy|kopya))?$/i);
  if (!m) return false;
  const num = m[1];
  // YYYYMMDD tarih formatındaki 8 haneli dosya adları NCMEC rapor numarası değildir
  if (/^(?:19|20)\d{2}(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01])$/.test(num)) return false;
  return true;
}

function acikcaNcmecDisiDosyaAdiMi(fileName = "") {
  const clean = String(fileName || "").replace(/\.pdf$/i, "").trim();
  if (!clean) return true;
  if (dosyaAdiRaporNoMu(fileName)) return false;
  // EBYS resmi paket dosya adları (Örn: E-12345678-... veya E.2025062317310293716)
  if (/^[eE][-._]\d{6,}/.test(clean)) return true;
  return /(?:ust[_\s-]*yazi|üstyazı|ustyazi|talimat|fezleke|ifade|tutanak|tutanağı|tutanagi|müzekkere|muzekkere|savcılık|savcilik|başsavcılık|bassavcilik|mahkeme|hakimlik|hakimliği|hakimligi|sulh[_\s-]*ceza|arama[_\s-]*karar|elkoyma|el[_\s-]*koyma|iddianame|yetkisizlik|görevsizlik|gorevsizlik|nufus|nüfus|mernis|kimlik[_\s-]*tespit|adli[_\s-]*sicil|sabika|sabıka|tebligat|bilirkişi|bilirkisi|acik[_\s-]*kaynak|açık[_\s-]*kaynak|arastirma|araştırma|analiz|ceviri|çeviri|turkce|türkçe|ip[_\s-]*talep|abone|cgnat|hts|btk|uyap|ebys|belgenet|ekran[_\s-]*goruntu|ekran[_\s-]*görüntü|screenshot|dilekce|dilekçe|cimer|s[_\s-]*formu)/i.test(clean);
}

function onElemePdfKontrol(fileName = "", { sadeceRaporNoIsimli = false, manuelDosyaSecimi = false } = {}) {
  if (!manuelDosyaSecimi && sadeceRaporNoIsimli && !dosyaAdiRaporNoMu(fileName)) {
    return { adayMi: false, neden: "rapor_no_degil" };
  }
  if (acikcaNcmecDisiDosyaAdiMi(fileName)) {
    return { adayMi: false, neden: "ncmec_disi_isim" };
  }
  return { adayMi: true, neden: "" };
}

// ── KATMAN 2 & 3: Yalnızca Orijinal İngilizce NCMEC CyberTipline İmza Doğrulaması ──
function turkceCeviriVeyaResmiEvrakBasligiVarMi(metin = "") {
  return /(?:SİBER\s+İHBAR\s+HATTI\s+RAPORU|CYBERTIPLINE\s+RAPORU|Ulusal\s+Kayıp\s+ve\s+İstismara\s+Uğramış\s+Çocuklar\s+Merkezi|Numaralı\s+NCMEC\s+Raporu|NCMEC\s+Rapor\s+Analizi|BÖLÜM\s+A\s*:\s*BİLDİRİLEN\s+BİLGİLER|Bölüm\s+A\s*:\s*Bildirilen\s+Bilgiler|YÖNETİCİ\s+ÖZETİ|NCMEC\s+Tarafından\s+Alınma|SONUÇ\s+VE\s+DEĞERLENDİRME|CUMHURİYET\s+BAŞSAVCILIĞI|Cumhuriyet\s+Başsavcılığı|SULH\s+CEZA\s+HAKİMLİĞİ|Sulh\s+Ceza\s+Hakimliği|EMNİYET\s+MÜDÜRLÜĞÜ|SİBER\s+SUÇLARLA\s+MÜCADELE|E-İmzalıdır|Evrak\s+Doğrulama\s+Kodu|FEZLEKE|İFADE\s+TUTANAĞI|KİMLİK\s+TESPİT\s+TUTANAĞI|NÜFUS\s+KAYIT\s+ÖRNEĞİ|AÇIK\s+KAYNAK\s+ARAŞTIRMA|ARAŞTIRMA\s+RAPORU|İP\s+TALEP|IP\s+TALEP)/i.test(metin);
}

function ilkSayfadaOrijinalNcmecIziVarMi(page1Text = "") {
  if (!page1Text || turkceCeviriVeyaResmiEvrakBasligiVarMi(page1Text)) return false;
  return /(?:CyberTipline\s+Report|National\s+Center\s+for\s+Missing\s*(?:&|and)\s*Exploited\s+Children|This\s+Report\s+is\s+provided\s+solely\s+for\s+informational\s+purposes|Section\s+A:\s*(?:Reported\s+Information|Electronic\s+Service\s+Provider)|Reporting\s+Electronic\s+Service\s+Provider|Received\s+by\s+NCMEC\s+on|NCMEC\s+Incident\s+Type)/i.test(page1Text);
}

function kesinOrijinalNcmecRaporuMu(baslikMetni = "") {
  const body = String(baslikMetni || "").replace(/---\s*BÖLÜM_SAYFA_AYIRICI_\d+\s*---/g, "").trim();
  if (!body || turkceCeviriVeyaResmiEvrakBasligiVarMi(body)) return false;

  const hasReportHeader =
    /CyberTipline\s+Report\s*#?\s*\d{6,12}/i.test(body) ||
    (/CyberTipline\s+Report/i.test(body) && /Received\s+by\s+NCMEC\s+on\s*\d{2}-\d{2}-\d{4}/i.test(body));

  if (!hasReportHeader) return false;

  const hasGenuineStructure = /(?:National\s+Center\s+for\s+Missing\s*(?:&|and)\s*Exploited\s+Children|This\s+Report\s+is\s+provided\s+solely\s+for\s+informational\s+purposes|Section\s+A:\s*(?:Reported\s+Information|Electronic\s+Service\s+Provider)|Reporting\s+Electronic\s+Service\s+Provider|Received\s+by\s+NCMEC\s+on\s*\d{2}-\d{2}-\d{4}|Executive\s+Summary[\s\S]{0,1800}(?:Summary\s+of\s+ESP|NCMEC\s+Incident\s+Type|Total\s+Uploaded\s+Files))/i.test(body);

  return hasGenuineStructure;
}

/**
 * Hızlı 2 Aşamalı Orijinal NCMEC PDF Okuyucu:
 * 1) Önce yalnızca 1. sayfanın metnini okur (Canvas render etmez, diğer sayfaları okumaz).
 *    Orijinal İngilizce NCMEC CyberTipline imzası yoksa birkaç milisaniye içinde dosyayı kapatıp atlar.
 * 2) Yalnızca gerçek orijinal NCMEC CyberTipline raporu olduğu doğrulanan PDF'lerde
 *    1. sayfa küçük önizleme görselini (_thumb) oluşturur ve Section A verilerini çıkarır.
 */
async function extractOriginalNcmecPdf(arrayBuffer, fileName = "") {
  const doc = await pdfjsLib.getDocument({
    data: new Uint8Array(arrayBuffer),
    useWorkerFetch: false,
    isEvalSupported: false,
    useSystemFonts: true
  }).promise;

  let tamMetin = "";
  let thumbBase64 = "";
  const pageCount = doc.numPages || 1;

  try {
    const page1 = await doc.getPage(1);
    const page1Text = await extractSinglePageText(page1);

    let adayGecti = ilkSayfadaOrijinalNcmecIziVarMi(page1Text);
    let page2PreText = null;

    // Nadir durum: Rapor numaralı bir PDF'in 1. sayfası boş kapak (<120 karakter) ise 2. sayfaya hızlıca bak
    if (!adayGecti && pageCount >= 2 && page1Text.trim().length < 120 && !turkceCeviriVeyaResmiEvrakBasligiVarMi(page1Text) && dosyaAdiRaporNoMu(fileName)) {
      const p2 = await doc.getPage(2);
      try {
        page2PreText = await extractSinglePageText(p2);
        adayGecti = ilkSayfadaOrijinalNcmecIziVarMi(page2PreText);
      } finally {
        try { p2.cleanup(); } catch (_) {}
      }
    }

    if (!adayGecti) {
      try { page1.cleanup(); } catch (_) {}
      return { isNcmec: false, metin: "", thumbBase64: "", pageCount };
    }

    // 2. sayfa varsa tam şablon doğrulaması için başlık metnine dahil et
    if (pageCount >= 2 && page2PreText === null) {
      const p2 = await doc.getPage(2);
      try {
        page2PreText = await extractSinglePageText(p2);
      } finally {
        try { p2.cleanup(); } catch (_) {}
      }
    }

    const dogrulamaMetni = page2PreText ? `${page1Text}\n${page2PreText}` : page1Text;
    if (!kesinOrijinalNcmecRaporuMu(dogrulamaMetni)) {
      try { page1.cleanup(); } catch (_) {}
      return { isNcmec: false, metin: "", thumbBase64: "", pageCount };
    }

    // Doğrulandı: Yalnızca gerçek NCMEC raporları için 1. sayfa küçük kapak görseli (_thumb) üret
    if (typeof document !== "undefined") {
      try {
        const baseVp = page1.getViewport({ scale: 1 });
        const tScale = Math.min(1.0, 140 / Math.max(baseVp.width || 1, 1));
        const vp = page1.getViewport({ scale: tScale });
        const canvas = document.createElement("canvas");
        canvas.width = Math.round(vp.width);
        canvas.height = Math.round(vp.height);
        const ctx = canvas.getContext("2d");
        if (ctx) {
          ctx.fillStyle = "#ffffff";
          ctx.fillRect(0, 0, canvas.width, canvas.height);
          await page1.render({ canvasContext: ctx, viewport: vp }).promise;
          thumbBase64 = canvas.toDataURL("image/jpeg", 0.40);
        }
      } catch (_) {}
    }
    try { page1.cleanup(); } catch (_) {}

    tamMetin += `${page1Text}--- BÖLÜM_SAYFA_AYIRICI_1 ---\n`;
    if (pageCount >= 2) {
      tamMetin += `${page2PreText || ""}--- BÖLÜM_SAYFA_AYIRICI_2 ---\n`;
    }

    // Section A sonuna ("This concludes Section A") ulaşıldığında yüzlerce sayfalık Section B IP tablolarını boşuna okuma
    let sectionATamamlandi = /This\s+concludes\s+Section\s+A/i.test(tamMetin);
    for (let p = 3; p <= pageCount && !sectionATamamlandi; p++) {
      const page = await doc.getPage(p);
      try {
        const pText = await extractSinglePageText(page);
        tamMetin += `${pText}--- BÖLÜM_SAYFA_AYIRICI_${p} ---\n`;
        if (/This\s+concludes\s+Section\s+A/i.test(pText)) {
          sectionATamamlandi = true;
        }
      } finally {
        try { page.cleanup(); } catch (_) {}
      }
    }

    return { isNcmec: true, metin: tamMetin, thumbBase64, pageCount };
  } finally {
    try { await doc.destroy(); } catch (_) {}
  }
}

/**
 * 800 KB üzerindeki PDF dosyalarını görsel kalitesini ve okunabilirliğini koruyarak
 * istemci tarafında (jsPDF + Canvas) web için sıkıştırır (%70 - %95 boyut tasarrufu sağlar).
 */
async function compressPdfForWeb(file, targetWidth = 1000, quality = 0.60) {
  if (!file) return file;
  // 800 KB veya daha küçükse zaten hafiftir, sıkıştırma gerekmez
  if (file.size <= 800 * 1024) {
    return file;
  }

  let pdf = null;
  try {
    const arrayBuffer = await file.arrayBuffer();
    pdf = await pdfjsLib.getDocument({
      data: new Uint8Array(arrayBuffer),
      useWorkerFetch: false,
      isEvalSupported: false,
      useSystemFonts: true
    }).promise;

    const numPages = pdf.numPages || 0;
    if (numPages === 0) return file;

    let doc = null;

    for (let i = 1; i <= numPages; i++) {
      const page = await pdf.getPage(i);
      const baseVp = page.getViewport({ scale: 1 });
      const isLandscape = baseVp.width > baseVp.height;
      const maxDim = isLandscape ? targetWidth * 1.35 : targetWidth;
      const scale = Math.min(2.0, maxDim / Math.max(baseVp.width || 1, 1));
      const viewport = page.getViewport({ scale });

      const canvas = document.createElement("canvas");
      canvas.width = Math.round(viewport.width);
      canvas.height = Math.round(viewport.height);
      const ctx = canvas.getContext("2d");
      if (!ctx) continue;

      ctx.fillStyle = "#ffffff";
      ctx.fillRect(0, 0, canvas.width, canvas.height);
      await page.render({ canvasContext: ctx, viewport }).promise;

      const imgData = canvas.toDataURL("image/jpeg", quality);

      // mm cinsinden orantılı sayfa ölçüsü
      const pageWidthMm = isLandscape ? 297 : 210;
      const pageHeightMm = Math.round(((baseVp.height || 1) / Math.max(baseVp.width || 1, 1)) * pageWidthMm * 10) / 10;
      const orientation = isLandscape ? "landscape" : "portrait";

      if (!doc) {
        doc = new jsPDF({
          orientation,
          unit: "mm",
          format: [pageWidthMm, pageHeightMm],
          compress: true
        });
      } else {
        doc.addPage([pageWidthMm, pageHeightMm], orientation);
      }

      doc.addImage(imgData, "JPEG", 0, 0, pageWidthMm, pageHeightMm, undefined, "FAST");
      try { page.cleanup(); } catch (_) {}
    }

    if (!doc) return file;

    const compressedBlob = doc.output("blob");
    // Sıkıştırılmış dosya orijinalinden daha küçükse sıkıştırılmış olanı döndür
    if (compressedBlob && compressedBlob.size < file.size) {
      return new File([compressedBlob], file.name, { type: "application/pdf" });
    }
    return file;
  } catch (err) {
    console.warn("PDF web sıkıştırma hatası, orijinal dosya kullanılacak:", err);
    return file;
  } finally {
    if (pdf) {
      try { await pdf.destroy(); } catch (_) {}
    }
  }
}

// PDF dosyasını sunucuya (/api/s3/upload-ncmec-pdf) yükleyerek kalıcı önizleme URL'si alır
async function uploadNcmecPdfFile(file, raporNo, thumbBase64 = "") {
  if (!file) return {};

  // 10 MB altındaki NCMEC PDF'lerinin metin katmanını korumak için orijinal yükle (Analize Aktar uyumluluğu)
  let fileToUpload = file;
  if (file.size > 10 * 1024 * 1024) {
    try {
      fileToUpload = await compressPdfForWeb(file, 1000, 0.60);
    } catch (cErr) {
      console.warn("PDF sıkıştırma atlandı, orijinal dosya yükleniyor:", cErr);
      fileToUpload = file;
    }
  }

  const formData = new FormData();
  const safeName = (file.name || `${raporNo || "ncmec"}.pdf`).replace(/\.[^.]+$/, "") + ".pdf";
  formData.append("pdf", fileToUpload, safeName);
  if (raporNo) formData.append("raporNo", String(raporNo));
  if (thumbBase64 && typeof thumbBase64 === "string" && thumbBase64.startsWith("data:image/")) {
    formData.append("thumb", thumbBase64);
  }

  const res = await fetch("/api/s3/upload-ncmec-pdf", {
    method: "POST",
    body: formData
  });
  if (!res.ok) {
    throw new Error("PDF sunucuya yüklenemedi");
  }
  return await res.json();
}

// NCMEC UTC (MM-DD-YYYY HH:mm[:ss]) zamanını TSİ (+3 saat) GG.AA.YYYY SS:DD formatına çevirme
function ncmecUtcToTsiTarihSaat(mm, dd, yyyy, hh, min) {
  const d = new Date(Date.UTC(Number(yyyy), Number(mm) - 1, Number(dd), Number(hh) + 3, Number(min) || 0));
  if (isNaN(d.getTime())) {
    return `${String(dd).padStart(2, "0")}.${String(mm).padStart(2, "0")}.${yyyy} ${String(hh).padStart(2, "0")}:${String(min).padStart(2, "0")}`;
  }
  const pad = (n) => String(n).padStart(2, "0");
  return `${pad(d.getUTCDate())}.${pad(d.getUTCMonth() + 1)}.${d.getUTCFullYear()} ${pad(d.getUTCHours())}:${pad(d.getUTCMinutes())}`;
}

// Metinden 13 sütunluk rapor verisi ayrıştırma (İngilizce orijinal ve Türkçe çeviri PDF desteğiyle)
function parseNcmecReportText(metin, varsayilanRaporNo = "") {
  const mRapor =
    metin.match(/CyberTipline\s+Report\s*#?\s*(\d{6,12})/i) ||
    metin.match(/(?:CYBERTIPLINE|SİBER\s+İHBAR\s+HATTI)\s+RAPORU\s*#?\s*(\d{6,12})/i) ||
    metin.match(/(?:Report\s+ID|Rapor\s+No|Rapor\s+Numarası)\s*[:#]?\s*(\d{6,12})/i) ||
    metin.match(/(\d{7,12})\s+Numaralı\s+NCMEC\s+Raporu/i);
  let fallbackNo = "";
  if (!mRapor && varsayilanRaporNo) {
    const mFileNo = String(varsayilanRaporNo).match(/(?:^|[^0-9])(\d{7,11})(?:[^0-9]|$)/);
    fallbackNo = mFileNo ? mFileNo[1] : String(varsayilanRaporNo).replace(/[^0-9]/g, "").slice(0, 12) || String(varsayilanRaporNo).trim();
  }
  const raporNo = mRapor ? mRapor[1].trim() : fallbackNo;

  // Platform (ESP Name — İngilizce ve Türkçe)
  let platform = "";
  const mEsp = metin.match(/Reporting\s+Electronic\s+Service\s+Provider\s*\(ESP\)[\s\S]*?Submitter:\s*(?:Point\s+of\s+Contact[^\n]*\n)?([^\n]+)/i);
  if (mEsp) {
    let raw = mEsp[1].replace(/Point\s+of\s+Contact.*/i, "").trim();
    platform = raw.split(/\s{2,}|https?:/i)[0].trim();
  }
  if (!platform) {
    const mSub = metin.match(/(?:Submitter|Gönderen(?:\s*\(Submitter\))?|Raporlama\s+ESP|Bildiren\s+ESP):\s*([^\n]+)/i);
    if (mSub) platform = mSub[1].split(/\s{2,}|https?:/i)[0].trim();
  }
  platform = platform.replace(/Email:.*$/i, "").replace(/E-?posta:.*$/i, "").replace(/Facebook Reporting.*/i, "").replace(/Jason Barry.*/i, "").replace(/WhatsApp Custodian.*/i, "").trim();
  if (/instagram/i.test(platform)) platform = "Instagram, Inc.";
  else if (/whatsapp/i.test(platform)) platform = "WhatsApp Inc.";
  else if (/tiktok/i.test(platform)) platform = "TikTok Inc.";
  else if (/google/i.test(platform)) platform = "Google";
  else if (/snapchat|\bsnap\b/i.test(platform)) platform = "Snapchat";
  else if (/x corp|twitter/i.test(platform)) platform = "X Corp";

  // Olay Zamanı (Incident Time -> UTC'den TSİ +3 saate çevrilir; Türkçe TSİ ise doğrudan alınır)
  let olayZamani = "";
  const mIncident = metin.match(/Incident\s+Time:\s*([0-9]{2})-([0-9]{2})-([0-9]{4})\s+([0-9]{2}):([0-9]{2})(?::[0-9]{2})?(?:\s*(UTC|TSİ))?/i);
  if (mIncident) {
    const [, mm, dd, yyyy, hh, min, tz] = mIncident;
    if (tz && /TSİ/i.test(tz)) {
      olayZamani = `${dd}.${mm}.${yyyy} ${hh}:${min}`;
    } else {
      olayZamani = ncmecUtcToTsiTarihSaat(mm, dd, yyyy, hh, min);
    }
  } else {
    const mTrInc = metin.match(/Olay\s+(?:Zamanı|Tarihi)\s*[:\s]*([0-9]{2})[.\/-]([0-9]{2})[.\/-]([0-9]{4})\s+([0-9]{2}):([0-9]{2})/i);
    if (mTrInc) {
      olayZamani = `${mTrInc[1]}.${mTrInc[2]}.${mTrInc[3]} ${mTrInc[4]}:${mTrInc[5]}`;
    }
  }

  // Sistem Kayıt Tarihi (Received by NCMEC on -> UTC'den TSİ +3 saate çevrilir; Türkçe TSİ ise doğrudan alınır)
  let sistemKayitTarihi = "";
  const mRec = metin.match(/Received\s+by\s+NCMEC\s+on\s*([0-9]{2})-([0-9]{2})-([0-9]{4})\s+([0-9]{2}):([0-9]{2})(?::[0-9]{2})?(?:\s*(UTC|TSİ))?/i);
  if (mRec) {
    const [, mm, dd, yyyy, hh, min, tz] = mRec;
    if (tz && /TSİ/i.test(tz)) {
      sistemKayitTarihi = `${dd}.${mm}.${yyyy} ${hh}:${min}`;
    } else {
      sistemKayitTarihi = ncmecUtcToTsiTarihSaat(mm, dd, yyyy, hh, min);
    }
  } else {
    const mTrRec = metin.match(/(?:NCMEC\s+Tarafından\s+Alınma(?:\s+Tarihi)?|NCMEC\s+Kayıt\s+Tarihi)\s*[:\s]*([0-9]{2})[.\/-]([0-9]{2})[.\/-]([0-9]{4})\s+([0-9]{2}):([0-9]{2})/i);
    if (mTrRec) {
      sistemKayitTarihi = `${mTrRec[1]}.${mTrRec[2]}.${mTrRec[3]} ${mTrRec[4]}:${mTrRec[5]}`;
    }
  }

  // Suspect (Şüpheli) Bloğu (İngilizce Section A veya Türkçe Bölüm A)
  const secAMatches = [...metin.matchAll(/(?:Section\s+A:\s*Reported\s+Information|Bölüm\s+A:\s*Bildirilen\s+Bilgiler)/gi)];
  const lastSecA = secAMatches.length > 0 ? secAMatches[secAMatches.length - 1] : null;
  const secAText = lastSecA ? metin.slice(lastSecA.index) : metin;
  const secBM = secAText.match(/(?:Section\s+B:|Bölüm\s+B:)/i);
  const secAOnly = secBM && secBM.index > 0 ? secAText.slice(0, secBM.index) : secAText;

  const satirlar = secAOnly.split("\n");
  let adiSoyadi = "";
  let epostaList = [];
  let telefonList = [];
  let kullaniciAdi = "";
  let adres = "";

  for (let i = 0; i < satirlar.length; i++) {
    const line = satirlar[i].trim();
    if (/^(?:Suspect(?:\s*[:#\d(]|$)|ŞÜPHELİ(?:\s*[—\-:(#\d]|$)|Şüpheli(?:\s*[—\-:(#\d]|$))/i.test(line)) {
      let bitis = satirlar.length;
      for (let j = i + 1; j < satirlar.length; j++) {
        const l2 = satirlar[j].trim();
        if (/^(?:Suspect(?:\s*[:#\d(]|$)|ŞÜPHELİ(?:\s*[—\-:(#\d]|$)|Child\s+Victim|Çocuk\s+Mağdur|Victim|Recipient|Alıcı|Reporter|Bildiren|Additional\s+Information\s+Submitted|Gönderilen\s+Ek\s+Bilgiler|Uploaded\s+File\s+Information|Yüklenen\s+Dosya\s+Bilgileri|This\s+concludes\s+Section\s+A|Bölüm\s+A'nın\s+Sonu)/i.test(l2)) {
          bitis = j;
          break;
        }
      }
      const blok = satirlar.slice(i + 1, bitis);
      for (let k = 0; k < blok.length; k++) {
        const bLine = blok[k].trim();
        const mName = bLine.match(/^(?:Name|Adı\s*Soyadı|Ad\s*Soyad|Adı|İsim):\s*(.+)/i);
        if (mName && !adiSoyadi && !mName[1].includes("http") && !/^(TR|None|Unknown|N\/A|Bilinmiyor|Yok|-)$/i.test(mName[1].trim())) {
          adiSoyadi = mName[1].trim();
        }
        const mEmail = bLine.match(/^(?:Email\s+Address|E-?[Pp]osta(?:\s+Adresi)?):\s*(.+)/i);
        if (mEmail) {
          const clean = mEmail[1].replace(/\(Verified[^\)]*\)/gi, "").replace(/\(Doğrulanmış[^\)]*\)/gi, "").trim();
          if (clean && !epostaList.includes(clean)) epostaList.push(clean);
        }
        const mPhone = bLine.match(/^(?:(?:Mobile\s+)?Phone|(?:Cep\s+)?Telefon(?:u|\s+Numarası)?):\s*(.+)/i);
        if (mPhone) {
          const clean = mPhone[1].replace(/\(Verified[^\)]*\)/gi, "").replace(/\(Doğrulanmış[^\)]*\)/gi, "").replace(/[^0-9]/g, "").trim();
          if (clean && !telefonList.includes(clean)) telefonList.push(clean);
        }
        const mUser = bLine.match(/^(?:Screen\/User\s+Name|Screen\s+Name|User\s+Name|Username|Ekran\s*\/\s*Kullanıcı\s+Adı|Ekran\s+Adı|Kullanıcı\s+Adı):\s*(.+)/i);
        if (mUser && !kullaniciAdi) {
          kullaniciAdi = mUser[1].trim();
        }
        const mEspId = bLine.match(/^(?:ESP\s+User\s+ID|ESP\s+Kullanıcı\s+(?:Kimliği|ID)):\s*([0-9]+)/i);
        if (mEspId && !kullaniciAdi && platform.includes("WhatsApp")) {
          kullaniciAdi = mEspId[1].trim();
        }
        const mAddr = bLine.match(/^(?:Address|Adres):\s*(.+)/i);
        if (mAddr && !adres && !/^(None|Unknown|N\/A|Bilinmiyor|Yok|-)$/i.test(mAddr[1].trim())) {
          adres = mAddr[1].trim();
        }
      }
    }
  }

  return {
    raporNo: raporNo || varsayilanRaporNo || "",
    adiSoyadi: adiSoyadi || "",
    eposta: epostaList.join(", ") || "",
    telefon: telefonList.join(", ") || "",
    kullaniciAdi: kullaniciAdi || "",
    platform: platform || "",
    olayZamani: olayZamani || "",
    sistemKayitTarihi: sistemKayitTarihi || "",
    yuklemeTarihi: new Date().toISOString(),
    adres: adres || "",
    ebysNo: "",
    aciklama: "",
    akibet: ""
  };
}

const BOS_SUTUN_FILTRELERI = {
  raporNo: "",
  adiSoyadi: "",
  eposta: "",
  telefon: "",
  kullaniciAdi: "",
  platform: "",
  olayZamani: "",
  sistemKayitTarihi: "",
  adres: "",
  ebysNo: "",
  aciklama: "",
  akibet: ""
};

export default function NcmecTopluPdfTakip({ onAnalizeAktar } = {}) {
  const [kayitlar, setKayitlar] = useState([]);
  const [seciliRaporNolar, setSeciliRaporNolar] = useState([]);
  const [analizeAktariliyor, setAnalizeAktariliyor] = useState(false);
  const [aramaMetni, setAramaMetni] = useState("");
  const [platformFiltre, setPlatformFiltre] = useState("tumu");
  const [akibetFiltre, setAkibetFiltre] = useState("tumu");
  const [sutunFiltreleri, setSutunFiltreleri] = useState(BOS_SUTUN_FILTRELERI);
  const [siralamaKriteri, setSiralamaKriteri] = useState("sistemKayit_desc");
  const [pageSize, setPageSize] = useState(() => {
    try {
      const saved = localStorage.getItem("ncmec_toplu_page_size");
      if (saved === "all") return "all";
      const num = Number(saved);
      if (num > 0) return num;
    } catch {}
    return 15;
  });
  const [currentPage, setCurrentPage] = useState(1);

  const handlePageSizeChange = (val) => {
    setPageSize(val);
    setCurrentPage(1);
    try {
      localStorage.setItem("ncmec_toplu_page_size", String(val));
    } catch {}
  };
  const [klasorYolu, setKlasorYolu] = useState("C:\\Users\\331533\\Desktop\\NC");
  const [sadeceRaporNoIsimli, setSadeceRaporNoIsimli] = useState(() => {
    try {
      return localStorage.getItem("ncmec_toplu_sadece_rapor_no_isimli") === "1";
    } catch {
      return false;
    }
  });
  const handleSadeceRaporNoIsimliDegistir = useCallback((checked) => {
    const val = Boolean(checked);
    setSadeceRaporNoIsimli(val);
    try {
      localStorage.setItem("ncmec_toplu_sadece_rapor_no_isimli", val ? "1" : "0");
    } catch {}
  }, []);
  const [isDragOver, setIsDragOver] = useState(false);

  // Yükleme & Ayrıştırma Durumları
  const [yukleniyor, setYukleniyor] = useState(false);
  const [yuklemeDurumMetni, setYuklemeDurumMetni] = useState("");
  const [yuklemeIlerleme, setYuklemeIlerleme] = useState({ mevcut: 0, toplam: 0 });

  // Önizleme & Toplu Bilgi Atama Modalı
  const [onizlemeModalAcik, setOnizlemeModalAcik] = useState(false);
  const [okunanGeciciKayitlar, setOkunanGeciciKayitlar] = useState([]);
  const [topluAdres, setTopluAdres] = useState("");
  const [topluEbysNo, setTopluEbysNo] = useState("");
  const [topluAciklama, setTopluAciklama] = useState("");
  const [topluAkibet, setTopluAkibet] = useState("");
  const [mukerrerDavranis, setMukerrerDavranis] = useState("guncelle");
  const [taramaOzeti, setTaramaOzeti] = useState({
    toplamPdf: 0,
    kesinNcmec: 0,
    olasiNcmec: 0,
    onElemeElenen: 0,
    icerikElenen: 0,
    elenenPdf: 0,
    elenenDosyaAdlari: []
  });
  const [kaydediliyor, setKaydediliyor] = useState(false);
  const [klasorYoluPanelAcik, setKlasorYoluPanelAcik] = useState(false);
  const eklemeModuRef = useRef(false);

  // Kurumsal Klasör Tarama ve İnceleme Onay Modalı
  const [klasorOnayModal, setKlasorOnayModal] = useState({
    open: false,
    klasorAdi: "",
    dosyaSayisi: 0,
    files: [],
    eklemeModu: false,
    manuelDosyaSecimi: false
  });

  // Klasör onay modalı açıkken seçili filtre moduna göre canlı ön eleme hesabı
  const klasorOnayOnElemeOzeti = useMemo(() => {
    const tumPdfDosyalari = Array.from(klasorOnayModal.files || []).filter(f => {
      const name = (f?.name || "").toLowerCase().trim();
      return (name.endsWith(".pdf") || f?.type === "application/pdf") && !name.startsWith("~$");
    });
    const adayFiles = [];
    const onElenenAdlar = [];
    const manuelMi = Boolean(klasorOnayModal.manuelDosyaSecimi);

    for (const f of tumPdfDosyalari) {
      const relPath = f._relativePath || f.webkitRelativePath || f.name;
      const kontrol = onElemePdfKontrol(f.name, {
        sadeceRaporNoIsimli,
        manuelDosyaSecimi: manuelMi
      });
      if (kontrol.adayMi) {
        adayFiles.push(f);
      } else {
        onElenenAdlar.push(relPath);
      }
    }

    return {
      toplamPdf: tumPdfDosyalari.length,
      adayFiles,
      onElenenSayisi: onElenenAdlar.length,
      onElenenAdlar
    };
  }, [klasorOnayModal.files, klasorOnayModal.manuelDosyaSecimi, sadeceRaporNoIsimli]);

  // Çok Sayfalı PDF / Evrak Önizleme Modalı (Önleme Resen Çalışmalar tarzı)
  const [pdfOnizlemeModal, setPdfOnizlemeModal] = useState({
    open: false,
    title: "",
    pdfUrl: "",
    rawFile: null,
    thumbBase64: "",
    pageCount: 0
  });
  const [onizlemeObjectUrl, setOnizlemeObjectUrl] = useState("");

  useEffect(() => {
    if (pdfOnizlemeModal.open && pdfOnizlemeModal.rawFile) {
      const url = URL.createObjectURL(pdfOnizlemeModal.rawFile);
      setOnizlemeObjectUrl(url);
      return () => {
        URL.revokeObjectURL(url);
        setOnizlemeObjectUrl("");
      };
    } else {
      setOnizlemeObjectUrl("");
    }
  }, [pdfOnizlemeModal.open, pdfOnizlemeModal.rawFile]);

  const openPdfPreview = useCallback((opts) => {
    setPdfOnizlemeModal({
      open: true,
      title: opts.title || "NCMEC Rapor Önizleme",
      pdfUrl: opts.pdfUrl || "",
      rawFile: opts.rawFile || null,
      thumbBase64: opts.thumbBase64 || "",
      pageCount: opts.pageCount || 0
    });
  }, []);

  // Hızlı Akıbet Giriş Modalı (Tekil Satır İçin)
  const [akibetModalAcik, setAkibetModalAcik] = useState(false);
  const [akibetDuzenlenenSatir, setAkibetDuzenlenenSatir] = useState(null);
  const [secilenAkibetTuru, setSecilenAkibetTuru] = useState("");
  const [secilenAkibetTarihi, setSecilenAkibetTarihi] = useState("");
  const [akibetOzelNot, setAkibetOzelNot] = useState("");

  // Kayıt Düzenleme Modalı (Tüm Alanları Tekil Düzenleme)
  const [duzenleModalAcik, setDuzenleModalAcik] = useState(false);
  const [duzenleOrijinalRaporNo, setDuzenleOrijinalRaporNo] = useState("");
  const [duzenleForm, setDuzenleForm] = useState({
    raporNo: "",
    adiSoyadi: "",
    eposta: "",
    telefon: "",
    kullaniciAdi: "",
    platform: "",
    olayZamani: "",
    sistemKayitTarihi: "",
    adres: "",
    ebysNo: "",
    aciklama: "",
    akibet: ""
  });

  // Toplu Alan Düzenleme Modalı (Seçili Satırlar İçin)
  const [topluIslemModalAcik, setTopluIslemModalAcik] = useState(false);
  const [topluIslemTuru, setTopluIslemTuru] = useState("akibet");
  const [topluIslemDeger, setTopluIslemDeger] = useState("");

  const folderInputRef = useRef(null);
  const fileInputRef = useRef(null);
  const excelInputRef = useRef(null);

  // Veritabanından (s3Storage) verileri yükle
  useEffect(() => {
    try {
      const ham = s3Storage.getItem(STORAGE_KEY);
      if (ham) {
        const parsed = JSON.parse(ham);
        if (Array.isArray(parsed)) setKayitlar(parsed);
      }
    } catch (e) {
      console.error("Kayıtlar yüklenemedi:", e);
    }
  }, []);

  // Kayıtları s3Storage'a kaydet
  const kayitlariKaydet = useCallback((yeniListe) => {
    setKayitlar(yeniListe);
    try {
      s3Storage.setItem(STORAGE_KEY, JSON.stringify(yeniListe));
    } catch (e) {
      console.error("Kayıtlar saklanamadı:", e);
    }
  }, []);

  // Geçici önizleme listesindeki aynı numaralı (mükerrer) dosyaları grupla ve varsayılan seçimi dengele
  const duzenleVeBirlestirGeciciListe = useCallback((yeniOkunanlar, eklemeModu = false) => {
    setOkunanGeciciKayitlar(prev => {
      const birlesik = eklemeModu ? [...prev, ...yeniOkunanlar] : [...yeniOkunanlar];
      birlesik.sort((a, b) => {
        const tA = parseTarihSaatZamani(a.sistemKayitTarihi || a.yuklemeTarihi);
        const tB = parseTarihSaatZamani(b.sistemKayitTarihi || b.yuklemeTarihi);
        if (tA !== tB) return tB - tA;
        return (Number(b.raporNo) || 0) - (Number(a.raporNo) || 0);
      });

      // Aynı Rapor No'ya sahip birden fazla dosya varsa varsayılan olarak ilkini seçili bırak, diğer kopyaları seçimsiz yap (kullanıcı istediği kopyayı seçebilsin)
      const gorulenSeciliRaporNolar = new Set();
      return birlesik.map((item, idx) => {
        const rNo = String(item.raporNo || "").trim();
        const geciciId = item.geciciId || `ncmec_tmp_${Date.now()}_${idx}_${Math.random().toString(36).slice(2, 6)}`;
        let secili = item.secili !== undefined ? item.secili : true;
        if (rNo && secili) {
          if (gorulenSeciliRaporNolar.has(rNo)) {
            secili = false;
          } else {
            gorulenSeciliRaporNolar.add(rNo);
          }
        }
        return { ...item, geciciId, secili };
      });
    });
  }, []);

  // Aynı numaralı NCMEC dosyalarından kullanıcının istediğini tek tıkla seçmesi
  const handleAyniNumaraliDosyaSec = useCallback((raporNo, secilenGeciciId) => {
    const hedefNo = String(raporNo || "").trim();
    setOkunanGeciciKayitlar(prev =>
      prev.map(item => {
        if (String(item.raporNo || "").trim() !== hedefNo) return item;
        return { ...item, secili: item.geciciId === secilenGeciciId };
      })
    );
  }, []);

  // Önizleme tablosunda tekil satır seçimini (checkbox) değiştirme
  const handleGeciciSatirSecimDegistir = useCallback((geciciId, checked) => {
    setOkunanGeciciKayitlar(prev => {
      const hedef = prev.find(x => x.geciciId === geciciId);
      const hedefRaporNo = hedef ? String(hedef.raporNo || "").trim() : "";
      return prev.map(item => {
        if (item.geciciId === geciciId) {
          return { ...item, secili: checked };
        }
        // Aynı rapor numaralı başka bir kopya varsa ve kullanıcı bu kopyayı seçtiyse diğer kopyanın seçimini kaldır
        if (checked && hedefRaporNo && String(item.raporNo || "").trim() === hedefRaporNo) {
          return { ...item, secili: false };
        }
        return item;
      });
    });
  }, []);

  // Önizleme listesi istatistikleri ve aynı numaralı rapor grupları
  const previewIstatistik = useMemo(() => {
    const sayilar = {};
    for (const item of okunanGeciciKayitlar) {
      const no = String(item.raporNo || "").trim();
      if (no) {
        sayilar[no] = (sayilar[no] || 0) + 1;
      }
    }
    let ayniGrupSayisi = 0;
    for (const count of Object.values(sayilar)) {
      if (count > 1) ayniGrupSayisi++;
    }
    const seciliSayisi = okunanGeciciKayitlar.filter(x => x.secili !== false).length;
    return {
      sayilar,
      ayniGrupSayisi,
      seciliSayisi
    };
  }, [okunanGeciciKayitlar]);

  // Modern showDirectoryPicker ile klasör seçimi (Tarayıcının ham 'Bu siteye dosya yüklensin mi?' uyarısını önler)
  const handleKlasorSecClick = async (eklemeModu = false) => {
    eklemeModuRef.current = eklemeModu;

    if (typeof window !== "undefined" && typeof window.showDirectoryPicker === "function") {
      try {
        const dirHandle = await window.showDirectoryPicker({ mode: "read" });
        if (!dirHandle) return;

        setYukleniyor(true);
        setYuklemeDurumMetni(`"${dirHandle.name}" klasörü taranıyor...`);

        const fileList = [];
        const readDirRecursive = async (handle, parentPath = "") => {
          for await (const entry of handle.values()) {
            const relPath = parentPath ? `${parentPath}/${entry.name}` : entry.name;
            if (entry.kind === "file") {
              const nameLower = entry.name.toLowerCase();
              if (nameLower.endsWith(".pdf") && !nameLower.startsWith("~$")) {
                try {
                  const f = await entry.getFile();
                  f._relativePath = `${dirHandle.name}/${relPath}`;
                  fileList.push(f);
                } catch (err) {
                  console.warn("Dosya okunamadı:", entry.name, err);
                }
              }
            } else if (entry.kind === "directory") {
              await readDirRecursive(entry, relPath);
            }
          }
        };

        await readDirRecursive(dirHandle, "");
        setYukleniyor(false);
        setYuklemeDurumMetni("");

        if (fileList.length === 0) {
          Modal.info({
            title: "PDF Dosyası Bulunamadı",
            content: `"${dirHandle.name}" klasöründe ve alt klasörlerinde hiç .pdf uzantılı dosya tespit edilemedi.`,
            okText: "Tamam"
          });
          return;
        }

        // Kurumsal Onay ve Analiz Modalı
        setKlasorOnayModal({
          open: true,
          klasorAdi: dirHandle.name,
          dosyaSayisi: fileList.length,
          files: fileList,
          eklemeModu,
          manuelDosyaSecimi: false
        });
        return;
      } catch (err) {
        setYukleniyor(false);
        setYuklemeDurumMetni("");
        if (err.name === "AbortError") {
          return; // Kullanıcı klasör seçiminden vazgeçti
        }
        console.warn("showDirectoryPicker hatası, fallback input:", err);
      }
    }

    // showDirectoryPicker desteklenmiyorsa veya hata verdiyse gizli input tetiklenir
    if (folderInputRef.current) {
      folderInputRef.current.value = "";
      folderInputRef.current.click();
    }
  };

  // Sunucu üzerinden klasör tara (PC / Ağ Klasör Yolu ile — Ön Eleme + Tekil Stream Uyumlu)
  const handleServerFolderScan = async () => {
    setYukleniyor(true);
    setYuklemeDurumMetni("Seçilen klasör taranıyor ve NCMEC dışı dosyalar ön elemeden geçiriliyor...");
    setYuklemeIlerleme({ mevcut: 0, toplam: 0 });
    try {
      const hedefKlasor = (klasorYolu || "").trim();
      const res = await fetch("/api/s3/scan-ncmec-folder", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          folderPath: hedefKlasor,
          metaOnly: true,
          onlyReportNamed: sadeceRaporNoIsimli
        })
      });
      const data = await res.json();
      if (!res.ok || !data.success) {
        throw new Error(data.error || "Klasör taranamadı.");
      }

      const sunucuToplamPdf = Number(data.totalPdfCount ?? (data.files?.length || 0));
      const sunucuOnElenen = Number(data.preFilteredCount || 0);
      const sunucuOnElenenAdlar = Array.isArray(data.preFilteredFiles) ? data.preFilteredFiles : [];

      if (sunucuToplamPdf === 0) {
        Modal.warning({
          title: "PDF Dosyası Bulunamadı",
          content: "Belirtilen klasörde hiç PDF dosyası bulunamadı.",
          okText: "Tamam"
        });
        setYukleniyor(false);
        setYuklemeDurumMetni("");
        return;
      }

      if (!data.files || data.files.length === 0) {
        Modal.info({
          title: "Uygun NCMEC Aday PDF Bulunamadı",
          content: (
            <div style={{ fontSize: 13, lineHeight: 1.6 }}>
              <p style={{ margin: "0 0 6px 0" }}>
                Belirtilen klasörde toplam <b>{sunucuToplamPdf}</b> adet PDF tespit edildi; ancak tamamı ön elemede NCMEC dışı dosya olarak atlandığı için hiçbir dosya açılmadı.
              </p>
              {sadeceRaporNoIsimli && (
                <p style={{ margin: 0, color: "#d97706", fontSize: 12 }}>
                  💡 <b>"Sadece Rapor No İsimli PDF'ler"</b> filtresi aktif. Farklı isimle kaydedilmiş orijinal NCMEC PDF'leriniz varsa bu seçeneğin işaretini kaldırıp tekrar tarayabilirsiniz.
                </p>
              )}
            </div>
          ),
          okText: "Tamam"
        });
        setYukleniyor(false);
        setYuklemeDurumMetni("");
        return;
      }

      const rootFolder = data.folder || hedefKlasor;
      const convertedFiles = [];
      for (let i = 0; i < data.files.length; i++) {
        const item = data.files[i];
        const rel = item.relativePath || item.name;
        setYuklemeDurumMetni(`Aday PDF Alınıyor (${i + 1} / ${data.files.length}): ${rel}`);
        setYuklemeIlerleme({ mevcut: i + 1, toplam: data.files.length });
        try {
          if (item.base64) {
            const binaryString = atob(item.base64);
            const bytes = new Uint8Array(binaryString.length);
            for (let b = 0; b < binaryString.length; b++) {
              bytes[b] = binaryString.charCodeAt(b);
            }
            const f = new File([bytes], item.name, { type: "application/pdf" });
            f._relativePath = rel;
            convertedFiles.push(f);
          } else {
            const pdfRes = await fetch(
              `/api/s3/ncmec-duzenleme/pdf?root=${encodeURIComponent(rootFolder)}&rel=${encodeURIComponent(rel)}`
            );
            if (!pdfRes.ok) {
              throw new Error(`HTTP ${pdfRes.status}`);
            }
            const blob = await pdfRes.blob();
            const f = new File([blob], item.name, { type: "application/pdf" });
            f._relativePath = rel;
            convertedFiles.push(f);
          }
        } catch (err) {
          console.error(`Dosya okuma hatası (${item.name}):`, err);
        }
      }

      await handleFilesChosen(convertedFiles, eklemeModuRef.current, {
        ekOnElenenSayisi: sunucuOnElenen,
        ekOnElenenAdlar: sunucuOnElenenAdlar,
        manuelDosyaSecimi: false,
        onElemeZatenYapildi: true
      });
    } catch (err) {
      Modal.error({
        title: "Klasör Tarama Hatası",
        content: err.message,
        okText: "Tamam"
      });
      setYukleniyor(false);
      setYuklemeDurumMetni("");
    }
  };

  // Tarayıcıdan Klasör veya Çoklu Dosya Seçimi (3 Katmanlı Akıllı Orijinal NCMEC Filtresi)
  const handleFilesChosen = async (files, forceAppend = false, secenekler = {}) => {
    const appendMode = forceAppend || eklemeModuRef.current;
    eklemeModuRef.current = false;

    const {
      ekOnElenenSayisi = 0,
      ekOnElenenAdlar = [],
      manuelDosyaSecimi = false,
      onElemeZatenYapildi = false
    } = secenekler;

    if ((!files || files.length === 0) && ekOnElenenSayisi === 0) return;
    const pdfFiles = Array.from(files || []).filter(f => {
      const name = (f.name || "").toLowerCase().trim();
      return (name.endsWith(".pdf") || f.type === "application/pdf") && !name.startsWith("~$");
    });
    if (pdfFiles.length === 0 && ekOnElenenSayisi === 0) {
      Modal.warning({
        title: "PDF Dosyası Bulunamadı",
        content: "Seçilen klasörlerde veya dosyalarda hiç .pdf uzantılı dosya bulunamadı.",
        okText: "Tamam"
      });
      return;
    }

    // KATMAN 1: Dosya adından ön eleme (eşleşmeyen evraklar hiç açılmaz / taranmaya çalışılmaz)
    let onElemeSayisi = Number(ekOnElenenSayisi) || 0;
    const elenenAdlar = [...ekOnElenenAdlar];
    const adayPdfFiles = [];

    if (onElemeZatenYapildi) {
      adayPdfFiles.push(...pdfFiles);
    } else {
      for (const file of pdfFiles) {
        const relPath = file._relativePath || file.webkitRelativePath || file.name;
        const kontrol = onElemePdfKontrol(file.name, {
          sadeceRaporNoIsimli,
          manuelDosyaSecimi
        });
        if (!kontrol.adayMi) {
          onElemeSayisi++;
          elenenAdlar.push(relPath);
          continue;
        }
        adayPdfFiles.push(file);
      }
    }

    const toplamIncelenenPdf = adayPdfFiles.length + onElemeSayisi;

    if (adayPdfFiles.length === 0) {
      Modal.info({
        title: "NCMEC Raporu Bulunamadı",
        content: (
          <div style={{ fontSize: 13, lineHeight: 1.6 }}>
            <p style={{ margin: "0 0 6px 0" }}>
              Seçilen klasörlerdeki <b>{toplamIncelenenPdf}</b> adet PDF dosyasının tamamı ön elemede NCMEC dışı olarak tespit edildiği için taranmadan atlandı.
            </p>
            {sadeceRaporNoIsimli && (
              <p style={{ margin: 0, color: "#d97706", fontSize: 12 }}>
                💡 <b>"Sadece Rapor No İsimli PDF'ler"</b> seçeneği aktif. Farklı dosya adıyla kaydedilmiş orijinal NCMEC PDF'leriniz varsa bu seçeneği kapatarak tekrar deneyebilirsiniz.
              </p>
            )}
          </div>
        ),
        okText: "Tamam"
      });
      return;
    }

    setYukleniyor(true);
    setYuklemeIlerleme({ mevcut: 0, toplam: adayPdfFiles.length });
    const okunanlar = [];
    let kesinSayisi = 0;
    let icerikElenenSayisi = 0;

    // KATMAN 2 & 3: Yalnızca aday PDF'lerin 1. sayfasında hızlı orijinal CyberTipline imzası kontrol edilir
    for (let i = 0; i < adayPdfFiles.length; i++) {
      const file = adayPdfFiles[i];
      const relPath = file._relativePath || file.webkitRelativePath || file.name;
      setYuklemeDurumMetni(`Orijinal NCMEC PDF Doğrulanıyor (${i + 1} / ${adayPdfFiles.length}): ${relPath}`);
      setYuklemeIlerleme({ mevcut: i + 1, toplam: adayPdfFiles.length });

      try {
        const arrayBuffer = await file.arrayBuffer();
        const { isNcmec, metin, thumbBase64, pageCount } = await extractOriginalNcmecPdf(arrayBuffer, file.name);

        if (!isNcmec) {
          icerikElenenSayisi++;
          elenenAdlar.push(relPath);
          continue;
        }

        const parsed = parseNcmecReportText(metin, file.name.replace(/\.pdf$/i, ""));
        const temizRaporNo = String(parsed.raporNo || "").trim();
        if (!/^\d{6,12}$/.test(temizRaporNo)) {
          icerikElenenSayisi++;
          elenenAdlar.push(relPath);
          continue;
        }

        kesinSayisi++;
        okunanlar.push({
          ...parsed,
          raporNo: temizRaporNo,
          geciciId: `ncmec_tmp_${Date.now()}_${i}_${Math.random().toString(36).slice(2, 6)}`,
          secili: true,
          ncmecSinif: "kesin_ncmec",
          rawFile: file,
          _thumb: thumbBase64 || "",
          _page_count: pageCount || 1,
          _kaynak: file.name,
          _klasorYolu: relPath,
          _dosyaBoyutu: file.size || 0
        });
      } catch (err) {
        console.warn(`PDF okuma/doğrulama atlandı (${file.name}):`, err);
        icerikElenenSayisi++;
        elenenAdlar.push(relPath);
      }
    }

    const toplamElenenSayisi = onElemeSayisi + icerikElenenSayisi;

    setYukleniyor(false);
    setYuklemeDurumMetni("");

    setTaramaOzeti(prev => ({
      toplamPdf: (appendMode ? prev.toplamPdf : 0) + toplamIncelenenPdf,
      kesinNcmec: (appendMode ? prev.kesinNcmec : 0) + kesinSayisi,
      olasiNcmec: 0,
      onElemeElenen: (appendMode ? (prev.onElemeElenen || 0) : 0) + onElemeSayisi,
      icerikElenen: (appendMode ? (prev.icerikElenen || 0) : 0) + icerikElenenSayisi,
      elenenPdf: (appendMode ? prev.elenenPdf : 0) + toplamElenenSayisi,
      elenenDosyaAdlari: appendMode ? [...prev.elenenDosyaAdlari, ...elenenAdlar] : elenenAdlar
    }));

    if (okunanlar.length > 0) {
      duzenleVeBirlestirGeciciListe(okunanlar, appendMode);
      setOnizlemeModalAcik(true);
    } else {
      Modal.info({
        title: "Orijinal NCMEC Raporu Bulunamadı",
        content: (
          <div style={{ fontSize: 13, lineHeight: 1.6 }}>
            <p style={{ margin: "0 0 6px 0" }}>
              Seçilen klasörlerde toplam <b>{toplamIncelenenPdf}</b> adet PDF kontrol edildi ancak orijinal İngilizce NCMEC CyberTipline raporu tespit edilemedi.
            </p>
            {toplamElenenSayisi > 0 && (
              <p style={{ margin: "0 0 6px 0", color: "var(--text-secondary)", fontSize: 12 }}>
                ℹ️ <b>{onElemeSayisi}</b> adet dosya adından hiç açılmadan atlandı; <b>{icerikElenenSayisi}</b> adet dosya ise 1. sayfa CyberTipline imza kontrolünde elendi (EBYS, talimat, fezleke, Türkçe çeviri/analiz vb.).
              </p>
            )}
            {sadeceRaporNoIsimli && (
              <p style={{ margin: 0, color: "#d97706", fontSize: 12 }}>
                💡 <b>"Sadece Rapor No İsimli PDF'ler"</b> filtresi açık. Dosya adı rapor numarası olmayan orijinal NCMEC PDF'leriniz varsa bu seçeneği kapatıp tekrar deneyebilirsiniz.
              </p>
            )}
          </div>
        ),
        okText: "Tamam"
      });
    }
  };

  // Sürükle-Bırak (Drag and Drop — İç İçe Klasör Tarama Desteğiyle)
  const handleDrop = async (e) => {
    e.preventDefault();
    e.stopPropagation();
    setIsDragOver(false);
    const items = e.dataTransfer?.items;
    const files = e.dataTransfer?.files;

    if (items && items.length > 0) {
      const fileList = [];
      const readAllDirectoryEntries = async (dirReader) => {
        const allEntries = [];
        while (true) {
          const batch = await new Promise(res => dirReader.readEntries(res, () => res([])));
          if (!batch || batch.length === 0) break;
          allEntries.push(...batch);
        }
        return allEntries;
      };

      const traverseFileTree = async (item, parentPath = "") => {
        if (!item) return;
        if (item.isFile) {
          const f = await new Promise(res => item.file(res, () => res(null)));
          if (f && f.name.toLowerCase().endsWith(".pdf")) {
            f._relativePath = parentPath ? `${parentPath}/${f.name}` : f.name;
            fileList.push(f);
          }
        } else if (item.isDirectory) {
          const dirReader = item.createReader();
          const entries = await readAllDirectoryEntries(dirReader);
          const nextParent = parentPath ? `${parentPath}/${item.name}` : item.name;
          for (const ent of entries) {
            await traverseFileTree(ent, nextParent);
          }
        }
      };

      const promises = [];
      for (let i = 0; i < items.length; i++) {
        const ent = items[i].webkitGetAsEntry ? items[i].webkitGetAsEntry() : null;
        if (ent) promises.push(traverseFileTree(ent, ""));
      }
      await Promise.all(promises);

      if (fileList.length > 0) {
        const folderName = fileList[0]._relativePath?.split("/")[0] || "Sürüklenen Klasör";
        setKlasorOnayModal({
          open: true,
          klasorAdi: folderName,
          dosyaSayisi: fileList.length,
          files: fileList,
          eklemeModu: onizlemeModalAcik,
          manuelDosyaSecimi: false
        });
        return;
      }
    }

    if (files && files.length > 0) {
      const pdfFiles = Array.from(files).filter(f => f.name?.toLowerCase().endsWith(".pdf"));
      if (pdfFiles.length > 0) {
        setKlasorOnayModal({
          open: true,
          klasorAdi: pdfFiles.length === 1 ? pdfFiles[0].name : `${pdfFiles.length} Adet PDF Belgesi`,
          dosyaSayisi: pdfFiles.length,
          files: pdfFiles,
          eklemeModu: onizlemeModalAcik,
          manuelDosyaSecimi: true
        });
      }
    }
  };

  // Önizleme Ekranındaki Seçili Raporları Onaylayıp (PDF Önizlemeleriyle Birlikte) Sisteme Ekleme
  const handleOnizlemeOnayla = async () => {
    const seciliOlanlar = okunanGeciciKayitlar.filter(r => r.secili !== false);
    if (seciliOlanlar.length === 0) {
      message.warning("Lütfen sisteme eklenecek en az 1 adet NCMEC raporu seçin.");
      return;
    }

    setKaydediliyor(true);
    setYukleniyor(true);
    setYuklemeIlerleme({ mevcut: 0, toplam: seciliOlanlar.length });

    try {
      const mevcutMap = new Map();
      kayitlar.forEach(k => mevcutMap.set(String(k.raporNo).trim(), { ...k }));

      let eklenenSayisi = 0;
      let guncellenenSayisi = 0;
      let atlananSayisi = 0;
      const yuklemeHataliRaporlar = [];
      const simdi = new Date().toISOString();

      for (let i = 0; i < seciliOlanlar.length; i++) {
        const yeni = seciliOlanlar[i];
        const rNo = String(yeni.raporNo || "").trim();
        if (!rNo) continue;

        const kayitMevcut = mevcutMap.get(rNo);
        if (kayitMevcut && mukerrerDavranis === "atla") {
          atlananSayisi++;
          continue;
        }

        setYuklemeDurumMetni(`PDF Önizlemesi Sisteme Kaydediliyor (${i + 1} / ${seciliOlanlar.length}): Rapor #${rNo}`);
        setYuklemeIlerleme({ mevcut: i + 1, toplam: seciliOlanlar.length });

        let pdfUrl = yeni._pdf_url || "";
        // Veritabanını base64 görsel ile şişirmemek için yalnızca sunucu URL'si olan küçük resimleri koru
        let thumbUrl = (yeni._thumb && !String(yeni._thumb).startsWith("data:")) ? yeni._thumb : "";
        if (yeni.rawFile) {
          try {
            const upRes = await uploadNcmecPdfFile(yeni.rawFile, rNo, yeni._thumb);
            if (upRes?.pdfUrl) pdfUrl = upRes.pdfUrl;
            if (upRes?.thumbUrl) thumbUrl = upRes.thumbUrl;
          } catch (upErr) {
            console.warn(`PDF sunucuya yüklenemedi (${rNo}):`, upErr);
            yuklemeHataliRaporlar.push(rNo);
          }
        }

        if (kayitMevcut) {
          // Yeni PDF/thumbnail yüklendiyse sunucudaki eski yetim dosyaları temizle
          if (pdfUrl && kayitMevcut._pdf_url && kayitMevcut._pdf_url !== pdfUrl && kayitMevcut._pdf_url.startsWith("/api/s3/ncmec-pdf/")) {
            fetch(kayitMevcut._pdf_url, { method: "DELETE" }).catch(() => {});
          }
          if (thumbUrl && kayitMevcut._thumb && kayitMevcut._thumb !== thumbUrl && kayitMevcut._thumb.startsWith("/api/s3/ncmec-thumb/")) {
            fetch(kayitMevcut._thumb, { method: "DELETE" }).catch(() => {});
          }

          const eskiThumb = (kayitMevcut._thumb && !String(kayitMevcut._thumb).startsWith("data:")) ? kayitMevcut._thumb : "";
          mevcutMap.set(rNo, {
            ...kayitMevcut,
            adiSoyadi: yeni.adiSoyadi || kayitMevcut.adiSoyadi,
            eposta: yeni.eposta || kayitMevcut.eposta,
            telefon: yeni.telefon || kayitMevcut.telefon,
            kullaniciAdi: yeni.kullaniciAdi || kayitMevcut.kullaniciAdi,
            platform: yeni.platform || kayitMevcut.platform,
            olayZamani: yeni.olayZamani || kayitMevcut.olayZamani,
            sistemKayitTarihi: yeni.sistemKayitTarihi || kayitMevcut.sistemKayitTarihi,
            yuklemeTarihi: kayitMevcut.yuklemeTarihi || yeni.yuklemeTarihi || simdi,
            adres: topluAdres.trim() ? topluAdres.trim() : (yeni.adres || kayitMevcut.adres || ""),
            ebysNo: topluEbysNo.trim() ? topluEbysNo.trim() : (yeni.ebysNo || kayitMevcut.ebysNo || ""),
            aciklama: topluAciklama.trim() ? topluAciklama.trim() : (yeni.aciklama || kayitMevcut.aciklama || ""),
            akibet: topluAkibet.trim() ? topluAkibet.trim() : (yeni.akibet || kayitMevcut.akibet || ""),
            _pdf_url: pdfUrl || kayitMevcut._pdf_url || "",
            _thumb: thumbUrl || eskiThumb,
            _page_count: yeni._page_count || kayitMevcut._page_count || 1,
            _kaynak: yeni._kaynak || kayitMevcut._kaynak || "",
            _klasorYolu: yeni._klasorYolu || kayitMevcut._klasorYolu || ""
          });
          guncellenenSayisi++;
        } else {
          const temizKayit = { ...yeni };
          delete temizKayit.rawFile;
          delete temizKayit.geciciId;
          delete temizKayit.secili;

          mevcutMap.set(rNo, {
            ...temizKayit,
            raporNo: rNo,
            yuklemeTarihi: yeni.yuklemeTarihi || simdi,
            adres: topluAdres.trim() || yeni.adres || "",
            ebysNo: topluEbysNo.trim() || yeni.ebysNo || "",
            aciklama: topluAciklama.trim() || yeni.aciklama || "",
            akibet: topluAkibet.trim() || yeni.akibet || "",
            _pdf_url: pdfUrl || "",
            _thumb: thumbUrl || "",
            _page_count: yeni._page_count || 1,
            _kaynak: yeni._kaynak || "",
            _klasorYolu: yeni._klasorYolu || ""
          });
          eklenenSayisi++;
        }
      }

      const sonListe = Array.from(mevcutMap.values()).sort((a, b) => {
        const tA = parseTarihSaatZamani(a.sistemKayitTarihi || a.yuklemeTarihi);
        const tB = parseTarihSaatZamani(b.sistemKayitTarihi || b.yuklemeTarihi);
        if (tA !== tB) return tB - tA;
        return (Number(b.raporNo) || 0) - (Number(a.raporNo) || 0);
      });
      kayitlariKaydet(sonListe);

      setOnizlemeModalAcik(false);
      setOkunanGeciciKayitlar([]);
      setTopluAdres("");
      setTopluEbysNo("");
      setTopluAciklama("");
      setTopluAkibet("");

      const modalFn = yuklemeHataliRaporlar.length > 0 ? Modal.warning : Modal.success;
      modalFn({
        title: yuklemeHataliRaporlar.length > 0 ? "İşlem Tamamlandı (Bazı PDF Dosyaları Yüklenemedi)" : "İşlem Başarıyla Tamamlandı",
        content: (
          <div style={{ fontSize: 13, lineHeight: 1.6 }}>
            <p style={{ margin: "4px 0" }}>• <b>{eklenenSayisi}</b> adet yeni NCMEC raporu sisteme eklendi.</p>
            {guncellenenSayisi > 0 && <p style={{ margin: "4px 0" }}>• <b>{guncellenenSayisi}</b> adet mükerrer rapor güncellendi.</p>}
            {atlananSayisi > 0 && <p style={{ margin: "4px 0", color: "var(--text-secondary)" }}>• {atlananSayisi} adet sistemde mevcut rapor atlandı.</p>}
            {yuklemeHataliRaporlar.length > 0 && (
              <p style={{ margin: "8px 0 0 0", color: "#d97706", fontWeight: 500 }}>
                ⚠️ <b>{yuklemeHataliRaporlar.length}</b> adet raporun PDF dosyası sunucuya yüklenemedi ({yuklemeHataliRaporlar.slice(0, 5).join(", ")}{yuklemeHataliRaporlar.length > 5 ? "..." : ""}). Kayıt bilgileri tabloya eklendi ancak PDF önizlemesi ve Analize Aktar özelliği için ilgili PDF'i tekrar yüklemeniz önerilir.
              </p>
            )}
          </div>
        ),
        okText: "Tamam"
      });
    } finally {
      setKaydediliyor(false);
      setYukleniyor(false);
      setYuklemeDurumMetni("");
    }
  };

  // Tekil Satır Hızlı Akıbet Güncelleme
  const handleAkibetKaydet = () => {
    if (!akibetDuzenlenenSatir) return;
    let yeniAkibetMetni = secilenAkibetTuru;
    if (secilenAkibetTarihi) yeniAkibetMetni += ` ${secilenAkibetTarihi}`;
    if (akibetOzelNot.trim()) yeniAkibetMetni += ` (${akibetOzelNot.trim()})`;

    const guncel = kayitlar.map(k => {
      if (k.raporNo === akibetDuzenlenenSatir.raporNo) {
        return { ...k, akibet: yeniAkibetMetni.trim() };
      }
      return k;
    });
    kayitlariKaydet(guncel);
    setAkibetModalAcik(false);
    setAkibetDuzenlenenSatir(null);
  };

  // Tekil Satır Tam Düzenleme Modalını Aç
  const handleDuzenleAc = (kayit) => {
    if (!kayit) return;
    setDuzenleOrijinalRaporNo(String(kayit.raporNo || ""));
    setDuzenleForm({
      raporNo: kayit.raporNo || "",
      adiSoyadi: kayit.adiSoyadi || "",
      eposta: kayit.eposta || "",
      telefon: kayit.telefon || "",
      kullaniciAdi: kayit.kullaniciAdi || "",
      platform: kayit.platform || "",
      olayZamani: kayit.olayZamani || "",
      sistemKayitTarihi: kayit.sistemKayitTarihi || "",
      adres: kayit.adres || "",
      ebysNo: kayit.ebysNo || "",
      aciklama: kayit.aciklama || "",
      akibet: kayit.akibet || ""
    });
    setDuzenleModalAcik(true);
  };

  // Tekil Satır Tam Düzenleme Kaydet
  const handleDuzenleKaydet = () => {
    const yeniRaporNo = String(duzenleForm.raporNo || "").trim();
    if (!yeniRaporNo) {
      message.warning("Rapor No alanı boş bırakılamaz.");
      return;
    }
    if (yeniRaporNo !== duzenleOrijinalRaporNo) {
      const cakisma = kayitlar.some(k => String(k.raporNo || "").trim() === yeniRaporNo);
      if (cakisma) {
        message.error(`"${yeniRaporNo}" numaralı başka bir rapor zaten listede kayıtlı.`);
        return;
      }
    }

    const guncel = kayitlar.map(k => {
      if (String(k.raporNo || "") === duzenleOrijinalRaporNo) {
        return {
          ...k,
          raporNo: yeniRaporNo,
          adiSoyadi: String(duzenleForm.adiSoyadi || "").trim(),
          eposta: String(duzenleForm.eposta || "").trim(),
          telefon: String(duzenleForm.telefon || "").trim(),
          kullaniciAdi: String(duzenleForm.kullaniciAdi || "").trim().replace(/^@/, ""),
          platform: String(duzenleForm.platform || "").trim(),
          olayZamani: String(duzenleForm.olayZamani || "").trim(),
          sistemKayitTarihi: String(duzenleForm.sistemKayitTarihi || "").trim(),
          adres: String(duzenleForm.adres || "").trim(),
          ebysNo: String(duzenleForm.ebysNo || "").trim(),
          aciklama: String(duzenleForm.aciklama || "").trim(),
          akibet: String(duzenleForm.akibet || "").trim()
        };
      }
      return k;
    });

    kayitlariKaydet(guncel);
    if (yeniRaporNo !== duzenleOrijinalRaporNo) {
      setSeciliRaporNolar(prev => prev.map(r => (r === duzenleOrijinalRaporNo ? yeniRaporNo : r)));
    }
    setDuzenleModalAcik(false);
    message.success("Rapor bilgileri başarıyla güncellendi.");
  };

  // Satır İçi Hızlı Düzenleme (Adres, EBYS No & Açıklama)
  const handleHucreDegistir = (raporNo, alan, deger) => {
    const guncel = kayitlar.map(k => {
      if (k.raporNo === raporNo) {
        return { ...k, [alan]: deger };
      }
      return k;
    });
    kayitlariKaydet(guncel);
  };

  // Tekil Satır Silme
  const handleSatirSil = (raporNo) => {
    const silinecek = kayitlar.find(k => k.raporNo === raporNo);
    if (silinecek?._pdf_url && silinecek._pdf_url.startsWith("/api/s3/ncmec-pdf/")) {
      fetch(silinecek._pdf_url, { method: "DELETE" }).catch(() => {});
    }
    if (silinecek?._thumb && silinecek._thumb.startsWith("/api/s3/ncmec-thumb/")) {
      fetch(silinecek._thumb, { method: "DELETE" }).catch(() => {});
    }
    const guncel = kayitlar.filter(k => k.raporNo !== raporNo);
    kayitlariKaydet(guncel);
    setSeciliRaporNolar(prev => prev.filter(r => r !== raporNo));
  };

  // Seçili Satırları Toplu Silme
  const handleSecilenleriSil = () => {
    if (seciliRaporNolar.length === 0) return;
    const seciliSet = new Set(seciliRaporNolar);
    kayitlar.forEach(k => {
      if (seciliSet.has(k.raporNo)) {
        if (k._pdf_url && k._pdf_url.startsWith("/api/s3/ncmec-pdf/")) {
          fetch(k._pdf_url, { method: "DELETE" }).catch(() => {});
        }
        if (k._thumb && k._thumb.startsWith("/api/s3/ncmec-thumb/")) {
          fetch(k._thumb, { method: "DELETE" }).catch(() => {});
        }
      }
    });
    const guncel = kayitlar.filter(k => !seciliSet.has(k.raporNo));
    kayitlariKaydet(guncel);
    setSeciliRaporNolar([]);
  };

  // Seçili Satırlara Toplu Adres, EBYS No veya Akıbet Atama
  const handleTopluIslemUygula = () => {
    if (seciliRaporNolar.length === 0 || !topluIslemDeger.trim()) return;
    const seciliSet = new Set(seciliRaporNolar);
    const guncel = kayitlar.map(k => {
      if (seciliSet.has(k.raporNo)) {
        if (topluIslemTuru === "adres") return { ...k, adres: topluIslemDeger.trim() };
        if (topluIslemTuru === "ebys") return { ...k, ebysNo: topluIslemDeger.trim() };
        if (topluIslemTuru === "akibet") return { ...k, akibet: topluIslemDeger.trim() };
        if (topluIslemTuru === "aciklama") return { ...k, aciklama: topluIslemDeger.trim() };
      }
      return k;
    });
    kayitlariKaydet(guncel);
    setTopluIslemModalAcik(false);
    setTopluIslemDeger("");
  };

  // Excel'e Aktar (.xlsx) — Birebir 13 Sütun (Aktif Sıralama ve Filtrelerle)
  const handleExportExcel = () => {
    if (kayitlar.length === 0) {
      message.warning("Dışa aktarılacak kayıt bulunmuyor.");
      return;
    }
    if (filtrelenmisKayitlar.length === 0) {
      message.warning("Aktif filtrelere uyan kayıt bulunmuyor.");
      return;
    }

    const satirlar = filtrelenmisKayitlar.map(k => ({
      "Rapor No": k.raporNo || "",
      "Adı Soyadı": k.adiSoyadi || "",
      "E-Posta": k.eposta || "",
      "Telefon": k.telefon ? String(k.telefon) : "",
      "Kullanıcı Adı": k.kullaniciAdi || "",
      "Platform": k.platform || "",
      "Olay Zamanı": k.olayZamani || "",
      "Sistem Kayıt Tarihi": k.sistemKayitTarihi || "",
      "Adres": k.adres || "",
      "EBYS No": k.ebysNo || "",
      "Açıklama": k.aciklama || "",
      "Akıbet": k.akibet || "",
      "Akıbet Gir": ""
    }));

    const ws = XLSX.utils.json_to_sheet(satirlar);
    ws["!cols"] = [
      { wch: 14 },
      { wch: 22 },
      { wch: 28 },
      { wch: 18 },
      { wch: 18 },
      { wch: 18 },
      { wch: 18 },
      { wch: 18 },
      { wch: 26 },
      { wch: 24 },
      { wch: 16 },
      { wch: 32 },
      { wch: 14 }
    ];

    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "NCMEC_Rapor_Listesi");
    const dosyaAdi = `NCMEC_Toplu_Raporlar_${new Date().toISOString().slice(0, 10)}.xlsx`;
    XLSX.writeFile(wb, dosyaAdi);
    message.success(`${filtrelenmisKayitlar.length} kayıt aktif sıralama ve filtrelerle Excel'e aktarıldı.`);
  };

  // Excel'den İçe Aktar / Güncelle (.xlsx / .xls)
  const handleImportExcel = (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const data = new Uint8Array(evt.target.result);
        const wb = XLSX.read(data, { type: "array" });
        const sheetName = wb.SheetNames[0];
        const sheet = wb.Sheets[sheetName];
        const rawJson = XLSX.utils.sheet_to_json(sheet, { raw: false, defval: "" });

        if (!rawJson || rawJson.length === 0) {
          message.warning("Excel dosyasında veri bulunamadı.");
          return;
        }

        const normalizeHeader = (row, ...keys) => {
          for (const k of keys) {
            const found = Object.keys(row).find(x => x.toLowerCase().trim() === k.toLowerCase().trim());
            if (found && row[found] !== undefined && row[found] !== null) return String(row[found]).trim();
          }
          return "";
        };

        const parsedList = rawJson.map((row, idx) => ({
          raporNo: normalizeHeader(row, "Rapor No", "RaporNo", "Report ID", "Report No"),
          adiSoyadi: normalizeHeader(row, "Adı Soyadı", "Adi Soyadi", "Name", "Suspect Name"),
          eposta: normalizeHeader(row, "E-Posta", "Eposta", "Email", "Email Address"),
          telefon: normalizeHeader(row, "Telefon", "Phone", "Phone Number", "Mobile Phone"),
          kullaniciAdi: normalizeHeader(row, "Kullanıcı Adı", "Kullanici Adi", "Screen Name", "Username"),
          platform: normalizeHeader(row, "Platform", "ESP", "Service Provider"),
          olayZamani: normalizeHeader(row, "Olay Zamanı", "Olay Zamani", "Incident Time"),
          sistemKayitTarihi: normalizeHeader(row, "Sistem Kayıt Tarihi", "Sistem Kayit Tarihi", "Received Date"),
          yuklemeTarihi: normalizeHeader(row, "Evrak Yükleme Tarihi", "Yükleme Tarihi", "Yukleme Tarihi", "Upload Date") || new Date().toISOString(),
          adres: normalizeHeader(row, "Adres", "Address", "Konum", "İl/İlçe", "Il/Ilce"),
          ebysNo: normalizeHeader(row, "EBYS No", "EBYS", "Evrak No"),
          aciklama: normalizeHeader(row, "Açıklama", "Aciklama", "Not"),
          akibet: normalizeHeader(row, "Akıbet", "Akibet", "Durum"),
          geciciId: `ncmec_xls_${Date.now()}_${idx}_${Math.random().toString(36).slice(2, 6)}`,
          secili: true,
          _kaynak: file.name,
          _klasorYolu: `${file.name} (Satır ${idx + 2})`
        })).filter(r => r.raporNo);

        if (parsedList.length === 0) {
          message.error("Excel'de geçerli 'Rapor No' sütunu bulunamadı.");
          return;
        }

        setTaramaOzeti({
          toplamPdf: parsedList.length,
          kesinNcmec: parsedList.length,
          olasiNcmec: 0,
          elenenPdf: 0,
          elenenDosyaAdlari: []
        });
        duzenleVeBirlestirGeciciListe(parsedList, false);
        setOnizlemeModalAcik(true);
      } catch (err) {
        message.error("Excel dosyası okunamadı: " + err.message);
      } finally {
        if (excelInputRef.current) excelInputRef.current.value = "";
      }
    };
    reader.readAsArrayBuffer(file);
  };

  // İstatistikler
  const istatistikler = useMemo(() => {
    const toplam = kayitlar.length;
    const platformSet = new Set(kayitlar.map(k => k.platform).filter(Boolean));
    const akibetiGirilen = kayitlar.filter(k => k.akibet && k.akibet.trim()).length;
    const bekleyen = toplam - akibetiGirilen;
    return { toplam, platformSayisi: platformSet.size, akibetiGirilen, bekleyen };
  }, [kayitlar]);

  // Filtreleme
  const platformlar = useMemo(() => {
    const set = new Set();
    kayitlar.forEach(k => { if (k.platform) set.add(k.platform); });
    return Array.from(set).sort();
  }, [kayitlar]);

  const akibetler = useMemo(() => {
    const set = new Set();
    kayitlar.forEach(k => { if (k.akibet) set.add(k.akibet); });
    return Array.from(set).sort((a, b) => a.localeCompare(b, "tr-TR"));
  }, [kayitlar]);

  const adresler = useMemo(() => {
    const set = new Set();
    kayitlar.forEach(k => {
      const v = String(k.adres || "").trim();
      if (v) set.add(v);
    });
    return Array.from(set).sort((a, b) => a.localeCompare(b, "tr-TR"));
  }, [kayitlar]);

  const aktifSutunFiltreSayisi = useMemo(
    () => Object.values(sutunFiltreleri).filter(v => String(v || "").trim() !== "").length,
    [sutunFiltreleri]
  );

  const handleSutunFiltreDegistir = (alan, deger) => {
    setSutunFiltreleri(prev => ({ ...prev, [alan]: deger }));
  };

  const filtrelenmisKayitlar = useMemo(() => {
    const aktifSutunlar = Object.entries(sutunFiltreleri)
      .map(([alan, val]) => [alan, String(val || "").trim().toLocaleLowerCase("tr-TR")])
      .filter(([, val]) => val !== "");

    const list = kayitlar.filter(k => {
      if (platformFiltre !== "tumu" && k.platform !== platformFiltre) return false;
      if (akibetFiltre !== "tumu" && k.akibet !== akibetFiltre) return false;
      if (aramaMetni.trim()) {
        const q = aramaMetni.toLocaleLowerCase("tr-TR");
        const metin = [
          k.raporNo, k.adiSoyadi, k.eposta, k.telefon,
          k.kullaniciAdi, k.platform, k.olayZamani, k.sistemKayitTarihi,
          k.adres, k.ebysNo, k.aciklama, k.akibet
        ].join(" ").toLocaleLowerCase("tr-TR");
        if (!metin.includes(q)) return false;
      }
      for (const [alan, aranan] of aktifSutunlar) {
        const hucre = String(k[alan] || "").toLocaleLowerCase("tr-TR");
        if (!hucre.includes(aranan)) return false;
      }
      return true;
    });

    const metinSirala = (aVal, bVal, yon) => {
      const aStr = String(aVal || "").trim();
      const bStr = String(bVal || "").trim();
      if (!aStr && !bStr) return 0;
      if (!aStr) return 1;
      if (!bStr) return -1;
      const cmp = aStr.localeCompare(bStr, "tr-TR", { numeric: true, sensitivity: "base" });
      return yon === "asc" ? cmp : -cmp;
    };

    const altCizgiIdx = siralamaKriteri.lastIndexOf("_");
    const alan = altCizgiIdx > 0 ? siralamaKriteri.slice(0, altCizgiIdx) : siralamaKriteri;
    const yon = altCizgiIdx > 0 ? siralamaKriteri.slice(altCizgiIdx + 1) : "asc";

    return [...list].sort((a, b) => {
      let fark = 0;
      if (alan === "sistemKayit") {
        const tA = parseTarihSaatZamani(a.sistemKayitTarihi || a.yuklemeTarihi);
        const tB = parseTarihSaatZamani(b.sistemKayitTarihi || b.yuklemeTarihi);
        fark = yon === "asc" ? tA - tB : tB - tA;
      } else if (alan === "yuklemeTarihi") {
        const tA = parseTarihSaatZamani(a.yuklemeTarihi || a.sistemKayitTarihi);
        const tB = parseTarihSaatZamani(b.yuklemeTarihi || b.sistemKayitTarihi);
        fark = yon === "asc" ? tA - tB : tB - tA;
      } else if (alan === "olayZamani") {
        const tA = parseTarihSaatZamani(a.olayZamani);
        const tB = parseTarihSaatZamani(b.olayZamani);
        fark = yon === "asc" ? tA - tB : tB - tA;
      } else if (alan === "raporNo") {
        const nA = Number(a.raporNo) || 0;
        const nB = Number(b.raporNo) || 0;
        fark = yon === "asc" ? nA - nB : nB - nA;
      } else if ([
        "adiSoyadi", "eposta", "telefon", "kullaniciAdi",
        "platform", "adres", "ebysNo", "aciklama", "akibet"
      ].includes(alan)) {
        fark = metinSirala(a[alan], b[alan], yon);
      }

      if (fark !== 0) return fark;
      return yon === "asc"
        ? (Number(a.raporNo) || 0) - (Number(b.raporNo) || 0)
        : (Number(b.raporNo) || 0) - (Number(a.raporNo) || 0);
    });
  }, [kayitlar, platformFiltre, akibetFiltre, aramaMetni, sutunFiltreleri, siralamaKriteri]);

  // Kolon Başlığına Tıklayarak Sıralama Yönünü Değiştirme (Tüm 12 Sütun)
  const handleKolonSiralama = (alan) => {
    if (alan === "sistemKayit") {
      setSiralamaKriteri(prev => {
        if (prev === "sistemKayit_desc" || prev === "yuklemeTarihi_desc") return "sistemKayit_asc";
        return "sistemKayit_desc";
      });
      return;
    }
    const varsayilanDesc = alan === "yuklemeTarihi" || alan === "olayZamani" || alan === "raporNo";
    setSiralamaKriteri(prev => {
      if (varsayilanDesc) {
        return prev === `${alan}_desc` ? `${alan}_asc` : `${alan}_desc`;
      }
      return prev === `${alan}_asc` ? `${alan}_desc` : `${alan}_asc`;
    });
  };

  const getSiralamaIkonu = (alan) => {
    if (alan === "sistemKayit") {
      if (siralamaKriteri === "sistemKayit_asc" || siralamaKriteri === "yuklemeTarihi_asc") {
        return <span style={{ color: "#ea580c", marginLeft: 4, fontWeight: "bold" }}>▲</span>;
      }
      if (siralamaKriteri === "sistemKayit_desc" || siralamaKriteri === "yuklemeTarihi_desc") {
        return <span style={{ color: "#ea580c", marginLeft: 4, fontWeight: "bold" }}>▼</span>;
      }
      return <span style={{ color: "var(--text-secondary)", opacity: 0.35, marginLeft: 4, fontSize: 11 }}>↕</span>;
    }
    if (siralamaKriteri === `${alan}_asc`) {
      return <span style={{ color: "#ea580c", marginLeft: 4, fontWeight: "bold" }}>▲</span>;
    }
    if (siralamaKriteri === `${alan}_desc`) {
      return <span style={{ color: "#ea580c", marginLeft: 4, fontWeight: "bold" }}>▼</span>;
    }
    return <span style={{ color: "var(--text-secondary)", opacity: 0.35, marginLeft: 4, fontSize: 11 }}>↕</span>;
  };

  // Filtre veya sıralama değişince 1. sayfaya dön
  useEffect(() => {
    setCurrentPage(1);
  }, [aramaMetni, platformFiltre, akibetFiltre, sutunFiltreleri, siralamaKriteri]);

  const efektifPageSize = pageSize === "all" ? Math.max(1, filtrelenmisKayitlar.length) : pageSize;
  const toplamSayfa = Math.max(1, Math.ceil(filtrelenmisKayitlar.length / efektifPageSize));
  const guvenliSayfa = Math.min(currentPage, toplamSayfa);

  const gosterilenKayitlar = useMemo(() => {
    if (pageSize === "all") return filtrelenmisKayitlar;
    const bas = (guvenliSayfa - 1) * efektifPageSize;
    return filtrelenmisKayitlar.slice(bas, bas + efektifPageSize);
  }, [filtrelenmisKayitlar, pageSize, guvenliSayfa, efektifPageSize]);

  const tumSayfaSecili = gosterilenKayitlar.length > 0 && gosterilenKayitlar.every(k => seciliRaporNolar.includes(k.raporNo));

  // Tümünü Seç / Kaldır (aktif sayfadaki kayıtlar)
  const handleSelectAll = (checked) => {
    const sayfaIds = gosterilenKayitlar.map(k => k.raporNo);
    if (checked) {
      setSeciliRaporNolar(prev => Array.from(new Set([...prev, ...sayfaIds])));
    } else {
      const sayfaSet = new Set(sayfaIds);
      setSeciliRaporNolar(prev => prev.filter(id => !sayfaSet.has(id)));
    }
  };

  const handleSelectRow = (raporNo, checked) => {
    if (checked) {
      setSeciliRaporNolar(prev => [...prev, raporNo]);
    } else {
      setSeciliRaporNolar(prev => prev.filter(r => r !== raporNo));
    }
  };

  // Seçili tek raporu NCMEC Rapor Analizi ekranına aktar ve otomatik analiz başlat
  const handleAnalizeAktar = async () => {
    if (seciliRaporNolar.length === 0) return;
    if (seciliRaporNolar.length > 1) {
      Modal.warning({
        title: "Tek Rapor Seçilmelidir",
        content: `NCMEC Rapor Analizi bölümüne raporlar yalnızca tek tek aktarılabilir. Şu anda ${seciliRaporNolar.length} adet kayıt seçili; lütfen yalnızca 1 adet rapor seçerek tekrar deneyin.`,
        okText: "Tamam"
      });
      return;
    }

    const hedefRaporNo = seciliRaporNolar[0];
    const seciliKayit = kayitlar.find(k => k.raporNo === hedefRaporNo);
    if (!seciliKayit) {
      message.error("Seçili rapor kaydı bulunamadı.");
      return;
    }
    if (!seciliKayit._pdf_url) {
      Modal.warning({
        title: "Kayıtlı PDF Dosyası Bulunamadı",
        content: `Rapor #${hedefRaporNo} için sistemde kayıtlı PDF dosyası bulunmamaktadır. Yalnızca PDF dosyasından taranan kayıtlar NCMEC Rapor Analizi ekranına aktarılabilir.`,
        okText: "Tamam"
      });
      return;
    }

    setAnalizeAktariliyor(true);
    try {
      const res = await fetch(seciliKayit._pdf_url);
      if (!res.ok) {
        throw new Error(`PDF dosyası sunucudan alınamadı (HTTP ${res.status}).`);
      }
      const blob = await res.blob();
      const dosyaAdiHam = (seciliKayit._kaynak || `${seciliKayit.raporNo}.pdf`).trim();
      const dosyaAdi = dosyaAdiHam.toLowerCase().endsWith(".pdf") ? dosyaAdiHam : `${dosyaAdiHam}.pdf`;
      const pdfFile = new File([blob], dosyaAdi, { type: "application/pdf" });

      const paket = { file: pdfFile, kayit: seciliKayit, token: Date.now() };
      try {
        window.__ncmecAnalizAktarim = paket;
      } catch {}

      if (typeof onAnalizeAktar === "function") {
        onAnalizeAktar(paket);
      } else {
        window.location.href = "/s3/ncmec_rapor";
      }
    } catch (err) {
      Modal.error({
        title: "Analize Aktarma Hatası",
        content: err?.message || "Seçili PDF dosyası NCMEC Rapor Analizi ekranına aktarılamadı.",
        okText: "Tamam"
      });
    } finally {
      setAnalizeAktariliyor(false);
    }
  };

  return (
    <div
      style={{
        padding: "16px 20px",
        display: "flex",
        flexDirection: "column",
        gap: 16,
        /* S3 kabuğu sabit açık renklidir; bu modül Şube Yönetim temasını (gece/gündüz) izlediği için kendi zeminini taşır */
        background: "var(--bg-base)",
        color: "var(--text-primary)",
        minHeight: "calc(100vh - 140px)"
      }}
      onDragOver={e => { e.preventDefault(); setIsDragOver(true); }}
      onDragLeave={e => { e.preventDefault(); setIsDragOver(false); }}
      onDrop={handleDrop}
    >
      {/* Gizli Dosya Girişleri */}
      <input
        type="file"
        ref={folderInputRef}
        style={{ display: "none" }}
        webkitdirectory="true"
        directory="true"
        multiple
        onChange={e => {
          const files = Array.from(e.target.files || []);
          if (files.length > 0) {
            const folderName = files[0].webkitRelativePath?.split("/")[0] || files[0].name || "Seçilen Klasör";
            const pdfCount = files.filter(f => f.name?.toLowerCase().endsWith(".pdf")).length;
            setKlasorOnayModal({
              open: true,
              klasorAdi: folderName,
              dosyaSayisi: pdfCount,
              files,
              eklemeModu: eklemeModuRef.current,
              manuelDosyaSecimi: false
            });
          }
          e.target.value = "";
        }}
      />
      <input
        type="file"
        ref={fileInputRef}
        style={{ display: "none" }}
        accept=".pdf"
        multiple
        onChange={e => {
          const files = Array.from(e.target.files || []);
          if (files.length > 0) {
            setKlasorOnayModal({
              open: true,
              klasorAdi: files.length === 1 ? files[0].name : `${files.length} Adet PDF Belgesi`,
              dosyaSayisi: files.length,
              files,
              eklemeModu: eklemeModuRef.current,
              manuelDosyaSecimi: true
            });
          }
          e.target.value = "";
        }}
      />
      <input
        type="file"
        ref={excelInputRef}
        style={{ display: "none" }}
        accept=".xlsx, .xls"
        onChange={handleImportExcel}
      />

      {/* ===== 1. KURUMSAL ÜST BAŞLIK VE AKSİYON PANELİ ===== */}
      <div
        style={{
          background: "var(--bg-surface)",
          border: "1px solid var(--border-color)",
          borderTop: "3px solid #ea580c",
          borderRadius: 12,
          padding: "18px 24px",
          boxShadow: "var(--shadow-sm)",
          display: "flex",
          flexDirection: "column",
          gap: 16
        }}
      >
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", flexWrap: "wrap", gap: 16 }}>
          {/* Sol Başlık & İkon */}
          <div style={{ display: "flex", alignItems: "center", gap: 14 }}>
            <div
              style={{
                width: 44,
                height: 44,
                borderRadius: 10,
                background: "linear-gradient(135deg, rgba(234, 88, 12, 0.15), rgba(194, 65, 12, 0.25))",
                border: "1px solid rgba(234, 88, 12, 0.3)",
                display: "flex",
                alignItems: "center",
                justifyContent: "center",
                color: "#ea580c",
                fontSize: 22,
                flexShrink: 0
              }}
            >
              <SafetyCertificateOutlined />
            </div>
            <div>
              <div style={{ display: "flex", alignItems: "center", gap: 10, flexWrap: "wrap" }}>
                <h1
                  style={{
                    margin: 0,
                    fontSize: 20,
                    fontWeight: 700,
                    color: "var(--text-primary)",
                    letterSpacing: "-0.3px",
                    lineHeight: 1.25
                  }}
                >
                  NCMEC Toplu PDF Okuma ve Rapor Takip
                </h1>
                <span
                  style={{
                    fontSize: 11.5,
                    fontWeight: 600,
                    padding: "2px 10px",
                    borderRadius: 20,
                    background: "rgba(234, 88, 12, 0.12)",
                    color: "#ea580c",
                    border: "1px solid rgba(234, 88, 12, 0.25)"
                  }}
                >
                  S3 Büro Amirliği
                </span>
                <Badge
                  count={`${istatistikler.toplam} Rapor`}
                  style={{
                    backgroundColor: "#10b981",
                    fontWeight: 600,
                    fontSize: 11
                  }}
                />
              </div>
              <p style={{ margin: "4px 0 0 0", fontSize: 13, color: "var(--text-secondary)" }}>
                CyberTipline PDF raporlarını toplu okuyup şüpheli, platform ve zaman verilerini ayrıştırabilir, EBYS ve akıbet durumlarını yönetebilirsiniz.
              </p>
            </div>
          </div>

          {/* Sağ: Excel ve Temizleme Butonları */}
          <div style={{ display: "flex", alignItems: "center", gap: 8, flexWrap: "wrap" }}>
            <Button
              icon={<FileExcelOutlined style={{ color: "#16a34a" }} />}
              onClick={handleExportExcel}
              style={{
                height: 34,
                borderRadius: 6,
                fontWeight: 600,
                fontSize: 13,
                borderColor: "#bbf7d0",
                background: "rgba(22, 163, 74, 0.05)"
              }}
            >
              Excel'e Aktar (.xlsx)
            </Button>

            <Button
              icon={<UploadOutlined style={{ color: "#2563eb" }} />}
              onClick={() => excelInputRef.current?.click()}
              style={{
                height: 34,
                borderRadius: 6,
                fontWeight: 600,
                fontSize: 13,
                borderColor: "#bfdbfe",
                background: "rgba(37, 99, 235, 0.05)"
              }}
            >
              Excel'den Yükle
            </Button>

            {kayitlar.length > 0 && (
              <Popconfirm
                title="Tüm Listeyi Temizle"
                description="Tablodaki tüm rapor kayıtlarını silmek istediğinize emin misiniz?"
                onConfirm={() => {
                  kayitlar.forEach(k => {
                    if (k._pdf_url && k._pdf_url.startsWith("/api/s3/ncmec-pdf/")) {
                      fetch(k._pdf_url, { method: "DELETE" }).catch(() => {});
                    }
                    if (k._thumb && k._thumb.startsWith("/api/s3/ncmec-thumb/")) {
                      fetch(k._thumb, { method: "DELETE" }).catch(() => {});
                    }
                  });
                  kayitlariKaydet([]);
                  setSeciliRaporNolar([]);
                }}
                okText="Evet, Temizle"
                cancelText="Vazgeç"
                okButtonProps={{ danger: true }}
              >
                <Button
                  danger
                  icon={<ClearOutlined />}
                  style={{ height: 34, borderRadius: 6, fontSize: 13 }}
                >
                  Temizle
                </Button>
              </Popconfirm>
            )}
          </div>
        </div>

        {/* 2. Satır: Modern Klasör Tarama & Dropzone Alanı */}
        <div
          style={{
            background: isDragOver ? "rgba(234, 88, 12, 0.08)" : "var(--bg-elevated)",
            border: isDragOver ? "2px dashed #ea580c" : "1px dashed var(--border-color)",
            borderRadius: 10,
            padding: "14px 18px",
            display: "flex",
            alignItems: "center",
            flexWrap: "wrap",
            gap: 12,
            transition: "all 0.2s ease"
          }}
        >
          {/* Tarama Butonları */}
          <div style={{ display: "flex", alignItems: "center", gap: 10, flexWrap: "wrap" }}>
            <Button
              type="primary"
              icon={<FolderOpenOutlined />}
              onClick={() => handleKlasorSecClick(false)}
              disabled={yukleniyor}
              style={{
                background: "linear-gradient(135deg, #ea580c, #c2410c)",
                borderColor: "#c2410c",
                height: 38,
                borderRadius: 6,
                fontWeight: 600,
                fontSize: 13,
                boxShadow: "0 2px 4px rgba(234, 88, 12, 0.25)"
              }}
            >
              PC'den Klasör Seç (Toplu NCMEC Oku)
            </Button>

            <Button
              icon={<FilePdfOutlined style={{ color: "#ea580c" }} />}
              onClick={() => {
                eklemeModuRef.current = false;
                fileInputRef.current?.click();
              }}
              disabled={yukleniyor}
              style={{
                height: 38,
                borderRadius: 6,
                fontWeight: 600,
                fontSize: 13
              }}
            >
              PDF Seç (Çoklu)
            </Button>

            <Button
              icon={<ThunderboltOutlined style={{ color: "#2563eb" }} />}
              onClick={() => setKlasorYoluPanelAcik(prev => !prev)}
              disabled={yukleniyor}
              style={{
                height: 38,
                borderRadius: 6,
                fontSize: 12.5,
                fontWeight: 500
              }}
            >
              {klasorYoluPanelAcik ? "Yol Girişini Gizle" : "Klasör / Ağ Yolu ile Tara"}
            </Button>

            <Tooltip
              title="Aktif edildiğinde klasör taramalarında yalnızca dosya adı NCMEC rapor numarası formatında olan (örn. 214491468.pdf, CyberTipline_214491468.pdf) dosyalar açılır; diğer hiçbir PDF dosyasına dokunulmaz. Kapalıyken 3 katmanlı akıllı filtre çalışır (NCMEC dışı isimli evraklar açılmadan atlanır, kalanlarda yalnızca 1. sayfada orijinal CyberTipline imzası kontrol edilir)."
            >
              <div
                style={{
                  display: "inline-flex",
                  alignItems: "center",
                  height: 38,
                  padding: "0 12px",
                  borderRadius: 6,
                  border: sadeceRaporNoIsimli ? "1px solid rgba(234, 88, 12, 0.45)" : "1px solid var(--border-color)",
                  background: sadeceRaporNoIsimli ? "rgba(234, 88, 12, 0.08)" : "var(--bg-surface)",
                  cursor: "pointer"
                }}
              >
                <Checkbox
                  checked={sadeceRaporNoIsimli}
                  onChange={e => handleSadeceRaporNoIsimliDegistir(e.target.checked)}
                  disabled={yukleniyor}
                  style={{ fontSize: 12.5, fontWeight: 600, color: "var(--text-primary)" }}
                >
                  Sadece Rapor No İsimli PDF'ler
                </Checkbox>
              </div>
            </Tooltip>
          </div>

          {/* Sürükle Bırak İpucu */}
          <div style={{ marginLeft: "auto", display: "flex", alignItems: "center", gap: 6, color: "var(--text-secondary)", fontSize: 12 }}>
            <CloudUploadOutlined style={{ fontSize: 15, color: "#ea580c" }} />
            <span>Klasörleri veya PDF'leri sürükleyebilirsiniz (Yalnızca orijinal NCMEC PDF'leri taranır)</span>
          </div>
        </div>

        {/* Klasör Yolu ile Doğrudan Tarama Kutusu (İsteğe Bağlı) */}
        {klasorYoluPanelAcik && (
          <div
            style={{
              padding: "12px 16px",
              background: "var(--bg-elevated)",
              borderRadius: 8,
              border: "1px solid var(--border-color)",
              display: "flex",
              alignItems: "center",
              gap: 10,
              flexWrap: "wrap"
            }}
          >
            <span style={{ fontSize: 12.5, fontWeight: 600, color: "var(--text-primary)" }}>
              🖥️ PC / Sunucu Klasör Yolu:
            </span>
            <Input
              value={klasorYolu}
              onChange={e => setKlasorYolu(e.target.value)}
              placeholder="Örn: C:\Users\331533\Desktop\NC veya \\sunucu\paylasim\ncmec"
              style={{ flex: "1 1 300px", maxWidth: 500 }}
              onPressEnter={handleServerFolderScan}
            />
            <Button
              type="primary"
              onClick={handleServerFolderScan}
              loading={yukleniyor}
              style={{ background: "#2563eb", borderColor: "#2563eb", fontWeight: 600 }}
            >
              Klasörü Tara
            </Button>
          </div>
        )}

        {/* Yükleme İlerleme Çubuğu */}
        {yukleniyor && (
          <div style={{ padding: "12px 16px", background: "rgba(37, 99, 235, 0.06)", borderRadius: 8, border: "1px solid rgba(37, 99, 235, 0.2)" }}>
            <div style={{ display: "flex", justifyContent: "space-between", fontSize: 13, fontWeight: 600, color: "#2563eb", marginBottom: 6 }}>
              <span><SyncOutlined spin style={{ marginRight: 6 }} /> {yuklemeDurumMetni}</span>
              <span>{yuklemeIlerleme.toplam > 0 ? `%${Math.round((yuklemeIlerleme.mevcut / yuklemeIlerleme.toplam) * 100)}` : ""}</span>
            </div>
            <Progress
              percent={yuklemeIlerleme.toplam > 0 ? Math.round((yuklemeIlerleme.mevcut / yuklemeIlerleme.toplam) * 100) : 0}
              status="active"
              strokeColor={{ "0%": "#ea580c", "100%": "#2563eb" }}
              showInfo={false}
            />
          </div>
        )}

        {/* 3. Satır: 4'lü KPI İstatistik Kartları */}
        <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(180px, 1fr))", gap: 12, marginTop: 4 }}>
          <div style={{ background: "var(--bg-elevated)", border: "1px solid var(--border-color)", borderRadius: 8, padding: "10px 14px", display: "flex", alignItems: "center", gap: 12 }}>
            <div style={{ width: 34, height: 34, borderRadius: 8, background: "rgba(37, 99, 235, 0.12)", color: "#2563eb", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 16 }}>
              📑
            </div>
            <div>
              <div style={{ fontSize: 11, color: "var(--text-secondary)", fontWeight: 500 }}>Toplam Rapor</div>
              <div style={{ fontSize: 18, fontWeight: 700, color: "var(--text-primary)", lineHeight: 1.2 }}>{istatistikler.toplam}</div>
            </div>
          </div>

          <div style={{ background: "var(--bg-elevated)", border: "1px solid var(--border-color)", borderRadius: 8, padding: "10px 14px", display: "flex", alignItems: "center", gap: 12 }}>
            <div style={{ width: 34, height: 34, borderRadius: 8, background: "rgba(16, 185, 129, 0.12)", color: "#10b981", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 16 }}>
              🏢
            </div>
            <div>
              <div style={{ fontSize: 11, color: "var(--text-secondary)", fontWeight: 500 }}>Platform Çeşidi</div>
              <div style={{ fontSize: 18, fontWeight: 700, color: "var(--text-primary)", lineHeight: 1.2 }}>{istatistikler.platformSayisi}</div>
            </div>
          </div>

          <div style={{ background: "var(--bg-elevated)", border: "1px solid var(--border-color)", borderRadius: 8, padding: "10px 14px", display: "flex", alignItems: "center", gap: 12 }}>
            <div style={{ width: 34, height: 34, borderRadius: 8, background: "rgba(4, 120, 87, 0.12)", color: "#047857", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 16 }}>
              ⚖️
            </div>
            <div>
              <div style={{ fontSize: 11, color: "var(--text-secondary)", fontWeight: 500 }}>Akıbeti Belirlenen</div>
              <div style={{ fontSize: 18, fontWeight: 700, color: "#10b981", lineHeight: 1.2 }}>{istatistikler.akibetiGirilen}</div>
            </div>
          </div>

          <div style={{ background: "var(--bg-elevated)", border: "1px solid var(--border-color)", borderRadius: 8, padding: "10px 14px", display: "flex", alignItems: "center", gap: 12 }}>
            <div style={{ width: 34, height: 34, borderRadius: 8, background: "rgba(217, 119, 6, 0.12)", color: "#d97706", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 16 }}>
              ⏳
            </div>
            <div>
              <div style={{ fontSize: 11, color: "var(--text-secondary)", fontWeight: 500 }}>İşlem Bekleyen</div>
              <div style={{ fontSize: 18, fontWeight: 700, color: "#f59e0b", lineHeight: 1.2 }}>{istatistikler.bekleyen}</div>
            </div>
          </div>
        </div>
      </div>

      {/* ===== 2. GELİŞMİŞ ARAMA & FİLTRELEME ÇUBUĞU ===== */}
      <div
        style={{
          background: "var(--bg-surface)",
          borderRadius: 10,
          padding: "12px 18px",
          boxShadow: "var(--shadow-sm)",
          border: "1px solid var(--border-color)",
          display: "flex",
          alignItems: "center",
          justifyContent: "space-between",
          flexWrap: "wrap",
          gap: 12
        }}
      >
        <div style={{ display: "flex", alignItems: "center", gap: 10, flex: "1 1 340px", flexWrap: "wrap" }}>
          <Input
            prefix={<SearchOutlined style={{ color: "var(--text-secondary)" }} />}
            value={aramaMetni}
            onChange={e => setAramaMetni(e.target.value)}
            placeholder="Rapor No, Şüpheli Adı, E-Posta, Telefon, Kullanıcı Adı, Adres, EBYS No ara..."
            style={{ width: "100%", maxWidth: 380, height: 36, borderRadius: 6 }}
            allowClear
          />

          <Select
            value={platformFiltre}
            onChange={setPlatformFiltre}
            style={{ minWidth: 170, height: 36 }}
            options={[
              { value: "tumu", label: `Tüm Platformlar (${platformlar.length})` },
              ...platformlar.map(p => ({ value: p, label: p }))
            ]}
          />

          <Select
            value={akibetFiltre}
            onChange={setAkibetFiltre}
            style={{ minWidth: 160, height: 36 }}
            options={[
              { value: "tumu", label: "Tüm Akıbetler" },
              ...akibetler.map(a => ({ value: a, label: a }))
            ]}
          />

          <Select
            value={siralamaKriteri}
            onChange={setSiralamaKriteri}
            style={{ minWidth: 220, height: 36 }}
            options={[
              { value: "sistemKayit_desc", label: "📅 Sistem Kayıt (Yeniden Eskiye)" },
              { value: "sistemKayit_asc", label: "📅 Sistem Kayıt (Eskiden Yeniye)" },
              { value: "yuklemeTarihi_desc", label: "📥 Evrak Yükleme (Son Eklenen)" },
              { value: "yuklemeTarihi_asc", label: "📥 Evrak Yükleme (İlk Eklenen)" },
              { value: "olayZamani_desc", label: "🕒 Olay Zamanı (Yeniden Eskiye)" },
              { value: "olayZamani_asc", label: "🕒 Olay Zamanı (Eskiden Yeniye)" },
              { value: "raporNo_desc", label: "🔢 Rapor No (Büyükten Küçüğe)" },
              { value: "raporNo_asc", label: "🔢 Rapor No (Küçükten Büyüğe)" },
              { value: "adiSoyadi_asc", label: "👤 Adı Soyadı (A-Z)" },
              { value: "adiSoyadi_desc", label: "👤 Adı Soyadı (Z-A)" },
              { value: "eposta_asc", label: "📧 E-Posta (A-Z)" },
              { value: "eposta_desc", label: "📧 E-Posta (Z-A)" },
              { value: "telefon_asc", label: "📞 Telefon (A-Z)" },
              { value: "telefon_desc", label: "📞 Telefon (Z-A)" },
              { value: "kullaniciAdi_asc", label: "🏷️ Kullanıcı Adı (A-Z)" },
              { value: "kullaniciAdi_desc", label: "🏷️ Kullanıcı Adı (Z-A)" },
              { value: "platform_asc", label: "🏢 Platform (A-Z)" },
              { value: "platform_desc", label: "🏢 Platform (Z-A)" },
              { value: "adres_asc", label: "📍 Adres (A-Z)" },
              { value: "adres_desc", label: "📍 Adres (Z-A)" },
              { value: "ebysNo_asc", label: "📄 EBYS No (A-Z)" },
              { value: "ebysNo_desc", label: "📄 EBYS No (Z-A)" },
              { value: "aciklama_asc", label: "📝 Açıklama (A-Z)" },
              { value: "aciklama_desc", label: "📝 Açıklama (Z-A)" },
              { value: "akibet_asc", label: "⚖️ Akıbet (A-Z)" },
              { value: "akibet_desc", label: "⚖️ Akıbet (Z-A)" }
            ]}
          />
        </div>

        {/* Çoklu Seçim Barı */}
        {seciliRaporNolar.length > 0 && (
          <div style={{ display: "flex", alignItems: "center", gap: 8, flexWrap: "wrap", background: "rgba(234, 88, 12, 0.08)", border: "1px solid rgba(234, 88, 12, 0.25)", padding: "4px 12px", borderRadius: 6 }}>
            <span style={{ fontSize: 12.5, fontWeight: 600, color: "#c2410c" }}>
              {seciliRaporNolar.length} satır seçildi:
            </span>
            <Button
              type="primary"
              size="small"
              icon={<ThunderboltOutlined />}
              loading={analizeAktariliyor}
              onClick={handleAnalizeAktar}
              style={{
                fontSize: 12,
                fontWeight: 600,
                borderRadius: 4,
                background: "#0284c7",
                borderColor: "#0284c7"
              }}
              title="Seçili tek raporu NCMEC Rapor Analizi ekranına aktararak otomatik analiz başlat"
            >
              Analize Aktar
            </Button>
            <Button
              size="small"
              onClick={() => { setTopluIslemTuru("akibet"); setTopluIslemDeger(""); setTopluIslemModalAcik(true); }}
              style={{ fontSize: 12, fontWeight: 500, borderRadius: 4 }}
            >
              Akıbet Ata
            </Button>
            <Button
              size="small"
              onClick={() => { setTopluIslemTuru("adres"); setTopluIslemDeger(""); setTopluIslemModalAcik(true); }}
              style={{ fontSize: 12, fontWeight: 500, borderRadius: 4 }}
            >
              Adres Ata
            </Button>
            <Button
              size="small"
              onClick={() => { setTopluIslemTuru("ebys"); setTopluIslemDeger(""); setTopluIslemModalAcik(true); }}
              style={{ fontSize: 12, fontWeight: 500, borderRadius: 4 }}
            >
              EBYS No Ata
            </Button>
            <Popconfirm
              title="Seçili Raporları Sil"
              description={`${seciliRaporNolar.length} adet raporu silmek istediğinize emin misiniz?`}
              onConfirm={handleSecilenleriSil}
              okText="Evet, Sil"
              cancelText="Vazgeç"
              okButtonProps={{ danger: true }}
            >
              <Button
                danger
                size="small"
                icon={<DeleteOutlined />}
                style={{ fontSize: 12, fontWeight: 500, borderRadius: 4 }}
              >
                Sil
              </Button>
            </Popconfirm>
          </div>
        )}

        <div style={{ display: "flex", alignItems: "center", gap: 10, marginLeft: "auto", flexWrap: "wrap" }}>
          {kayitlar.length !== filtrelenmisKayitlar.length && (
            <span style={{ fontSize: 12, color: "var(--text-secondary)" }}>
              Toplam <b>{kayitlar.length}</b> kayıttan
            </span>
          )}
          <TablePageSizeControl
            totalCount={filtrelenmisKayitlar.length}
            pageSize={pageSize}
            onChange={handlePageSizeChange}
            accentColor="#8c6e4b"
          />
        </div>
      </div>

      {/* ===== 3. 13 SÜTUNLU ANA TABLO ===== */}
      <div
        style={{
          background: "var(--bg-surface)",
          borderRadius: 10,
          boxShadow: "var(--shadow-sm)",
          border: "1px solid var(--border-color)",
          overflow: "hidden"
        }}
      >
        <div style={{ width: "100%", overflowX: "auto" }}>
        <datalist id="ncmec-filtre-platform">
          {platformlar.map(p => <option key={p} value={p} />)}
        </datalist>
        <datalist id="ncmec-filtre-adres">
          {adresler.map(a => <option key={a} value={a} />)}
        </datalist>
        <datalist id="ncmec-filtre-akibet">
          {akibetler.map(a => <option key={a} value={a} />)}
        </datalist>
        <table
          style={{
            width: "100%",
            minWidth: 980,
            tableLayout: "fixed",
            borderCollapse: "collapse",
            fontSize: 12,
            textAlign: "left"
          }}
        >
          <colgroup>
            <col style={{ width: "2.4%" }} />
            <col style={{ width: "9.4%" }} />
            <col style={{ width: "6.6%" }} />
            <col style={{ width: "9.2%" }} />
            <col style={{ width: "7.2%" }} />
            <col style={{ width: "7.2%" }} />
            <col style={{ width: "7.2%" }} />
            <col style={{ width: "6.0%" }} />
            <col style={{ width: "6.0%" }} />
            <col style={{ width: "7.8%" }} />
            <col style={{ width: "7.0%" }} />
            <col style={{ width: "7.0%" }} />
            <col style={{ width: "8.0%" }} />
            <col style={{ width: "9.0%" }} />
          </colgroup>
          <thead>
            <tr
              style={{
                background: "var(--bg-elevated)",
                borderBottom: "2px solid var(--border-color)",
                color: "var(--text-primary)",
                fontSize: 11.5,
                lineHeight: 1.25
              }}
            >
              <th style={{ padding: "9px 4px", textAlign: "center" }}>
                <input
                  type="checkbox"
                  checked={tumSayfaSecili}
                  onChange={e => handleSelectAll(e.target.checked)}
                />
              </th>
              <th
                onClick={() => handleKolonSiralama("raporNo")}
                style={{ padding: "9px 6px", fontWeight: 700, borderRight: "1px solid var(--border-color)", cursor: "pointer", userSelect: "none" }}
                title="Rapor Numarasına göre sırala"
              >
                Rapor No {getSiralamaIkonu("raporNo")}
              </th>
              <th
                onClick={() => handleKolonSiralama("adiSoyadi")}
                style={{ padding: "9px 6px", fontWeight: 700, borderRight: "1px solid var(--border-color)", cursor: "pointer", userSelect: "none" }}
                title="Şüpheli Adı Soyadına göre sırala"
              >
                Adı Soyadı {getSiralamaIkonu("adiSoyadi")}
              </th>
              <th
                onClick={() => handleKolonSiralama("eposta")}
                style={{ padding: "9px 6px", fontWeight: 700, borderRight: "1px solid var(--border-color)", cursor: "pointer", userSelect: "none" }}
                title="E-Posta adresine göre sırala"
              >
                E-Posta {getSiralamaIkonu("eposta")}
              </th>
              <th
                onClick={() => handleKolonSiralama("telefon")}
                style={{ padding: "9px 6px", fontWeight: 700, borderRight: "1px solid var(--border-color)", cursor: "pointer", userSelect: "none" }}
                title="Telefon numarasına göre sırala"
              >
                Telefon {getSiralamaIkonu("telefon")}
              </th>
              <th
                onClick={() => handleKolonSiralama("kullaniciAdi")}
                style={{ padding: "9px 6px", fontWeight: 700, borderRight: "1px solid var(--border-color)", cursor: "pointer", userSelect: "none" }}
                title="Kullanıcı adına göre sırala"
              >
                Kullanıcı Adı {getSiralamaIkonu("kullaniciAdi")}
              </th>
              <th
                onClick={() => handleKolonSiralama("platform")}
                style={{ padding: "9px 6px", fontWeight: 700, borderRight: "1px solid var(--border-color)", cursor: "pointer", userSelect: "none" }}
                title="Platforma göre sırala"
              >
                Platform {getSiralamaIkonu("platform")}
              </th>
              <th
                onClick={() => handleKolonSiralama("olayZamani")}
                style={{ padding: "9px 6px", fontWeight: 700, borderRight: "1px solid var(--border-color)", cursor: "pointer", userSelect: "none" }}
                title="Olay Zamanına göre sırala"
              >
                Olay Zamanı {getSiralamaIkonu("olayZamani")}
              </th>
              <th
                onClick={() => handleKolonSiralama("sistemKayit")}
                style={{ padding: "9px 6px", fontWeight: 700, borderRight: "1px solid var(--border-color)", cursor: "pointer", userSelect: "none" }}
                title="Sistem Kayıt / Evrak Yükleme Tarihine göre sırala (Tıklayarak yön değiştirin)"
              >
                Sistem Kayıt {getSiralamaIkonu("sistemKayit")}
              </th>
              <th
                onClick={() => handleKolonSiralama("adres")}
                style={{ padding: "9px 6px", fontWeight: 700, borderRight: "1px solid var(--border-color)", cursor: "pointer", userSelect: "none" }}
                title="Adrese göre sırala"
              >
                Adres {getSiralamaIkonu("adres")}
              </th>
              <th
                onClick={() => handleKolonSiralama("ebysNo")}
                style={{ padding: "9px 6px", fontWeight: 700, borderRight: "1px solid var(--border-color)", cursor: "pointer", userSelect: "none" }}
                title="EBYS Numarasına göre sırala"
              >
                EBYS No {getSiralamaIkonu("ebysNo")}
              </th>
              <th
                onClick={() => handleKolonSiralama("aciklama")}
                style={{ padding: "9px 6px", fontWeight: 700, borderRight: "1px solid var(--border-color)", cursor: "pointer", userSelect: "none" }}
                title="Açıklamaya göre sırala"
              >
                Açıklama {getSiralamaIkonu("aciklama")}
              </th>
              <th
                onClick={() => handleKolonSiralama("akibet")}
                style={{ padding: "9px 6px", fontWeight: 700, borderRight: "1px solid var(--border-color)", cursor: "pointer", userSelect: "none" }}
                title="Akıbet durumuna göre sırala"
              >
                Akıbet {getSiralamaIkonu("akibet")}
              </th>
              <th style={{ padding: "9px 6px", fontWeight: 700, textAlign: "center" }}>İşlemler</th>
            </tr>
            {/* Sütun Bazlı Hızlı Filtreleme Satırı */}
            <tr style={{ background: "var(--bg-surface)", borderBottom: "1px solid var(--border-color)" }}>
              <th style={{ padding: "4px 2px", textAlign: "center", fontSize: 10, color: "var(--text-secondary)" }}>
                <SearchOutlined style={{ opacity: 0.55 }} />
              </th>
              {[
                { alan: "raporNo", placeholder: "Filtrele" },
                { alan: "adiSoyadi", placeholder: "Filtrele" },
                { alan: "eposta", placeholder: "Filtrele" },
                { alan: "telefon", placeholder: "Filtrele" },
                { alan: "kullaniciAdi", placeholder: "Filtrele" },
                { alan: "platform", placeholder: "Filtrele", listId: "ncmec-filtre-platform" },
                { alan: "olayZamani", placeholder: "Tarih..." },
                { alan: "sistemKayitTarihi", placeholder: "Tarih..." },
                { alan: "adres", placeholder: "Filtrele", listId: "ncmec-filtre-adres" },
                { alan: "ebysNo", placeholder: "Filtrele" },
                { alan: "aciklama", placeholder: "Filtrele" },
                { alan: "akibet", placeholder: "Filtrele", listId: "ncmec-filtre-akibet" }
              ].map(col => {
                const aktif = String(sutunFiltreleri[col.alan] || "").trim() !== "";
                return (
                  <th key={col.alan} style={{ padding: "4px 4px", borderRight: "1px solid var(--border-color)" }}>
                    <input
                      type="text"
                      list={col.listId}
                      value={sutunFiltreleri[col.alan] || ""}
                      onChange={e => handleSutunFiltreDegistir(col.alan, e.target.value)}
                      placeholder={col.placeholder}
                      style={{
                        width: "100%",
                        minWidth: 0,
                        boxSizing: "border-box",
                        height: 24,
                        padding: "2px 5px",
                        fontSize: 11,
                        fontWeight: 400,
                        borderRadius: 4,
                        border: aktif ? "1px solid #ea580c" : "1px solid var(--border-color)",
                        background: aktif ? "rgba(234, 88, 12, 0.08)" : "var(--bg-elevated)",
                        color: "var(--text-primary)",
                        outline: "none"
                      }}
                    />
                  </th>
                );
              })}
              <th style={{ padding: "4px 4px", textAlign: "center" }}>
                {aktifSutunFiltreSayisi > 0 ? (
                  <Button
                    size="small"
                    danger
                    type="text"
                    icon={<ClearOutlined />}
                    onClick={() => setSutunFiltreleri(BOS_SUTUN_FILTRELERI)}
                    style={{ fontSize: 11, padding: "0 4px", height: 24 }}
                    title="Tüm sütun filtrelerini temizle"
                  >
                    Temizle ({aktifSutunFiltreSayisi})
                  </Button>
                ) : (
                  <span style={{ fontSize: 10.5, fontWeight: 400, color: "var(--text-secondary)", opacity: 0.6 }}>Filtre</span>
                )}
              </th>
            </tr>
          </thead>
          <tbody>
            {filtrelenmisKayitlar.length === 0 ? (
              <tr>
                <td colSpan={14} style={{ padding: "50px 20px", textAlign: "center", color: "var(--text-secondary)" }}>
                  <div style={{ fontSize: 32, marginBottom: 10 }}>📁</div>
                  <div style={{ fontSize: 14, fontWeight: 600, color: "var(--text-primary)", marginBottom: 4 }}>
                    {kayitlar.length === 0 ? "Henüz Yüklenmiş NCMEC Raporu Bulunmuyor" : "Filtreye Uygun Rapor Bulunamadı"}
                  </div>
                  <div style={{ fontSize: 12 }}>
                    Yukarıdaki <b>"Klasör Seç"</b> veya <b>"PDF Seç"</b> butonlarını kullanarak PDF raporlarını içeri aktarabilirsiniz.
                  </div>
                </td>
              </tr>
            ) : (
              gosterilenKayitlar.map(k => {
                const isSecili = seciliRaporNolar.includes(k.raporNo);

                return (
                  <tr
                    key={k.raporNo}
                    style={{
                      borderBottom: "1px solid var(--border-color)",
                      background: isSecili ? "rgba(234, 88, 12, 0.05)" : "transparent",
                      transition: "background 0.15s"
                    }}
                  >
                    <td style={{ padding: "6px 4px", textAlign: "center" }}>
                      <input
                        type="checkbox"
                        checked={isSecili}
                        onChange={e => handleSelectRow(k.raporNo, e.target.checked)}
                      />
                    </td>
                    <td style={{ padding: "6px 6px", fontWeight: 700, color: "var(--text-primary)", borderRight: "1px solid var(--border-color)", fontFamily: "monospace", fontSize: 12 }}>
                      <div style={{ display: "flex", alignItems: "center", gap: 6, minWidth: 0 }}>
                        {(k._thumb || k._pdf_url) ? (
                          <Tooltip title={k._page_count ? `PDF Önizle (${k._page_count} Sayfa)` : "PDF Önizle"}>
                            <div
                              onClick={() => openPdfPreview({
                                title: `NCMEC Rapor #${k.raporNo} — ${k._kaynak || k.adiSoyadi || k.platform || "Rapor"}`,
                                pdfUrl: k._pdf_url,
                                thumbBase64: k._thumb,
                                pageCount: k._page_count
                              })}
                              style={{
                                width: 26,
                                height: 26,
                                borderRadius: 5,
                                overflow: "hidden",
                                border: "1px solid rgba(234, 88, 12, 0.4)",
                                cursor: "pointer",
                                position: "relative",
                                flexShrink: 0,
                                background: "var(--bg-elevated)",
                                display: "flex",
                                alignItems: "center",
                                justifyContent: "center",
                                transition: "all 0.2s"
                              }}
                            >
                              {k._thumb ? (
                                <img
                                  src={k._thumb}
                                  alt="PDF"
                                  loading="lazy"
                                  style={{ width: "100%", height: "100%", objectFit: "cover" }}
                                />
                              ) : (
                                <FilePdfOutlined style={{ color: "#ea580c", fontSize: 14 }} />
                              )}
                              {k._page_count > 1 && (
                                <span
                                  style={{
                                    position: "absolute",
                                    bottom: 0,
                                    right: 0,
                                    background: "rgba(0,0,0,0.72)",
                                    color: "#fff",
                                    fontSize: 8,
                                    padding: "0 2px",
                                    borderRadius: 2,
                                    lineHeight: 1.1,
                                    fontWeight: 700
                                  }}
                                >
                                  {k._page_count}s
                                </span>
                              )}
                            </div>
                          </Tooltip>
                        ) : null}
                        <div style={{ display: "flex", flexDirection: "column", gap: 1, minWidth: 0, flex: 1 }}>
                          <span
                            onClick={() => (k._pdf_url || k._thumb) && openPdfPreview({
                              title: `NCMEC Rapor #${k.raporNo} — ${k._kaynak || k.adiSoyadi || k.platform || "Rapor"}`,
                              pdfUrl: k._pdf_url,
                              thumbBase64: k._thumb,
                              pageCount: k._page_count
                            })}
                            style={{
                              color: "#2563eb",
                              cursor: (k._pdf_url || k._thumb) ? "pointer" : "default",
                              textDecoration: (k._pdf_url || k._thumb) ? "underline" : "none",
                              overflowWrap: "anywhere"
                            }}
                            title={(k._pdf_url || k._thumb) ? "PDF Önizlemesini Aç" : "Rapor Numarası"}
                          >
                            {k.raporNo}
                          </span>
                          {k._klasorYolu && (
                            <span
                              style={{
                                fontSize: 9.5,
                                color: "var(--text-secondary)",
                                overflow: "hidden",
                                textOverflow: "ellipsis",
                                whiteSpace: "nowrap",
                                display: "block"
                              }}
                              title={k._klasorYolu}
                            >
                              📁 {k._klasorYolu.split("/").pop()}
                            </span>
                          )}
                        </div>
                      </div>
                    </td>
                    <td style={{ padding: "6px 6px", color: "var(--text-primary)", fontWeight: 500, borderRight: "1px solid var(--border-color)", overflowWrap: "anywhere", lineHeight: 1.3 }} title={k.adiSoyadi || ""}>
                      {k.adiSoyadi || <span style={{ color: "var(--text-secondary)", opacity: 0.5 }}>—</span>}
                    </td>
                    <td style={{ padding: "6px 6px", color: "#2563eb", borderRight: "1px solid var(--border-color)", fontSize: 11.5, overflowWrap: "anywhere", lineHeight: 1.3 }} title={k.eposta || ""}>
                      {k.eposta || <span style={{ color: "var(--text-secondary)", opacity: 0.5 }}>—</span>}
                    </td>
                    <td style={{ padding: "6px 6px", color: "var(--text-primary)", borderRight: "1px solid var(--border-color)", fontFamily: "monospace", fontSize: 11.5, overflowWrap: "anywhere", lineHeight: 1.3 }} title={k.telefon || ""}>
                      {k.telefon || <span style={{ color: "var(--text-secondary)", opacity: 0.5 }}>—</span>}
                    </td>
                    <td style={{ padding: "6px 6px", fontWeight: 600, color: "var(--text-primary)", borderRight: "1px solid var(--border-color)", fontSize: 11.5, overflowWrap: "anywhere", lineHeight: 1.3 }} title={k.kullaniciAdi || ""}>
                      {k.kullaniciAdi ? `@${k.kullaniciAdi.replace(/^@/, '')}` : <span style={{ color: "var(--text-secondary)", opacity: 0.5 }}>—</span>}
                    </td>
                    <td style={{ padding: "6px 6px", borderRight: "1px solid var(--border-color)" }}>
                      {platformBadge(k.platform)}
                    </td>
                    <td style={{ padding: "6px 6px", color: "var(--text-secondary)", borderRight: "1px solid var(--border-color)", fontSize: 11.5, lineHeight: 1.3, whiteSpace: "normal" }}>
                      {k.olayZamani || "—"}
                    </td>
                    <td style={{ padding: "6px 6px", color: "var(--text-secondary)", borderRight: "1px solid var(--border-color)", fontSize: 11.5, lineHeight: 1.3, whiteSpace: "normal" }}>
                      <Tooltip title={k.yuklemeTarihi ? `Evrak Sisteme Yükleme: ${new Date(k.yuklemeTarihi).toLocaleString("tr-TR")}` : undefined}>
                        <span>{k.sistemKayitTarihi || "—"}</span>
                      </Tooltip>
                    </td>
                    <td style={{ padding: "6px 6px", color: "var(--text-primary)", borderRight: "1px solid var(--border-color)", fontSize: 11.5, overflowWrap: "anywhere", whiteSpace: "pre-wrap", lineHeight: 1.3 }} title={k.adres || ""}>
                      {k.adres || <span style={{ color: "var(--text-secondary)", opacity: 0.5 }}>—</span>}
                    </td>
                    <td style={{ padding: "6px 6px", color: "var(--text-primary)", borderRight: "1px solid var(--border-color)", fontFamily: "monospace", fontSize: 11.5, overflowWrap: "anywhere", lineHeight: 1.3 }} title={k.ebysNo || ""}>
                      {k.ebysNo || <span style={{ color: "var(--text-secondary)", opacity: 0.5 }}>—</span>}
                    </td>
                    <td style={{ padding: "6px 6px", color: "var(--text-primary)", borderRight: "1px solid var(--border-color)", fontSize: 11.5, overflowWrap: "anywhere", whiteSpace: "pre-wrap", lineHeight: 1.3 }} title={k.aciklama || ""}>
                      {k.aciklama || <span style={{ color: "var(--text-secondary)", opacity: 0.5 }}>—</span>}
                    </td>
                    <td style={{ padding: "6px 6px", borderRight: "1px solid var(--border-color)", whiteSpace: "normal", wordBreak: "break-word" }}>
                      {akibetBadge(k.akibet)}
                    </td>
                    <td style={{ padding: "5px 4px", textAlign: "center" }}>
                      <div style={{ display: "flex", flexDirection: "column", alignItems: "center", justifyContent: "center", gap: 4 }}>
                        <div style={{ display: "flex", alignItems: "center", justifyContent: "center", gap: 3, flexWrap: "wrap" }}>
                          {(k._pdf_url || k._thumb) && (
                            <Tooltip title="PDF Önizle">
                              <Button
                                size="small"
                                icon={<EyeOutlined />}
                                onClick={() => openPdfPreview({
                                  title: `NCMEC Rapor #${k.raporNo} — ${k._kaynak || k.adiSoyadi || k.platform || "Rapor"}`,
                                  pdfUrl: k._pdf_url,
                                  thumbBase64: k._thumb,
                                  pageCount: k._page_count
                                })}
                                style={{
                                  borderRadius: 4,
                                  padding: "0 4px",
                                  minWidth: 24,
                                  color: "#ea580c",
                                  borderColor: "rgba(234, 88, 12, 0.4)"
                                }}
                              />
                            </Tooltip>
                          )}
                          <Tooltip title="Kaydı Düzenle (Tüm Bilgiler)">
                            <Button
                              size="small"
                              icon={<FormOutlined />}
                              onClick={() => handleDuzenleAc(k)}
                              style={{
                                borderRadius: 4,
                                padding: "0 6px",
                                fontSize: 11,
                                fontWeight: 600,
                                color: "#10b981",
                                borderColor: "rgba(16, 185, 129, 0.45)",
                                background: "rgba(16, 185, 129, 0.08)"
                              }}
                            >
                              Düzenle
                            </Button>
                          </Tooltip>
                        </div>
                        <div style={{ display: "flex", alignItems: "center", justifyContent: "center", gap: 3, flexWrap: "wrap" }}>
                          <Tooltip title="Akıbet Gir">
                            <Button
                              size="small"
                              type="primary"
                              icon={<EditOutlined />}
                              onClick={() => {
                                setAkibetDuzenlenenSatir(k);
                                setSecilenAkibetTuru(k.akibet ? k.akibet.split(" ")[0] : "Savcılıktan Talimat Alındı");
                                setSecilenAkibetTarihi(new Date().toISOString().slice(0, 10));
                                setAkibetOzelNot("");
                                setAkibetModalAcik(true);
                              }}
                              style={{
                                borderRadius: 4,
                                padding: "0 6px",
                                fontSize: 11,
                                fontWeight: 600,
                                background: "#2563eb",
                                borderColor: "#2563eb"
                              }}
                            >
                              Akıbet
                            </Button>
                          </Tooltip>
                          <Popconfirm
                            title="Raporu Sil"
                            description={`${k.raporNo} numaralı raporu tablodan silmek istediğinize emin misiniz?`}
                            onConfirm={() => handleSatirSil(k.raporNo)}
                            okText="Evet, Sil"
                            cancelText="Vazgeç"
                            okButtonProps={{ danger: true }}
                          >
                            <Tooltip title="Raporu Sil">
                              <Button
                                danger
                                size="small"
                                type="text"
                                icon={<DeleteOutlined />}
                                style={{ borderRadius: 4, padding: "0 4px", minWidth: 22 }}
                              />
                            </Tooltip>
                          </Popconfirm>
                        </div>
                      </div>
                    </td>
                  </tr>
                );
              })
            )}
          </tbody>
        </table>
        </div>

        {filtrelenmisKayitlar.length > 0 && (
          <div
            style={{
              display: "flex",
              alignItems: "center",
              justifyContent: "space-between",
              flexWrap: "wrap",
              gap: 10,
              padding: "10px 14px",
              borderTop: "1px solid var(--border-color)",
              background: "var(--bg-elevated)"
            }}
          >
            <span style={{ fontSize: 12, color: "var(--text-secondary)" }}>
              {pageSize === "all"
                ? `Toplam ${filtrelenmisKayitlar.length} kaydın tamamı gösteriliyor`
                : `${(guvenliSayfa - 1) * efektifPageSize + 1}–${Math.min(guvenliSayfa * efektifPageSize, filtrelenmisKayitlar.length)} / ${filtrelenmisKayitlar.length} kayıt gösteriliyor`}
            </span>
            {pageSize !== "all" && toplamSayfa > 1 && (
              <Pagination
                size="small"
                current={guvenliSayfa}
                pageSize={efektifPageSize}
                total={filtrelenmisKayitlar.length}
                onChange={(page) => setCurrentPage(page)}
                showSizeChanger={false}
                showQuickJumper={toplamSayfa > 5}
              />
            )}
          </div>
        )}
      </div>

      {/* ===== KURUMSAL KLASÖR İÇERİĞİ VE TARAMA ONAY MODALI (Tarayıcı Güvenlik Uyarısı Yerine) ===== */}
      <Modal
        open={klasorOnayModal.open}
        onCancel={() => setKlasorOnayModal(prev => ({ ...prev, open: false, files: [] }))}
        width={560}
        zIndex={1250}
        style={{ top: 80 }}
        title={
          <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
            <div
              style={{
                width: 36,
                height: 36,
                borderRadius: 8,
                background: "linear-gradient(135deg, rgba(234, 88, 12, 0.15), rgba(194, 65, 12, 0.25))",
                display: "flex",
                alignItems: "center",
                justifyContent: "center",
                color: "#ea580c",
                fontSize: 18
              }}
            >
              <FolderOpenOutlined />
            </div>
            <div>
              <div style={{ fontWeight: 700, fontSize: 15, color: "var(--text-primary)" }}>
                Klasör Yükleme ve NCMEC Tarama Onayı
              </div>
              <div style={{ fontSize: 11, color: "var(--text-secondary)", fontWeight: 500 }}>
                S3 Büro Amirliği — Güvenli Evrak Ayrıştırma
              </div>
            </div>
          </div>
        }
        footer={[
          <Button
            key="iptal"
            onClick={() => setKlasorOnayModal(prev => ({ ...prev, open: false, files: [] }))}
            style={{ borderRadius: 6, fontWeight: 500 }}
          >
            Vazgeç
          </Button>,
          <Button
            key="onayla"
            type="primary"
            icon={<CheckCircleOutlined />}
            disabled={klasorOnayOnElemeOzeti.adayFiles.length === 0}
            onClick={() => {
              const { eklemeModu, manuelDosyaSecimi } = klasorOnayModal;
              const { adayFiles, onElenenSayisi, onElenenAdlar } = klasorOnayOnElemeOzeti;
              setKlasorOnayModal(prev => ({ ...prev, open: false, files: [] }));
              handleFilesChosen(adayFiles, eklemeModu, {
                ekOnElenenSayisi: onElenenSayisi,
                ekOnElenenAdlar: onElenenAdlar,
                manuelDosyaSecimi: Boolean(manuelDosyaSecimi),
                onElemeZatenYapildi: true
              });
            }}
            style={{
              background: klasorOnayOnElemeOzeti.adayFiles.length === 0 ? undefined : "linear-gradient(135deg, #ea580c, #c2410c)",
              borderColor: klasorOnayOnElemeOzeti.adayFiles.length === 0 ? undefined : "#c2410c",
              borderRadius: 6,
              fontWeight: 600,
              boxShadow: klasorOnayOnElemeOzeti.adayFiles.length === 0 ? undefined : "0 2px 6px rgba(234, 88, 12, 0.3)"
            }}
          >
            🚀 Aday PDF'leri İncele ({klasorOnayOnElemeOzeti.adayFiles.length} Dosya)
          </Button>
        ]}
      >
        <div style={{ padding: "12px 4px", display: "flex", flexDirection: "column", gap: 14 }}>
          {/* Hedef Klasör Bilgi Kartı */}
          <div
            style={{
              background: "var(--bg-elevated)",
              border: "1px solid var(--border-color)",
              borderRadius: 10,
              padding: "14px 16px",
              display: "flex",
              alignItems: "center",
              gap: 14
            }}
          >
            <div
              style={{
                width: 46,
                height: 46,
                borderRadius: 10,
                background: "rgba(37, 99, 235, 0.1)",
                color: "#2563eb",
                display: "flex",
                alignItems: "center",
                justifyContent: "center",
                fontSize: 22,
                flexShrink: 0
              }}
            >
              📁
            </div>
            <div style={{ overflow: "hidden", flex: 1 }}>
              <div style={{ fontSize: 11, color: "var(--text-secondary)", fontWeight: 500, textTransform: "uppercase", letterSpacing: 0.5 }}>
                Seçilen Klasör / Kaynak
              </div>
              <div
                style={{
                  fontSize: 15,
                  fontWeight: 700,
                  color: "var(--text-primary)",
                  whiteSpace: "nowrap",
                  overflow: "hidden",
                  textOverflow: "ellipsis"
                }}
                title={klasorOnayModal.klasorAdi}
              >
                {klasorOnayModal.klasorAdi || "Seçilen Klasör"}
              </div>
              <div style={{ display: "flex", alignItems: "center", gap: 6, marginTop: 6, flexWrap: "wrap" }}>
                <Tag color="default" style={{ fontWeight: 600, fontSize: 11, margin: 0 }}>
                  📑 Toplam {klasorOnayOnElemeOzeti.toplamPdf} PDF Bulundu
                </Tag>
                <Tag color="orange" style={{ fontWeight: 600, fontSize: 11, margin: 0 }}>
                  🎯 {klasorOnayOnElemeOzeti.adayFiles.length} Aday PDF Taranacak
                </Tag>
                {klasorOnayOnElemeOzeti.onElenenSayisi > 0 && (
                  <Tooltip title={klasorOnayOnElemeOzeti.onElenenAdlar.slice(0, 12).join("\n")}>
                    <Tag color="green" style={{ fontSize: 11, margin: 0 }}>
                      🚫 {klasorOnayOnElemeOzeti.onElenenSayisi} NCMEC Dışı Dosya Açılmadan Atlandı
                    </Tag>
                  </Tooltip>
                )}
              </div>
            </div>
          </div>

          {/* Klasör Taramalarında Hızlı Filtre Modu Seçimi */}
          {!klasorOnayModal.manuelDosyaSecimi && (
            <div
              style={{
                padding: "10px 14px",
                borderRadius: 8,
                background: sadeceRaporNoIsimli ? "rgba(234, 88, 12, 0.07)" : "var(--bg-elevated)",
                border: sadeceRaporNoIsimli ? "1px solid rgba(234, 88, 12, 0.35)" : "1px solid var(--border-color)"
              }}
            >
              <Checkbox
                checked={sadeceRaporNoIsimli}
                onChange={e => handleSadeceRaporNoIsimliDegistir(e.target.checked)}
                style={{ fontWeight: 600, fontSize: 12.5, color: "var(--text-primary)" }}
              >
                Sadece Rapor Numarası İsimli PDF'leri Tara (örn. <code>214491468.pdf</code>)
              </Checkbox>
              <div style={{ fontSize: 11.5, color: "var(--text-secondary)", marginTop: 4, paddingLeft: 24, lineHeight: 1.45 }}>
                {sadeceRaporNoIsimli
                  ? "Yalnızca dosya adı NCMEC rapor numarası formatında olan PDF'ler açılacak; diğer tüm PDF'ler hiç okunmadan atlanacaktır."
                  : "Akıllı 3 katmanlı filtre aktif: Üst yazı, talimat, fezleke, Türkçe çeviri/analiz, BTK ve EBYS isimli dosyalar hiç açılmadan atlanır; kalan dosyalarda yalnızca 1. sayfada orijinal CyberTipline imzası kontrol edilir."}
              </div>
            </div>
          )}

          {klasorOnayOnElemeOzeti.adayFiles.length === 0 && (
            <Alert
              type="warning"
              showIcon
              message="Taranacak Uygun Aday PDF Bulunamadı"
              description={
                sadeceRaporNoIsimli
                  ? `Klasördeki ${klasorOnayOnElemeOzeti.toplamPdf} adet PDF arasında rapor numarası isimli (örn. 214491468.pdf) dosya bulunamadı. Farklı adla kaydedilmiş orijinal NCMEC PDF'leriniz varsa yukarıdaki seçeneğin işaretini kaldırabilirsiniz.`
                  : "Seçilen dosyaların tamamı dosya adından NCMEC dışı evrak olarak tespit edildi."
              }
              style={{ borderRadius: 8 }}
            />
          )}

          {/* Güvenlik & Filtreleme Bilgilendirmesi */}
          <Alert
            type="info"
            showIcon
            icon={<SafetyCertificateOutlined style={{ color: "#2563eb", fontSize: 18 }} />}
            message={
              <span style={{ fontWeight: 600, fontSize: 12.5, color: "var(--text-primary)" }}>
                3 Katmanlı Orijinal NCMEC CyberTipline Filtresi Aktif
              </span>
            }
            description={
              <div style={{ fontSize: 11.5, color: "var(--text-secondary)", lineHeight: 1.55, marginTop: 3 }}>
                NCMEC dışı evraklar ön elemede hiç açılmaz; aday dosyalarda ise tüm sayfalar taranmadan önce yalnızca <b>1. sayfa başlığı</b> kontrol edilir. Yalnızca orijinal İngilizce NCMEC CyberTipline PDF'leri kabul edilir; Türkçe analiz/çeviri çıktıları, taranmış görsel evraklar ve resmi yazışmalar elenir.
              </div>
            }
            style={{ borderRadius: 8, background: "rgba(37, 99, 235, 0.04)", border: "1px solid rgba(37, 99, 235, 0.18)" }}
          />
        </div>
      </Modal>

      {/* ===== 4. ÖNİZLEME VE TOPLU ATAMA MODALI ===== */}
      <Modal
        title={
          <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", flexWrap: "wrap", gap: 10, paddingRight: 24 }}>
            <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
              <FilePdfOutlined style={{ color: "#ea580c", fontSize: 18 }} />
              <span style={{ fontWeight: 700, fontSize: 15 }}>Okunan NCMEC Raporları Önizleme ve Toplu Bilgi Atama</span>
            </div>
            <div style={{ display: "flex", alignItems: "center", gap: 6, flexWrap: "wrap" }}>
              <Tag color="blue" style={{ fontSize: 12 }}>Orijinal NCMEC: <b>{okunanGeciciKayitlar.length}</b> Dosya</Tag>
              <Tag color="green" style={{ fontSize: 12 }}>Eklenecek Seçili: <b>{previewIstatistik.seciliSayisi}</b> Rapor</Tag>
              {previewIstatistik.ayniGrupSayisi > 0 && (
                <Tag color="red" icon={<WarningOutlined />} style={{ fontSize: 12 }}>
                  {previewIstatistik.ayniGrupSayisi} Grup Aynı No (Kopya)
                </Tag>
              )}
              {taramaOzeti.elenenPdf > 0 && (
                <Tooltip
                  title={
                    <div>
                      <div style={{ fontWeight: 600, marginBottom: 4 }}>
                        Atlanan NCMEC Dışı PDF: {taramaOzeti.elenenPdf} Adet
                      </div>
                      <div style={{ fontSize: 11, marginBottom: 4 }}>
                        • Dosya adından hiç açılmadan atlanan: {taramaOzeti.onElemeElenen || 0}<br />
                        • 1. sayfa imza kontrolünde elenen: {taramaOzeti.icerikElenen || 0}
                      </div>
                      {taramaOzeti.elenenDosyaAdlari?.slice(0, 10).map((ad, i) => (
                        <div key={i} style={{ fontSize: 11, opacity: 0.9 }}>• {ad}</div>
                      ))}
                      {(taramaOzeti.elenenDosyaAdlari?.length || 0) > 10 && (
                        <div style={{ fontSize: 11, opacity: 0.75 }}>...ve {taramaOzeti.elenenDosyaAdlari.length - 10} dosya daha</div>
                      )}
                    </div>
                  }
                >
                  <Tag color="default" style={{ fontSize: 11, cursor: "help" }}>
                    🚫 {taramaOzeti.elenenPdf} NCMEC Dışı Atlandı
                  </Tag>
                </Tooltip>
              )}
            </div>
          </div>
        }
        open={onizlemeModalAcik}
        onCancel={() => setOnizlemeModalAcik(false)}
        width={1100}
        footer={[
          <Button key="iptal" onClick={() => setOnizlemeModalAcik(false)} disabled={kaydediliyor}>
            Vazgeç
          </Button>,
          <Button
            key="onay"
            type="primary"
            loading={kaydediliyor}
            onClick={handleOnizlemeOnayla}
            style={{ background: "#10b981", borderColor: "#10b981", fontWeight: 600 }}
          >
            ✅ Onayla ve Sisteme Ekle ({previewIstatistik.seciliSayisi} Rapor)
          </Button>
        ]}
      >
        <div style={{ display: "flex", flexDirection: "column", gap: 14 }}>
          {/* Aynı Numaralı Dosyalar Uyarısı */}
          {previewIstatistik.ayniGrupSayisi > 0 ? (
            <Alert
              type="warning"
              showIcon
              icon={<WarningOutlined style={{ color: "#d97706", fontSize: 20 }} />}
              message={
                <span style={{ fontWeight: 700, fontSize: 13.5 }}>
                  ⚠️ Aynı Rapor Numarasına Sahip Çakışan PDF Dosyaları Tespit Edildi!
                </span>
              }
              description={
                <div style={{ fontSize: 12, marginTop: 4, lineHeight: 1.5 }}>
                  Taranan klasörler arasında <b>{previewIstatistik.ayniGrupSayisi}</b> farklı rapor numarası için birden fazla dosya bulundu (kırmızı "Aynı No (Kopya)" etiketi ile işaretlenmiştir). Sistem varsayılan olarak her numaradan <b>en güncel/ilk dosyayı</b> seçti. Hangi kopyanın sisteme ekleneceğini belirlemek için tabloda ilgili satırdaki <b>"Bu Dosyayı Seç"</b> butonuna basabilir veya seçim kutusunu işaretleyebilirsiniz. Dosyalar arasındaki farkı görmek için <b>"👁️ Önizle"</b> butonuna tıklayabilirsiniz.
                </div>
              }
            />
          ) : (
            <Alert
              type="info"
              showIcon
              message={
                <span>
                  Toplam <b>{okunanGeciciKayitlar.length}</b> adet orijinal NCMEC CyberTipline raporu başarıyla ayrıştırıldı.
                  {taramaOzeti.elenenPdf > 0 && (
                    <span style={{ marginLeft: 8, color: "var(--text-secondary)" }}>
                      ({taramaOzeti.elenenPdf} adet NCMEC dışı PDF elendi: {taramaOzeti.onElemeElenen || 0} adedi hiç açılmadan, {taramaOzeti.icerikElenen || 0} adedi 1. sayfa imza kontrolünde atlandı.)
                    </span>
                  )}
                  Aşağıdaki alanlardan tüm raporlara tek seferde ortak Adres, EBYS No, Açıklama ve Akıbet atayabilirsiniz.
                </span>
              }
            />
          )}

          {/* Hızlı Aksiyon Araç Çubuğu (Daha Fazla Klasör/PDF Ekle & Seçim) */}
          <div
            style={{
              display: "flex",
              alignItems: "center",
              justifyContent: "space-between",
              flexWrap: "wrap",
              gap: 8,
              padding: "8px 12px",
              background: "var(--bg-elevated)",
              borderRadius: 6,
              border: "1px solid var(--border-color)"
            }}
          >
            <div style={{ display: "flex", alignItems: "center", gap: 8, flexWrap: "wrap" }}>
              <Button
                size="small"
                icon={<FolderAddOutlined style={{ color: "#ea580c" }} />}
                onClick={() => handleKlasorSecClick(true)}
                disabled={yukleniyor || kaydediliyor}
                style={{ fontWeight: 500 }}
              >
                ➕ Başka Klasör Ekle
              </Button>
              <Button
                size="small"
                icon={<FilePdfOutlined style={{ color: "#2563eb" }} />}
                onClick={() => {
                  eklemeModuRef.current = true;
                  fileInputRef.current?.click();
                }}
                disabled={yukleniyor || kaydediliyor}
                style={{ fontWeight: 500 }}
              >
                ➕ PDF Ekle (Çoklu)
              </Button>
            </div>
            <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
              <Button
                size="small"
                onClick={() => {
                  const seen = new Set();
                  setOkunanGeciciKayitlar(prev => prev.map(item => {
                    const rNo = String(item.raporNo || "").trim();
                    if (rNo) {
                      if (seen.has(rNo)) return { ...item, secili: false };
                      seen.add(rNo);
                      return { ...item, secili: true };
                    }
                    return { ...item, secili: true };
                  }));
                }}
              >
                Tüm Tekilleri Seç
              </Button>
              <Button
                size="small"
                onClick={() => {
                  setOkunanGeciciKayitlar(prev => prev.map(item => ({ ...item, secili: false })));
                }}
              >
                Seçimi Temizle
              </Button>
            </div>
          </div>

          {/* Ortak Alan Girişleri */}
          <div
            style={{
              display: "grid",
              gridTemplateColumns: "repeat(auto-fit, minmax(200px, 1fr))",
              gap: 12,
              background: "var(--bg-elevated)",
              padding: "14px 16px",
              borderRadius: 8,
              border: "1px solid var(--border-color)"
            }}
          >
            <div>
              <label style={{ display: "block", fontSize: 12, fontWeight: 600, color: "var(--text-primary)", marginBottom: 4 }}>
                Ortak Adres:
              </label>
              <Input
                value={topluAdres}
                onChange={e => setTopluAdres(e.target.value)}
                placeholder="Örn: Tokat / Merkez"
              />
            </div>

            <div>
              <label style={{ display: "block", fontSize: 12, fontWeight: 600, color: "var(--text-primary)", marginBottom: 4 }}>
                Ortak EBYS No:
              </label>
              <Input
                value={topluEbysNo}
                onChange={e => setTopluEbysNo(e.target.value)}
                placeholder="Örn: E.2025062317310293716"
              />
            </div>

            <div>
              <label style={{ display: "block", fontSize: 12, fontWeight: 600, color: "var(--text-primary)", marginBottom: 4 }}>
                Ortak Açıklama / Tarih:
              </label>
              <Input
                value={topluAciklama}
                onChange={e => setTopluAciklama(e.target.value)}
                placeholder="Örn: 24.06.2025"
              />
            </div>

            <div>
              <label style={{ display: "block", fontSize: 12, fontWeight: 600, color: "var(--text-primary)", marginBottom: 4 }}>
                Ortak Akıbet Durumu:
              </label>
              <Select
                value={topluAkibet}
                onChange={setTopluAkibet}
                style={{ width: "100%" }}
                options={[
                  { value: "", label: "(Seçilmedi - Boş kalsın)" },
                  ...AKIBET_SECENEKLERI.map(a => ({ value: a, label: a }))
                ]}
              />
            </div>

            <div>
              <label style={{ display: "block", fontSize: 12, fontWeight: 600, color: "var(--text-primary)", marginBottom: 4 }}>
                Mükerrer Kayıt Davranışı:
              </label>
              <Select
                value={mukerrerDavranis}
                onChange={setMukerrerDavranis}
                style={{ width: "100%" }}
                options={[
                  { value: "guncelle", label: "Mükerrer Varsa Bilgileri Güncelle" },
                  { value: "atla", label: "Mükerrerleri Atla (Mevcudu Koru)" }
                ]}
              />
            </div>
          </div>

          {/* Önizleme Tablosu */}
          <div style={{ maxHeight: 380, overflowY: "auto", border: "1px solid var(--border-color)", borderRadius: 6 }}>
            <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 12 }}>
              <thead style={{ background: "var(--bg-elevated)", position: "sticky", top: 0, zIndex: 2 }}>
                <tr>
                  <th style={{ padding: "8px 6px", borderBottom: "1px solid var(--border-color)", width: 45, textAlign: "center" }}>Seç</th>
                  <th style={{ padding: "8px 6px", borderBottom: "1px solid var(--border-color)", width: 50, textAlign: "center" }}>Önizle</th>
                  <th style={{ padding: "8px 6px", borderBottom: "1px solid var(--border-color)", minWidth: 140 }}>Rapor No & Durum</th>
                  <th style={{ padding: "8px 6px", borderBottom: "1px solid var(--border-color)" }}>Adı Soyadı</th>
                  <th style={{ padding: "8px 6px", borderBottom: "1px solid var(--border-color)" }}>Platform</th>
                  <th style={{ padding: "8px 6px", borderBottom: "1px solid var(--border-color)", minWidth: 160 }}>Klasör / Dosya Yolu</th>
                  <th style={{ padding: "8px 6px", borderBottom: "1px solid var(--border-color)" }}>Olay Zamanı</th>
                  <th style={{ padding: "8px 6px", borderBottom: "1px solid var(--border-color)" }}>Sistem Kayıt</th>
                  <th style={{ padding: "8px 6px", borderBottom: "1px solid var(--border-color)", textAlign: "center", width: 140 }}>Kopya Seçimi / İşlem</th>
                </tr>
              </thead>
              <tbody>
                {okunanGeciciKayitlar.map((r, idx) => {
                  const mevcutVar = kayitlar.some(k => k.raporNo === r.raporNo);
                  const isAyniNumarali = (previewIstatistik.sayilar[r.raporNo] || 0) > 1;
                  const isSecili = r.secili !== false;

                  return (
                    <tr
                      key={r.geciciId || idx}
                      style={{
                        borderBottom: "1px solid var(--border-color)",
                        background: !isSecili
                          ? "rgba(100, 116, 139, 0.08)"
                          : isAyniNumarali
                            ? "rgba(239, 68, 68, 0.07)"
                            : mevcutVar
                              ? "rgba(245, 158, 11, 0.08)"
                              : "transparent",
                        opacity: isSecili ? 1 : 0.65,
                        transition: "all 0.15s"
                      }}
                    >
                      {/* Checkbox Seçim */}
                      <td style={{ padding: "6px", textAlign: "center" }}>
                        <input
                          type="checkbox"
                          checked={isSecili}
                          onChange={e => handleGeciciSatirSecimDegistir(r.geciciId, e.target.checked)}
                          title={isSecili ? "Seçili (Sisteme eklenecek)" : "Seçimi kaldırıldı (Eklenmeyecek)"}
                        />
                      </td>

                      {/* Küçük Kapak Görseli / Thumbnail */}
                      <td style={{ padding: "4px 6px", textAlign: "center" }}>
                        <div
                          onClick={() => openPdfPreview({
                            title: `NCMEC Rapor #${r.raporNo} — ${r.adiSoyadi || r._klasorYolu || "Önizleme"}`,
                            rawFile: r.rawFile,
                            thumbBase64: r._thumb,
                            pageCount: r._page_count
                          })}
                          style={{
                            width: 32,
                            height: 32,
                            borderRadius: 4,
                            overflow: "hidden",
                            border: "1px solid rgba(234, 88, 12, 0.4)",
                            cursor: "pointer",
                            margin: "0 auto",
                            position: "relative",
                            display: "flex",
                            alignItems: "center",
                            justifyContent: "center",
                            background: "var(--bg-elevated)"
                          }}
                          title="PDF Önizlemesini Aç"
                        >
                          {r._thumb ? (
                            <img
                              src={r._thumb}
                              alt="PDF"
                              style={{ width: "100%", height: "100%", objectFit: "cover" }}
                            />
                          ) : (
                            <FilePdfOutlined style={{ color: "#ea580c", fontSize: 16 }} />
                          )}
                          {r._page_count > 1 && (
                            <span
                              style={{
                                position: "absolute",
                                bottom: 0,
                                right: 0,
                                background: "rgba(0,0,0,0.72)",
                                color: "#fff",
                                fontSize: 8,
                                padding: "0 2px",
                                borderRadius: 2,
                                lineHeight: 1,
                                fontWeight: 700
                              }}
                            >
                              {r._page_count}s
                            </span>
                          )}
                        </div>
                      </td>

                      {/* Rapor No ve Durum Rozetleri */}
                      <td style={{ padding: "6px 8px" }}>
                        <div style={{ display: "flex", flexDirection: "column", gap: 3 }}>
                          <span
                            onClick={() => openPdfPreview({
                              title: `NCMEC Rapor #${r.raporNo} — ${r.adiSoyadi || r._klasorYolu || "Önizleme"}`,
                              rawFile: r.rawFile,
                              thumbBase64: r._thumb,
                              pageCount: r._page_count
                            })}
                            style={{ fontWeight: 700, fontFamily: "monospace", color: "#2563eb", cursor: "pointer", fontSize: 12.5 }}
                            title="Önizlemeyi Aç"
                          >
                            {r.raporNo}
                          </span>
                          <div style={{ display: "flex", flexWrap: "wrap", gap: 3 }}>
                            {isAyniNumarali && (
                              <Tag color="red" icon={<WarningOutlined />} style={{ fontSize: 9.5, padding: "0 4px", margin: 0 }}>
                                Aynı No (Kopya)
                              </Tag>
                            )}
                            {mevcutVar && (
                              <Tag color="orange" style={{ fontSize: 9.5, padding: "0 4px", margin: 0 }}>
                                Sistemde Kayıtlı
                              </Tag>
                            )}
                            {r.ncmecSinif === "olasi_ncmec" && (
                              <Tag color="purple" style={{ fontSize: 9.5, padding: "0 4px", margin: 0 }}>
                                Olası NCMEC
                              </Tag>
                            )}
                            {r.ncmecSinif === "kesin_ncmec" && (
                              <Tag color="blue" style={{ fontSize: 9.5, padding: "0 4px", margin: 0 }}>
                                NCMEC
                              </Tag>
                            )}
                          </div>
                        </div>
                      </td>

                      <td style={{ padding: "6px" }}>{r.adiSoyadi || "—"}</td>
                      <td style={{ padding: "6px" }}>{platformBadge(r.platform)}</td>

                      {/* Dosya / Klasör Yolu */}
                      <td style={{ padding: "6px" }}>
                        <div style={{ display: "flex", flexDirection: "column", gap: 2 }}>
                          <span
                            style={{
                              fontSize: 11,
                              color: "var(--text-primary)",
                              maxWidth: 180,
                              overflow: "hidden",
                              textOverflow: "ellipsis",
                              whiteSpace: "nowrap"
                            }}
                            title={r._klasorYolu || r._dosyaAdi}
                          >
                            📁 {r._klasorYolu || r._dosyaAdi || "NCMEC Belgesi"}
                          </span>
                          {r._dosyaBoyutu > 0 && (
                            <span style={{ fontSize: 10, color: "var(--text-secondary)" }}>
                              {(r._dosyaBoyutu / 1024).toFixed(0)} KB
                            </span>
                          )}
                        </div>
                      </td>

                      <td style={{ padding: "6px", fontSize: 11 }}>{r.olayZamani || "—"}</td>
                      <td style={{ padding: "6px", fontSize: 11 }}>{r.sistemKayitTarihi || "—"}</td>

                      {/* Kopya Seçimi / İşlem */}
                      <td style={{ padding: "6px", textAlign: "center" }}>
                        <Space size={4}>
                          {isAyniNumarali ? (
                            isSecili ? (
                              <Tag color="success" icon={<CheckOutlined />} style={{ fontSize: 11, padding: "2px 6px" }}>
                                Seçili Kopya
                              </Tag>
                            ) : (
                              <Button
                                size="small"
                                type="primary"
                                onClick={() => handleAyniNumaraliDosyaSec(r.raporNo, r.geciciId)}
                                style={{
                                  background: "#ea580c",
                                  borderColor: "#ea580c",
                                  fontSize: 11,
                                  fontWeight: 600
                                }}
                              >
                                Bu Dosyayı Seç
                              </Button>
                            )
                          ) : null}

                          <Button
                            size="small"
                            icon={<EyeOutlined />}
                            onClick={() => openPdfPreview({
                              title: `NCMEC Rapor #${r.raporNo} — ${r.adiSoyadi || r._klasorYolu || "Önizleme"}`,
                              rawFile: r.rawFile,
                              thumbBase64: r._thumb,
                              pageCount: r._page_count
                            })}
                            style={{ fontSize: 11 }}
                          >
                            Önizle
                          </Button>
                        </Space>
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        </div>
      </Modal>

      {/* ===== 5. HIZLI AKIBET GİRİŞ MODALI ===== */}
      <Modal
        title={
          <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
            <EditOutlined style={{ color: "#2563eb" }} />
            <span>Akıbet Durumu Girişi — Rapor No: {akibetDuzenlenenSatir?.raporNo}</span>
          </div>
        }
        open={akibetModalAcik}
        onCancel={() => setAkibetModalAcik(false)}
        onOk={handleAkibetKaydet}
        okText="Kaydet"
        cancelText="Vazgeç"
      >
        <div style={{ display: "flex", flexDirection: "column", gap: 14, paddingTop: 8 }}>
          <div>
            <label style={{ display: "block", fontSize: 12, fontWeight: 600, color: "var(--text-primary)", marginBottom: 4 }}>
              Akıbet Kararı / Durumu:
            </label>
            <Select
              value={secilenAkibetTuru}
              onChange={setSecilenAkibetTuru}
              style={{ width: "100%" }}
              options={[
                ...AKIBET_SECENEKLERI.map(a => ({ value: a, label: a })),
                { value: "Özel", label: "Diğer (Özel Karar)" }
              ]}
            />
          </div>

          <div>
            <label style={{ display: "block", fontSize: 12, fontWeight: 600, color: "var(--text-primary)", marginBottom: 4 }}>
              İşlem Tarihi:
            </label>
            <Input
              type="date"
              value={secilenAkibetTarihi}
              onChange={e => setSecilenAkibetTarihi(e.target.value)}
            />
          </div>

          <div>
            <label style={{ display: "block", fontSize: 12, fontWeight: 600, color: "var(--text-primary)", marginBottom: 4 }}>
              Ek Not / Soruşturma No (İsteğe Bağlı):
            </label>
            <Input
              value={akibetOzelNot}
              onChange={e => setAkibetOzelNot(e.target.value)}
              placeholder="Örn: 2025/1234 Hazırlık, Talimat Gönderildi"
            />
          </div>
        </div>
      </Modal>

      {/* ===== 5B. KAYIT DÜZENLEME MODALI (TÜM ALANLAR) ===== */}
      <Modal
        title={
          <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
            <FormOutlined style={{ color: "#10b981", fontSize: 17 }} />
            <span>NCMEC Rapor Kaydını Düzenle — Rapor No: {duzenleOrijinalRaporNo}</span>
          </div>
        }
        open={duzenleModalAcik}
        onCancel={() => setDuzenleModalAcik(false)}
        onOk={handleDuzenleKaydet}
        okText="Değişiklikleri Kaydet"
        cancelText="Vazgeç"
        okButtonProps={{ style: { background: "#10b981", borderColor: "#10b981", fontWeight: 600 } }}
        width={760}
      >
        <div style={{ display: "flex", flexDirection: "column", gap: 12, paddingTop: 10 }}>
          <div style={{ display: "grid", gridTemplateColumns: "repeat(2, minmax(0, 1fr))", gap: 12 }}>
            <div>
              <label style={{ display: "block", fontSize: 12, fontWeight: 600, color: "var(--text-primary)", marginBottom: 4 }}>
                Rapor No <span style={{ color: "#ef4444" }}>*</span>
              </label>
              <Input
                value={duzenleForm.raporNo}
                onChange={e => setDuzenleForm(prev => ({ ...prev, raporNo: e.target.value }))}
                placeholder="Örn: 222769844"
              />
            </div>

            <div>
              <label style={{ display: "block", fontSize: 12, fontWeight: 600, color: "var(--text-primary)", marginBottom: 4 }}>
                Platform
              </label>
              <Input
                value={duzenleForm.platform}
                onChange={e => setDuzenleForm(prev => ({ ...prev, platform: e.target.value }))}
                placeholder="Örn: Instagram, Inc. / WhatsApp Inc."
              />
            </div>

            <div>
              <label style={{ display: "block", fontSize: 12, fontWeight: 600, color: "var(--text-primary)", marginBottom: 4 }}>
                Adı Soyadı
              </label>
              <Input
                value={duzenleForm.adiSoyadi}
                onChange={e => setDuzenleForm(prev => ({ ...prev, adiSoyadi: e.target.value }))}
                placeholder="Şüpheli Adı Soyadı"
              />
            </div>

            <div>
              <label style={{ display: "block", fontSize: 12, fontWeight: 600, color: "var(--text-primary)", marginBottom: 4 }}>
                Kullanıcı Adı
              </label>
              <Input
                value={duzenleForm.kullaniciAdi}
                onChange={e => setDuzenleForm(prev => ({ ...prev, kullaniciAdi: e.target.value }))}
                placeholder="Kullanıcı adı (@ olmadan)"
              />
            </div>

            <div>
              <label style={{ display: "block", fontSize: 12, fontWeight: 600, color: "var(--text-primary)", marginBottom: 4 }}>
                E-Posta
              </label>
              <Input
                value={duzenleForm.eposta}
                onChange={e => setDuzenleForm(prev => ({ ...prev, eposta: e.target.value }))}
                placeholder="ornek@gmail.com"
              />
            </div>

            <div>
              <label style={{ display: "block", fontSize: 12, fontWeight: 600, color: "var(--text-primary)", marginBottom: 4 }}>
                Telefon
              </label>
              <Input
                value={duzenleForm.telefon}
                onChange={e => setDuzenleForm(prev => ({ ...prev, telefon: e.target.value }))}
                placeholder="Örn: 905xxxxxxxxx"
              />
            </div>

            <div>
              <label style={{ display: "block", fontSize: 12, fontWeight: 600, color: "var(--text-primary)", marginBottom: 4 }}>
                Olay Zamanı
              </label>
              <Input
                value={duzenleForm.olayZamani}
                onChange={e => setDuzenleForm(prev => ({ ...prev, olayZamani: e.target.value }))}
                placeholder="GG.AA.YYYY SS:DD"
              />
            </div>

            <div>
              <label style={{ display: "block", fontSize: 12, fontWeight: 600, color: "var(--text-primary)", marginBottom: 4 }}>
                Sistem Kayıt Tarihi
              </label>
              <Input
                value={duzenleForm.sistemKayitTarihi}
                onChange={e => setDuzenleForm(prev => ({ ...prev, sistemKayitTarihi: e.target.value }))}
                placeholder="GG.AA.YYYY SS:DD"
              />
            </div>
          </div>

          <div>
            <label style={{ display: "block", fontSize: 12, fontWeight: 600, color: "var(--text-primary)", marginBottom: 4 }}>
              Adres
            </label>
            <Input.TextArea
              rows={2}
              value={duzenleForm.adres}
              onChange={e => setDuzenleForm(prev => ({ ...prev, adres: e.target.value }))}
              placeholder="İl / İlçe / Açık Adres bilgisi..."
            />
          </div>

          <div style={{ display: "grid", gridTemplateColumns: "repeat(2, minmax(0, 1fr))", gap: 12 }}>
            <div>
              <label style={{ display: "block", fontSize: 12, fontWeight: 600, color: "var(--text-primary)", marginBottom: 4 }}>
                EBYS No
              </label>
              <Input
                value={duzenleForm.ebysNo}
                onChange={e => setDuzenleForm(prev => ({ ...prev, ebysNo: e.target.value }))}
                placeholder="Örn: E.2025062317310293716"
              />
            </div>

            <div>
              <label style={{ display: "block", fontSize: 12, fontWeight: 600, color: "var(--text-primary)", marginBottom: 4 }}>
                Akıbet
              </label>
              <Input
                value={duzenleForm.akibet}
                onChange={e => setDuzenleForm(prev => ({ ...prev, akibet: e.target.value }))}
                placeholder="Akıbet durumu"
              />
            </div>
          </div>

          <div style={{ display: "flex", flexWrap: "wrap", gap: 4, alignItems: "center" }}>
            <span style={{ fontSize: 11, color: "var(--text-secondary)", marginRight: 4 }}>Hızlı Akıbet Seç:</span>
            {AKIBET_SECENEKLERI.map(sec => (
              <Tag
                key={sec}
                style={{ cursor: "pointer", fontSize: 11, margin: 0 }}
                color={duzenleForm.akibet === sec ? "blue" : "default"}
                onClick={() => setDuzenleForm(prev => ({ ...prev, akibet: sec }))}
              >
                {sec}
              </Tag>
            ))}
          </div>

          <div>
            <label style={{ display: "block", fontSize: 12, fontWeight: 600, color: "var(--text-primary)", marginBottom: 4 }}>
              Açıklama / Not
            </label>
            <Input.TextArea
              rows={2}
              value={duzenleForm.aciklama}
              onChange={e => setDuzenleForm(prev => ({ ...prev, aciklama: e.target.value }))}
              placeholder="Açıklama veya ek notlar..."
            />
          </div>
        </div>
      </Modal>

      {/* ===== 6. TOPLU ALAN ATAMA MODALI ===== */}
      <Modal
        title={`⚡ Seçili ${seciliRaporNolar.length} Rapora Toplu ${topluIslemTuru === "akibet" ? "Akıbet" : topluIslemTuru === "adres" ? "Adres" : "EBYS No"} Ata`}
        open={topluIslemModalAcik}
        onCancel={() => setTopluIslemModalAcik(false)}
        onOk={handleTopluIslemUygula}
        okText="Uygula"
        cancelText="Vazgeç"
      >
        <div style={{ paddingTop: 8 }}>
          {topluIslemTuru === "akibet" ? (
            <div>
              <label style={{ display: "block", fontSize: 12, fontWeight: 600, color: "var(--text-primary)", marginBottom: 4 }}>
                Atanacak Akıbet:
              </label>
              <Select
                value={topluIslemDeger}
                onChange={setTopluIslemDeger}
                style={{ width: "100%" }}
                options={AKIBET_SECENEKLERI.map(a => ({ value: a, label: a }))}
                placeholder="Seçiniz..."
              />
            </div>
          ) : topluIslemTuru === "adres" ? (
            <div>
              <label style={{ display: "block", fontSize: 12, fontWeight: 600, color: "var(--text-primary)", marginBottom: 4 }}>
                Atanacak Adres:
              </label>
              <Input
                value={topluIslemDeger}
                onChange={e => setTopluIslemDeger(e.target.value)}
                placeholder="Örn: Tokat / Merkez"
              />
            </div>
          ) : (
            <div>
              <label style={{ display: "block", fontSize: 12, fontWeight: 600, color: "var(--text-primary)", marginBottom: 4 }}>
                Atanacak EBYS No:
              </label>
              <Input
                value={topluIslemDeger}
                onChange={e => setTopluIslemDeger(e.target.value)}
                placeholder="Örn: E.2025062317310293716"
              />
            </div>
          )}
        </div>
      </Modal>

      {/* ===== 7. ÇOK SAYFALI PDF / EVRAK ÖNİZLEME MODALI (Önleme Resen Çalışmalar Standartında) ===== */}
      <Modal
        open={pdfOnizlemeModal.open}
        onCancel={() => setPdfOnizlemeModal(prev => ({ ...prev, open: false }))}
        width={1000}
        zIndex={1300}
        style={{ top: 20 }}
        title={
          <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", paddingRight: 28, flexWrap: "wrap", gap: 8 }}>
            <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
              <FilePdfOutlined style={{ color: "#ea580c", fontSize: 20 }} />
              <div>
                <span style={{ color: "var(--text-primary)", fontWeight: 700, fontSize: 14 }}>
                  {pdfOnizlemeModal.title || "NCMEC Rapor Önizleme"}
                </span>
                {pdfOnizlemeModal.pageCount > 0 && (
                  <Tag color="blue" style={{ marginLeft: 8, fontSize: 11 }}>
                    {pdfOnizlemeModal.pageCount} Sayfa
                  </Tag>
                )}
              </div>
            </div>
            {(onizlemeObjectUrl || pdfOnizlemeModal.pdfUrl) && (
              <Button
                size="small"
                type="primary"
                ghost
                icon={<ExportOutlined />}
                onClick={() => window.open(onizlemeObjectUrl || pdfOnizlemeModal.pdfUrl, "_blank")}
                style={{ borderColor: "#2563eb", color: "#2563eb" }}
              >
                Yeni Sekmede Aç / İndir
              </Button>
            )}
          </div>
        }
        footer={
          <Button onClick={() => setPdfOnizlemeModal(prev => ({ ...prev, open: false }))}>
            Kapat
          </Button>
        }
        styles={{
          body: { background: "var(--bg-surface)", padding: 12 },
          header: { background: "var(--bg-surface)", borderBottom: "1px solid var(--border-color)" }
        }}
      >
        {(onizlemeObjectUrl || pdfOnizlemeModal.pdfUrl) ? (
          <div style={{ height: "76vh", background: "#525659", borderRadius: 8, overflow: "hidden", border: "1px solid var(--border-color)" }}>
            <iframe
              src={onizlemeObjectUrl || pdfOnizlemeModal.pdfUrl}
              title="PDF Önizleme"
              style={{ width: "100%", height: "100%", border: "none" }}
            />
          </div>
        ) : pdfOnizlemeModal.thumbBase64 ? (
          <div style={{ maxHeight: "76vh", overflowY: "auto", background: "var(--bg-base)", padding: 16, borderRadius: 8, border: "1px solid var(--border-color)", textAlign: "center" }}>
            <div style={{ marginBottom: 12, color: "var(--text-secondary)", fontSize: 12 }}>
              İlk Sayfa Küçük Önizlemesi (Tam PDF sunucudan kaldırılmış veya yüklenmemiş olabilir)
            </div>
            <img
              src={pdfOnizlemeModal.thumbBase64}
              alt="PDF Önizleme"
              style={{ maxWidth: "100%", maxHeight: "70vh", objectFit: "contain", borderRadius: 6, boxShadow: "0 2px 8px rgba(0,0,0,0.15)" }}
            />
          </div>
        ) : (
          <div style={{ padding: 40, textAlign: "center", color: "var(--text-secondary)" }}>
            Önizlenecek PDF dosyası bulunamadı.
          </div>
        )}
      </Modal>
    </div>
  );
}
