/**
 * S3 Büro Amirliği — İnceleme ve Analiz Raporlama Yardımcı Motoru
 * 1) Kaynak Rapor (Word .docx / PDF / Excel / Fotoğraf) Künye + Görsel + MD5 Hash Ayıklama
 * 2) Dinamik Kriter & Kırmızı (#FF0000) Vurgulama Motoru (+18 / 18 Yaş Altı akıllı tespiti dahil)
 * 3) Word (.docx), Excel (.xlsx - RichText kırmızı yazılı) ve PDF Rapor Üreticileri
 */
import JSZip from "jszip";
import mammoth from "mammoth";
import * as XLSX from "xlsx";
import ExcelJS from "exceljs";
import html2canvas from "html2canvas";
import { jsPDF } from "jspdf";
import {
  Document,
  Packer,
  Paragraph,
  TextRun,
  ImageRun,
  Table,
  TableRow,
  TableCell,
  WidthType,
  BorderStyle,
  AlignmentType,
  VerticalAlign,
  ShadingType,
} from "docx";
import { pdfjsLib } from "./pdfHelper.js";

// ─── Türkçe Uyumlu Küçük/Büyük Harf Dönüşümü ─────────────────────────────────
export function trLower(str) {
  return String(str || "")
    .replace(/İ/g, "i")
    .replace(/I/g, "ı")
    .replace(/Ğ/g, "ğ")
    .replace(/Ş/g, "ş")
    .replace(/Ç/g, "ç")
    .replace(/Ö/g, "ö")
    .replace(/Ü/g, "ü")
    .toLowerCase();
}

export const VARSAYILAN_KRITER_CONFIG = {
  ruleUnder18: true, // +18 / 18 Yaş Altı ve Yaş Sorusu Tespiti
  ruleEphemeral: true, // Süresi geçmiş fotoğraf / video
  ruleContact: false, // @kullanici_adi, t.me linkleri, telefon numaraları
  keywords: [
    "+18",
    "yaş kaç",
    "alet",
    "gay",
    "arayış",
    "aktif",
    "pasif",
    "video",
    "görüntülü",
    "azdım",
    "vücut",
    "çıplak",
    "ücret",
  ],
};

function escapeRegExp(s) {
  return String(s || "").replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

// ─── Kriter Eşleştirme ve Metni Kırmızı/Normal Segmentlere Bölme ─────────────
export function metniKriterSegmentlerineAyir(rawText, config = VARSAYILAN_KRITER_CONFIG, prevMessageText = "") {
  const text = String(rawText || "");
  if (!text) {
    return { hasHit: false, matchedLabels: [], segments: [{ text: "", hit: false }] };
  }

  const lower = trLower(text);
  const prevLower = trLower(prevMessageText);
  const ranges = []; // { start, end, label }

  const addRange = (start, end, label) => {
    if (start < 0 || end <= start || end > text.length) return;
    ranges.push({ start, end, label });
  };

  const keywords = Array.isArray(config?.keywords) ? config.keywords : [];
  const hasPlus18Keyword = keywords.some((k) => {
    const kl = trLower(k).trim();
    return kl === "+18" || kl === "-18" || kl === "18 yaş" || kl === "18 yaş altı";
  });

  // 1) Akıllı Kural: +18 / 18 Yaş Altı Tespiti (kural açıksa VEYA kullanıcı kriterlere "+18" eklediyse aktif!)
  if (config?.ruleUnder18 || hasPlus18Keyword) {
    // a) "17 sen", "15 yaş", "16 yaşındayım", "14'üm", "lise", "ortaokul"
    const under18Patterns = [
      { re: /\b(1[0-7]|[7-9])\s*(?:yaş[ıi]nday[ıi]m|yaş[ıi]nda|yaş|yas|sen|ben|yim|üm|ım|im)\b/gi, label: "+18 (18 Yaş Altı Beyanı)" },
      { re: /\b(?:yaş|yas)\s*(?:kaç|kac)\b/gi, label: "+18 (Yaş Sorgusu)" },
      { re: /\b(?:kaç|kac)\s*yaş[ıi]ndas[ıi]n\b/gi, label: "+18 (Yaş Sorgusu)" },
      { re: /(?:^|\s)(\+18|-18|18\s*yaş\s*alt[ıi])(?=\s|$|[.,!?])/gi, label: "+18" },
      { re: /\b(?:ortaokul|liseli|lise\s*[1-4]|çocuk)\b/gi, label: "+18 (Yaş/Öğrenci İbaresi)" },
    ];
    for (const pat of under18Patterns) {
      let m;
      while ((m = pat.re.exec(lower)) !== null) {
        addRange(m.index, m.index + m[0].length, pat.label);
      }
    }

    // b) Önceki mesajda "yaş" veya "kaç" sorulduysa ve bu mesaj tek başına "11".."17" sayısı içeriyorsa!
    if (/\byaş|\byas|\bkaç|\bkac|\bsen\b/.test(prevLower)) {
      const bareAgeRe = /^\s*(1[0-7])\b/g;
      let bm;
      while ((bm = bareAgeRe.exec(lower)) !== null) {
        addRange(bm.index, bm.index + bm[0].length, `+18 (18 Yaş Altı: ${bm[1]})`);
      }
    }
  }

  // 2) Akıllı Kural: Süresi geçmiş fotoğraf / video (tek görünümlük medya)
  if (config?.ruleEphemeral) {
    const ephRe = /süresi\s*geçmiş\s*(?:fotoğraf|video|medya)?|tek\s*görünümlük/gi;
    let m;
    while ((m = ephRe.exec(lower)) !== null) {
      addRange(m.index, m.index + m[0].length, "Süreli/Silinen Medya");
    }
  }

  // 3) Akıllı Kural: Kullanıcı adı / t.me linki / GSM
  if (config?.ruleContact) {
    const contactPatterns = [
      { re: /@[a-z0-9_]{3,32}/gi, label: "Kullanıcı Adı" },
      { re: /\bt[.,]me\/[a-z0-9_?=&/]+/gi, label: "Telegram Bağlantısı" },
      { re: /(?:\+?90\s*)?5\d{2}[\s\-]?\d{3}[\s\-]?\d{2}[\s\-]?\d{2}/g, label: "GSM Numarası" },
    ];
    for (const pat of contactPatterns) {
      let m;
      while ((m = pat.re.exec(lower)) !== null) {
        addRange(m.index, m.index + m[0].length, pat.label);
      }
    }
  }

  // 4) Kullanıcının eklediği özel anahtar kelimeler
  for (const rawKw of keywords) {
    const kw = trLower(rawKw).trim();
    if (!kw) continue;
    const escaped = escapeRegExp(kw);
    // Kısa kelimelerde (<= 2 harf, örn: "ap") başka kelimenin ortasında ("yapmak") eşleşmemesi için kelime sınırı uygula
    const re =
      kw.length <= 2 && /^[a-zçğıöşü0-9]+$/i.test(kw)
        ? new RegExp(`(?:^|[^a-zçğıöşü0-9])(${escaped})(?=$|[^a-zçğıöşü0-9])`, "gi")
        : new RegExp(escaped, "gi");

    let m;
    while ((m = re.exec(lower)) !== null) {
      if (m[1] !== undefined && kw.length <= 2 && /^[a-zçğıöşü0-9]+$/i.test(kw)) {
        const offset = m[0].indexOf(m[1]);
        addRange(m.index + offset, m.index + offset + m[1].length, String(rawKw).trim());
      } else {
        addRange(m.index, m.index + m[0].length, String(rawKw).trim());
      }
    }
  }

  if (ranges.length === 0) {
    return {
      hasHit: false,
      matchedLabels: [],
      segments: [{ text, hit: false }],
    };
  }

  // Çakışan aralıkları birleştir
  ranges.sort((a, b) => a.start - b.start || b.end - a.end);
  const merged = [];
  for (const r of ranges) {
    const last = merged[merged.length - 1];
    if (last && r.start <= last.end) {
      last.end = Math.max(last.end, r.end);
      if (!last.labels.includes(r.label)) last.labels.push(r.label);
    } else {
      merged.push({ start: r.start, end: r.end, labels: [r.label] });
    }
  }

  const segments = [];
  const allLabels = new Set();
  let cursor = 0;
  for (const m of merged) {
    if (m.start > cursor) {
      segments.push({ text: text.slice(cursor, m.start), hit: false });
    }
    m.labels.forEach((l) => allLabels.add(l));
    segments.push({
      text: text.slice(m.start, m.end),
      hit: true,
      labels: m.labels,
    });
    cursor = m.end;
  }
  if (cursor < text.length) {
    segments.push({ text: text.slice(cursor), hit: false });
  }

  return {
    hasHit: true,
    matchedLabels: Array.from(allLabels),
    segments,
  };
}

// ─── Harici Kriter Dosyasından (Word / Excel / PDF / TXT) Kriter Listesi Çıkarma ─
export async function dosyadanKriterListesiCikar(file) {
  const name = String(file?.name || "").toLowerCase();
  const ab = await file.arrayBuffer();
  let rawText = "";

  if (name.endsWith(".docx")) {
    const res = await mammoth.extractRawText({ arrayBuffer: ab });
    rawText = res.value || "";
  } else if (name.endsWith(".xlsx") || name.endsWith(".xls") || name.endsWith(".csv")) {
    const wb = XLSX.read(ab, { type: "array" });
    const lines = [];
    for (const sn of wb.SheetNames) {
      const rows = XLSX.utils.sheet_to_json(wb.Sheets[sn], { header: 1, defval: "" });
      for (const r of rows) {
        for (const cell of r) {
          const val = String(cell || "").trim();
          if (val) lines.push(val);
        }
      }
    }
    rawText = lines.join("\n");
  } else if (name.endsWith(".pdf")) {
    const pdf = await pdfjsLib.getDocument({ data: new Uint8Array(ab) }).promise;
    const chunks = [];
    for (let p = 1; p <= pdf.numPages; p++) {
      const page = await pdf.getPage(p);
      const tc = await page.getTextContent();
      chunks.push(tc.items.map((it) => it.str || "").join(" "));
    }
    rawText = chunks.join("\n");
  } else {
    rawText = new TextDecoder("utf-8").decode(ab);
  }

  // Satır, virgül veya noktalı virgüle göre ayır; madde numaralarını temizle
  const tokens = rawText
    .split(/[\r\n,;]+/)
    .map((s) =>
      s
        .replace(/^\s*(?:\d+[.)\-:]|[•\-*])\s*/, "")
        .replace(/\s+/g, " ")
        .trim()
    )
    .filter((s) => s.length >= 2 && s.length <= 60 && !/^(?:kriter|anahtar\s*kelime|s\.?no|sıra\s*no)$/i.test(s));

  const seen = new Set();
  const unique = [];
  for (const t of tokens) {
    const k = trLower(t);
    if (!seen.has(k)) {
      seen.add(k);
      unique.push(t);
    }
  }
  return unique;
}

// ─── Görsel Boyutunu Okuma ve Word / EXIF Yönünü Piksellere İşleme Yardımcıları ─
function getImageDimensions(dataUrl) {
  return new Promise((resolve) => {
    const img = new Image();
    img.onload = () => resolve({ width: img.naturalWidth || img.width, height: img.naturalHeight || img.height });
    img.onerror = () => resolve({ width: 0, height: 0 });
    img.src = dataUrl;
  });
}

function getWordBlipTransform(blipNode) {
  let rotDeg = 0;
  let flipH = false;
  let flipV = false;
  let extCx = 0;
  let extCy = 0;

  let cur = blipNode;
  for (let depth = 0; cur && depth < 8; depth++) {
    const name = cur.localName || cur.nodeName || "";
    if (name === "pic" || name === "pic:pic" || name === "drawing" || name === "w:drawing") {
      const all = Array.from(cur.getElementsByTagName("*"));
      const xfrm = all.find((el) => (el.localName || el.nodeName) === "xfrm" || el.nodeName === "a:xfrm");
      if (xfrm) {
        const rotAttr = xfrm.getAttribute("rot");
        if (rotAttr) {
          const rawDeg = ((Math.round(Number(rotAttr) / 60000) % 360) + 360) % 360;
          if (Math.abs(rawDeg - 90) <= 2) rotDeg = 90;
          else if (Math.abs(rawDeg - 180) <= 2) rotDeg = 180;
          else if (Math.abs(rawDeg - 270) <= 2) rotDeg = 270;
          else if (rawDeg <= 2 || rawDeg >= 358) rotDeg = 0;
          else rotDeg = rawDeg;
        }
        const fh = xfrm.getAttribute("flipH");
        const fv = xfrm.getAttribute("flipV");
        flipH = fh === "1" || fh === "true";
        flipV = fv === "1" || fv === "true";

        const extEl = Array.from(xfrm.childNodes || []).find(
          (c) => c.nodeType === 1 && ((c.localName || c.nodeName) === "ext" || c.nodeName === "a:ext")
        );
        if (extEl) {
          extCx = Number(extEl.getAttribute("cx")) || 0;
          extCy = Number(extEl.getAttribute("cy")) || 0;
        }
        break;
      }
    }
    cur = cur.parentNode;
  }

  return { rotDeg, flipH, flipV, extCx, extCy };
}

async function normalizeExtractedImage(u8, mime = "image/jpeg", wordTransform = null) {
  const fallbackUrl = `data:${mime};base64,${uint8ToBase64(u8)}`;
  try {
    const blob = new Blob([u8], { type: mime });
    let rotDeg = wordTransform?.rotDeg || 0;
    const flipH = Boolean(wordTransform?.flipH);
    const flipV = Boolean(wordTransform?.flipV);
    const extCx = wordTransform?.extCx || 0;
    const extCy = wordTransform?.extCy || 0;

    let sourceDrawable = null;
    let srcW = 0;
    let srcH = 0;

    if (typeof createImageBitmap === "function") {
      const bmpExif = await createImageBitmap(blob, { imageOrientation: "from-image" });
      sourceDrawable = bmpExif;
      srcW = bmpExif.width;
      srcH = bmpExif.height;

      // Eğer Word XML kutusu (a:ext) dönmemiş boyutu EXIF'siz ham piksele göre kaydetmiş ve üstüne 90/270 rot vermişse,
      // tarayıcının EXIF döndürmesi ile Word'ün rot döndürmesinin üst üste binip resmi ters çevirmesini önle:
      if ((rotDeg === 90 || rotDeg === 270) && extCx > 0 && extCy > 0) {
        const xmlLandscape = extCx > extCy * 1.05;
        const xmlPortrait = extCy > extCx * 1.05;
        const exifLandscape = srcW > srcH * 1.05;
        const exifPortrait = srcH > srcW * 1.05;
        if ((xmlLandscape && exifPortrait) || (xmlPortrait && exifLandscape)) {
          try {
            const bmpRaw = await createImageBitmap(blob, { imageOrientation: "none" });
            const rawLandscape = bmpRaw.width > bmpRaw.height * 1.05;
            const rawPortrait = bmpRaw.height > bmpRaw.width * 1.05;
            if ((xmlLandscape && rawLandscape) || (xmlPortrait && rawPortrait)) {
              bmpExif.close?.();
              sourceDrawable = bmpRaw;
              srcW = bmpRaw.width;
              srcH = bmpRaw.height;
            } else {
              bmpRaw.close?.();
            }
          } catch {}
        }
      }
    } else {
      const img = await new Promise((resolve, reject) => {
        const im = new Image();
        im.onload = () => resolve(im);
        im.onerror = reject;
        im.src = fallbackUrl;
      });
      sourceDrawable = img;
      srcW = img.naturalWidth || img.width;
      srcH = img.naturalHeight || img.height;
    }

    if (!srcW || !srcH) {
      const dims = await getImageDimensions(fallbackUrl);
      return { dataUrl: fallbackUrl, width: dims.width, height: dims.height };
    }

    const swap = rotDeg === 90 || rotDeg === 270;
    const outW = swap ? srcH : srcW;
    const outH = swap ? srcW : srcH;

    const canvas = document.createElement("canvas");
    canvas.width = outW;
    canvas.height = outH;
    const ctx = canvas.getContext("2d");
    ctx.translate(outW / 2, outH / 2);
    if (rotDeg) {
      ctx.rotate((rotDeg * Math.PI) / 180);
    }
    if (flipH || flipV) {
      ctx.scale(flipH ? -1 : 1, flipV ? -1 : 1);
    }
    ctx.drawImage(sourceDrawable, -srcW / 2, -srcH / 2);
    sourceDrawable.close?.();

    const outMime = mime === "image/png" ? "image/png" : "image/jpeg";
    const normalizedUrl = canvas.toDataURL(outMime, 0.92);
    return { dataUrl: normalizedUrl, width: outW, height: outH };
  } catch {
    const dims = await getImageDimensions(fallbackUrl);
    return { dataUrl: fallbackUrl, width: dims.width, height: dims.height };
  }
}

function uint8ToBase64(u8) {
  let binary = "";
  const chunkSize = 0x8000;
  for (let i = 0; i < u8.length; i += chunkSize) {
    binary += String.fromCharCode.apply(null, u8.subarray(i, i + chunkSize));
  }
  return btoa(binary);
}

// ─── Künye ve Adli Bilişim Hash Tablosu Tanıma ───────────────────────────────
function parseForensicHashTable(rows) {
  if (!Array.isArray(rows) || rows.length < 2 || rows.length > 10) return null;
  const meta = {};
  let matchCount = 0;
  for (const r of rows) {
    if (!Array.isArray(r) || r.length < 2) continue;
    const k = trLower(r[0]).trim();
    const v = String(r.slice(1).join(" ") || "").trim();
    if (!v) continue;
    if (k.includes("dosya ismi") || k.includes("dosya adı")) {
      meta.fileName = v;
      matchCount++;
    } else if (k.includes("değiştirme tarihi") || k.includes("tarih")) {
      meta.modifiedAt = v;
      matchCount++;
    } else if (k.includes("boyut")) {
      meta.fileSize = v;
      matchCount++;
    } else if (k.includes("md5") || k.includes("sha1") || k.includes("sha256") || k.includes("hash")) {
      meta.md5 = v;
      matchCount++;
    } else if (k.includes("kaynak bütünlüğü") || k.includes("bütünlük")) {
      meta.integrity = v;
      matchCount++;
    }
  }
  return matchCount >= 2 ? meta : null;
}

function parseReportHeaderTable(rows, reportMeta) {
  let found = false;
  for (const r of rows) {
    if (!Array.isArray(r) || r.length < 2) continue;
    const c0 = trLower(r[0]).trim();
    const val = String(r.slice(1).join(" ") || "").trim();
    if (c0.includes("talep eden makam") && val) {
      reportMeta.requestingAuthority = val;
      found = true;
    } else if (c0.includes("kararı veren makam") && val) {
      reportMeta.decisionAuthority = val;
      found = true;
    } else if (r.length >= 4 && /^\d+$/.test(String(r[0]).trim())) {
      const owner = String(r[1] || "").trim();
      const type = String(r[2] || "").trim();
      const desc = String(r.slice(3).join(" ") || "").trim();
      if (owner && !reportMeta.suspectName) reportMeta.suspectName = owner;
      reportMeta.materials.push({
        no: String(r[0]).trim(),
        owner,
        type,
        description: desc,
      });
      found = true;
    }
  }
  return found;
}

function parseReportMetaFromFreeText(text, reportMeta) {
  const t = String(text || "");
  if (!reportMeta.requestingAuthority) {
    const m1 = t.match(/Talep\s*Eden\s*Makam\s*:\s*([^\n\r]+)/i);
    if (m1) reportMeta.requestingAuthority = m1[1].trim();
  }
  if (!reportMeta.decisionAuthority) {
    const m2 = t.match(/Karar[ıi]\s*veren\s*Makam\s*:\s*([^\n\r]+)/i);
    if (m2) reportMeta.decisionAuthority = m2[1].trim();
  }
  if (!reportMeta.suspectName) {
    const m3 = t.match(/Şüpheli\s+([A-ZÇĞİÖŞÜa-zçğıöşü]+\s+[A-ZÇĞİÖŞÜ]{2,})\s+isimli/u);
    if (m3) reportMeta.suspectName = m3[1].trim();
  }
}

const IMAGE_EXT_RE = /\.(?:jpe?g|png|webp|bmp|gif)$/i;

// ─── 1. WORD (.docx) Rapor Sökücü (Sıralı Metin + Gömülü Fotoğraflar + Hash Tablosu) ─
async function extractFromDocx(file, reportMeta, evidenceItems, textNotes, onProgress) {
  onProgress?.(`${file.name}: Word belgesi açılıyor...`);
  const zip = await JSZip.loadAsync(await file.arrayBuffer());
  const docXmlFile = zip.file("word/document.xml");
  if (!docXmlFile) return;

  const docEvidence = [];

  const relsMap = {};
  const relsFile = zip.file("word/_rels/document.xml.rels");
  if (relsFile) {
    const relsXml = await relsFile.async("string");
    const relDoc = new DOMParser().parseFromString(relsXml, "application/xml");
    const relNodes = Array.from(relDoc.getElementsByTagName("Relationship"));
    for (const rn of relNodes) {
      const id = rn.getAttribute("Id");
      const target = rn.getAttribute("Target") || "";
      if (id && target) {
        relsMap[id] = target.startsWith("word/") ? target : `word/${target.replace(/^\.?\//, "")}`;
      }
    }
  }

  // Hangi görsel rId'sinin belgede kaç kez tekrar ettiğini say (antet logoları her sayfada tekrar eder)
  const docXml = await docXmlFile.async("string");
  const xmlDoc = new DOMParser().parseFromString(docXml, "application/xml");
  const body = xmlDoc.getElementsByTagName("w:body")[0] || xmlDoc.documentElement;

  const allBlips = Array.from(body.getElementsByTagName("a:blip"));
  const rIdCounts = {};
  for (const bl of allBlips) {
    const rid = bl.getAttribute("r:embed") || bl.getAttribute("embed");
    if (rid) rIdCounts[rid] = (rIdCounts[rid] || 0) + 1;
  }

  const children = Array.from(body.childNodes).filter((n) => n.nodeType === 1);
  let lastParagraphNote = "";
  let lastAddedEvidence = null;

  for (let ci = 0; ci < children.length; ci++) {
    const node = children[ci];
    const tag = node.nodeName;

    if (tag === "w:p") {
      // Paragraftaki metni topla
      const tNodes = Array.from(node.getElementsByTagName("w:t"));
      const pText = tNodes.map((tn) => tn.textContent || "").join("").replace(/\s+/g, " ").trim();
      if (pText) {
        parseReportMetaFromFreeText(pText, reportMeta);
        if (
          pText.length >= 25 &&
          !/^(?:MOBİL CİHAZ EXPORT|İNCELEME RAPORUNDAKİ TEKNİK|Fiziksel İmaj:|Mantıksal İmaj:|HASH Değeri;|VERİ İNCELEME SÜRECİ)/i.test(pText)
        ) {
          lastParagraphNote = pText;
          if (/soruşturma\s*konusu|GSM\s*numaras|Telegram|SMS\s*kayıtlar|kullanıcı\s*hesaplar/i.test(pText)) {
            textNotes.push({ sourceFile: file.name, text: pText });
          }
        }
      }

      // Paragrafta gömülü görsel var mı?
      const blips = Array.from(node.getElementsByTagName("a:blip"));
      for (const bl of blips) {
        const rid = bl.getAttribute("r:embed") || bl.getAttribute("embed");
        if (!rid || (rIdCounts[rid] || 0) > 6) continue; // 6'dan fazla tekrar eden küçük şablon ikonu/logosudur
        const mediaPath = relsMap[rid];
        if (!mediaPath || !IMAGE_EXT_RE.test(mediaPath)) continue;
        const imgEntry = zip.file(mediaPath);
        if (!imgEntry) continue;

        const u8 = await imgEntry.async("uint8array");
        if (u8.byteLength < 6500) continue; // Küçük ikonları (örn. silinmiş veri kırmızı yıldız ikonu) atla

        const ext = mediaPath.split(".").pop()?.toLowerCase() || "jpeg";
        const mime = ext === "png" ? "image/png" : ext === "webp" ? "image/webp" : "image/jpeg";
        const wordTransform = getWordBlipTransform(bl);
        const norm = await normalizeExtractedImage(u8, mime, wordTransform);
        const dataUrl = norm.dataUrl;
        const dims = { width: norm.width, height: norm.height };
        if (dims.width > 0 && (dims.width < 160 || dims.height < 160)) continue;

        const item = {
          id: `ev_${Date.now()}_${evidenceItems.length + docEvidence.length + 1}_${Math.random().toString(36).slice(2, 6)}`,
          index: evidenceItems.length + docEvidence.length + 1,
          sourceFile: file.name,
          mediaName: mediaPath.split("/").pop() || `image_${evidenceItems.length + docEvidence.length + 1}.jpg`,
          imageDataUrl: dataUrl,
          width: dims.width,
          height: dims.height,
          byteSize: u8.byteLength,
          contextNote: lastParagraphNote,
          forensicMeta: null,
          ocrStatus: "pending",
          screenType: "pending",
          peerName: "",
          peerUsername: "",
          profile: null,
          ownAccount: null,
          deviceInfo: null,
          messages: [],
          rawText: "",
        };
        docEvidence.push(item);
        lastAddedEvidence = item;
      }
    } else if (tag === "w:tbl") {
      const trNodes = Array.from(node.getElementsByTagName("w:tr"));
      const rows = trNodes.map((tr) => {
        const tcNodes = Array.from(tr.getElementsByTagName("w:tc"));
        return tcNodes.map((tc) =>
          Array.from(tc.getElementsByTagName("w:t"))
            .map((t) => t.textContent || "")
            .join("")
            .replace(/\s+/g, " ")
            .trim()
        );
      });

      // 1) Rapor 1. sayfa künye / materyal tablosu mu?
      if (parseReportHeaderTable(rows, reportMeta)) continue;

      // 2) Fotoğrafın hemen altındaki Adli Bilişim Dosya/MD5 Hash tablosu mu?
      const hashMeta = parseForensicHashTable(rows);
      if (hashMeta && lastAddedEvidence && !lastAddedEvidence.forensicMeta) {
        lastAddedEvidence.forensicMeta = hashMeta;
        if (hashMeta.fileName) lastAddedEvidence.mediaName = hashMeta.fileName;
        continue;
      }

      // 3) Tablo hücresinin içine gömülmüş görseller varsa onları da kontrol et
      const tblBlips = Array.from(node.getElementsByTagName("a:blip"));
      for (const bl of tblBlips) {
        const rid = bl.getAttribute("r:embed") || bl.getAttribute("embed");
        if (!rid || (rIdCounts[rid] || 0) > 6) continue;
        const mediaPath = relsMap[rid];
        if (!mediaPath || !IMAGE_EXT_RE.test(mediaPath)) continue;
        const imgEntry = zip.file(mediaPath);
        if (!imgEntry) continue;
        const u8 = await imgEntry.async("uint8array");
        if (u8.byteLength < 6500) continue;
        const ext = mediaPath.split(".").pop()?.toLowerCase() || "jpeg";
        const mime = ext === "png" ? "image/png" : "image/jpeg";
        const wordTransform = getWordBlipTransform(bl);
        const norm = await normalizeExtractedImage(u8, mime, wordTransform);
        const dataUrl = norm.dataUrl;
        const dims = { width: norm.width, height: norm.height };
        if (dims.width > 0 && (dims.width < 160 || dims.height < 160)) continue;

        const item = {
          id: `ev_${Date.now()}_${evidenceItems.length + docEvidence.length + 1}_${Math.random().toString(36).slice(2, 6)}`,
          index: evidenceItems.length + docEvidence.length + 1,
          sourceFile: file.name,
          mediaName: mediaPath.split("/").pop() || `image_${evidenceItems.length + docEvidence.length + 1}.jpg`,
          imageDataUrl: dataUrl,
          width: dims.width,
          height: dims.height,
          byteSize: u8.byteLength,
          contextNote: lastParagraphNote,
          forensicMeta: null,
          ocrStatus: "pending",
          screenType: "pending",
          peerName: "",
          peerUsername: "",
          profile: null,
          ownAccount: null,
          deviceInfo: null,
          messages: [],
          rawText: "",
        };
        docEvidence.push(item);
        lastAddedEvidence = item;
      }
    }
  }

  // Eğer raporda "Dosya İsmi" tablosu varsa sadece sonu .jpg/.png/.jpeg/.webp/.bmp/.gif ile bitenleri al
  const hasNamedForensicFiles = docEvidence.some((e) => Boolean(e.forensicMeta?.fileName));
  const filteredDocEvidence = hasNamedForensicFiles
    ? docEvidence.filter((e) => IMAGE_EXT_RE.test(e.forensicMeta?.fileName || ""))
    : docEvidence.filter((e) => IMAGE_EXT_RE.test(e.mediaName || ""));

  for (const item of filteredDocEvidence) {
    item.index = evidenceItems.length + 1;
    evidenceItems.push(item);
  }
}

// ─── 2. PDF (.pdf) Rapor Sökücü (Künye + Görsel İçeren Sayfaları Render & Hash Eşleme) ─
async function extractFromPdf(file, reportMeta, evidenceItems, textNotes, onProgress) {
  onProgress?.(`${file.name}: PDF sayfaları inceleniyor...`);
  const ab = await file.arrayBuffer();
  const pdf = await pdfjsLib.getDocument({ data: new Uint8Array(ab) }).promise;
  const OPS = pdfjsLib.OPS || {};

  for (let p = 1; p <= pdf.numPages; p++) {
    onProgress?.(`${file.name}: PDF Sayfa ${p} / ${pdf.numPages} taranıyor...`);
    const page = await pdf.getPage(p);
    const tc = await page.getTextContent();
    const pageText = tc.items.map((it) => it.str || "").join(" ").replace(/\s+/g, " ").trim();

    if (p <= 3) {
      parseReportMetaFromFreeText(pageText, reportMeta);
    }
    if (/soruşturma\s*konusu|Telegram\s*Sohbet|GSM\s*numaras/i.test(pageText)) {
      textNotes.push({ sourceFile: `${file.name} (Sayfa ${p})`, text: pageText });
    }

    // Bu sayfada gömülü görsel operatörü veya "Dosya İsmi / imageXXXX.jpg / MD5 Hash" var mı?
    let hasImageOp = false;
    try {
      const opList = await page.getOperatorList();
      for (const fnId of opList.fnArray) {
        if (
          fnId === OPS.paintImageXObject ||
          fnId === OPS.paintInlineImageXObject ||
          fnId === OPS.paintJpegXObject
        ) {
          hasImageOp = true;
          break;
        }
      }
    } catch {
      hasImageOp = true;
    }

    const imgNameMatch = pageText.match(/Dosya\s*[İI]smi\s+(\S+\.(?:jpe?g|png|webp|bmp|gif))/i);
    const md5Match = pageText.match(/MD5\s*Hash\s+([A-Fa-f0-9]{32})/i);
    const sizeMatch = pageText.match(/Boyut\s+([\d.]+\s*bayt)/i);
    const dateMatch = pageText.match(/Değiştirme\s*Tarihi\s+(\d{2}\.\d{2}\.\d{4}\s+\d{2}:\d{2}:\d{2})/i);

    // Sadece sonunda .jpg / .png vb. resim uzantısı olan dosya ismi belirtilen sayfaları tara (rapordaki diğer tablo/ekranları atla)
    const isForensicReport = Boolean(reportMeta.requestingAuthority) || /TOKAT EMNİYET|İMAJ ALMA|MD5\s*Hash|Dosya\s*[İI]smi/i.test(pageText);
    if (isForensicReport && !imgNameMatch) continue;
    const isCoverTextOnly = p === 1 && /İMAJ ALMA ve İNCELEME RAPORU/i.test(pageText) && !imgNameMatch;
    if (!hasImageOp || isCoverTextOnly) continue;

    // Sayfayı yüksek çözünürlükte çiz; sayfanın üst/alt antet ve altındaki hash tablosunu dışarıda bırakacak orta görsel alanını al
    const vp = page.getViewport({ scale: 2.0 });
    const c = document.createElement("canvas");
    c.width = Math.floor(vp.width);
    c.height = Math.floor(vp.height);
    const ctx = c.getContext("2d");
    await page.render({ canvasContext: ctx, viewport: vp }).promise;

    // Eğer Adli Bilişim şablonlu sayfaysa ("TOKAT EMNİYET MÜDÜRLÜĞÜ" alt bilgi + altta Hash tablosu), antet ve alt tabloyu kırp
    let cropY0 = 0;
    let cropH = c.height;
    if (/TOKAT EMNİYET MÜDÜRLÜĞÜ/i.test(pageText) && imgNameMatch) {
      cropY0 = Math.floor(c.height * 0.08);
      cropH = Math.floor(c.height * 0.72);
    }

    const outC = document.createElement("canvas");
    outC.width = c.width;
    outC.height = cropH;
    outC.getContext("2d").drawImage(c, 0, cropY0, c.width, cropH, 0, 0, c.width, cropH);
    const dataUrl = outC.toDataURL("image/jpeg", 0.92);

    evidenceItems.push({
      id: `ev_${Date.now()}_${evidenceItems.length + 1}_${p}`,
      index: evidenceItems.length + 1,
      sourceFile: file.name,
      pageNumber: p,
      mediaName: imgNameMatch ? imgNameMatch[1] : `Sayfa_${p}.jpg`,
      imageDataUrl: dataUrl,
      width: outC.width,
      height: outC.height,
      contextNote: "",
      forensicMeta:
        imgNameMatch || md5Match
          ? {
              fileName: imgNameMatch ? imgNameMatch[1] : `Sayfa ${p}`,
              modifiedAt: dateMatch ? dateMatch[1] : "",
              fileSize: sizeMatch ? sizeMatch[1] : "",
              md5: md5Match ? md5Match[1] : "",
              integrity: /Doğrulandı/i.test(pageText) ? "Doğrulandı" : "",
            }
          : null,
      ocrStatus: "pending",
      screenType: "pending",
      peerName: "",
      peerUsername: "",
      profile: null,
      ownAccount: null,
      deviceInfo: null,
      messages: [],
      rawText: "",
    });
  }
}

// ─── 3. EXCEL (.xlsx) Rapor Sökücü (Satır Metinleri + Gömülü Fotoğraflar) ────
async function extractFromExcel(file, reportMeta, evidenceItems, textNotes, onProgress) {
  onProgress?.(`${file.name}: Excel çalışma kitabı okunuyor...`);
  const ab = await file.arrayBuffer();

  // Metin satırları
  const wb = XLSX.read(ab, { type: "array" });
  for (const sn of wb.SheetNames) {
    const rows = XLSX.utils.sheet_to_json(wb.Sheets[sn], { header: 1, defval: "" });
    parseReportHeaderTable(rows, reportMeta);
    for (let ri = 0; ri < rows.length; ri++) {
      const joined = rows[ri].map((c) => String(c || "").trim()).filter(Boolean).join(" | ");
      if (joined.length >= 4) {
        textNotes.push({ sourceFile: `${file.name} (${sn} #${ri + 1})`, text: joined });
      }
    }
  }

  // Gömülü görseller (ExcelJS)
  try {
    const ewb = new ExcelJS.Workbook();
    await ewb.xlsx.load(ab);
    const mediaList = ewb.model?.media || [];
    for (let mi = 0; mi < mediaList.length; mi++) {
      const m = mediaList[mi];
      if (!m?.buffer || m.buffer.byteLength < 5000) continue;
      const u8 = new Uint8Array(m.buffer);
      const ext = String(m.extension || "jpeg").toLowerCase();
      const mime = ext === "png" ? "image/png" : "image/jpeg";
      const norm = await normalizeExtractedImage(u8, mime, null);
      const dataUrl = norm.dataUrl;
      const dims = { width: norm.width, height: norm.height };
      evidenceItems.push({
        id: `ev_${Date.now()}_${evidenceItems.length + 1}_${mi}`,
        index: evidenceItems.length + 1,
        sourceFile: file.name,
        mediaName: m.name || `excel_gorsel_${mi + 1}.${ext}`,
        imageDataUrl: dataUrl,
        width: dims.width,
        height: dims.height,
        contextNote: "",
        forensicMeta: null,
        ocrStatus: "pending",
        screenType: "pending",
        peerName: "",
        peerUsername: "",
        profile: null,
        ownAccount: null,
        deviceInfo: null,
        messages: [],
        rawText: "",
      });
    }
  } catch {}
}

// ─── 4. Doğrudan Görsel (.jpg/.png/.webp) Okuyucu ────────────────────────────
async function extractFromDirectImage(file, evidenceItems) {
  const ab = await file.arrayBuffer();
  const u8 = new Uint8Array(ab);
  const mime = file.type && file.type.startsWith("image/") ? file.type : "image/jpeg";
  const norm = await normalizeExtractedImage(u8, mime, null);
  const dataUrl = norm.dataUrl;
  const dims = { width: norm.width, height: norm.height };
  evidenceItems.push({
    id: `ev_${Date.now()}_${evidenceItems.length + 1}_${Math.random().toString(36).slice(2, 6)}`,
    index: evidenceItems.length + 1,
    sourceFile: file.name,
    mediaName: file.name,
    imageDataUrl: dataUrl,
    width: dims.width,
    height: dims.height,
    byteSize: file.size,
    contextNote: "",
    forensicMeta: null,
    ocrStatus: "pending",
    screenType: "pending",
    peerName: "",
    peerUsername: "",
    profile: null,
    ownAccount: null,
    deviceInfo: null,
    messages: [],
    rawText: "",
  });
}

// ─── Ana Kaynak Dosya Ayıklayıcı ─────────────────────────────────────────────
export async function kaynakDosyalariAyikla(fileList, onProgress) {
  const files = Array.from(fileList || []);
  const reportMeta = {
    requestingAuthority: "",
    decisionAuthority: "",
    suspectName: "",
    suspectAccount: "",
    materials: [],
  };
  const evidenceItems = [];
  const textNotes = [];

  for (const file of files) {
    const low = String(file.name || "").toLowerCase();
    if (low.endsWith(".docx")) {
      await extractFromDocx(file, reportMeta, evidenceItems, textNotes, onProgress);
    } else if (low.endsWith(".pdf")) {
      await extractFromPdf(file, reportMeta, evidenceItems, textNotes, onProgress);
    } else if (low.endsWith(".xlsx") || low.endsWith(".xls")) {
      await extractFromExcel(file, reportMeta, evidenceItems, textNotes, onProgress);
    } else if (/\.(?:jpe?g|png|webp|bmp)$/i.test(low)) {
      await extractFromDirectImage(file, evidenceItems);
    }
  }

  return { reportMeta, evidenceItems, textNotes };
}

// ─── Ardışık Profil -> Sohbet ve Kendi Hesabı Eşleştirici ───────────────────
export function analizSonuclariniBagla(items, currentMeta) {
  const updatedMeta = { ...currentMeta };
  let lastSeenProfile = null;

  const linked = items.map((it) => {
    const copy = { ...it };
    if (copy.screenType === "telegram_own_account" && copy.ownAccount) {
      const parts = [copy.ownAccount.phone, copy.ownAccount.username].filter(Boolean);
      if (parts.length > 0 && !updatedMeta.suspectAccount) {
        updatedMeta.suspectAccount = parts.join(" • ");
      }
    } else if (copy.screenType === "telegram_profile" && copy.profile) {
      lastSeenProfile = copy.profile;
      copy.peerName = copy.profile.displayName || copy.peerName || "";
      copy.peerUsername = copy.profile.username || copy.peerUsername || "";
    } else if (copy.screenType === "telegram_chat") {
      // Kendinden hemen önce gelen profil kartı varsa ve isim boş/kısmi ise eşleştir
      if (lastSeenProfile) {
        if (!copy.peerName || copy.peerName.length <= 3 || trLower(lastSeenProfile.displayName).includes(trLower(copy.peerName).slice(0, 4))) {
          if (lastSeenProfile.displayName) copy.peerName = lastSeenProfile.displayName;
        }
        if (!copy.peerUsername && lastSeenProfile.username) {
          copy.peerUsername = lastSeenProfile.username;
        }
      }
    }
    return copy;
  });

  return { items: linked, reportMeta: updatedMeta };
}

// ─── Ekran Türü Türkçe Etiketleri ────────────────────────────────────────────
export function ekranTuruEtiketi(screenType) {
  switch (screenType) {
    case "telegram_chat":
      return "Telegram Sohbet Kaydı";
    case "telegram_profile":
      return "Telegram Profil Kartı";
    case "telegram_own_account":
      return "İncelenen Cihaz Telegram Hesabı";
    case "device_info":
      return "Cihaz Hakkında / IMEI Ekranı";
    case "general_text":
      return "Genel Görsel / Ekran Kaydı";
    default:
      return "Bekliyor";
  }
}

// ─── WORD (.docx) RENKLİ İNCELEME VE ANALİZ RAPORU ÜRETİCİ ──────────────────
function dataUrlToUint8Array(dataUrl) {
  const base64 = dataUrl.includes(",") ? dataUrl.split(",")[1] : dataUrl;
  const bin = atob(base64);
  const arr = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) arr[i] = bin.charCodeAt(i);
  return arr;
}

function buildDocxRunsFromSegments(segments, defaultColor = "1E293B", fontSize = 20) {
  return segments.map(
    (seg) =>
      new TextRun({
        text: seg.text,
        bold: Boolean(seg.hit),
        color: seg.hit ? "FF0000" : defaultColor,
        size: fontSize,
        font: "Times New Roman",
      })
  );
}

const thinBorder = {
  top: { style: BorderStyle.SINGLE, size: 4, color: "94A3B8" },
  bottom: { style: BorderStyle.SINGLE, size: 4, color: "94A3B8" },
  left: { style: BorderStyle.SINGLE, size: 4, color: "94A3B8" },
  right: { style: BorderStyle.SINGLE, size: 4, color: "94A3B8" },
};

export async function wordAnalizRaporuIndir({
  reportMeta,
  items,
  textNotes = [],
  criteriaConfig,
  rightSpeakerLabel,
  includeImages = true,
  onlyHits = false,
}) {
  const children = [];

  // Başlık Bloğu
  const headerLines = [
    "T.C.",
    "TOKAT VALİLİĞİ",
    "İl Emniyet Müdürlüğü",
    "Siber Suçlarla Mücadele Şube Müdürlüğü — S3 Büro Amirliği",
  ];
  for (const hl of headerLines) {
    children.push(
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { after: 40 },
        children: [new TextRun({ text: hl, bold: true, size: 22, font: "Times New Roman" })],
      })
    );
  }
  children.push(
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 140, after: 200 },
      children: [
        new TextRun({
          text: "İMAJ İNCELEME RAPORU",
          bold: true,
          size: 26,
          font: "Times New Roman",
        }),
      ],
    })
  );

  // Künye Tablosu
  const metaRows = [
    ["Talep Eden Makam", reportMeta?.requestingAuthority || "—"],
    ["Kararı Veren Makam", reportMeta?.decisionAuthority || "—"],
    ["Materyal Sahibi / Şüpheli", reportMeta?.suspectName || rightSpeakerLabel || "—"],
    ["Cihazda Kurulu Hesap", reportMeta?.suspectAccount || "—"],
    [
      "Uygulanan Kriterler",
      [
        criteriaConfig?.ruleUnder18 ? "+18 / 18 Yaş Altı Tespiti" : null,
        criteriaConfig?.ruleEphemeral ? "Süreli/Silinen Medya" : null,
        ...(criteriaConfig?.keywords || []),
      ]
        .filter(Boolean)
        .join(", ") || "—",
    ],
  ];

  children.push(
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      rows: metaRows.map(
        ([k, v]) =>
          new TableRow({
            children: [
              new TableCell({
                width: { size: 28, type: WidthType.PERCENTAGE },
                borders: thinBorder,
                shading: { type: ShadingType.CLEAR, fill: "E2E8F0" },
                verticalAlign: VerticalAlign.CENTER,
                children: [
                  new Paragraph({
                    spacing: { before: 60, after: 60 },
                    children: [new TextRun({ text: k, bold: true, size: 20, font: "Times New Roman" })],
                  }),
                ],
              }),
              new TableCell({
                width: { size: 72, type: WidthType.PERCENTAGE },
                borders: thinBorder,
                verticalAlign: VerticalAlign.CENTER,
                children: [
                  new Paragraph({
                    spacing: { before: 60, after: 60 },
                    children: [new TextRun({ text: v, size: 20, font: "Times New Roman" })],
                  }),
                ],
              }),
            ],
          })
      ),
    })
  );

  // Rapor içi önemli metin notları varsa
  if (textNotes.length > 0) {
    children.push(
      new Paragraph({
        spacing: { before: 240, after: 100 },
        children: [new TextRun({ text: "RAPOR METİN BULGULARI", bold: true, size: 22, font: "Times New Roman" })],
      })
    );
    for (const tn of textNotes) {
      const ev = metniKriterSegmentlerineAyir(tn.text, criteriaConfig);
      if (onlyHits && !ev.hasHit) continue;
      children.push(
        new Paragraph({
          spacing: { after: 100 },
          children: buildDocxRunsFromSegments(ev.segments, "1E293B", 20),
        })
      );
    }
  }

  // Her bir görsel / sohbet kartı
  for (const it of items) {
    // Kartta kriter eşleşmesi var mı hesapla
    let itemHasHit = false;
    const msgEvaluations = (it.messages || []).map((m, idx) => {
      const prevTxt = idx > 0 ? it.messages[idx - 1].text : "";
      const ev = metniKriterSegmentlerineAyir(m.text, criteriaConfig, prevTxt);
      if (ev.hasHit) itemHasHit = true;
      return { msg: m, ev };
    });

    const profileBioEv = it.profile?.bio ? metniKriterSegmentlerineAyir(it.profile.bio, criteriaConfig) : null;
    const profileGroupEvs = (it.profile?.groups || []).map((g) => metniKriterSegmentlerineAyir(g, criteriaConfig));
    if (profileBioEv?.hasHit || profileGroupEvs.some((g) => g.hasHit)) itemHasHit = true;

    if (onlyHits && !itemHasHit) continue;
    if (it.screenType === "device_info" && onlyHits) continue;

    // Bölüm başlığı
    const sectionTitle = [
      `#${it.index}`,
      it.mediaName,
      ekranTuruEtiketi(it.screenType),
      it.peerName ? `— ${it.peerName}${it.peerUsername ? ` (${it.peerUsername})` : ""}` : "",
    ]
      .filter(Boolean)
      .join(" ");

    children.push(
      new Paragraph({
        spacing: { before: 280, after: 100 },
        children: [
          new TextRun({
            text: sectionTitle,
            bold: true,
            size: 22,
            color: itemHasHit ? "B91C1C" : "0F172A",
            font: "Times New Roman",
          }),
        ],
      })
    );

    // Görsel gömme (isteğe bağlı)
    if (includeImages && it.imageDataUrl) {
      try {
        const imgBytes = dataUrlToUint8Array(it.imageDataUrl);
        const targetW = 260;
        const ratio = it.height && it.width ? it.height / it.width : 1.3;
        const targetH = Math.min(390, Math.max(160, Math.round(targetW * ratio)));
        children.push(
          new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: { after: 80 },
            children: [
              new ImageRun({
                data: imgBytes,
                transformation: { width: targetW, height: targetH },
                type: it.imageDataUrl.includes("image/png") ? "png" : "jpg",
              }),
            ],
          })
        );
      } catch {}
    }

    // Adli Bilişim Hash satırı varsa göster
    if (it.forensicMeta) {
      const fm = it.forensicMeta;
      const hashLine = [
        fm.fileName ? `Dosya: ${fm.fileName}` : "",
        fm.modifiedAt ? `Tarih: ${fm.modifiedAt}` : "",
        fm.md5 ? `MD5: ${fm.md5}` : "",
      ]
        .filter(Boolean)
        .join("  |  ");
      if (hashLine) {
        children.push(
          new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: { after: 100 },
            children: [new TextRun({ text: hashLine, size: 17, color: "475569", italics: true, font: "Times New Roman" })],
          })
        );
      }
    }

    // Profil Kartı Detayı
    if (it.screenType === "telegram_profile" && it.profile) {
      const pLines = [
        { label: "Görünen Ad: ", val: it.profile.displayName || "—" },
        { label: "Kullanıcı Adı: ", val: it.profile.username || "—" },
      ];
      for (const pl of pLines) {
        const ev = metniKriterSegmentlerineAyir(pl.val, criteriaConfig);
        children.push(
          new Paragraph({
            spacing: { after: 50 },
            children: [
              new TextRun({ text: pl.label, bold: true, size: 20, font: "Times New Roman" }),
              ...buildDocxRunsFromSegments(ev.segments, "1E293B", 20),
            ],
          })
        );
      }
      if (it.profile.bio) {
        children.push(
          new Paragraph({
            spacing: { after: 50 },
            children: [
              new TextRun({ text: "Hakkında: ", bold: true, size: 20, font: "Times New Roman" }),
              ...buildDocxRunsFromSegments(profileBioEv.segments, "1E293B", 20),
            ],
          })
        );
      }
      if ((it.profile.groups || []).length > 0) {
        for (let gi = 0; gi < it.profile.groups.length; gi++) {
          children.push(
            new Paragraph({
              spacing: { after: 50 },
              children: [
                new TextRun({ text: "Üye Olunan / Ortak Grup: ", bold: true, size: 20, font: "Times New Roman" }),
                ...buildDocxRunsFromSegments(profileGroupEvs[gi].segments, "1E293B", 20),
              ],
            })
          );
        }
      }
    }

    // Cihazda Kurulu Kendi Hesabı
    if (it.screenType === "telegram_own_account" && it.ownAccount) {
      const accStr = [it.ownAccount.displayName, it.ownAccount.phone, it.ownAccount.username].filter(Boolean).join(" • ") || it.rawText;
      const ev = metniKriterSegmentlerineAyir(accStr, criteriaConfig);
      children.push(
        new Paragraph({
          spacing: { after: 80 },
          children: [
            new TextRun({ text: "Cihazda Kurulu Telegram Hesabı: ", bold: true, size: 20, font: "Times New Roman" }),
            ...buildDocxRunsFromSegments(ev.segments, "1E293B", 20),
          ],
        })
      );
    }

    // Sohbet Kaydı Tablosu
    if (msgEvaluations.length > 0) {
      const peerLabel = [it.peerName || "Karşı Taraf", it.peerUsername ? `(${it.peerUsername})` : ""].filter(Boolean).join(" ");
      const chatRows = [
        new TableRow({
          children: ["Saat", "Konuşmacı", "Mesaj İçeriği", "Tespit Edilen Kriter"].map(
            (hdr, idx) =>
              new TableCell({
                width: { size: [10, 24, 46, 20][idx], type: WidthType.PERCENTAGE },
                borders: thinBorder,
                shading: { type: ShadingType.CLEAR, fill: "F1F5F9" },
                children: [
                  new Paragraph({
                    children: [new TextRun({ text: hdr, bold: true, size: 19, font: "Times New Roman" })],
                  }),
                ],
              })
          ),
        }),
      ];

      for (const { msg, ev } of msgEvaluations) {
        const speaker =
          msg.side === "right"
            ? rightSpeakerLabel || "İncelenen Cihaz (Şüpheli)"
            : msg.side === "left"
            ? peerLabel
            : "Sistem / Medya Notu";

        chatRows.push(
          new TableRow({
            children: [
              new TableCell({
                borders: thinBorder,
                shading: ev.hasHit ? { type: ShadingType.CLEAR, fill: "FEF2F2" } : undefined,
                children: [
                  new Paragraph({
                    children: [new TextRun({ text: msg.time || "—", size: 19, font: "Times New Roman" })],
                  }),
                ],
              }),
              new TableCell({
                borders: thinBorder,
                shading: ev.hasHit ? { type: ShadingType.CLEAR, fill: "FEF2F2" } : undefined,
                children: [
                  new Paragraph({
                    children: [
                      new TextRun({
                        text: speaker,
                        bold: true,
                        size: 19,
                        color: ev.hasHit ? "B91C1C" : "0F172A",
                        font: "Times New Roman",
                      }),
                    ],
                  }),
                ],
              }),
              new TableCell({
                borders: thinBorder,
                shading: ev.hasHit ? { type: ShadingType.CLEAR, fill: "FEF2F2" } : undefined,
                children: [
                  new Paragraph({
                    children: buildDocxRunsFromSegments(ev.segments, "1E293B", 20),
                  }),
                ],
              }),
              new TableCell({
                borders: thinBorder,
                shading: ev.hasHit ? { type: ShadingType.CLEAR, fill: "FEF2F2" } : undefined,
                children: [
                  new Paragraph({
                    children: [
                      new TextRun({
                        text: ev.hasHit ? ev.matchedLabels.join(", ") : "",
                        bold: true,
                        color: "FF0000",
                        size: 18,
                        font: "Times New Roman",
                      }),
                    ],
                  }),
                ],
              }),
            ],
          })
        );
      }

      children.push(
        new Table({
          width: { size: 100, type: WidthType.PERCENTAGE },
          rows: chatRows,
        })
      );
    } else if (it.screenType === "general_text" && it.rawText) {
      const ev = metniKriterSegmentlerineAyir(it.rawText, criteriaConfig);
      children.push(
        new Paragraph({
          spacing: { after: 80 },
          children: buildDocxRunsFromSegments(ev.segments, "334155", 19),
        })
      );
    }
  }

  const doc = new Document({
    sections: [{ properties: {}, children }],
  });
  const blob = await Packer.toBlob(doc);
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  const safeSuspect = (reportMeta?.suspectName || "Analiz").replace(/[^A-Za-zÇĞİÖŞÜçğıöşü0-9_-]/g, "_");
  a.href = url;
  a.download = `S3_Inceleme_ve_Analiz_Raporu_${safeSuspect}.docx`;
  a.click();
  setTimeout(() => URL.revokeObjectURL(url), 4000);
}

// ─── EXCEL (.xlsx) RICHTEXT KIRMIZI YAZILI RAPOR ÜRETİCİ ─────────────────────
export async function excelAnalizRaporuIndir({
  reportMeta,
  items,
  criteriaConfig,
  rightSpeakerLabel,
  onlyHits = false,
}) {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet("Sohbet ve Kriter Analizi");

  ws.columns = [
    { header: "Görsel No", key: "no", width: 10 },
    { header: "Kaynak Görsel", key: "media", width: 18 },
    { header: "MD5 Hash", key: "md5", width: 34 },
    { header: "Tür", key: "type", width: 22 },
    { header: "Karşı Profil / Hesap", key: "peer", width: 26 },
    { header: "Saat", key: "time", width: 10 },
    { header: "Konuşmacı", key: "speaker", width: 26 },
    { header: "Sohbet / İçerik Metni", key: "content", width: 52 },
    { header: "Tespit Edilen Kriterler", key: "hits", width: 28 },
  ];

  ws.getRow(1).font = { bold: true, color: { argb: "FFFFFFFF" } };
  ws.getRow(1).fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF1E293B" } };

  const addFormattedRow = ({ no, media, md5, type, peer, time, speaker, text, prevText = "" }) => {
    const ev = metniKriterSegmentlerineAyir(text, criteriaConfig, prevText);
    if (onlyHits && !ev.hasHit) return;

    const row = ws.addRow({
      no,
      media,
      md5,
      type,
      peer,
      time,
      speaker,
      content: "",
      hits: ev.hasHit ? ev.matchedLabels.join(", ") : "",
    });

    // Hücre içi RichText (kriter eşleşmeleri KIRMIZI ve KALIN)
    row.getCell("content").value = {
      richText: ev.segments.map((seg) => ({
        text: seg.text,
        font: {
          name: "Calibri",
          size: 11,
          bold: Boolean(seg.hit),
          color: { argb: seg.hit ? "FFFF0000" : "FF1E293B" },
        },
      })),
    };

    if (ev.hasHit) {
      row.getCell("hits").font = { bold: true, color: { argb: "FFFF0000" } };
      row.eachCell((cell) => {
        cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFFF1F2" } };
      });
    }
  };

  for (const it of items) {
    const peerStr = [it.peerName, it.peerUsername].filter(Boolean).join(" ");
    const md5 = it.forensicMeta?.md5 || "";
    const typeLabel = ekranTuruEtiketi(it.screenType);

    if (it.screenType === "telegram_profile" && it.profile) {
      const summary = [
        it.profile.displayName ? `Ad: ${it.profile.displayName}` : "",
        it.profile.username ? `Kullanıcı: ${it.profile.username}` : "",
        it.profile.bio ? `Hakkında: ${it.profile.bio}` : "",
        (it.profile.groups || []).length ? `Gruplar: ${it.profile.groups.join(", ")}` : "",
      ]
        .filter(Boolean)
        .join(" | ");
      addFormattedRow({
        no: it.index,
        media: it.mediaName,
        md5,
        type: typeLabel,
        peer: peerStr,
        time: "",
        speaker: "Profil Bilgisi",
        text: summary,
      });
    } else if ((it.messages || []).length > 0) {
      for (let mi = 0; mi < it.messages.length; mi++) {
        const m = it.messages[mi];
        const prevTxt = mi > 0 ? it.messages[mi - 1].text : "";
        const speaker =
          m.side === "right"
            ? rightSpeakerLabel || "İncelenen Cihaz (Şüpheli)"
            : m.side === "left"
            ? peerStr || "Karşı Taraf"
            : "Sistem Notu";
        addFormattedRow({
          no: it.index,
          media: it.mediaName,
          md5,
          type: typeLabel,
          peer: peerStr,
          time: m.time || "",
          speaker,
          text: m.text,
          prevText: prevTxt,
        });
      }
    } else if (it.rawText) {
      addFormattedRow({
        no: it.index,
        media: it.mediaName,
        md5,
        type: typeLabel,
        peer: peerStr,
        time: "",
        speaker: "Ekran Metni",
        text: it.rawText.replace(/\s+/g, " ").trim(),
      });
    }
  }

  // 2. Sekme: Künye Özeti
  const wsMeta = wb.addWorksheet("Rapor Künyesi");
  wsMeta.columns = [
    { header: "Alan", key: "k", width: 28 },
    { header: "Değer", key: "v", width: 70 },
  ];
  wsMeta.getRow(1).font = { bold: true };
  wsMeta.addRow({ k: "Talep Eden Makam", v: reportMeta?.requestingAuthority || "—" });
  wsMeta.addRow({ k: "Kararı Veren Makam", v: reportMeta?.decisionAuthority || "—" });
  wsMeta.addRow({ k: "Materyal Sahibi / Şüpheli", v: reportMeta?.suspectName || rightSpeakerLabel || "—" });
  wsMeta.addRow({ k: "Cihazda Kurulu Hesap", v: reportMeta?.suspectAccount || "—" });

  const buf = await wb.xlsx.writeBuffer();
  const blob = new Blob([buf], {
    type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  const safeSuspect = (reportMeta?.suspectName || "Analiz").replace(/[^A-Za-zÇĞİÖŞÜçğıöşü0-9_-]/g, "_");
  a.href = url;
  a.download = `S3_Inceleme_ve_Analiz_Tablosu_${safeSuspect}.xlsx`;
  a.click();
  setTimeout(() => URL.revokeObjectURL(url), 4000);
}

// ─── PDF RENKLİ RAPOR ÜRETİCİ (Türkçe Karakter Tam Uyumlu Çok Sayfalı Çıktı) ──
export async function pdfAnalizRaporuIndir(domElement, suspectName = "Analiz") {
  if (!domElement) return;
  const canvas = await html2canvas(domElement, {
    scale: 2,
    useCORS: true,
    backgroundColor: "#ffffff",
  });

  const pdf = new jsPDF("p", "mm", "a4");
  const pageW = pdf.internal.pageSize.getWidth();
  const pageH = pdf.internal.pageSize.getHeight();
  const margin = 10;
  const usableW = pageW - margin * 2;
  const usableH = pageH - margin * 2;

  const pxPerMm = canvas.width / usableW;
  const sliceHeightPx = Math.floor(usableH * pxPerMm);

  let yOffset = 0;
  let pageIdx = 0;
  while (yOffset < canvas.height) {
    const hPx = Math.min(sliceHeightPx, canvas.height - yOffset);
    const sliceCanvas = document.createElement("canvas");
    sliceCanvas.width = canvas.width;
    sliceCanvas.height = hPx;
    sliceCanvas.getContext("2d").drawImage(canvas, 0, yOffset, canvas.width, hPx, 0, 0, canvas.width, hPx);

    if (pageIdx > 0) pdf.addPage();
    const hMm = hPx / pxPerMm;
    pdf.addImage(sliceCanvas.toDataURL("image/jpeg", 0.92), "JPEG", margin, margin, usableW, hMm);

    yOffset += hPx;
    pageIdx++;
  }

  const safeSuspect = String(suspectName || "Analiz").replace(/[^A-Za-zÇĞİÖŞÜçğıöşü0-9_-]/g, "_");
  pdf.save(`S3_Inceleme_ve_Analiz_Raporu_${safeSuspect}.pdf`);
}
