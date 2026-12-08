/**
 * S Formu — Soruşturma özeti: Word'den yapıştırılan kalın/italik korunur.
 * Depolama: temizlenmiş HTML (p, br, b, strong, i, em).
 */

const S_FORMU_OZET_IZINLI_ETIKET = new Set(["p", "br", "b", "strong", "i", "em"]);

function sFormuOzetMetinKacis(metin) {
  return String(metin ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;");
}

function sFormuOzetSpanKalinMi(stil) {
  if (!stil) return false;
  const s = String(stil).toLowerCase();
  return /font-weight\s*:\s*(bold|[7-9]00)/.test(s) || /mso-bidi-font-weight\s*:\s*bold/.test(s);
}

function sFormuOzetSpanItalikMi(stil) {
  if (!stil) return false;
  const s = String(stil).toLowerCase();
  return /font-style\s*:\s*italic/.test(s) || /mso-bidi-font-style\s*:\s*italic/.test(s);
}

/** Word / tarayıcı HTML → sade p, b, i, br */
export function sFormuOzetWordHtmldenTemizle(htmlHam) {
  if (typeof document === "undefined") return sFormuOzetHtmlTemizle(htmlHam);
  const ham = String(htmlHam ?? "").trim();
  if (!ham) return "";

  const doc = new DOMParser().parseFromString(ham, "text/html");
  const kok = doc.body;

  const sar = (node, kalin, italik) => {
    if (!node) return "";
    if (node.nodeType === Node.TEXT_NODE) {
      return sFormuOzetMetinKacis(node.textContent);
    }
    if (node.nodeType !== Node.ELEMENT_NODE) return "";

    const etiket = node.tagName.toLowerCase();
    if (etiket === "br") return "<br/>";

    let k = kalin || etiket === "b" || etiket === "strong";
    let i = italik || etiket === "i" || etiket === "em";
    if (etiket === "span" && node.getAttribute("style")) {
      k = k || sFormuOzetSpanKalinMi(node.getAttribute("style"));
      i = i || sFormuOzetSpanItalikMi(node.getAttribute("style"));
    }

    const blok = etiket === "p" || etiket === "div" || etiket === "li";
    const ic = Array.from(node.childNodes).map((c) => sar(c, k, i)).join("");

    if (blok) {
      const metin = ic.replace(/<br\/?>/gi, "").trim();
      return metin ? `<p>${metin}</p>` : "";
    }

    let s = ic;
    if (!s) return "";
    if (k && i) return `<strong><em>${s}</em></strong>`;
    if (k) return `<strong>${s}</strong>`;
    if (i) return `<em>${s}</em>`;
    return s;
  };

  const govde = Array.from(kok.childNodes)
    .map((n) => sar(n, false, false))
    .join("");
  return sFormuOzetHtmlTemizle(govde || kok.innerHTML);
}

export function sFormuOzetDuzMetindenHtml(metin) {
  const parcalar = String(metin ?? "")
    .split(/\n\s*\n|\n/)
    .map((p) => p.trim())
    .filter(Boolean);
  if (!parcalar.length) return "";
  return parcalar.map((p) => `<p>${sFormuOzetMetinKacis(p)}</p>`).join("");
}

export function sFormuOzetHtmlMi(ham) {
  return /<(?:p|br|strong|em|b|i)\b/i.test(String(ham ?? ""));
}

/** Kayıtlı metin → düzenleyicide gösterilecek HTML */
export function sFormuOzetHtmlHazirla(ham) {
  const s = String(ham ?? "").trim();
  if (!s) return "";
  if (sFormuOzetHtmlMi(s)) return sFormuOzetHtmlTemizle(s);
  return sFormuOzetDuzMetindenHtml(s);
}

export function sFormuOzetHtmlTemizle(htmlHam) {
  if (typeof document === "undefined") {
    return String(htmlHam ?? "").trim();
  }
  const ham = String(htmlHam ?? "").trim();
  if (!ham) return "";

  const sar = (node) => {
    if (!node) return "";
    if (node.nodeType === Node.TEXT_NODE) {
      return sFormuOzetMetinKacis(node.textContent);
    }
    if (node.nodeType !== Node.ELEMENT_NODE) return "";
    const etiket = node.tagName.toLowerCase();
    if (etiket === "div") {
      const ic = Array.from(node.childNodes).map(sar).join("");
      return ic.trim() ? `<p>${ic}</p>` : "";
    }
    if (!S_FORMU_OZET_IZINLI_ETIKET.has(etiket)) {
      return Array.from(node.childNodes).map(sar).join("");
    }
    if (etiket === "br") return "<br/>";
    const ic = Array.from(node.childNodes).map(sar).join("");
    if (etiket === "p") return ic.trim() ? `<p>${ic}</p>` : "";
    return ic ? `<${etiket}>${ic}</${etiket}>` : "";
  };

  const doc = new DOMParser().parseFromString(`<div>${ham}</div>`, "text/html");
  const kok = doc.body.firstElementChild;
  if (!kok) return "";
  return Array.from(kok.childNodes)
    .map(sar)
    .join("")
    .replace(/<p>\s*<\/p>/gi, "");
}

function sFormuOzetHtmlKok(html) {
  if (typeof document === "undefined") return null;
  const temiz = sFormuOzetHtmlTemizle(html);
  if (!temiz) return null;
  const doc = new DOMParser().parseFromString(`<div>${temiz}</div>`, "text/html");
  return doc.body.firstElementChild;
}

function sFormuOzetHtmlNodeRunleri(node) {
  const runs = [];
  const yuru = (n, kalin, italik) => {
    if (!n) return;
    if (n.nodeType === Node.TEXT_NODE) {
      const t = n.textContent;
      if (t) runs.push({ text: t, bold: kalin, italics: italik });
      return;
    }
    if (n.nodeType !== Node.ELEMENT_NODE) return;
    const etiket = n.tagName.toLowerCase();
    const k = kalin || etiket === "b" || etiket === "strong";
    const i = italik || etiket === "i" || etiket === "em";
    if (etiket === "br") {
      runs.push({ text: "", break: true });
      return;
    }
    Array.from(n.childNodes).forEach((c) => yuru(c, k, i));
  };
  yuru(node, false, false);
  return runs;
}

/** Word / yazdırma: paragraf → TextRun dizisi */
export function sFormuOzetHtmlParagrafRunleri(htmlHam) {
  const kok = sFormuOzetHtmlKok(htmlHam);
  if (!kok) return [];

  const paragraflar = [];
  const ekleParagraf = (el) => {
    const runs = sFormuOzetHtmlNodeRunleri(el);
    if (runs.length) paragraflar.push(runs);
    else paragraflar.push([{ text: "", bold: false, italics: false }]);
  };

  const pList = kok.querySelectorAll(":scope > p");
  if (pList.length) {
    pList.forEach(ekleParagraf);
    return paragraflar;
  }

  const kokMetin = kok.textContent?.trim();
  if (kokMetin) {
    const runs = sFormuOzetHtmlNodeRunleri(kok);
    paragraflar.push(runs.length ? runs : [{ text: kokMetin, bold: false, italics: false }]);
  }
  return paragraflar;
}

/** Yazdırma / önizleme gövdesi HTML */
export function sFormuOzetHtmlYazdirGovde(htmlHam) {
  return sFormuOzetHtmlTemizle(htmlHam);
}

/** contenteditable içine Word HTML veya düz metin ekle */
export function sFormuOzetPasteIcerikEkle(editorEl, htmlParca) {
  if (!editorEl || !htmlParca) return;
  editorEl.focus();
  const sel = window.getSelection();
  if (sel && sel.rangeCount > 0) {
    const range = sel.getRangeAt(0);
    if (!editorEl.contains(range.commonAncestorContainer)) {
      range.selectNodeContents(editorEl);
      range.collapse(false);
    }
    range.deleteContents();
    const frag = range.createContextualFragment(htmlParca);
    range.insertNode(frag);
    range.collapse(false);
    sel.removeAllRanges();
    sel.addRange(range);
  } else {
    editorEl.innerHTML += htmlParca;
  }
}
