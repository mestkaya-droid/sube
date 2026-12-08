import React, { useState, useMemo, useRef } from "react";
import * as XLSX from "xlsx";
import mammoth from "mammoth";
import JSZip from "jszip";
import ExcelJS from "exceljs";
import { Document, Packer, Paragraph, TextRun, ImageRun, Table, TableRow, TableCell, WidthType, BorderStyle, VerticalAlign, AlignmentType } from "docx";
import PptxGenJS from "pptxgenjs";

async function excelBufferOlustur(data, sheetName) {
  const workbook = new ExcelJS.Workbook();
  const worksheet = workbook.addWorksheet(sheetName.substring(0, 31));

  if (data.length > 0) {
    const keys = Object.keys(data[0]);
    worksheet.columns = keys.map(k => {
      if (k === "Fotoğraf") {
        return { header: k, key: k, width: 14 };
      }
      let maxLen = k.length;
      for (const row of data) {
        if (row[k] !== undefined && row[k] !== null) {
          const valStr = String(row[k]);
          if (valStr.length > maxLen && !valStr.startsWith("data:image")) {
            maxLen = valStr.length;
          }
        }
      }
      return { header: k, key: k, width: maxLen + 2 };
    });

    const imagesToEmbed = [];

    data.forEach((rowData, index) => {
      const rowNum = index + 2; 
      const newRow = { ...rowData };
      
      if (newRow["Fotoğraf"] && newRow["Fotoğraf"].includes("base64,")) {
        const base64Data = newRow["Fotoğraf"].split(',')[1];
        let extension = "jpeg";
        if (newRow["Fotoğraf"].includes("image/png")) extension = "png";
        
        imagesToEmbed.push({
          base64: base64Data,
          extension: extension,
          col: keys.indexOf("Fotoğraf"),
          row: rowNum
        });
        newRow["Fotoğraf"] = ""; 
      }

      worksheet.addRow(newRow);
    });

    worksheet.getRow(1).font = { bold: true };

    for (const img of imagesToEmbed) {
      const imageId = workbook.addImage({
        base64: img.base64,
        extension: img.extension,
      });

      worksheet.getRow(img.row).height = 75;

      worksheet.addImage(imageId, {
        tl: { col: img.col, row: img.row - 1 },
        ext: { width: 75, height: 95 }
      });
    }
  }
  
  return await workbook.xlsx.writeBuffer();
}

const toTitleCase = (str) => {
  if (!str || str === "Bulunamadı" || str === "Veri Bulunamadı") return str;
  return str.split(/\s+/).map(word => {
    if (!word) return "";
    return word.charAt(0).toLocaleUpperCase('tr-TR') + word.slice(1).toLocaleLowerCase('tr-TR');
  }).join(" ");
};

const formatAdSoyad = (tamAd) => {
  if (!tamAd) return "";
  const parcalar = tamAd.trim().split(/\s+/);
  if (parcalar.length <= 1) return toTitleCase(tamAd);
  const soyad = parcalar.pop().toLocaleUpperCase('tr-TR');
  const ad = parcalar.map(p => toTitleCase(p)).join(" ");
  return `${ad} ${soyad}`;
};

const standartTarih = (tarihStr) => {
  if (!tarihStr) return "";
  const ham = tarihStr.toString().trim();

  // YYYY-MM-DD (ISO — tire ile ayrılmış, ilk parça 4 hane)
  const isoMatch = ham.match(/^(\d{4})[-\/](\d{1,2})[-\/](\d{1,2})$/);
  if (isoMatch) {
    const year  = isoMatch[1];
    const month = isoMatch[2].padStart(2, '0');
    const day   = isoMatch[3].padStart(2, '0');
    return `${day}.${month}.${year}`;
  }

  // GG.AA.YYYY veya GG/AA/YYYY veya GG-AA-YYYY (günlük Türkçe format)
  // İlk parça 4 haneli değilse GG.AA.YYYY gibi kabul et — sırayı ASLA değiştirme
  const turMatch = ham.match(/^(\d{1,2})[.\/-](\d{1,2})[.\/-](\d{2,4})$/);
  if (turMatch) {
    const day   = turMatch[1].padStart(2, '0');
    const month = turMatch[2].padStart(2, '0');
    let   year  = turMatch[3];
    // 2 haneli yıl → >= 30 ise 1900'lü, < 30 ise 2000'li
    if (year.length === 2) {
      year = (parseInt(year, 10) >= 30 ? "19" : "20") + year;
    }
    return `${day}.${month}.${year}`;
  }

  // Başka bir format → olduğu gibi döndür
  return ham;
};

const yasHesapla = (dogumTarihiStr) => {
  if (!dogumTarihiStr) return "";
  const parts = dogumTarihiStr.split(/[./-]/);
  if (parts.length === 3) {
    const day = parseInt(parts[0], 10);
    const month = parseInt(parts[1], 10) - 1;
    const year = parseInt(parts[2], 10);
    const birthDate = new Date(year, month, day);
    const today = new Date(2025, 10, 18); // 18 Kasım 2025 baz alınır
    let age = today.getFullYear() - birthDate.getFullYear();
    const m = today.getMonth() - birthDate.getMonth();
    if (m < 0 || (m === 0 && today.getDate() < birthDate.getDate())) {
      age--;
    }
    if (!isNaN(age)) return `${age} yaş`;
  }
  return "";
};

const formatGsmNumarasi = (gsmStr) => {
  if (!gsmStr || gsmStr === "Veri Bulunamadı") return gsmStr;
  let currentNumbers = gsmStr.toString().split(/[,/-]/);
  return currentNumbers.map(part => {
     let clean = part.replace(/\D/g, "");
     if (clean.length === 10) clean = "0" + clean;
     if (clean.length === 11 && clean.startsWith("0")) {
       return `${clean[0]} ${clean.substring(1,4)} ${clean.substring(4,7)} ${clean.substring(7,9)} ${clean.substring(9,11)}`;
     }
     return part.trim();
  }).filter(Boolean).join(" - ");
};

const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

const DOCX_ZIP_SECENEKLERI = {
  type: "blob",
  streamFiles: true,
  compression: "DEFLATE",
  compressionOptions: { level: 1 }
};

const beklet = (ms = 40) => new Promise((resolve) => setTimeout(resolve, ms));

function dosyaArrayBufferOku(dosya) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (e) => resolve(e.target.result);
    reader.onerror = reject;
    reader.readAsArrayBuffer(dosya);
  });
}

async function docxBlobUret(sablonDosyalar, documentXmlStr) {
  const zip = new JSZip();
  for (const [path, data] of sablonDosyalar) {
    zip.file(path, data);
  }
  zip.file("word/document.xml", documentXmlStr);
  return zip.generateAsync(DOCX_ZIP_SECENEKLERI);
}

function illerSirala(iller, siralama) {
  const entries = Object.entries(iller).filter(([, liste]) => liste.length > 0);
  if (siralama === "alfabetik") {
    entries.sort((a, b) => a[0].localeCompare(b[0], "tr-TR"));
  } else {
    entries.sort((a, b) => b[1].length - a[1].length || a[0].localeCompare(b[0], "tr-TR"));
  }
  return entries;
}

function ilBasligiParagrafiOlustur(ilXmlDoc, ilAdi, kisiSayisi) {
  const p = ilXmlDoc.createElementNS(W_NS, "w:p");
  const pPr = ilXmlDoc.createElementNS(W_NS, "w:pPr");

  // Stil: Normal — otomatik liste numaralandırmasını engeller
  const pStyle = ilXmlDoc.createElementNS(W_NS, "w:pStyle");
  pStyle.setAttribute("w:val", "Normal");
  pPr.appendChild(pStyle);

  // outlineLvl=0 → Gezinti bölmesinde Başlık 1 düzeyinde görünür
  const outlineLvl = ilXmlDoc.createElementNS(W_NS, "w:outlineLvl");
  outlineLvl.setAttribute("w:val", "0");
  pPr.appendChild(outlineLvl);

  // Word'ün otomatik numaralandırmasını kapat (numId=0)
  const numPr = ilXmlDoc.createElementNS(W_NS, "w:numPr");
  const ilvl = ilXmlDoc.createElementNS(W_NS, "w:ilvl");
  ilvl.setAttribute("w:val", "0");
  const numId = ilXmlDoc.createElementNS(W_NS, "w:numId");
  numId.setAttribute("w:val", "0");
  numPr.appendChild(ilvl);
  numPr.appendChild(numId);
  pPr.appendChild(numPr);

  const jc = ilXmlDoc.createElementNS(W_NS, "w:jc");
  jc.setAttribute("w:val", "center");
  pPr.appendChild(jc);

  const spacing = ilXmlDoc.createElementNS(W_NS, "w:spacing");
  spacing.setAttribute("w:before", "240");
  spacing.setAttribute("w:after", "120");
  pPr.appendChild(spacing);
  p.appendChild(pPr);

  const r = ilXmlDoc.createElementNS(W_NS, "w:r");
  const rPr = ilXmlDoc.createElementNS(W_NS, "w:rPr");
  rPr.appendChild(ilXmlDoc.createElementNS(W_NS, "w:b"));
  // Koyu mor renk
  const color = ilXmlDoc.createElementNS(W_NS, "w:color");
  color.setAttribute("w:val", "7030A0");
  rPr.appendChild(color);
  const sz = ilXmlDoc.createElementNS(W_NS, "w:sz");
  sz.setAttribute("w:val", "28");
  rPr.appendChild(sz);
  r.appendChild(rPr);

  const t = ilXmlDoc.createElementNS(W_NS, "w:t");
  let baslikMetni = `${ilAdi} İLİNDE İKAMET EDEN ŞÜPHELİ ŞAHISLAR (${kisiSayisi} ŞAHIS)`;
  if (ilAdi === "Belirsiz") {
    baslikMetni = `İLİ BELİRSİZ OLAN ŞÜPHELİ ŞAHISLAR (${kisiSayisi} ŞAHIS)`;
  }
  t.textContent = baslikMetni;
  t.setAttribute("xml:space", "preserve");
  r.appendChild(t);
  p.appendChild(r);
  return p;
}

function kisiBloklariniGovdeyeEkle(ilBody, ilXmlDoc, kisiNodelariListesi, disaAktarimListesi) {
  let kisiIndex = 0;
  const tcknSiraNo = {};

  for (const pNodes of kisiNodelariListesi) {
    const kisi = disaAktarimListesi.find(k => k["TCKN/YKN"] === pNodes.tckn);
    
    let mevcutSira = null;
    if (kisi) {
      mevcutSira = tcknSiraNo[kisi["TCKN/YKN"]];
      if (!mevcutSira) {
        kisiIndex++;
        mevcutSira = kisiIndex;
        tcknSiraNo[kisi["TCKN/YKN"]] = mevcutSira;
      }
    }

    let hasGsmPara = false;
    for (let i = 0; i < pNodes.nodes.length; i++) {
      if (pNodes.nodes[i].textContent && pNodes.nodes[i].textContent.match(/GSM\s+numaras/i)) {
        hasGsmPara = true;
        break;
      }
    }
    let needsGsmInjection = !hasGsmPara && kisi && kisi["GSM NO"] && kisi["GSM NO"] !== "Veri Bulunamadı";

    for (let i = 0; i < pNodes.nodes.length; i++) {
      const node = pNodes.nodes[i];
      let importedNode = ilXmlDoc.importNode(node, true);
      let gsmNodeToAppend = null;

      if (i === 0 && kisi && importedNode.nodeName === "w:p") {
        let pPr = importedNode.getElementsByTagName("w:pPr")[0];
        if (!pPr) {
          pPr = ilXmlDoc.createElementNS(W_NS, "w:pPr");
          importedNode.insertBefore(pPr, importedNode.firstChild);
        }

        // Paragraf stilini Normal yap — miras alınan liste stilini iptal eder
        let pStyle = pPr.getElementsByTagName("w:pStyle")[0];
        if (!pStyle) {
          pStyle = ilXmlDoc.createElementNS(W_NS, "w:pStyle");
          pPr.insertBefore(pStyle, pPr.firstChild);
        }
        pStyle.setAttribute("w:val", "Normal");

        // outlineLvl=1 → Gezinti bölmesinde Başlık 2 düzeyinde (il başlığının altında) görünür
        let outlineLvl = pPr.getElementsByTagName("w:outlineLvl")[0];
        if (!outlineLvl) {
          outlineLvl = ilXmlDoc.createElementNS(W_NS, "w:outlineLvl");
          pPr.appendChild(outlineLvl);
        }
        outlineLvl.setAttribute("w:val", "1");

        // Word'ün otomatik numaralandırmasını tamamen kapat (numId=0)
        let numPr = pPr.getElementsByTagName("w:numPr")[0];
        if (numPr) pPr.removeChild(numPr);
        numPr = ilXmlDoc.createElementNS(W_NS, "w:numPr");
        const ilvlEl = ilXmlDoc.createElementNS(W_NS, "w:ilvl");
        ilvlEl.setAttribute("w:val", "0");
        const numIdEl = ilXmlDoc.createElementNS(W_NS, "w:numId");
        numIdEl.setAttribute("w:val", "0");
        numPr.appendChild(ilvlEl);
        numPr.appendChild(numIdEl);
        pPr.appendChild(numPr);

        let existingRPr = null;
        const headerRuns = Array.from(importedNode.getElementsByTagName("w:r"));
        for (const run of headerRuns) {
          const rPrs = run.getElementsByTagName("w:rPr");
          if (rPrs.length > 0) {
            existingRPr = rPrs[0].cloneNode(true);
            break;
          }
        }
        if (!existingRPr) {
          existingRPr = ilXmlDoc.createElementNS(W_NS, "w:rPr");
        }

        let targetColor = null;
        if (kisi && kisi["Yazı Rengi"]) {
           const yr = kisi["Yazı Rengi"];
           if (yr === "Kırmızı") targetColor = "FF0000";
           else if (yr === "Mavi") targetColor = "0070C0";
           else if (yr === "Yeşil") targetColor = "00B050";
           else if (yr.startsWith("#")) targetColor = yr.substring(1);
        }

        if (targetColor) {
           let colorEl = existingRPr.getElementsByTagName("w:color")[0];
           if (!colorEl) {
              colorEl = ilXmlDoc.createElementNS(W_NS, "w:color");
              existingRPr.appendChild(colorEl);
           }
           colorEl.setAttribute("w:val", targetColor);
        } else {
           for (const run of headerRuns) {
             const colors = run.getElementsByTagName("w:color");
             if (colors.length > 0) {
               const val = colors[0].getAttribute("w:val");
               if (val && val.toUpperCase() !== "000000" && val.toUpperCase() !== "AUTO") {
                 let colorEl = existingRPr.getElementsByTagName("w:color")[0];
                 if (!colorEl) {
                    colorEl = ilXmlDoc.createElementNS(W_NS, "w:color");
                    existingRPr.appendChild(colorEl);
                 }
                 colorEl.setAttribute("w:val", val);
                 break;
               }
             }
           }
        }

        let eskiBaslikMetni = importedNode.textContent || "";
        let temizMetin = eskiBaslikMetni.replace(/^\s*\d+[\.\-\)]?\s*/, "");
        const yeniBaslikMetni = `${mevcutSira}. ${temizMetin}`;

        const childrenToRemove = [];
        for (let j = 0; j < importedNode.childNodes.length; j++) {
          const child = importedNode.childNodes[j];
          if (child.nodeName !== "w:pPr") childrenToRemove.push(child);
        }
        childrenToRemove.forEach(c => importedNode.removeChild(c));

        const newRun = ilXmlDoc.createElementNS(W_NS, "w:r");
        if (existingRPr) {
          const bTags = existingRPr.getElementsByTagName("w:b");
          if (bTags.length === 0) {
            existingRPr.appendChild(ilXmlDoc.createElementNS(W_NS, "w:b"));
          }
          newRun.appendChild(existingRPr);
        } else {
          const rPr = ilXmlDoc.createElementNS(W_NS, "w:rPr");
          rPr.appendChild(ilXmlDoc.createElementNS(W_NS, "w:b"));
          newRun.appendChild(rPr);
        }

        const newText = ilXmlDoc.createElementNS(W_NS, "w:t");
        newText.textContent = yeniBaslikMetni;
        newText.setAttribute("xml:space", "preserve");
        newRun.appendChild(newText);

        importedNode.appendChild(newRun);
      } else if (kisi && importedNode.nodeName === "w:p") {
        let fullText = "";
        let baseRPr = null;

        for (let k = 0; k < importedNode.childNodes.length; k++) {
          const child = importedNode.childNodes[k];
          if (child.nodeName === "w:r") {
            if (!baseRPr) {
              const rPrs = child.getElementsByTagName("w:rPr");
              if (rPrs.length > 0) baseRPr = rPrs[0].cloneNode(true);
            }
            for (let j = 0; j < child.childNodes.length; j++) {
              const rChild = child.childNodes[j];
              if (rChild.nodeName === "w:t") fullText += rChild.textContent;
              else if (rChild.nodeName === "w:tab") fullText += "\t";
              else if (rChild.nodeName === "w:br") fullText += "\n";
            }
          }
        }
        
        let changed = false;
        let stripBoldFromNormalText = false;
        const oFullText = fullText;

        if (fullText && fullText.match(/Mernis adresinin\s+(.*?)\s+olduğ/i)) {
          fullText = fullText.replace(/(Mernis adresinin\s+)(.*?)(\s+olduğ)/is, (m, p1, p2, p3) => {
            return p1 + "\x01" + kisi["Mernis Adresi"] + "\x02 sayılı adres" + p3;
          });
          changed = true;
        }

        if (fullText && fullText.match(/GSM\s+numaras/i)) {
          fullText = fullText.replace(/-\s*GSM/gi, "- GSM");
          fullText = fullText.replace(/(GSM\s+numarasının\s+)(.*?)(\s+olduğ)/is, (m, p1, p2, p3) => {
            let gsm = kisi["GSM NO"] && kisi["GSM NO"] !== "Veri Bulunamadı" ? formatGsmNumarasi(kisi["GSM NO"]) : formatGsmNumarasi(p2);
            return p1 + "\x01" + gsm + "\x02" + p3;
          });
          changed = true;
          stripBoldFromNormalText = true;
        }

        if (fullText && kisi["Orijinal Doğum Tarihi"] && kisi["Doğum Tarihi"] !== "Veri Bulunamadı" && fullText.includes(kisi["Orijinal Doğum Tarihi"]) && fullText.match(/doğumlu/i)) {
          if (needsGsmInjection) {
            needsGsmInjection = false;
            gsmNodeToAppend = importedNode.cloneNode(true);
            const childrenToRemove = [];
            for (let k = 0; k < gsmNodeToAppend.childNodes.length; k++) {
              if (gsmNodeToAppend.childNodes[k].nodeName !== "w:pPr") childrenToRemove.push(gsmNodeToAppend.childNodes[k]);
            }
            childrenToRemove.forEach(c => gsmNodeToAppend.removeChild(c));
            
            let rPr = baseRPr ? baseRPr.cloneNode(true) : ilXmlDoc.createElementNS(W_NS, "w:rPr");
            let normalRPr = rPr.cloneNode(true);
            let bs = normalRPr.getElementsByTagName("w:b");
            while (bs.length > 0) normalRPr.removeChild(bs[0]);
            let bCss = normalRPr.getElementsByTagName("w:bCs");
            while (bCss.length > 0) normalRPr.removeChild(bCss[0]);

            let boldRPr = rPr.cloneNode(true);
            if (boldRPr.getElementsByTagName("w:b").length === 0) boldRPr.appendChild(ilXmlDoc.createElementNS(W_NS, "w:b"));
            if (boldRPr.getElementsByTagName("w:bCs").length === 0) boldRPr.appendChild(ilXmlDoc.createElementNS(W_NS, "w:bCs"));

            const r1 = ilXmlDoc.createElementNS(W_NS, "w:r");
            if (normalRPr.childNodes.length > 0) r1.appendChild(normalRPr.cloneNode(true));
            const t1 = ilXmlDoc.createElementNS(W_NS, "w:t");
            t1.textContent = "- GSM numarasının ";
            t1.setAttribute("xml:space", "preserve");
            r1.appendChild(t1);

            const r2 = ilXmlDoc.createElementNS(W_NS, "w:r");
            if (boldRPr.childNodes.length > 0) r2.appendChild(boldRPr);
            const t2 = ilXmlDoc.createElementNS(W_NS, "w:t");
            t2.textContent = kisi["GSM NO"] && kisi["GSM NO"] !== "Veri Bulunamadı" ? formatGsmNumarasi(kisi["GSM NO"]) : "";
            t2.setAttribute("xml:space", "preserve");
            r2.appendChild(t2);

            const r3 = ilXmlDoc.createElementNS(W_NS, "w:r");
            if (normalRPr.childNodes.length > 0) r3.appendChild(normalRPr.cloneNode(true));
            const t3 = ilXmlDoc.createElementNS(W_NS, "w:t");
            t3.textContent = " olduğu,";
            t3.setAttribute("xml:space", "preserve");
            r3.appendChild(t3);

            gsmNodeToAppend.appendChild(r1);
            gsmNodeToAppend.appendChild(r2);
            gsmNodeToAppend.appendChild(r3);
          }

          // Bekar / Boşanmış / Evli gibi 1-N kelimeli medeni haller desteklenir.
          // Grup 2 → "ve ... olduğ[X]" durumunda suffix  |  Grup 3 → doğrudan "olduğ[X]" durumunda suffix
          // ,? → orijinal metindeki virgülü regex içinde tüket (mükerrer olmasın)
          const regexStr = kisi["Orijinal Doğum Tarihi"].replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
            + '([^\\d]*?)doğumlu(?:\\s+ve\\s+[a-zA-ZÇĞİÖŞÜçğıöşüâîûÂÎÛ]+(?:\\s+[a-zA-ZÇĞİÖŞÜçğıöşüâîûÂÎÛ]+)*\\s+olduğ([a-zçğıöşü]+),?|\\s+olduğ([a-zçğıöşü]+),?)?';
          const match = fullText.match(new RegExp(regexStr, 'i'));

          if (match) {
             const dt = kisi["Doğum Tarihi"] !== "Veri Bulunamadı" ? kisi["Doğum Tarihi"] : kisi["Orijinal Doğum Tarihi"];
             let ayracVeYer = match[1]; // Orijinal "-Midyat " gibi
             if (kisi["Doğum Yeri"] && kisi["Doğum Yeri"] !== "Veri Bulunamadı") {
                ayracVeYer = "-" + toTitleCase(kisi["Doğum Yeri"]) + " ";
             }
             let yeniMetin = dt + ayracVeYer + "doğumlu";

             // match[2] → "ve [Medeni] olduğ[X]" grubundan suffix
             // match[3] → doğrudan "olduğ[X]" grubundan suffix
             const suffix = match[2] || match[3];

             if (kisi["Medeni Hali"] && kisi["Medeni Hali"] !== "Veri Bulunamadı") {
                yeniMetin += " ve " + toTitleCase(kisi["Medeni Hali"]);
             }
             if (suffix) {
                // Her zaman virgülle bitir (orijinal virgül regex'te tüketildi)
                yeniMetin += " olduğ" + suffix + ",";
             } else if (kisi["Medeni Hali"] && !suffix) {
                yeniMetin += " olduğu,"; // Orijinalinde yoksa ama medeni hal eklendiyse
             }

             fullText = fullText.replace(match[0], yeniMetin);
          } else {
             fullText = fullText.replace(kisi["Orijinal Doğum Tarihi"], kisi["Doğum Tarihi"] !== "Veri Bulunamadı" ? kisi["Doğum Tarihi"] : kisi["Orijinal Doğum Tarihi"]);
          }

          changed = true;
        }

        if (changed && fullText !== oFullText) {
          const childrenToRemove = [];
          for (let k = 0; k < importedNode.childNodes.length; k++) {
            const child = importedNode.childNodes[k];
            if (child.nodeName !== "w:pPr") childrenToRemove.push(child);
          }
          childrenToRemove.forEach(c => importedNode.removeChild(c));

          const appendRun = (textPiece, isBoldFlag, isTab, isBr) => {
            if (!textPiece && !isTab && !isBr) return;
            const newRun = ilXmlDoc.createElementNS(W_NS, "w:r");
            
            let rPr = baseRPr ? baseRPr.cloneNode(true) : ilXmlDoc.createElementNS(W_NS, "w:rPr");
            
            if (isBoldFlag) {
              if (rPr.getElementsByTagName("w:b").length === 0) {
                rPr.appendChild(ilXmlDoc.createElementNS(W_NS, "w:b"));
              }
              if (rPr.getElementsByTagName("w:bCs").length === 0) {
                rPr.appendChild(ilXmlDoc.createElementNS(W_NS, "w:bCs"));
              }
            } else if (stripBoldFromNormalText) {
              let bs = rPr.getElementsByTagName("w:b");
              while (bs.length > 0) rPr.removeChild(bs[0]);
              let bCss = rPr.getElementsByTagName("w:bCs");
              while (bCss.length > 0) rPr.removeChild(bCss[0]);
            }
            
            if (rPr.childNodes.length > 0) {
              newRun.appendChild(rPr);
            }
            
            if (isTab) {
              newRun.appendChild(ilXmlDoc.createElementNS(W_NS, "w:tab"));
            } else if (isBr) {
              newRun.appendChild(ilXmlDoc.createElementNS(W_NS, "w:br"));
            } else if (textPiece) {
              const t = ilXmlDoc.createElementNS(W_NS, "w:t");
              t.textContent = textPiece;
              t.setAttribute("xml:space", "preserve");
              newRun.appendChild(t);
            }
            
            importedNode.appendChild(newRun);
          };

          let buffer = "";
          let isBold = false;
          for (let i = 0; i < fullText.length; i++) {
             const char = fullText[i];
             if (char === '\x01') {
               if (buffer) { appendRun(buffer, isBold, false, false); buffer = ""; }
               isBold = true;
             } else if (char === '\x02') {
               if (buffer) { appendRun(buffer, isBold, false, false); buffer = ""; }
               isBold = false;
             } else if (char === '\t') {
               if (buffer) { appendRun(buffer, isBold, false, false); buffer = ""; }
               appendRun("", isBold, true, false);
             } else if (char === '\n') {
               if (buffer) { appendRun(buffer, isBold, false, false); buffer = ""; }
               appendRun("", isBold, false, true);
             } else {
               buffer += char;
             }
          }
          if (buffer) { appendRun(buffer, isBold, false, false); }
        }
      }
      ilBody.appendChild(importedNode);
      if (typeof gsmNodeToAppend !== "undefined" && gsmNodeToAppend) {
        ilBody.appendChild(gsmNodeToAppend);
      }
    }

    if (needsGsmInjection && pNodes.nodes.length > 0) {
      needsGsmInjection = false;
      const lastNode = ilXmlDoc.importNode(pNodes.nodes[pNodes.nodes.length - 1], true);
      if (lastNode.nodeName === "w:p") {
        let baseRPr = null;
        for (let k = 0; k < lastNode.childNodes.length; k++) {
          if (lastNode.childNodes[k].nodeName === "w:r") {
             const rPrs = lastNode.childNodes[k].getElementsByTagName("w:rPr");
             if (rPrs.length > 0) { baseRPr = rPrs[0].cloneNode(true); break; }
          }
        }
        const gsmNode = lastNode.cloneNode(true);
        const childrenToRemove = [];
        for (let k = 0; k < gsmNode.childNodes.length; k++) {
          if (gsmNode.childNodes[k].nodeName !== "w:pPr") childrenToRemove.push(gsmNode.childNodes[k]);
        }
        childrenToRemove.forEach(c => gsmNode.removeChild(c));
        
        let rPr = baseRPr ? baseRPr.cloneNode(true) : ilXmlDoc.createElementNS(W_NS, "w:rPr");
        let normalRPr = rPr.cloneNode(true);
        let bs = normalRPr.getElementsByTagName("w:b");
        while (bs.length > 0) normalRPr.removeChild(bs[0]);
        let bCss = normalRPr.getElementsByTagName("w:bCs");
        while (bCss.length > 0) normalRPr.removeChild(bCss[0]);

        let boldRPr = rPr.cloneNode(true);
        if (boldRPr.getElementsByTagName("w:b").length === 0) boldRPr.appendChild(ilXmlDoc.createElementNS(W_NS, "w:b"));
        if (boldRPr.getElementsByTagName("w:bCs").length === 0) boldRPr.appendChild(ilXmlDoc.createElementNS(W_NS, "w:bCs"));

        const r1 = ilXmlDoc.createElementNS(W_NS, "w:r");
        if (normalRPr.childNodes.length > 0) r1.appendChild(normalRPr.cloneNode(true));
        const t1 = ilXmlDoc.createElementNS(W_NS, "w:t");
        t1.textContent = "- GSM numarasının ";
        t1.setAttribute("xml:space", "preserve");
        r1.appendChild(t1);

        const r2 = ilXmlDoc.createElementNS(W_NS, "w:r");
        if (boldRPr.childNodes.length > 0) r2.appendChild(boldRPr);
        const t2 = ilXmlDoc.createElementNS(W_NS, "w:t");
        t2.textContent = kisi["GSM NO"] && kisi["GSM NO"] !== "Veri Bulunamadı" ? formatGsmNumarasi(kisi["GSM NO"]) : "";
        t2.setAttribute("xml:space", "preserve");
        r2.appendChild(t2);

        const r3 = ilXmlDoc.createElementNS(W_NS, "w:r");
        if (normalRPr.childNodes.length > 0) r3.appendChild(normalRPr.cloneNode(true));
        const t3 = ilXmlDoc.createElementNS(W_NS, "w:t");
        t3.textContent = " olduğu,";
        t3.setAttribute("xml:space", "preserve");
        r3.appendChild(t3);

        gsmNode.appendChild(r1);
        gsmNode.appendChild(r2);
        gsmNode.appendChild(r3);
        
        ilBody.appendChild(gsmNode);
      }
    }
  }
}

async function wordKaynakVerisiniOku(secilenDosya, veriListesi, disaAktarimListesi, mukerrerBireDusur) {
  const dosyaBuffer = await dosyaArrayBufferOku(secilenDosya);
  const kaynakZip = await JSZip.loadAsync(dosyaBuffer);
  const docXmlString = await kaynakZip.file("word/document.xml").async("text");

  const sablonDosyalar = new Map();
  for (const [path, file] of Object.entries(kaynakZip.files)) {
    if (!file.dir && path !== "word/document.xml") {
      sablonDosyalar.set(path, await file.async("uint8array"));
    }
  }

  const parser = new DOMParser();
  const xmlDoc = parser.parseFromString(docXmlString, "text/xml");
  const body = xmlDoc.getElementsByTagName("w:body")[0];

  if (!body) throw new Error("Geçerli bir Word gövdesi (w:body) bulunamadı.");

  const children = Array.from(body.childNodes);
  const headerNodes = [];
  const personNodesList = [];
  let currentPersonNodes = null;
  let isHeader = true;
  let sonSectPrNode = null;

  const beklenenTcknler = new Set(veriListesi.map(k => k["TCKN/YKN"]).filter(Boolean));
  const headingTcknRegex = /^\s*([^\n(]+?)\((TCKN|YKN):\s*(\d{11})\)\s*$/i;

  let isIgnoredDuplicate = false;

  for (let i = 0; i < children.length; i++) {
    const node = children[i];

    if (node.nodeName === "w:sectPr") {
      sonSectPrNode = node;
      continue;
    }

    let nodeTckn = null;
    if (node.nodeName === "w:p") {
      const text = node.textContent || "";
      const match = text.match(headingTcknRegex);
      if (match && match[3] && beklenenTcknler.has(match[3])) {
        nodeTckn = match[3];
      }
    }

    if (nodeTckn) {
      isHeader = false;
      const activeTckn = nodeTckn;
      currentPersonNodes = personNodesList.find(p => p.tckn === activeTckn);
      if (!currentPersonNodes) {
        currentPersonNodes = { tckn: activeTckn, nodes: [] };
        personNodesList.push(currentPersonNodes);
        isIgnoredDuplicate = false;
      } else {
        isIgnoredDuplicate = mukerrerBireDusur;
      }
    }

    if (isHeader) {
      headerNodes.push(node);
    } else if (currentPersonNodes && !isIgnoredDuplicate) {
      currentPersonNodes.nodes.push(node);
    }
  }

  const iller = {};
  for (const k of disaAktarimListesi) {
    const tckn = k["TCKN/YKN"];
    let il = k["Mernis İl"];
    if (!il || il === "Veri Bulunamadı" || il.trim() === "") il = "Belirsiz";

    if (!iller[il]) iller[il] = [];

    const pNode = personNodesList.find(p => p.tckn === tckn);
    if (pNode && !iller[il].includes(pNode)) {
      iller[il].push(pNode);
    }
  }

  const xmlDocTemplate = parser.parseFromString(docXmlString, "text/xml");
  const templateBody = xmlDocTemplate.getElementsByTagName("w:body")[0];
  while (templateBody.firstChild) {
    templateBody.removeChild(templateBody.firstChild);
  }

  return {
    sablonDosyalar,
    headerNodes,
    iller,
    personNodesList,
    sonSectPrNode,
    xmlDocTemplate,
    serializer: new XMLSerializer()
  };
}

function ilOzetiTablosuOlustur(doc, siraliIller) {
  const tbl = doc.createElementNS(W_NS, "w:tbl");

  const tblPr = doc.createElementNS(W_NS, "w:tblPr");
  const tblBorders = doc.createElementNS(W_NS, "w:tblBorders");
  ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].forEach(borderType => {
    const border = doc.createElementNS(W_NS, `w:${borderType}`);
    border.setAttribute("w:val", "single");
    border.setAttribute("w:sz", "4");
    border.setAttribute("w:space", "0");
    border.setAttribute("w:color", "000000");
    tblBorders.appendChild(border);
  });
  tblPr.appendChild(tblBorders);
  
  const jc = doc.createElementNS(W_NS, "w:jc");
  jc.setAttribute("w:val", "center");
  tblPr.appendChild(jc);

  tbl.appendChild(tblPr);

  const cols = 4;

  const createCell = (text, isHeader = false, isNumber = false, bgColor = null) => {
    const tc = doc.createElementNS(W_NS, "w:tc");
    const tcPr = doc.createElementNS(W_NS, "w:tcPr");
    
    if (bgColor) {
      const shd = doc.createElementNS(W_NS, "w:shd");
      shd.setAttribute("w:val", "clear");
      shd.setAttribute("w:color", "auto");
      shd.setAttribute("w:fill", bgColor);
      tcPr.appendChild(shd);
    }

    const vAlign = doc.createElementNS(W_NS, "w:vAlign");
    vAlign.setAttribute("w:val", "center");
    tcPr.appendChild(vAlign);
    
    tc.appendChild(tcPr);

    const p = doc.createElementNS(W_NS, "w:p");
    const pPr = doc.createElementNS(W_NS, "w:pPr");
    const spacing = doc.createElementNS(W_NS, "w:spacing");
    spacing.setAttribute("w:before", "40");
    spacing.setAttribute("w:after", "40");
    pPr.appendChild(spacing);
    
    const pJc = doc.createElementNS(W_NS, "w:jc");
    pJc.setAttribute("w:val", isNumber ? "center" : "left");
    pPr.appendChild(pJc);
    
    p.appendChild(pPr);
    
    const r = doc.createElementNS(W_NS, "w:r");
    const rPr = doc.createElementNS(W_NS, "w:rPr");
    const sz = doc.createElementNS(W_NS, "w:sz");
    sz.setAttribute("w:val", "20"); 
    rPr.appendChild(sz);
    if (isHeader) {
      rPr.appendChild(doc.createElementNS(W_NS, "w:b"));
    }
    r.appendChild(rPr);
    const t = doc.createElementNS(W_NS, "w:t");
    t.textContent = text || "";
    r.appendChild(t);
    p.appendChild(r);
    tc.appendChild(p);
    return tc;
  };

  const headerTr = doc.createElementNS(W_NS, "w:tr");
  for (let i = 0; i < cols; i++) {
    headerTr.appendChild(createCell("İl", true, false, "E0E0E0"));
    headerTr.appendChild(createCell("Sayı", true, true, "E0E0E0"));
  }
  tbl.appendChild(headerTr);

  const numRows = Math.ceil(siraliIller.length / cols);
  for (let r = 0; r < numRows; r++) {
    const tr = doc.createElementNS(W_NS, "w:tr");
    for (let c = 0; c < cols; c++) {
      const idx = r * cols + c;
      if (idx < siraliIller.length) {
        tr.appendChild(createCell(siraliIller[idx][0], true));
        tr.appendChild(createCell(siraliIller[idx][1].length.toString(), false, true));
      } else {
        tr.appendChild(createCell(""));
        tr.appendChild(createCell(""));
      }
    }
    tbl.appendChild(tr);
  }

  return tbl;
}

export function WordExcelAktarim() {
  const [yukleniyor, setYukleniyor] = useState(false);
  const [veriListesi, setVeriListesi] = useState([]);
  const [secilenDosya, setSecilenDosya] = useState(null);
  const [istatistikAcik, setIstatistikAcik] = useState(false);
  const [istatistikSiralama, setIstatistikSiralama] = useState("sayi");
  const [mukerrerBireDusur, setMukerrerBireDusur] = useState(true);
  const [yasFiltreMin, setYasFiltreMin] = useState("");
  const [yasFiltreMax, setYasFiltreMax] = useState("");
  const [seciliIl, setSeciliIl] = useState(null);
  const [seciliRenkler, setSeciliRenkler] = useState([]);
  const [mukerrerGruplu, setMukerrerGruplu] = useState(false);
  const [tekWordSiralama, setTekWordSiralama] = useState("sayi");
  const [islemMesaji, setIslemMesaji] = useState("");
  const [adresFiltresiAcik, setAdresFiltresiAcik] = useState(false);
  const [binaFiltresiAcik, setBinaFiltresiAcik] = useState(false);
  const [gsmFiltresiAcik, setGsmFiltresiAcik] = useState(false);
  const [paraTransferFiltresi, setParaTransferFiltresi] = useState(false);
  const [telegramDevilFiltresi, setTelegramDevilFiltresi] = useState(false);
  const [ikisiBirdenFiltresi, setIkisiBirdenFiltresi] = useState(false);
  const [ayniResimFiltresi, setAyniResimFiltresi] = useState(false);
  const [sadeceExcelYukleniyor, setSadeceExcelYukleniyor] = useState(false);
  // Excel güncelleme onay modalı
  const [excelGuncelleModal, setExcelGuncelleModal] = useState(false);
  const [okunanExcelVerisi, setOkunanExcelVerisi] = useState([]);
  const [excelGuncelleKolonlar, setExcelGuncelleKolonlar] = useState({ gsm: true, adres: true, dogumTarihi: true, dogumYeri: true, medeniHali: true });
  const [excelGuncelleYontem, setExcelGuncelleYontem] = useState("uzerineYaz");
  const excelGuncelleInputRef = useRef(null);

  // Gelen/Giden Excel Analizi
  const [gelenGidenYukleniyor, setGelenGidenYukleniyor] = useState(false);
  const [gelenGidenSonuc, setGelenGidenSonuc] = useState(null);
  const [gelenGidenHata, setGelenGidenHata] = useState("");
  const [gelenGidenFiltre, setGelenGidenFiltre] = useState("ikisindeDe");
  const gelenGidenInputRef = useRef(null);
  // 2. adım: sütun seçimi için önizleme state'i
  const [gelenGidenOnizleme, setGelenGidenOnizleme] = useState(null);
  const [gelenGidenAnalizTuru, setGelenGidenAnalizTuru] = useState("word");

  // --- GSM ANALİZİ STATE'LERİ ---
  const [gsmAnalizTuru, setGsmAnalizTuru] = useState("word");
  const [gsmKaynakYukleniyor, setGsmKaynakYukleniyor] = useState(false);
  const [gsmKaynakHata, setGsmKaynakHata] = useState("");
  const [gsmKaynakOnizleme, setGsmKaynakOnizleme] = useState(null);
  const gsmKaynakInputRef = useRef(null);
  const [gsmYukleniyor, setGsmYukleniyor] = useState(false);
  const [gsmHata, setGsmHata] = useState("");
  const [gsmOnizleme, setGsmOnizleme] = useState(null); 
  const [gsmSonuc, setGsmSonuc] = useState(null);
  const gsmInputRef = useRef(null);
  // { gelenAdi, gidenAdi, gelenKeys, gidenKeys, gelenJson, gidenJson,
  //   secilenGelenTckn, secilenGidenTckn, secilenGelenAd, secilenGidenAd }

  // --- KİŞİ KARTI STATE'LERİ ---
  const [kisiKartiModalAcik, setKisiKartiModalAcik] = useState(false);
  const [kisiKartiFormat, setKisiKartiFormat] = useState("word");
  const [kisiKartiKolonlar, setKisiKartiKolonlar] = useState({}); 

  // --- SUNUM STATE'LERİ ---
  const [sunumModalAcik, setSunumModalAcik] = useState(false);
  const [sunumGirisMetni, setSunumGirisMetni] = useState("Bu sunum Siber Operasyon kapsamında elde edilen verilerin özetini içermektedir.");
  const [sunumKolonlar, setSunumKolonlar] = useState({});


  const handleSadeceExcelIlGrupla = async (e) => {
    const dosya = e.target.files[0];
    if (!dosya) return;
    
    setSadeceExcelYukleniyor(true);
    
    const reader = new FileReader();
    reader.onload = async (event) => {
      try {
        const data = new Uint8Array(event.target.result);
        const workbook = XLSX.read(data, { type: "array" });
        const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
        const jsonData = XLSX.utils.sheet_to_json(firstSheet, { defval: "", raw: false });

        if (jsonData.length === 0) {
           alert("Excel dosyası boş.");
           return;
        }

        const keys = Object.keys(jsonData[0]);
        const tcknKey = keys.find(k => k.match(/TCKN|TC K|KİMLİK|YKN/i));
        const adKey = keys.find(k => k.match(/AD SOYAD|ADI SOYADI|AD|SOYAD/i));
        const adresKey = keys.find(k => k.match(/ADRES|MERNİS|İKAMET/i) && !k.match(/İL|İLÇE/i));
        const ilKey = keys.find(k => k.match(/İL|MERNİS İL|ŞEHİR/i) && !k.match(/İLÇE/i));
        const ilceKey = keys.find(k => k.match(/İLÇE|MERNİS İLÇE/i));

        const ilGruplari = {};

        jsonData.forEach(row => {
          let il = ilKey && row[ilKey] ? row[ilKey].toString().trim() : "Belirsiz";
          if (!il || il === "") il = "Belirsiz";
          il = il.toLocaleUpperCase('tr-TR');

          if (!ilGruplari[il]) ilGruplari[il] = [];

          ilGruplari[il].push({
            "Ad Soyad": adKey && row[adKey] ? row[adKey].toString().trim() : "",
            "TCKN/YKN": tcknKey && row[tcknKey] ? row[tcknKey].toString().trim() : "",
            "Mernis Adresi": adresKey && row[adresKey] ? row[adresKey].toString().trim() : "",
            "Mernis İl": il,
            "Mernis İlçe": ilceKey && row[ilceKey] ? row[ilceKey].toString().trim() : ""
          });
        });

        const zip = new JSZip();

        for (const [ilAdi, kisiler] of Object.entries(ilGruplari)) {
          const excelBuffer = await excelBufferOlustur(kisiler, ilAdi);
          const dosyaAdi = `${ilAdi}_${kisiler.length}_Kisi.xlsx`;
          zip.file(dosyaAdi, excelBuffer);
        }

        const zipBlob = await zip.generateAsync({
          type: "blob",
          compression: "DEFLATE",
          compressionOptions: { level: 1 }
        });

        const toplamKisiSayisi = Object.values(ilGruplari).reduce((sum, arr) => sum + arr.length, 0);
        const link = document.createElement("a");
        link.href = URL.createObjectURL(zipBlob);
        link.download = `Dogrudan_Excel_Illere_Gore_Gruplanmis_${toplamKisiSayisi}_Kisi.zip`;
        document.body.appendChild(link);
        link.click();
        document.body.removeChild(link);
        setTimeout(() => URL.revokeObjectURL(link.href), 1000);

      } catch (err) {
        console.error(err);
        alert("Excel dosyası okunurken veya ZIP oluşturulurken hata oluştu: " + err.message);
      } finally {
        setSadeceExcelYukleniyor(false);
        e.target.value = null;
      }
    };
    reader.onerror = () => {
       alert("Dosya okunurken hata oluştu.");
       setSadeceExcelYukleniyor(false);
    };
    reader.readAsArrayBuffer(dosya);
  };

  const mevcutRenkler = useMemo(() => {
    if (veriListesi.length === 0 || veriListesi[0].Bilgi) return [];
    const renkler = new Set();
    veriListesi.forEach(k => {
      if (k["Yazı Rengi"]) renkler.add(k["Yazı Rengi"]);
    });
    return Array.from(renkler).sort();
  }, [veriListesi]);

  const genelFiltreliListe = useMemo(() => {
    if (veriListesi.length === 0 || veriListesi[0].Bilgi) return veriListesi;
    
    let min = parseInt(yasFiltreMin, 10);
    let max = parseInt(yasFiltreMax, 10);
    const minGecerli = !isNaN(min);
    const maxGecerli = !isNaN(max);

    if (!minGecerli && !maxGecerli && seciliRenkler.length === 0) return veriListesi;

    return veriListesi.filter(kisi => {
      if (minGecerli || maxGecerli) {
        const yasStr = kisi["Yaş"];
        if (!yasStr || yasStr === "Veri Bulunamadı") return false;
        const yasDegeri = parseInt(yasStr, 10);
        if (isNaN(yasDegeri)) return false;
        if (minGecerli && yasDegeri < min) return false;
        if (maxGecerli && yasDegeri > max) return false;
      }

      if (seciliRenkler.length > 0) {
        if (!seciliRenkler.includes(kisi["Yazı Rengi"])) {
          return false;
        }
      }

      return true;
    });
  }, [veriListesi, yasFiltreMin, yasFiltreMax, seciliRenkler]);

  const ayniAdresGruplari = useMemo(() => {
    if (veriListesi.length === 0 || veriListesi[0].Bilgi) return [];
    const map = {};
    veriListesi.forEach(k => {
      if (!k.isSilinmis && k["Mernis Adresi"] && k["Mernis Adresi"] !== "Veri Bulunamadı") {
        const adr = k["Mernis Adresi"];
        if (!map[adr]) map[adr] = [];
        map[adr].push(k);
      }
    });
    return Object.values(map).filter(grup => grup.length > 1);
  }, [veriListesi]);

  const ayniBinaGruplari = useMemo(() => {
    if (veriListesi.length === 0 || veriListesi[0].Bilgi) return [];
    const map = {};
    veriListesi.forEach(k => {
      if (!k.isSilinmis && k["Mernis Adresi"] && k["Mernis Adresi"] !== "Veri Bulunamadı") {
        const binaAdr = k["Mernis Adresi"].replace(/İç Kapı No:\s*\d+/i, "").replace(/\s+/g, " ").trim();
        if (!map[binaAdr]) map[binaAdr] = [];
        map[binaAdr].push(k);
      }
    });
    return Object.values(map).filter(grup => grup.length > 1);
  }, [veriListesi]);

  const tamFiltreliListe = useMemo(() => {
    let liste = genelFiltreliListe;
    if (seciliIl) {
      liste = liste.filter(kisi => {
        let il = kisi["Mernis İl"];
        if (!il || il === "Veri Bulunamadı" || il.trim() === "") il = "Belirsiz";
        return il === seciliIl;
      });
    }

    if (adresFiltresiAcik) {
       const paylasilanAdresler = new Set(ayniAdresGruplari.flatMap(g => g.map(k => k["TCKN/YKN"])));
       liste = liste.filter(k => paylasilanAdresler.has(k["TCKN/YKN"]));
    } else if (binaFiltresiAcik) {
       const paylasilanBinalar = new Set(ayniBinaGruplari.flatMap(g => g.map(k => k["TCKN/YKN"])));
       liste = liste.filter(k => paylasilanBinalar.has(k["TCKN/YKN"]));
    } else if (gsmFiltresiAcik) {
       liste = liste.filter(k => k.isGsmDuplicate);
    }

    if (ikisiBirdenFiltresi) {
       liste = liste.filter(k => k.hasParaTransfer && k.hasTelegramDevil);
    } else if (paraTransferFiltresi) {
       liste = liste.filter(k => k.hasParaTransfer);
    } else if (telegramDevilFiltresi) {
       liste = liste.filter(k => k.hasTelegramDevil);
    }

    if (ayniResimFiltresi) {
       liste = liste.filter(k => k.isFotoDuplicate);
    }

    liste = [...liste].sort((a, b) => {
      if (a.isSilinmis && !b.isSilinmis) return 1;
      if (!a.isSilinmis && b.isSilinmis) return -1;
      
      if (mukerrerGruplu) {
        if (a.isDuplicate && !b.isDuplicate) return -1;
        if (!a.isDuplicate && b.isDuplicate) return 1;
        if (a.isDuplicate && b.isDuplicate) {
           const tcknCmp = (a["TCKN/YKN"] || "").localeCompare(b["TCKN/YKN"] || "");
           if (tcknCmp !== 0) return tcknCmp;
        }
      }

      if (adresFiltresiAcik) {
        const cmp = (a["Mernis Adresi"] || "").localeCompare(b["Mernis Adresi"] || "");
        if (cmp !== 0) return cmp;
      } else if (binaFiltresiAcik) {
        const binaA = (a["Mernis Adresi"] || "").replace(/İç Kapı No:\s*\d+/i, "").replace(/\s+/g, " ").trim();
        const binaB = (b["Mernis Adresi"] || "").replace(/İç Kapı No:\s*\d+/i, "").replace(/\s+/g, " ").trim();
        const cmp = binaA.localeCompare(binaB);
        if (cmp !== 0) return cmp;
      } else if (gsmFiltresiAcik) {
        const getGsmKey = (k) => {
           if (!k.duplicateGsms || k.duplicateGsms.length === 0) return "";
           return [...k.duplicateGsms].sort().join(",");
        };
        const cmp = getGsmKey(a).localeCompare(getGsmKey(b));
        if (cmp !== 0) return cmp;
      }

      if (seciliIl) {
        return (a["Ad Soyad"] || "").localeCompare(b["Ad Soyad"] || "");
      }
      
      return (a["Sıra Numarası"] || 0) - (b["Sıra Numarası"] || 0);
    });

    return liste;
  }, [genelFiltreliListe, seciliIl, mukerrerGruplu, adresFiltresiAcik, binaFiltresiAcik, gsmFiltresiAcik, ayniAdresGruplari, ayniBinaGruplari, paraTransferFiltresi, telegramDevilFiltresi, ikisiBirdenFiltresi]);

  const disaAktarimListesi = useMemo(() => {
    return tamFiltreliListe.filter(v => !v.isSilinmis);
  }, [tamFiltreliListe]);

  const toggleSilDurumu = (siraNo) => {
    setVeriListesi(eskiListe => eskiListe.map(v => v["Sıra Numarası"] === siraNo ? { ...v, isSilinmis: !v.isSilinmis } : v));
  };

  const handleExcelYukle = (e) => {
    const dosya = e.target.files[0];
    if (!dosya) return;
    setYukleniyor(true);
    setIslemMesaji("Excel dosyası okunuyor…");

    const reader = new FileReader();
    reader.onload = (event) => {
      try {
        const data = new Uint8Array(event.target.result);
        const workbook = XLSX.read(data, { type: "array" });
        const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
        const jsonData = XLSX.utils.sheet_to_json(firstSheet, { defval: "", raw: false });

        if (jsonData.length === 0) {
          alert("Excel dosyası boş.");
          setYukleniyor(false);
          setIslemMesaji("");
          return;
        }

        const keys = Object.keys(jsonData[0]);
        const tcknKey = keys.find(k => k.match(/TCKN|TC K|KİMLİK/i));

        if (!tcknKey) {
          alert("Excel'de TCKN başlığı bulunamadı! Lütfen TCKN, TC KİMLİK NO veya TCKN/YKN gibi bir başlık kullanın.");
          setYukleniyor(false);
          setIslemMesaji("");
          return;
        }

        // Ham veriyi sakla, modalı aç — otomatik güncelleme yapma
        setOkunanExcelVerisi(jsonData);
        setExcelGuncelleKolonlar({ gsm: true, adres: true, dogumTarihi: true, dogumYeri: true, medeniHali: true });
        setExcelGuncelleYontem("uzerineYaz");
        setExcelGuncelleModal(true);
      } catch (err) {
        console.error(err);
        alert("Excel dosyası okunurken hata oluştu: " + err.message);
      } finally {
        setYukleniyor(false);
        setIslemMesaji("");
        if (excelGuncelleInputRef.current) excelGuncelleInputRef.current.value = null;
      }
    };
    reader.onerror = () => {
      alert("Dosya okunurken hata oluştu.");
      setYukleniyor(false);
      setIslemMesaji("");
    };
    reader.readAsArrayBuffer(dosya);
  };

  // TCKN/YKN değerini normalize eder.
  // "Muhammed Emin ADAM (TCKN: 17315844700)" → "17315844700"
  // "17315844700.0" → "17315844700"
  // "17315844700"   → "17315844700"
  const tcknNormalize = (ham) => {
    if (ham === undefined || ham === null) return "";
    let s = ham.toString().trim();
    // "... (TCKN: 12345678901)" veya "... TCKN: 12345678901" formatı
    const tcknEtiketli = s.match(/TCKN[:/\s]+(\d{10,11})/i);
    if (tcknEtiketli) return tcknEtiketli[1];
    // İçinde 10-11 haneli bağımsız sayı varsa onu al (YKN 10, TCKN 11 hane)
    const sayiBlok = s.match(/\b(\d{10,11})\b/);
    if (sayiBlok) return sayiBlok[1];
    // Sayısal ondalık format: "17315844700.0"
    if (s.includes(".")) {
      const sayi = parseFloat(s);
      if (!isNaN(sayi)) s = Math.round(sayi).toString();
    }
    return s;
  };

  const excelGuncelleUygula = () => {
    const hicbirSec = !excelGuncelleKolonlar.gsm && !excelGuncelleKolonlar.adres
      && !excelGuncelleKolonlar.dogumTarihi && !excelGuncelleKolonlar.dogumYeri
      && !excelGuncelleKolonlar.medeniHali;
    if (hicbirSec) {
      alert("Lütfen güncellenecek en az bir alan seçin.");
      return;
    }

    const jsonData = okunanExcelVerisi;
    const keys = Object.keys(jsonData[0] || {});
    const tcknKey = keys.find(k => k.match(/TCKN|TC K|KİMLİK|YKN/i));
    const gsmKey  = keys.find(k => k.match(/GSM|TELEFON|TEL/i));

    // Adres kolonunu bul: önce "toplu sorgu adresi" kolonuna bak
    const adresKey =
      keys.find(k => k.match(/toplu\s*sorgu\s*adres/i)) ||
      keys.find(k => k.match(/ADRES|MERNİS|İKAMET/i));

    // Doğum tarihi kolonu
    const dogumTarihiKey = keys.find(k => k.match(/do[gğ]um\s*tar/i));
    // Doğum yeri kolonu
    const dogumYeriKey = keys.find(k => k.match(/do[gğ]um\s*yer/i));
    // Medeni Hali kolonu
    const medeniHaliKey = keys.find(k => k.match(/medeni\s*hal/i));

    if (!tcknKey) {
      alert("Excel'de TCKN başlığı bulunamadı!");
      return;
    }

    let guncellenenSayi = 0;

    setVeriListesi(eskiListe => {
      const yeniListe = eskiListe.map(kisi => ({ ...kisi }));

      jsonData.forEach(row => {
        const hamTckn = row[tcknKey];
        if (hamTckn === undefined || hamTckn === null) return;
        const tcknVal = tcknNormalize(hamTckn);
        if (!tcknVal) return;

        const gsmVal         = gsmKey         && row[gsmKey]         ? row[gsmKey].toString().trim()         : null;
        const adresVal       = adresKey       && row[adresKey]       ? row[adresKey].toString().trim()       : null;
        let dogumTarihiVal = dogumTarihiKey && row[dogumTarihiKey] ? standartTarih(row[dogumTarihiKey].toString().trim()) : null;
        const dogumYeriVal   = dogumYeriKey   && row[dogumYeriKey]   ? row[dogumYeriKey].toString().trim()   : null;
        const medeniHaliVal  = medeniHaliKey  && row[medeniHaliKey]  ? row[medeniHaliKey].toString().trim()  : null;

        yeniListe.forEach(kisi => {
          if (tcknNormalize(kisi["TCKN/YKN"]) !== tcknVal) return;
          let degisti = false;

          if (excelGuncelleKolonlar.gsm && gsmVal) {
            if (excelGuncelleYontem === "uzerineYaz") {
              kisi["GSM NO"] = gsmVal;
            } else {
              const eskiGsm = (kisi["GSM NO"] || "").toString().trim();
              kisi["GSM NO"] = eskiGsm && eskiGsm !== gsmVal
                ? `${eskiGsm} / ${gsmVal}`
                : gsmVal;
            }
            degisti = true;
          }

          if (excelGuncelleKolonlar.adres && adresVal) {
            if (excelGuncelleYontem === "uzerineYaz") {
              kisi["Mernis Adresi"] = adresVal;
            } else {
              const eskiAdres = (kisi["Mernis Adresi"] || "").toString().trim();
              kisi["Mernis Adresi"] = eskiAdres && eskiAdres !== adresVal
                ? `${eskiAdres} / ${adresVal}`
                : adresVal;
            }
            degisti = true;
          }

          if (excelGuncelleKolonlar.dogumTarihi && dogumTarihiVal) {
            if (excelGuncelleYontem === "uzerineYaz") {
              kisi["Doğum Tarihi"] = dogumTarihiVal;
              // Yaşı da güncelle
              const hesaplananYas = yasHesapla(dogumTarihiVal);
              if (hesaplananYas) kisi["Yaş"] = hesaplananYas;
            } else {
              const eskiDt = (kisi["Doğum Tarihi"] || "").toString().trim();
              kisi["Doğum Tarihi"] = eskiDt && eskiDt !== dogumTarihiVal
                ? `${eskiDt} / ${dogumTarihiVal}`
                : dogumTarihiVal;
            }
            degisti = true;
          }

          if (excelGuncelleKolonlar.dogumYeri && dogumYeriVal) {
            if (excelGuncelleYontem === "uzerineYaz") {
              kisi["Doğum Yeri"] = toTitleCase(dogumYeriVal);
            } else {
              const eskiDy = (kisi["Doğum Yeri"] || "").toString().trim();
              kisi["Doğum Yeri"] = eskiDy && eskiDy !== toTitleCase(dogumYeriVal)
                ? `${eskiDy} / ${toTitleCase(dogumYeriVal)}`
                : toTitleCase(dogumYeriVal);
            }
            degisti = true;
          }

          if (excelGuncelleKolonlar.medeniHali && medeniHaliVal) {
            if (excelGuncelleYontem === "uzerineYaz") {
              kisi["Medeni Hali"] = toTitleCase(medeniHaliVal);
            } else {
              const eskiMh = (kisi["Medeni Hali"] || "").toString().trim();
              kisi["Medeni Hali"] = eskiMh && eskiMh !== toTitleCase(medeniHaliVal)
                ? `${eskiMh} / ${toTitleCase(medeniHaliVal)}`
                : toTitleCase(medeniHaliVal);
            }
            degisti = true;
          }

          if (degisti) guncellenenSayi++;
        });
      });

      return yeniListe;
    });

    setExcelGuncelleModal(false);
    setOkunanExcelVerisi([]);
    setTimeout(() => {
      alert(`İşlem tamamlandı! ${guncellenenSayi} adet eşleşen kaydın seçili alanları güncellendi.`);
    }, 50);
  };




  const mukerrerRenkHaritasi = useMemo(() => {
    const map = {};
    const renkler = ["#ffebee", "#e3f2fd", "#e8f5e9", "#fff3e0", "#f3e5f5", "#e0f7fa", "#fce4ec", "#f0f4c3", "#e8eaf6", "#fff9c4"];
    let renkIndex = 0;
    
    veriListesi.forEach(kisi => {
      if (kisi.isDuplicate && kisi["TCKN/YKN"]) {
        const tckn = kisi["TCKN/YKN"];
        if (!map[tckn]) {
          map[tckn] = renkler[renkIndex % renkler.length];
          renkIndex++;
        }
      }
    });
    return map;
  }, [veriListesi]);

  const ilIstatistikleri = useMemo(() => {
    if (disaAktarimListesi.length === 0 || disaAktarimListesi[0].Bilgi) return [];
    const counts = {};
    disaAktarimListesi.forEach(kisi => {
      let il = kisi["Mernis İl"];
      if (!il || il === "Veri Bulunamadı" || il.trim() === "") il = "Belirsiz";
      counts[il] = (counts[il] || 0) + 1;
    });
    
    const list = Object.entries(counts).map(([il, sayi]) => ({ il, sayi }));
    if (istatistikSiralama === "sayi") {
      list.sort((a, b) => b.sayi - a.sayi || a.il.localeCompare(b.il, 'tr-TR'));
    } else {
      list.sort((a, b) => a.il.localeCompare(b.il, 'tr-TR'));
    }
    return list;
  }, [disaAktarimListesi, istatistikSiralama]);

  const handleDosyaYukle = (e) => {
    const dosya = e.target.files[0];
    if (!dosya) return;
    setSecilenDosya(dosya);
    setYukleniyor(true);
    setVeriListesi([]);
    setSeciliIl(null);
    setSeciliRenkler([]);
    setAdresFiltresiAcik(false);
    setBinaFiltresiAcik(false);
    setGsmFiltresiAcik(false);
    setParaTransferFiltresi(false);
    setTelegramDevilFiltresi(false);
    setIkisiBirdenFiltresi(false);

    const reader = new FileReader();
    reader.onload = async (event) => {
      try {
        const arrayBuffer = event.target.result;
        // Word dosyasından metni çıkar
        const result = await mammoth.extractRawText({ arrayBuffer });
        const text = result.value;

        // Kişi bloklarını bul (Örn: "1. YASİN BEKDEMİR (TCKN: 18311768724)")
        // Sadece başlık gibi görünen (devamında yazı olmayan, satır sonunda biten) TCKN ve YKN'leri yakalar.
        const personRegex = /(?:^|\n)([^\n(]+?)\((TCKN|YKN):\s*(\d{11})\)\s*(?:\n|$)/g;
        const matches = [...text.matchAll(personRegex)];
        
        // Renk tespiti ve Fotoğraf çekimi için arka planda ZIP içinden okuma yapalım
        let xmlText = "";
        let stylesXml = "";
        let relMap = {};
        let loadedImages = {};
        let tcknImages = {};
        
        try {
          const zip = await JSZip.loadAsync(dosya);
          xmlText = await zip.file("word/document.xml").async("text");
          if (zip.file("word/styles.xml")) {
            stylesXml = await zip.file("word/styles.xml").async("text");
          }
          if (zip.file("word/_rels/document.xml.rels")) {
             const relsXml = await zip.file("word/_rels/document.xml.rels").async("text");
             const relMatches = [...relsXml.matchAll(/Id="([^"]+)".*?Target="([^"]+)"/g)];
             relMatches.forEach(m => relMap[m[1]] = m[2]);
          }

          let currentSearchIndex = 0;
          for (let i = 0; i < matches.length; i++) {
            const tckn = matches[i][3];
            let startIndex = xmlText.indexOf(tckn, currentSearchIndex);
            if (startIndex === -1) startIndex = currentSearchIndex;
            
            let endIndex = xmlText.length;
            if (i + 1 < matches.length) {
               const nextTckn = matches[i+1][3];
               endIndex = xmlText.indexOf(nextTckn, startIndex);
               if (endIndex === -1) endIndex = xmlText.length;
            }
            
            const blockXml = xmlText.substring(startIndex, endIndex);
            const drawingBlocks = [...blockXml.matchAll(/<w:drawing>[\s\S]*?<\/w:drawing>|<v:shape[\s\S]*?(?:<\/v:shape>|\/>)/g)];
            
            let bestRId = null;
            let bestRatioDiff = 999;

            for (const d of drawingBlocks) {
               const blockStr = d[0];
               const embedMatch = blockStr.match(/r:embed="([^"]+)"/) || blockStr.match(/r:id="([^"]+)"/);
               if (!embedMatch) continue;
               
               let width = 0;
               let height = 0;
               
               const extentMatch = blockStr.match(/cx="(\d+)"\s*cy="(\d+)"/);
               if (extentMatch) {
                  width = parseInt(extentMatch[1], 10);
                  height = parseInt(extentMatch[2], 10);
               } else {
                  const wMatch = blockStr.match(/width:\s*([\d.]+)(pt|px|in|cm|mm)/i);
                  const hMatch = blockStr.match(/height:\s*([\d.]+)(pt|px|in|cm|mm)/i);
                  if (wMatch && hMatch) {
                     width = parseFloat(wMatch[1]);
                     height = parseFloat(hMatch[1]);
                  }
               }
               
               if (width > 0 && height > 0) {
                  // Boyutları cm cinsine çevirip kontrol edelim
                  let widthCm = 0;
                  let heightCm = 0;
                  if (extentMatch) {
                     widthCm = width / 360000;
                     heightCm = height / 360000;
                  } else {
                     const convertToCm = (val, unit) => {
                         unit = unit.toLowerCase();
                         if (unit === "cm") return val;
                         if (unit === "mm") return val / 10;
                         if (unit === "in") return val * 2.54;
                         if (unit === "pt") return val * 0.03527;
                         if (unit === "px") return val * 0.026458;
                         return val;
                     };
                     widthCm = convertToCm(width, extentMatch ? "emu" : (blockStr.match(/width:\s*([\d.]+)(pt|px|in|cm|mm)/i)?.[2] || "cm"));
                     heightCm = convertToCm(height, extentMatch ? "emu" : (blockStr.match(/height:\s*([\d.]+)(pt|px|in|cm|mm)/i)?.[2] || "cm"));
                  }

                  // Eğer resim çok büyükse (belge sayfası, ekran görüntüsü vs.) vesikalık olamaz, yoksayalım
                  if (widthCm > 10 || heightCm > 12) {
                     continue;
                  }

                  const ratio = width / height;
                  // Vesikalık için ideal en/boy oranı ~0.75 (3:4) veya ~0.8
                  // Banka tablolarının en/boy oranı çok geniş (genelde > 2.0) olur.
                  let ratioDiff = Math.abs(ratio - 0.75);
                  
                  // Kullanıcının belirttiği "bütün resimler metinlerin sağında" kuralı
                  let isRight = blockStr.includes("right</wp:align>") || 
                                blockStr.includes('align="right"') || 
                                blockStr.includes('align:right') ||
                                blockStr.includes('position="right"');
                                
                  if (isRight) {
                     ratioDiff -= 2.0; // Sağa hizalı resimlere devasa öncelik
                  } else if (blockStr.includes("<wp:anchor") || blockStr.includes("position:absolute") || blockStr.includes("z-index")) {
                     ratioDiff -= 0.2; // Metnin üstünde/yanında yüzen (floating) resimlere küçük öncelik
                  }
                  
                  // Çok küçük resimlere (ikon, logo vs) ceza verelim ki vesikalık yerine onları seçmesin
                  if (widthCm < 1.5 || heightCm < 1.5) {
                     ratioDiff += 0.5;
                  }
                  
                  if (ratioDiff < bestRatioDiff) {
                     bestRatioDiff = ratioDiff;
                     bestRId = embedMatch[1];
                  }
               } else if (!bestRId) {
                  bestRId = embedMatch[1];
               }
            }

            if (!bestRId) {
               const embeds = [...blockXml.matchAll(/r:embed="([^"]+)"/g)];
               const ids = [...blockXml.matchAll(/r:id="([^"]+)"/g)];
               if (embeds.length > 0) bestRId = embeds[0][1];
               else if (ids.length > 0) bestRId = ids[0][1];
            }

            if (bestRId) {
               const targetPath = relMap[bestRId];
               if (targetPath) {
                 let finalPath = targetPath;
                 if (finalPath.startsWith("/")) finalPath = finalPath.substring(1);
                 if (!finalPath.startsWith("word/")) finalPath = "word/" + finalPath;
                 
                 if (!loadedImages[finalPath]) {
                    const imgFile = zip.file(finalPath);
                    if (imgFile) {
                       const uint8 = await imgFile.async("uint8array");
                       let hash = 0;
                       for (let k = 0; k < uint8.length; k+=50) {
                         hash = ((hash << 5) - hash) + uint8[k];
                         hash = hash & hash; 
                       }
                       const blob = new Blob([uint8]);
                       const dataUrl = await new Promise(res => {
                          const r = new FileReader();
                          r.onload = () => res(r.result);
                          r.readAsDataURL(blob);
                       });
                       loadedImages[finalPath] = { dataUrl, hash };
                    }
                 }
                 if (loadedImages[finalPath]) {
                    tcknImages[tckn] = loadedImages[finalPath];
                 }
               }
            }
            currentSearchIndex = endIndex;
          }
        } catch (e) {
          console.error("Renk okuması için JSZip hatası:", e);
        }

        const xmlParagraflar = xmlText ? xmlText.split("</w:p>") : [];
        
        // Stilleri ayrıştırıp hangi stilin hangi renge sahip olduğunu haritalayalım
        const stilRenkleri = {};
        if (stylesXml) {
          const styles = stylesXml.split("</w:style>");
          for (let s of styles) {
            const styleIdMatch = s.match(/<w:style[^>]*w:styleId="([^"]+)"/);
            if (styleIdMatch) {
              const styleId = styleIdMatch[1];
              const colorMatch = s.match(/<w:color\s+[^>]*w:val="([^"]+)"/);
              if (colorMatch) {
                stilRenkleri[styleId] = colorMatch[1].toUpperCase();
              }
            }
          }
        }

        const veriler = [];
        const gorulenTcknler = new Set();
        const tcknSayilari = {};
        
        for (let i = 0; i < matches.length; i++) {
           const tckn = matches[i][3];
           tcknSayilari[tckn] = (tcknSayilari[tckn] || 0) + 1;
        }

        for (let i = 0; i < matches.length; i++) {
          const match = matches[i];
          const adSoyadHam = match[1].trim(); 
          const kimlikTuru = match[2];
          const tckn = match[3];
          
          const isDuplicate = tcknSayilari[tckn] > 1;
          let isExtraDuplicate = false;
          
          if (gorulenTcknler.has(tckn)) {
            isExtraDuplicate = true;
          } else {
            gorulenTcknler.add(tckn);
          }
          
          const adSoyad = formatAdSoyad(adSoyadHam.replace(/^\d+[\.\-\)]?\s*/, "").trim());
          const adSoyadTcknFull = `${adSoyad} (${kimlikTuru}: ${tckn})`;

          // Yazı Rengi Bulma (XML ve Stiller içinden)
          let yaziRengi = "Siyah (Varsayılan)";
          for (let p of xmlParagraflar) {
            const temizMetin = p.replace(/<[^>]+>/g, "");
            if (temizMetin.includes(tckn)) {
              let foundHex = null;

              // 1. Önce doğrudan (inline) metne uygulanmış bir renk var mı bak:
              const inlineColorMatch = [...p.matchAll(/<w:color\s+[^>]*w:val="([^"]+)"/g)];
              if (inlineColorMatch.length > 0) {
                foundHex = inlineColorMatch[inlineColorMatch.length - 1][1].toUpperCase();
              } else {
                // 2. Inline renk yoksa, paragrafın seçili olan stiline (Örn: Başlık 1) bak:
                const pStyleMatch = p.match(/<w:pStyle\s+[^>]*w:val="([^"]+)"/);
                if (pStyleMatch && stilRenkleri[pStyleMatch[1]]) {
                  foundHex = stilRenkleri[pStyleMatch[1]];
                } else {
                  // 3. Belki run level (harf bazlı) bir stili vardır:
                  const rStyleMatch = p.match(/<w:rStyle\s+[^>]*w:val="([^"]+)"/);
                  if (rStyleMatch && stilRenkleri[rStyleMatch[1]]) {
                    foundHex = stilRenkleri[rStyleMatch[1]];
                  }
                }
              }

              if (foundHex) {
                const hex = foundHex;
                if (hex === "FF0000" || hex === "C00000" || hex === "ED1C24" || hex === "RED") { yaziRengi = "Kırmızı"; }
                else if (hex === "0000FF" || hex === "0070C0" || hex === "4472C4" || hex === "BLUE") { yaziRengi = "Mavi"; }
                else if (hex === "00B050" || hex === "00FF00" || hex === "008000" || hex === "GREEN") { yaziRengi = "Yeşil"; }
                else if (hex !== "AUTO" && hex !== "000000" && hex !== "BLACK") { yaziRengi = `#${hex}`; }
              }
              
              if (yaziRengi !== "Siyah (Varsayılan)") {
                break;
              }
            }
          }

          const startIndex = match.index;
          const endIndex = i + 1 < matches.length ? matches[i + 1].index : text.length;
          let personBlock = text.substring(startIndex, endIndex);

          // Eğer bu son kişiyse, raporun genel değerlendirme, sonuç gibi ortak footer kısımlarını keselim.
          // Aksi takdirde, footer içindeki "Telegram", "Para Transferi" gibi ibareler son kişiye aitmiş gibi algılanır.
          if (i + 1 === matches.length) {
              const footerRegex = /\n(SONUÇ|KANAAT|KANAAT VE SONUÇ|GENEL DEĞERLENDİRME|DEĞERLENDİRME|NETİCE|NETİCE VE KANAAT|ARZ EDERİM|HUKUKİ DEĞERLENDİRME|İNCELEME SONUCU|SONUÇ VE KANAAT)\s*\n/i;
              const footerMatch = personBlock.match(footerRegex);
              if (footerMatch) {
                  personBlock = personBlock.substring(0, footerMatch.index);
              } else {
                  // İkinci bir güvenlik: Belgedeki kişi listesi (profiller) bittikten sonra,
                  // rapor genellikle tekrar 1. kişiye dönerek "Ele geçirilen materyaller" vb. bir bölüme başlar.
                  // Eğer son kişinin metni içinde 1. kişinin adı (örn: Sertan) tekrar geçiyorsa metni oradan kesmeliyiz.
                  const firstPersonName = matches[0][1].trim();
                  if (firstPersonName.length > 3) {
                      const offset = 150; // Hemen ilk satırlardaki geçişleri atlamak için
                      if (personBlock.length > offset) {
                          const firstPersonIndex = personBlock.indexOf(firstPersonName, offset);
                          if (firstPersonIndex !== -1) {
                              const cutIndex = personBlock.lastIndexOf("\n", firstPersonIndex);
                              personBlock = personBlock.substring(0, cutIndex !== -1 ? cutIndex : firstPersonIndex);
                          }
                      }
                  }
              }
          }

          // Para transferi tablosu tespiti: blok içinde tablo başlığı veya işlem ibareleri var mı?
          // mammoth metni satır satır gider; tablo hücreleri de sıralı metin olarak gelir.
          const PARA_KEYWORDS = [
            /para\s+transfer/i,
            /havale/i,
            /eft\b/i,
            /TR\d{24}/,
            /G[OÖoö]NDER[Iİıi]C[Iİıi][_\s]HESAP/i,
            /G[OÖoö]NDER[Iİıi]C[Iİıi][_\s]VKN[_\s]TCKN/i,
            /G[OÖoö]NDER[Iİıi]C[Iİıi][_\s]AD[Iİıi][_\s]SOYAD[Iİıi]/i,
            /HESAP[_\s]SAH[Iİıi]B[Iİıi][_\s]AD[Iİıi][_\s]SOYAD[Iİıi]/i,
            /HESAP[_\s]SAH[Iİıi]B[Iİıi][_\s]TCKN/i,
            /[Iİıi][SŞşs]LEM[_\s]TAR[Iİıi]H[Iİıi]/i,
            /[Iİıi][SŞşs]LEM[_\s]TUTAR[Iİıi]/i,
            /AL[Iİıi]C[Iİıi][_\s]HESAP/i
          ];
          const hasParaTransfer = PARA_KEYWORDS.some(rx => rx.test(personBlock));

          // Telegram / Devil ibaresi tespiti
          const TELEGRAM_DEVIL_KEYWORDS = [
            /telegram/i,
            /\bdevil\b/i,
            /t\.me\//i,
            /telegram\s+hesab/i,
            /telegram\s+kullan/i
          ];
          let hasTelegramDevil = false;
          const sentences = personBlock.split(/[.\n;]/);
          for (const sentence of sentences) {
             if (TELEGRAM_DEVIL_KEYWORDS.some(rx => rx.test(sentence))) {
                 const s = sentence.toLowerCase();
                 // Cümle olumsuz ise (Örn: Telegram hesabı bulunmamaktadır) yoksay
                 if (s.includes("bulunma") || s.includes("rastlan") || s.match(/\byok\b/) || s.includes("yoktur") || s.includes("olmadı") || s.includes("görülme") || s.includes("tespit edilme")) {
                     continue;
                 }
                 hasTelegramDevil = sentence.trim().substring(0, 30) + "...";
                 break;
             }
          }

          const mernisMatch = personBlock.match(/Mernis adresinin\s+(.*?)\s+olduğu/is);
          let hamMernis = mernisMatch ? mernisMatch[1].replace(/\s+/g, " ").trim() : "Veri Bulunamadı";
          
          let il = "";
          let ilce = "";
          let mernisAdresi = hamMernis;

          if (hamMernis !== "Veri Bulunamadı") {
            const sayiliAdresMatch = hamMernis.match(/(.*?)\s+sayılı\s+adres/i);
            if (sayiliAdresMatch) {
              hamMernis = sayiliAdresMatch[1].trim();
            }

            const lastSlashIndex = hamMernis.lastIndexOf("/");
            if (lastSlashIndex !== -1) {
               let part1 = hamMernis.substring(0, lastSlashIndex).trim(); 
               let part2 = hamMernis.substring(lastSlashIndex + 1).trim(); 
               
               let ilceKismi = part1;
               let adresKismi = "";
               
               let matchSondan = part1.match(/(.*?(?:No|Kapı|Daire|Blok|Kat)\s*[:.]?\s*[a-zA-Z0-9/-]+)\s+([a-zA-ZÇĞİÖŞÜçğıöşü\s]+)$/i);
               if (matchSondan) {
                   adresKismi = matchSondan[1].trim();
                   ilceKismi = matchSondan[2].trim();
               } else {
                   matchSondan = part1.match(/(.*?\d+[^a-zA-ZÇĞİÖŞÜçğıöşü]*)([a-zA-ZÇĞİÖŞÜçğıöşü\s]+)$/);
                   if (matchSondan) {
                       adresKismi = matchSondan[1].trim();
                       ilceKismi = matchSondan[2].trim();
                   }
               }
               
               il = part2.toLocaleUpperCase('tr-TR');
               ilce = toTitleCase(ilceKismi);
               
               mernisAdresi = `${toTitleCase(adresKismi)} ${ilce}/${il}`.trim();
            } else {
               mernisAdresi = toTitleCase(hamMernis);
            }
          }

          let sgkKaydi = "Veri Bulunamadı";
          const sgkAnaMatch = personBlock.match(/SGK\b(.*?)(olma|bulunma|yok|yer ald|anlaşıl|görülm|tespit)/is);
          if (sgkAnaMatch) {
            const icerik = sgkAnaMatch[1];
            const bitisKelimesi = sgkAnaMatch[2].toLowerCase();

            if (bitisKelimesi.includes("olma") || bitisKelimesi.includes("bulunma") || bitisKelimesi.includes("yok")) {
              sgkKaydi = "SGK kaydının olmadığı";
            } else {
              let temiz = icerik
                .replace(/^(?:\s*)(?:bilgisinde|kaydında|kayıtlarında|kayıtlarına\s+göre)?[,:\s]*/i, "")
                .replace(/(?:ibaresinin|ibaresi|meslek bilgisinin|bilgisinin|şeklinde|kaydının)\s*$/i, "")
                .replace(/\s+/g, " ")
                .trim();
              
              if (temiz) {
                sgkKaydi = toTitleCase(temiz);
              }
            }
          }

          let dogumTarihi = "Veri Bulunamadı";
          let yas = "Veri Bulunamadı";
          let orijinalDogumTarihiStr = null;

          const dogumRegex = /(\d{1,2}[./-]\d{1,2}[./-]\d{2,4})[^\d]*?doğumlu/i;
          const dogumMatch = personBlock.match(dogumRegex);
          if (dogumMatch) {
            orijinalDogumTarihiStr = dogumMatch[1];
            dogumTarihi = standartTarih(orijinalDogumTarihiStr);
            const hesaplananYas = yasHesapla(dogumTarihi);
            if (hesaplananYas) yas = hesaplananYas;
          }

          let gsmNo = "Veri Bulunamadı";
          const gsmIndex = personBlock.search(/\bGSM\b/i);
          if (gsmIndex !== -1) {
            const textAfterGsm = personBlock.substring(Math.max(0, gsmIndex - 5));
            const phoneRegex = /(?:\+?90\s*)?(?:0\s*)?5(?:\s*\d){9}/g;
            let match;
            const validMatches = [];
            while ((match = phoneRegex.exec(textAfterGsm)) !== null) {
              const matchedStr = match[0];
              const startIndex = match.index;
              const endIndex = phoneRegex.lastIndex;

              let isPrecededByDigit = false;
              for (let j = startIndex - 1; j >= 0; j--) {
                const char = textAfterGsm[j];
                if (/\d/.test(char)) { isPrecededByDigit = true; break; }
                if (char !== ' ') { break; } 
              }

              let isFollowedByDigit = false;
              for (let j = endIndex; j < textAfterGsm.length; j++) {
                const char = textAfterGsm[j];
                if (/\d/.test(char)) { isFollowedByDigit = true; break; }
                if (char !== ' ') { break; }
              }

              if (!isPrecededByDigit && !isFollowedByDigit) {
                validMatches.push(matchedStr);
              }
            }

            if (validMatches.length > 0) {
              const cleanedNumbers = validMatches.map(m => {
                let nums = m.replace(/\D/g, '');
                if (nums.length === 12 && nums.startsWith("905")) nums = "0" + nums.substring(2);
                else if (nums.length === 10 && nums.startsWith("5")) nums = "0" + nums;
                return nums;
              });
              const uniqueNumbers = [...new Set(cleanedNumbers)];
              gsmNo = uniqueNumbers.join(", ");
            }
          }

          let fotoData = null;
          let fotoHash = null;
          if (tcknImages[tckn]) {
             fotoData = tcknImages[tckn].dataUrl;
             fotoHash = tcknImages[tckn].hash;
          }

          let sucKaydi = "Veri Bulunamadı";
          const sucCümleRegex = /(?:^|\.|\n|;|:)\s*([^\.\n;:]*(?:suç kayd|adli sicil|sabıka)[^\.\n;:]*(?:bulunduğu|olmadığı|yoktur|tespit|görül|anlaşıl|olduğu|mevcut)[^\.\n;:]*)/i;
          const sucMatch = personBlock.match(sucCümleRegex);
          if (sucMatch) {
             sucKaydi = sucMatch[1].trim();
          } else {
             const fallback = personBlock.match(/(?:^|\.|\n|;|:)\s*([^\.\n;:]*(?:suç kayd|adli sicil|sabıka)[^\.\n;:]*)/i);
             if (fallback) {
                sucKaydi = fallback[1].trim();
             }
          }
          if (sucKaydi !== "Veri Bulunamadı") {
             sucKaydi = sucKaydi.replace(/^(şahsın|şüpheli|şüphelinin|isimli şahsın)\s+/i, "");
             if (sucKaydi.length > 0) {
                 sucKaydi = sucKaydi.charAt(0).toUpperCase() + sucKaydi.slice(1);
             }
          }

          veriler.push({
            "Sıra Numarası": i + 1,
            "Fotoğraf": fotoData,
            "Yazı Rengi": yaziRengi,
            "Ad Soyad TCKN/YKN": adSoyadTcknFull,
            "Ad Soyad": adSoyad,
            "TCKN/YKN": tckn,
            "Doğum Tarihi": dogumTarihi,
            "Yaş": yas,
            "Mernis Adresi": mernisAdresi,
            "Mernis İl": il,
            "Mernis İlçe": ilce,
            "SGK Kaydı": sgkKaydi,
            "Suç Kaydı": sucKaydi,
            "GSM NO": gsmNo,
            hasParaTransfer,
            hasTelegramDevil,
            isDuplicate: isDuplicate,
            isExtraDuplicate: isExtraDuplicate,
            "Ham Metin": personBlock,
            "Orijinal Doğum Tarihi": orijinalDogumTarihiStr
          });
        }

        // Fotoğraf mükerrer kontrolü
        const hashCounts = {};
        veriler.forEach(k => {
           if (k["FotoHash"]) {
              hashCounts[k["FotoHash"]] = (hashCounts[k["FotoHash"]] || 0) + 1;
           }
        });
        veriler.forEach(k => {
           if (k["FotoHash"] && hashCounts[k["FotoHash"]] > 1) {
              k["isFotoDuplicate"] = true;
           }
        });

        // Telefon numarası mükerrer kontrolü
        const gsmCounts = {};
        veriler.forEach(k => {
           if (k["GSM NO"] && k["GSM NO"] !== "Veri Bulunamadı") {
              const numbers = k["GSM NO"].split(",").map(n => n.trim());
              numbers.forEach(n => {
                 gsmCounts[n] = (gsmCounts[n] || 0) + 1;
              });
           }
        });
        veriler.forEach(k => {
           if (k["GSM NO"] && k["GSM NO"] !== "Veri Bulunamadı") {
              const numbers = k["GSM NO"].split(",").map(n => n.trim());
              const duplicateGsms = numbers.filter(n => gsmCounts[n] > 1);
              if (duplicateGsms.length > 0) {
                 k["isGsmDuplicate"] = true;
                 k["duplicateGsms"] = duplicateGsms;
              }
           }
        });

        if (veriler.length === 0) {
          setVeriListesi([{ "Bilgi": "Belirtilen şablona uygun (Sıra No. Ad Soyad (TCKN: X)) kişi bulunamadı." }]);
        } else {
          setVeriListesi(veriler);
        }
      } catch (hata) {
        console.error("Mammoth hatası (Muhtemelen HTML/Eski DOC formatı):", hata);
        
        try {
          const decoder = new TextDecoder("windows-1254");
          const rawText = decoder.decode(arrayBuffer);
          
          let cleanText = rawText.replace(/<style[^>]*>.*?<\/style>/gis, " ")
                                 .replace(/<script[^>]*>.*?<\/script>/gis, " ")
                                 .replace(/<[^>]+>/g, " \n ")
                                 .replace(/&nbsp;/g, " ");
                                 
          let veriler = [];
          const gorulenTcknler = new Set();

          // 1. Standart Liste Formatını Ara
          const fallbackPersonRegex = /([a-zA-ZçğıöşüÇĞİÖŞÜ\s]{3,40}?)\s*\((TCKN|YKN):\s*(\d{11})\)/gi;
          let matches = [...cleanText.matchAll(fallbackPersonRegex)];
          
          if (matches.length > 0) {
             for (const match of matches) {
                const tckn = match[3];
                if (gorulenTcknler.has(tckn)) continue;
                gorulenTcknler.add(tckn);
                const adSoyad = formatAdSoyad(match[1].replace(/^\d+[\.\-\)]?\s*/, "").trim());
                veriler.push({
                   "Ad Soyad": adSoyad,
                   "TCKN / YKN": tckn,
                   "GSM NO": "Veri Bulunamadı",
                   "Mernis Adresi": "Veri Bulunamadı",
                   "Renk Durumu": "Siyah (Varsayılan)",
                   "İl": "",
                   "İlçe": ""
                });
             }
          } else {
             // 2. Kişi Kartı Özel Formatını Ara
             const tcknMatch = cleanText.match(/(?:TC\s*Kimlik\s*No|T\.C\.\s*Kimlik\s*No|TCKN)[\s:.\-]*(\d{11})/i);
             const adMatch = cleanText.match(/(?:Adı|Ad)[\s:.\-]*([a-zA-ZçğıöşüÇĞİÖŞÜ]+)/i);
             const soyadMatch = cleanText.match(/(?:Soyadı|Soyad)[\s:.\-]*([a-zA-ZçğıöşüÇĞİÖŞÜ]+)/i);
             
             if (tcknMatch && (adMatch || soyadMatch)) {
                const tckn = tcknMatch[1];
                const ad = adMatch ? adMatch[1].trim() : "";
                const soyad = soyadMatch ? soyadMatch[1].trim() : "";
                const adSoyad = formatAdSoyad(`${ad} ${soyad}`.trim());
                
                // Varsa Mernis ve GSM yakalamaya çalışalım
                const gsmMatch = cleanText.match(/0\s*5\d{2}\s*\d{3}\s*\d{2}\s*\d{2}/);
                const mernisMatch = cleanText.match(/Mernis adresinin\s+(.*?)\s+olduğu/is);
                const hamMernis = mernisMatch ? mernisMatch[1].replace(/\s+/g, " ").trim() : "Veri Bulunamadı";

                veriler.push({
                   "Ad Soyad": adSoyad,
                   "TCKN / YKN": tckn,
                   "GSM NO": gsmMatch ? gsmMatch[0].replace(/\s+/g, "") : "Veri Bulunamadı",
                   "Mernis Adresi": hamMernis,
                   "Renk Durumu": "Siyah (Varsayılan)",
                   "İl": "",
                   "İlçe": ""
                });
             }
          }

          if (veriler.length > 0) {
             setVeriListesi(veriler);
          } else {
             alert("Dosya okunurken bir hata oluştu veya desteklenmeyen format. Lütfen geçerli bir DOCX belgesi seçin.");
          }
        } catch (fbErr) {
          console.error("Fallback ayrıştırma başarısız:", fbErr);
          alert("Dosya okunurken bir hata oluştu. Lütfen geçerli bir Word belgesi (DOCX) seçin.");
        }
      } finally {
        setYukleniyor(false);
      }
    };
    reader.onerror = () => {
      alert("Dosya okuma hatası!");
      setYukleniyor(false);
    };
    reader.readAsArrayBuffer(dosya);
  };

  const excelOlarakIndir = async () => {
    if (disaAktarimListesi.length === 0 || disaAktarimListesi[0].Bilgi) {
      alert("İndirilecek veri bulunamadı.");
      return;
    }

    try {
      setYukleniyor(true);
      const excelData = disaAktarimListesi.map(({ "Sıra Numarası": _siraNo, "Ham Metin": _, isDuplicate: __, isExtraDuplicate: ___, "Orijinal Doğum Tarihi": ____, isSilinmis: _____, hasParaTransfer, hasTelegramDevil, "Fotoğraf": _f, "FotoHash": _fh, isFotoDuplicate: _fd, isGsmDuplicate: _gd, duplicateGsms: _dgs, ...rest }, index) => ({
        "Sıra Numarası": index + 1,
        "Fotoğraf": _f,
        ...rest,
        "Para Transferi": hasParaTransfer ? "Var" : "Yok",
        "Telegram Yazışması": hasTelegramDevil ? "Var" : "Yok",
      }));
      const excelBuffer = await excelBufferOlustur(excelData, "Çekilen Veriler");
      const blob = new Blob([excelBuffer], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
      const link = document.createElement("a");
      link.href = URL.createObjectURL(blob);
      link.download = "Word_Cekilen_Veriler.xlsx";
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);
      setTimeout(() => URL.revokeObjectURL(link.href), 1000);
    } catch(err) {
      console.error(err);
      alert("Excel oluşturulurken hata: " + err.message);
    } finally {
      setYukleniyor(false);
    }
  };

  const illereGoreExcelIndir = async () => {
    if (disaAktarimListesi.length === 0 || disaAktarimListesi[0].Bilgi) {
      alert("İndirilecek veri bulunamadı.");
      return;
    }

    try {
      setYukleniyor(true);
      setIslemMesaji("Excel dosyaları hazırlanıyor ve paketleniyor…");

      const zip = new JSZip();
      
      const ilGruplari = {};
      disaAktarimListesi.forEach(kisi => {
        let il = kisi["Mernis İl"];
        if (!il || il === "Veri Bulunamadı" || il.trim() === "") il = "Belirsiz";
        if (!ilGruplari[il]) ilGruplari[il] = [];
        ilGruplari[il].push(kisi);
      });

      for (const [ilAdi, kisiler] of Object.entries(ilGruplari)) {
        const excelData = kisiler.map((k, index) => ({
          "Sıra Numarası": index + 1,
          "Fotoğraf": k["Fotoğraf"],
          "Ad Soyad": k["Ad Soyad"],
          "TCKN/YKN": k["TCKN/YKN"],
          "Mernis Adresi": k["Mernis Adresi"],
          "Mernis İl": k["Mernis İl"],
          "Mernis İlçe": k["Mernis İlçe"]
        }));

        const excelBuffer = await excelBufferOlustur(excelData, ilAdi);
        const dosyaAdi = `${ilAdi}_${kisiler.length}_Kisi.xlsx`;
        zip.file(dosyaAdi, excelBuffer);
      }

      const zipBlob = await zip.generateAsync({
        type: "blob",
        compression: "DEFLATE",
        compressionOptions: { level: 1 }
      });

      const link = document.createElement("a");
      link.href = URL.createObjectURL(zipBlob);
      link.download = `Illere_Gore_Adresler_Excel_${disaAktarimListesi.length}_Kisi.zip`;
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);
      setTimeout(() => URL.revokeObjectURL(link.href), 1000);

    } catch (hata) {
      console.error(hata);
      alert("Excel dosyaları oluşturulurken hata meydana geldi: " + hata.message);
    } finally {
      setYukleniyor(false);
      setIslemMesaji("");
    }
  };

  const wordOlarakIndir = async (ayriAyri = false) => {
    if (disaAktarimListesi.length === 0 || disaAktarimListesi[0].Bilgi) {
      alert("İndirilecek veri bulunamadı.");
      return;
    }
    if (!secilenDosya) {
      alert("Lütfen önce bir dosya yükleyin.");
      return;
    }

    try {
      setYukleniyor(true);
      setIslemMesaji("Word dosyası okunuyor…");
      const anaZip = ayriAyri ? null : new JSZip();
      const { sablonDosyalar, headerNodes, iller, sonSectPrNode, xmlDocTemplate, serializer } =
        await wordKaynakVerisiniOku(secilenDosya, veriListesi, disaAktarimListesi, mukerrerBireDusur);

      const siraliIller = illerSirala(iller, "sayi");

      for (let idx = 0; idx < siraliIller.length; idx++) {
        const [ilAdi, kisiNodelariListesi] = siraliIller[idx];
        setIslemMesaji(`${idx + 1}/${siraliIller.length}: ${ilAdi} hazırlanıyor…`);

        const ilXmlDoc = xmlDocTemplate.cloneNode(true);
        const ilBody = ilXmlDoc.getElementsByTagName("w:body")[0];

        for (const node of headerNodes) {
          ilBody.appendChild(ilXmlDoc.importNode(node, true));
        }

        kisiBloklariniGovdeyeEkle(ilBody, ilXmlDoc, kisiNodelariListesi, disaAktarimListesi);

        if (sonSectPrNode) {
          ilBody.appendChild(ilXmlDoc.importNode(sonSectPrNode, true));
        }

        const yeniDocXmlStr = serializer.serializeToString(ilXmlDoc).replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, "");
        const ilBlob = await docxBlobUret(sablonDosyalar, yeniDocXmlStr);
        const dosyaAdi = `${ilAdi}_Rapor_${kisiNodelariListesi.length}_Kisi.docx`;

        if (ayriAyri) {
          const link = document.createElement("a");
          link.href = URL.createObjectURL(ilBlob);
          link.download = dosyaAdi;
          document.body.appendChild(link);
          link.click();
          document.body.removeChild(link);
          setTimeout(() => URL.revokeObjectURL(link.href), 1000);
          await beklet(300);
        } else {
          anaZip.file(dosyaAdi, ilBlob, { compression: "STORE" });
        }

        await beklet();
      }

      if (!ayriAyri) {
        setIslemMesaji("ZIP dosyası paketleniyor…");
        const zipBlob = await anaZip.generateAsync({
          type: "blob",
          streamFiles: true,
          compression: "DEFLATE",
          compressionOptions: { level: 1 }
        });
        const link = document.createElement("a");
        link.href = URL.createObjectURL(zipBlob);
        link.download = `Illere_Gore_Word_Raporlari_${disaAktarimListesi.length}_Kisi.zip`;
        document.body.appendChild(link);
        link.click();
        document.body.removeChild(link);
      }
    } catch (hata) {
      console.error(hata);
      const bellekHatasi = /array buffer allocation failed|out of memory|memory/i.test(hata.message || "");
      alert(
        bellekHatasi
          ? "Bellek yetersiz — dosya çok büyük. «Tek Word İndir» veya «Ayrı Ayrı İndir» seçeneğini deneyin; yaş filtresiyle kişi sayısını azaltmak da yardımcı olur."
          : "Word dosyaları oluşturulurken hata meydana geldi: " + hata.message
      );
    } finally {
      setYukleniyor(false);
      setIslemMesaji("");
    }
  };

  const handleSunumModalAc = () => {
    if (disaAktarimListesi.length === 0 || disaAktarimListesi[0].Bilgi) {
      alert("Gösterilecek veri yok.");
      return;
    }
    const sample = disaAktarimListesi[0];
    const excludeKeys = ["Sıra Numarası", "Fotoğraf", "Yazı Rengi", "Ad Soyad TCKN/YKN", "Ham Metin", "isDuplicate", "isExtraDuplicate", "isFotoDuplicate", "isGsmDuplicate", "duplicateGsms", "hasParaTransfer", "hasTelegramDevil", "Orijinal Doğum Tarihi", "isSilinmis"];
    
    const initialCols = {};
    Object.keys(sample).forEach(k => {
       if (!excludeKeys.includes(k)) initialCols[k] = true;
    });
    initialCols["Para Transferi"] = true;
    initialCols["Telegram Yazışması"] = true;

    setSunumKolonlar(initialCols);
    setSunumModalAcik(true);
  };

  const sunumOlustur = async () => {
    setYukleniyor(true);
    setIslemMesaji("Sunum hazırlanıyor...");
    try {
      const pres = new PptxGenJS();
      pres.layout = "LAYOUT_16x9";
      pres.author = "Siber Operasyon";

      // 1. Genel Anlatım Slaytı
      const slideGiris = pres.addSlide();
      slideGiris.background = { color: "1e293b" }; // Koyu mavi arka plan
      slideGiris.addText("Genel Bilgilendirme", {
        x: 1, y: 1, w: "80%", h: 1, fontSize: 36, color: "ffffff", bold: true, align: "center", fill: { color: "3b82f6" }, shape: pres.ShapeType.rect, shadow: { type: "outer", color: "000000", blur: 3 }
      });
      slideGiris.addText(sunumGirisMetni, {
        x: 1.5, y: 3, w: "70%", h: 3, fontSize: 24, color: "f1f5f9", align: "center", valign: "middle"
      });

      // 1.5. İl İstatistikleri Slaytı
      if (ilIstatistikleri && ilIstatistikleri.length > 0) {
        const gecerliSahislar = disaAktarimListesi.filter(k => !k.Bilgi);
        const toplamSahis = gecerliSahislar.length;
        const toplamIl = ilIstatistikleri.length;
        
        let slideIstatistik = pres.addSlide();
        
        const cizBaslikVeOzet = (sl) => {
           sl.background = { color: "ffffff" };
           sl.addShape(pres.ShapeType.rect, { x: 0, y: 0, w: "100%", h: 0.8, fill: { color: "1e293b" } });
           sl.addText("İl İstatistikleri Özeti", { x: 0.5, y: 0.1, w: "90%", h: 0.6, fontSize: 28, color: "ffffff", bold: true, valign: "middle" });
           
           sl.addShape(pres.ShapeType.roundRect, { x: 0.5, y: 1.0, w: 9.0, h: 0.5, fill: { color: "e0f2fe" }, line: { color: "bae6fd", width: 1 }, rectRadius: 0.1 });
           sl.addText(`Toplam İl: ${toplamIl}    |    Toplam Şahıs: ${toplamSahis}`, {
              x: 0.5, y: 1.0, w: 9.0, h: 0.5, fontSize: 16, color: "0369a1", bold: true, align: "center", valign: "middle"
           });
        };
        
        cizBaslikVeOzet(slideIstatistik);
        
        // Tüm illeri tek sayfaya sığdırmak için dinamik hesaplama
        let cols = 5;
        if (toplamIl > 30) cols = 6;
        if (toplamIl > 48) cols = 7;
        if (toplamIl > 63) cols = 8;
        
        let rows = Math.ceil(toplamIl / cols);
        let maxH = 3.6; // Yüksekliği 5.4'e kadar kullanabiliriz (1.8 + 3.6 = 5.4)
        
        let gapX = 0.08;
        let gapY = 0.1;
        
        let badgeW = (9.0 - (cols - 1) * gapX) / cols;
        let badgeH = Math.min(0.4, (maxH - (rows - 1) * gapY) / rows);
        
        const startX = 0.5;
        const startY = 1.75;
        
        let currX = startX;
        let currY = startY;

        ilIstatistikleri.forEach((item) => {
           // auto-page kaldırıldı, çünkü dinamik olarak hepsini tek sayfaya sığdırıyoruz.

           slideIstatistik.addShape(pres.ShapeType.roundRect, {
              x: currX, y: currY, w: badgeW, h: badgeH,
              fill: { color: "f1f5f9" },
              rectRadius: 0.2
           });

           let fontSizeIl = badgeH < 0.3 ? 9 : 11;
           slideIstatistik.addText(item.il, {
              x: currX + 0.05, y: currY, w: badgeW - 0.4, h: badgeH,
              fontSize: fontSizeIl, color: "334155", bold: true, valign: "middle"
           });

           // Çift hanelilerin sığması için yuvarlağın genişliğini açıp hap (pill) şekline veya büyük daireye getiriyoruz
           let circleH = Math.max(badgeH * 0.75, 0.25);
           let circleW = Math.max(circleH, 0.35); // Genişlik minimum 0.35 olsun ki 2 hane rahat sığsın
           
           const circleX = currX + badgeW - circleW - 0.05;
           const circleY = currY + (badgeH - circleH) / 2;
           
           slideIstatistik.addShape(pres.ShapeType.ellipse, {
              x: circleX, y: circleY, w: circleW, h: circleH,
              fill: { color: "1e40af" }
           });
           
           let fontSizeSayi = badgeH < 0.3 ? 9 : 11;
           slideIstatistik.addText(String(item.sayi), {
              x: circleX, y: circleY, w: circleW, h: circleH,
              fontSize: fontSizeSayi, color: "ffffff", bold: true, align: "center", valign: "middle", margin: 0, wrap: false
           });

           currX += badgeW + gapX;
           if (currX + badgeW > 9.6) {
              currX = startX;
              currY += badgeH + gapY;
           }
        });
      }

      // 2. Kişi Slaytları
      const excludeKeys = ["Sıra Numarası", "Fotoğraf", "Yazı Rengi", "Ad Soyad TCKN/YKN", "Ham Metin", "isDuplicate", "isExtraDuplicate", "isFotoDuplicate", "isGsmDuplicate", "duplicateGsms", "hasParaTransfer", "hasTelegramDevil", "Orijinal Doğum Tarihi", "isSilinmis"];

      let profilIndex = 1;
      for (const kisi of disaAktarimListesi) {
        if (kisi.Bilgi) continue;
        
        const slide = pres.addSlide();
        slide.background = { color: "f2f2f2" };
        
        // Üst Başlık
        slide.addText(`ŞÜPHELİ PROFİLİ-${profilIndex}`, { 
           x: 0, y: 0.1, w: "100%", h: 0.5, fontSize: 32, color: "cc0000", bold: true, align: "center", fontFace: "Times New Roman"
        });
        
        let subtitleParts = [];
        if (kisi.hasTelegramDevil) subtitleParts.push("Telegram Yazışması");
        if (kisi.hasParaTransfer) subtitleParts.push("Para Transferi");
        let subtitle = subtitleParts.length > 0 ? subtitleParts.join(" ve ") + " Yapan" : "Genel Profil";

        slide.addText(subtitle, { 
           x: 0, y: 0.6, w: "100%", h: 0.5, fontSize: 24, color: "1a3a8b", align: "center", fontFace: "Times New Roman"
        });

        // Fotoğraf Ekleme
        if (kisi["Fotoğraf"] && kisi["Fotoğraf"].includes("base64,")) {
          slide.addShape(pres.ShapeType.rect, { x: 0.5, y: 1.3, w: 3.0, h: 4.0, fill: { color: "ffffff" }, line: { color: "000000", width: 4 } });
          slide.addImage({ data: kisi["Fotoğraf"], x: 0.5, y: 1.3, w: 3.0, h: 4.0, sizing: { type: "contain", w: 3.0, h: 4.0 } });
        } else {
          slide.addShape(pres.ShapeType.rect, { x: 0.5, y: 1.3, w: 3.0, h: 4.0, fill: { color: "e2e8f0" }, line: { color: "000000", width: 4 } });
          slide.addText("FOTOĞRAF\nYOK", { x: 0.5, y: 1.3, w: 3.0, h: 4.0, fontSize: 16, color: "94a3b8", align: "center", valign: "middle", bold: true });
        }

        // Bilgileri Ekleme
        let tableRows = [];
        Object.keys(sunumKolonlar).forEach(key => {
          if (sunumKolonlar[key]) {
            let value = kisi[key];
            if (key === "Para Transferi") {
              value = kisi.hasParaTransfer ? "Var" : null;
            } else if (key === "Telegram Yazışması") {
              value = kisi.hasTelegramDevil ? (typeof kisi.hasTelegramDevil === 'string' ? `Var (${kisi.hasTelegramDevil})` : "Var") : null;
            }

            if (value) {
              let displayValue = String(value);
              if (key === "Yaş") {
                 displayValue = displayValue.replace(/yaş/gi, "").trim();
              }
              tableRows.push([
                { text: key, options: { bold: true, color: "1e293b", fill: "f2f5f9", fontFace: "Arial", valign: "middle" } },
                { text: displayValue, options: { color: "334155", fill: "ffffff", fontFace: "Arial", valign: "middle" } }
              ]);
            }
          }
        });

        if (tableRows.length > 0) {
          slide.addTable(tableRows, {
            x: 3.8, y: 1.3, w: 5.8, h: 4.0,
            colW: [1.6, 4.2],
            border: { type: "solid", color: "cccccc", pt: 1 },
            fontSize: 12,
            valign: "middle",
            margin: [0.03, 0.05, 0.03, 0.05]
          });
        }
        
        profilIndex++;
      }

      await pres.writeFile({ fileName: "Sahis_Sunumu.pptx" });
      setSunumModalAcik(false);
    } catch (err) {
      console.error(err);
      alert("Sunum oluşturulurken hata: " + err.message);
    } finally {
      setYukleniyor(false);
      setIslemMesaji("");
    }
  };

  const handleKisiKartiAc = () => {
     if (disaAktarimListesi.length === 0 || disaAktarimListesi[0].Bilgi) {
        alert("Gösterilecek veri yok.");
        return;
     }
     
     const sample = disaAktarimListesi[0];
     const excludeKeys = ["Sıra Numarası", "Fotoğraf", "Yazı Rengi", "Ad Soyad TCKN/YKN", "Ham Metin", "isDuplicate", "isExtraDuplicate", "isFotoDuplicate", "isGsmDuplicate", "duplicateGsms", "hasParaTransfer", "hasTelegramDevil", "Orijinal Doğum Tarihi", "isSilinmis"];
     
     const initialCols = {};
     Object.keys(sample).forEach(k => {
        if (!excludeKeys.includes(k)) {
           initialCols[k] = true;
        }
     });
     initialCols["Para Transferi"] = true;
     initialCols["Telegram Yazışması"] = true;

     setKisiKartiKolonlar(initialCols);
     setKisiKartiModalAcik(true);
  };

  const kisiKartiExcelIndir = async () => {
    try {
      setYukleniyor(true);
      const workbook = new ExcelJS.Workbook();
      const worksheet = workbook.addWorksheet("Kişi Kartları");

      worksheet.columns = [
        { header: 'Sıra', key: 'sira', width: 5 },
        { header: 'Fotoğraf', key: 'foto', width: 18 },
        { header: 'Bilgi', key: 'bilgi', width: 25 },
        { header: 'Değer', key: 'deger', width: 60 }
      ];

      const seciliAnahtarlar = Object.keys(kisiKartiKolonlar).filter(k => kisiKartiKolonlar[k]);
      let currentRowIndex = 2; // header is 1

      for (let i = 0; i < disaAktarimListesi.length; i++) {
        const kisi = disaAktarimListesi[i];
        const numRows = seciliAnahtarlar.length || 1;
        
        const startRow = currentRowIndex;
        const endRow = currentRowIndex + numRows - 1;

        // Populate labels and values
        for (let j = 0; j < seciliAnahtarlar.length; j++) {
           const key = seciliAnahtarlar[j];
           let val = kisi[key];
           if (key === "Para Transferi") val = kisi.hasParaTransfer ? "Var" : "Yok";
           if (key === "Telegram Yazışması") val = kisi.hasTelegramDevil ? "Var" : "Yok";
           
           const row = worksheet.getRow(startRow + j);
           row.getCell(3).value = key;
           row.getCell(4).value = val !== undefined && val !== null ? String(val) : "";
           
           row.getCell(3).font = { bold: false };
           row.getCell(4).font = { bold: true };
           
           row.getCell(3).alignment = { vertical: 'middle', wrapText: true };
           row.getCell(4).alignment = { vertical: 'middle', wrapText: true };
           
           row.getCell(3).border = {
              top: { style: 'thin' }, left: { style: 'thin' }, bottom: { style: 'thin' }, right: { style: 'thin' }
           };
           row.getCell(4).border = {
              top: { style: 'thin' }, left: { style: 'thin' }, bottom: { style: 'thin' }, right: { style: 'thin' }
           };
           
           row.height = 20;
        }

        // Merge Sira
        worksheet.mergeCells(`A${startRow}:A${endRow}`);
        const cellA = worksheet.getCell(`A${startRow}`);
        cellA.value = i + 1;
        cellA.alignment = { vertical: 'middle', horizontal: 'center' };
        cellA.font = { bold: true, size: 16 };
        cellA.border = { top: { style: 'double' }, left: { style: 'double' }, bottom: { style: 'double' }, right: { style: 'thin' } };

        // Merge Foto
        worksheet.mergeCells(`B${startRow}:B${endRow}`);
        const cellB = worksheet.getCell(`B${startRow}`);
        cellB.alignment = { vertical: 'middle', horizontal: 'center' };
        cellB.border = { top: { style: 'double' }, left: { style: 'thin' }, bottom: { style: 'double' }, right: { style: 'thin' } };

        // Double border for outer edges of C and D
        for (let j = startRow; j <= endRow; j++) {
           worksheet.getCell(`C${j}`).border = {
              ...worksheet.getCell(`C${j}`).border,
              top: j === startRow ? { style: 'double' } : { style: 'thin' },
              bottom: j === endRow ? { style: 'double' } : { style: 'thin' }
           };
           worksheet.getCell(`D${j}`).border = {
              ...worksheet.getCell(`D${j}`).border,
              top: j === startRow ? { style: 'double' } : { style: 'thin' },
              bottom: j === endRow ? { style: 'double' } : { style: 'thin' },
              right: { style: 'double' }
           };
        }

        if (kisi["Fotoğraf"] && kisi["Fotoğraf"].includes("base64,")) {
          const base64Data = kisi["Fotoğraf"].split(',')[1];
          let extension = "jpeg";
          if (kisi["Fotoğraf"].includes("image/png")) extension = "png";
          
          const imageId = workbook.addImage({
            base64: base64Data,
            extension: extension,
          });

          worksheet.addImage(imageId, {
            tl: { col: 1.1, row: startRow - 1 + 0.1 },
            ext: { width: 100, height: 130 }
          });
        }

        currentRowIndex += numRows;
      }

      const buffer = await workbook.xlsx.writeBuffer();
      const blob = new Blob([buffer], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
      const link = document.createElement("a");
      link.href = URL.createObjectURL(blob);
      link.download = "Kisi_Kartlari.xlsx";
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);

    } catch (err) {
      console.error(err);
      alert("Excel Kart oluşturulurken hata: " + err.message);
    } finally {
      setYukleniyor(false);
      setKisiKartiModalAcik(false);
    }
  };

  const kisiKartiWordIndir = async () => {
    try {
      setYukleniyor(true);
      const seciliAnahtarlar = Object.keys(kisiKartiKolonlar).filter(k => kisiKartiKolonlar[k]);
      
      const tableRows = [];

      for (let i = 0; i < disaAktarimListesi.length; i++) {
        const kisi = disaAktarimListesi[i];
        
        const innerRows = [];
        for (let j = 0; j < seciliAnahtarlar.length; j++) {
           const key = seciliAnahtarlar[j];
           let val = kisi[key];
           if (key === "Para Transferi") val = kisi.hasParaTransfer ? "Var" : "Yok";
           if (key === "Telegram Yazışması") val = kisi.hasTelegramDevil ? "Var" : "Yok";
           
           const cleanXmlStr = (str) => {
              if (str === null || str === undefined) return "";
              return String(str).replace(/[\x00-\x08\x0B-\x0C\x0E-\x1F\x7F-\x9F]/g, " ").trim();
           };
           
           const safeKey = cleanXmlStr(key);
           const safeVal = cleanXmlStr(val);

           innerRows.push(
              new TableRow({
                 children: [
                    new TableCell({
                       children: [new Paragraph({ text: safeKey })],
                       width: { size: 3000, type: WidthType.DXA },
                       borders: { 
                          top: { style: BorderStyle.SINGLE, size: 4, color: "auto" }, 
                          bottom: { style: BorderStyle.SINGLE, size: 4, color: "auto" }, 
                          left: { style: BorderStyle.SINGLE, size: 4, color: "auto" }, 
                          right: { style: BorderStyle.SINGLE, size: 4, color: "auto" } 
                       }
                    }),
                    new TableCell({
                       children: [new Paragraph({ children: [new TextRun({ text: safeVal, bold: true })] })],
                       width: { size: 7000, type: WidthType.DXA },
                       borders: { 
                          top: { style: BorderStyle.SINGLE, size: 4, color: "auto" }, 
                          bottom: { style: BorderStyle.SINGLE, size: 4, color: "auto" }, 
                          left: { style: BorderStyle.SINGLE, size: 4, color: "auto" }, 
                          right: { style: BorderStyle.SINGLE, size: 4, color: "auto" } 
                       }
                    })
                 ]
              })
           );
        }
        
        const infoTable = new Table({
           rows: innerRows,
           width: { size: 7500, type: WidthType.DXA }
        });

        let imageCellContent = [];
        if (kisi["Fotoğraf"] && kisi["Fotoğraf"].includes("base64,")) {
           const base64Data = kisi["Fotoğraf"].split(',')[1];
           const byteString = atob(base64Data);
           const ab = new ArrayBuffer(byteString.length);
           const ia = new Uint8Array(ab);
           for (let k = 0; k < byteString.length; k++) {
              ia[k] = byteString.charCodeAt(k);
           }
           
           imageCellContent.push(new Paragraph({
              children: [
                 new ImageRun({
                    data: ia,
                    transformation: { width: 100, height: 130 }
                 })
              ],
              alignment: AlignmentType.CENTER
           }));
        } else {
           imageCellContent.push(new Paragraph({ text: "" }));
        }

        tableRows.push(
           new TableRow({
              children: [
                 new TableCell({
                    children: [new Paragraph({ children: [new TextRun({ text: String(i + 1), bold: true, size: 32 })], alignment: AlignmentType.CENTER })],
                    verticalAlign: VerticalAlign.CENTER,
                    width: { size: 500, type: WidthType.DXA },
                    borders: { 
                        top: { style: BorderStyle.SINGLE, size: 4, color: "auto" }, 
                        bottom: { style: BorderStyle.SINGLE, size: 4, color: "auto" }, 
                        left: { style: BorderStyle.SINGLE, size: 4, color: "auto" }, 
                        right: { style: BorderStyle.SINGLE, size: 4, color: "auto" } 
                    }
                 }),
                 new TableCell({
                    children: imageCellContent,
                    verticalAlign: VerticalAlign.CENTER,
                    width: { size: 2000, type: WidthType.DXA },
                    borders: { 
                        top: { style: BorderStyle.SINGLE, size: 4, color: "auto" }, 
                        bottom: { style: BorderStyle.SINGLE, size: 4, color: "auto" }, 
                        left: { style: BorderStyle.SINGLE, size: 4, color: "auto" }, 
                        right: { style: BorderStyle.SINGLE, size: 4, color: "auto" } 
                    }
                 }),
                 new TableCell({
                    children: [infoTable],
                    verticalAlign: VerticalAlign.CENTER,
                    width: { size: 7500, type: WidthType.DXA },
                    borders: { 
                        top: { style: BorderStyle.SINGLE, size: 4, color: "auto" }, 
                        bottom: { style: BorderStyle.SINGLE, size: 4, color: "auto" }, 
                        left: { style: BorderStyle.SINGLE, size: 4, color: "auto" }, 
                        right: { style: BorderStyle.SINGLE, size: 4, color: "auto" } 
                    },
                    margins: { top: 0, bottom: 0, left: 0, right: 0 }
                 })
              ]
           })
        );
      }

      const doc = new Document({
         sections: [{
            properties: {},
            children: [
               new Table({
                  rows: tableRows,
                  width: { size: 10000, type: WidthType.DXA }
               }),
               new Paragraph({ text: "" })
            ]
         }]
      });

      const blob = await Packer.toBlob(doc);
      const link = document.createElement("a");
      link.href = URL.createObjectURL(blob);
      link.download = "Kisi_Kartlari.docx";
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);

    } catch (err) {
      console.error(err);
      alert("Word Kart oluşturulurken hata: " + err.message);
    } finally {
      setYukleniyor(false);
      setKisiKartiModalAcik(false);
    }
  };

  const tekWordOlarakIndir = async () => {
    if (disaAktarimListesi.length === 0 || disaAktarimListesi[0].Bilgi) {
      alert("İndirilecek veri bulunamadı.");
      return;
    }
    if (!secilenDosya) {
      alert("Lütfen önce bir dosya yükleyin.");
      return;
    }

    try {
      setYukleniyor(true);
      setIslemMesaji("Word dosyası okunuyor…");
      const { sablonDosyalar, headerNodes, iller, personNodesList, sonSectPrNode, xmlDocTemplate, serializer } =
        await wordKaynakVerisiniOku(secilenDosya, veriListesi, disaAktarimListesi, mukerrerBireDusur);

      const belgeXmlDoc = xmlDocTemplate.cloneNode(true);
      const belgeBody = belgeXmlDoc.getElementsByTagName("w:body")[0];

      if (tekWordSiralama === "orijinal") {
        setIslemMesaji("Orijinal yapı korunarak Word dosyası oluşturuluyor…");

        const siraliIllerTabloIcin = illerSirala(iller, "alfabetik");
        if (siraliIllerTabloIcin.length > 0) {
          const toplamIl = siraliIllerTabloIcin.length;
          const toplamSupheli = disaAktarimListesi.length;
          
          const bilgiP = belgeXmlDoc.createElementNS(W_NS, "w:p");
          const bilgiPPr = belgeXmlDoc.createElementNS(W_NS, "w:pPr");
          const bilgiJc = belgeXmlDoc.createElementNS(W_NS, "w:jc");
          bilgiJc.setAttribute("w:val", "center");
          bilgiPPr.appendChild(bilgiJc);
          
          const bilgiSpacing = belgeXmlDoc.createElementNS(W_NS, "w:spacing");
          bilgiSpacing.setAttribute("w:after", "200");
          bilgiPPr.appendChild(bilgiSpacing);
          bilgiP.appendChild(bilgiPPr);

          const bilgiR = belgeXmlDoc.createElementNS(W_NS, "w:r");
          const bilgiRPr = belgeXmlDoc.createElementNS(W_NS, "w:rPr");
          bilgiRPr.appendChild(belgeXmlDoc.createElementNS(W_NS, "w:b"));
          const bilgiSz = belgeXmlDoc.createElementNS(W_NS, "w:sz");
          bilgiSz.setAttribute("w:val", "28"); 
          bilgiRPr.appendChild(bilgiSz);
          bilgiR.appendChild(bilgiRPr);

          const bilgiT = belgeXmlDoc.createElementNS(W_NS, "w:t");
          bilgiT.textContent = `TOPLAM ${toplamIl} İL, ${toplamSupheli} ŞÜPHELİ ŞAHIS`;
          bilgiR.appendChild(bilgiT);
          bilgiP.appendChild(bilgiR);

          belgeBody.appendChild(bilgiP);
          belgeBody.appendChild(ilOzetiTablosuOlustur(belgeXmlDoc, siraliIllerTabloIcin));

          const sayfaSonuP = belgeXmlDoc.createElementNS(W_NS, "w:p");
          const sayfaSonuR = belgeXmlDoc.createElementNS(W_NS, "w:r");
          const sayfaSonuBr = belgeXmlDoc.createElementNS(W_NS, "w:br");
          sayfaSonuBr.setAttribute("w:type", "page");
          sayfaSonuR.appendChild(sayfaSonuBr);
          sayfaSonuP.appendChild(sayfaSonuR);
          belgeBody.appendChild(sayfaSonuP);
        }

        for (const node of headerNodes) {
          belgeBody.appendChild(belgeXmlDoc.importNode(node, true));
        }

        kisiBloklariniGovdeyeEkle(belgeBody, belgeXmlDoc, personNodesList, disaAktarimListesi);

        if (sonSectPrNode) {
          belgeBody.appendChild(belgeXmlDoc.importNode(sonSectPrNode, true));
        }
      } else {
        const siraliIller = illerSirala(iller, tekWordSiralama);
        if (siraliIller.length === 0) {
          alert("Word belgesine eklenecek il verisi bulunamadı.");
          return;
        }

        setIslemMesaji("Belge içeriği birleştiriliyor…");

        const toplamIl = siraliIller.length;
        const toplamSupheli = disaAktarimListesi.length;
        
        const bilgiP = belgeXmlDoc.createElementNS(W_NS, "w:p");
        const bilgiPPr = belgeXmlDoc.createElementNS(W_NS, "w:pPr");
        const bilgiJc = belgeXmlDoc.createElementNS(W_NS, "w:jc");
        bilgiJc.setAttribute("w:val", "center");
        bilgiPPr.appendChild(bilgiJc);
        
        const bilgiSpacing = belgeXmlDoc.createElementNS(W_NS, "w:spacing");
        bilgiSpacing.setAttribute("w:after", "200");
        bilgiPPr.appendChild(bilgiSpacing);
        bilgiP.appendChild(bilgiPPr);

        const bilgiR = belgeXmlDoc.createElementNS(W_NS, "w:r");
        const bilgiRPr = belgeXmlDoc.createElementNS(W_NS, "w:rPr");
        bilgiRPr.appendChild(belgeXmlDoc.createElementNS(W_NS, "w:b"));
        const bilgiSz = belgeXmlDoc.createElementNS(W_NS, "w:sz");
        bilgiSz.setAttribute("w:val", "28"); 
        bilgiRPr.appendChild(bilgiSz);
        bilgiR.appendChild(bilgiRPr);

        const bilgiT = belgeXmlDoc.createElementNS(W_NS, "w:t");
        bilgiT.textContent = `TOPLAM ${toplamIl} İL, ${toplamSupheli} ŞÜPHELİ ŞAHIS`;
        bilgiR.appendChild(bilgiT);
        bilgiP.appendChild(bilgiR);

        belgeBody.appendChild(bilgiP);

        belgeBody.appendChild(ilOzetiTablosuOlustur(belgeXmlDoc, siraliIller));

        const sayfaSonuP = belgeXmlDoc.createElementNS(W_NS, "w:p");
        const sayfaSonuR = belgeXmlDoc.createElementNS(W_NS, "w:r");
        const sayfaSonuBr = belgeXmlDoc.createElementNS(W_NS, "w:br");
        sayfaSonuBr.setAttribute("w:type", "page");
        sayfaSonuR.appendChild(sayfaSonuBr);
        sayfaSonuP.appendChild(sayfaSonuR);
        belgeBody.appendChild(sayfaSonuP);

        for (const node of headerNodes) {
          belgeBody.appendChild(belgeXmlDoc.importNode(node, true));
        }

        for (let idx = 0; idx < siraliIller.length; idx++) {
          const [ilAdi, kisiNodelariListesi] = siraliIller[idx];
          setIslemMesaji(`${idx + 1}/${siraliIller.length}: ${ilAdi} ekleniyor…`);
          belgeBody.appendChild(ilBasligiParagrafiOlustur(belgeXmlDoc, ilAdi, kisiNodelariListesi.length));
          kisiBloklariniGovdeyeEkle(belgeBody, belgeXmlDoc, kisiNodelariListesi, disaAktarimListesi);
          if (idx % 5 === 4) await beklet();
        }

        if (sonSectPrNode) {
          belgeBody.appendChild(belgeXmlDoc.importNode(sonSectPrNode, true));
        }
      }

      setIslemMesaji("Word dosyası oluşturuluyor…");
      const yeniDocXmlStr = serializer.serializeToString(belgeXmlDoc).replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, "");
      await beklet();
      const blob = await docxBlobUret(sablonDosyalar, yeniDocXmlStr);
      const toplamKisi = disaAktarimListesi.length;
      const siralamaEtiketi = tekWordSiralama === "orijinal" ? "Orijinal_Sira" : tekWordSiralama === "alfabetik" ? "Alfabetik" : "Sayi";
      const link = document.createElement("a");
      link.href = URL.createObjectURL(blob);
      link.download = `Tum_Iller_Rapor_${toplamKisi}_Kisi_${siralamaEtiketi}.docx`;
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);
      setTimeout(() => URL.revokeObjectURL(link.href), 1000);
    } catch (hata) {
      console.error(hata);
      const bellekHatasi = /array buffer allocation failed|out of memory|memory/i.test(hata.message || "");
      alert(
        bellekHatasi
          ? "Bellek yetersiz — dosya çok büyük. Yaş filtresiyle kişi sayısını azaltın veya «Ayrı Ayrı İndir» seçeneğini deneyin."
          : "Tek Word belgesi oluşturulurken hata meydana geldi: " + hata.message
      );
    } finally {
      setYukleniyor(false);
      setIslemMesaji("");
    }
  };

  return (
    <>
    <section className="kart">
      <h2>Word'den Excel'e Aktarım</h2>
      <p className="bilgi">
        Lütfen dönüştürmek istediğiniz Word (.docx) dosyasını yükleyin. 
        Kişi blokları tespit edilerek istenen bilgiler (Mernis, SGK vb.) Excel'e aktarılır.
      </p>

      <div style={{ marginTop: "1.5rem", display: "flex", gap: "1rem", alignItems: "flex-end", flexWrap: "wrap", background: "#f8f9fa", padding: "15px", borderRadius: "8px", border: "1px solid #ddd" }}>
        <div>
          <label style={{ display: "block", fontSize: "0.85rem", marginBottom: "4px", fontWeight: "bold", color: "#444" }}>1. Word Dosyası Yükle</label>
          <input
            type="file"
            accept=".docx"
            onChange={handleDosyaYukle}
            disabled={yukleniyor}
          />
        </div>
        <div>
          <label style={{ display: "block", fontSize: "0.85rem", marginBottom: "4px", fontWeight: "bold", color: "#444" }}>2. Excel'den Adres/GSM Güncelle (İsteğe Bağlı)</label>
          <input
            ref={excelGuncelleInputRef}
            type="file"
            accept=".xlsx, .xls"
            onChange={handleExcelYukle}
            disabled={yukleniyor || veriListesi.length === 0 || (veriListesi.length > 0 && veriListesi[0].Bilgi != null)}
            title="Önce Word yükleyin, ardından eşleşme için Excel dosyası yükleyin."
          />
          <span style={{ display: "block", fontSize: "0.75rem", color: "#888", marginTop: "3px" }}>Yükleme sonrası hangi alanların güncelleneceğini seçmeniz istenecek.</span>
        </div>

        {/* Excel Güncelleme Onay Modalı */}
        {excelGuncelleModal && (
          <div style={{
            position: "fixed", inset: 0, zIndex: 9999,
            background: "rgba(0,0,0,0.45)",
            display: "flex", alignItems: "center", justifyContent: "center"
          }}>
            <div style={{
              background: "#fff", borderRadius: "12px", padding: "32px",
              minWidth: "360px", maxWidth: "480px", width: "90%",
              boxShadow: "0 8px 40px rgba(0,0,0,0.22)"
            }}>
              <h3 style={{ margin: "0 0 6px 0", fontSize: "1.1rem", color: "#1a237e" }}>Excel'den Veri Güncelle</h3>
              <p style={{ margin: "0 0 20px 0", fontSize: "0.85rem", color: "#555" }}>
                {okunanExcelVerisi.length} satır okundu. Aşağıdaki seçenekleri belirleyip "Uygula" butonuna basın.
              </p>

              <p style={{ fontWeight: "bold", fontSize: "0.88rem", marginBottom: "8px", color: "#333" }}>Hangi alanlar güncellensin?</p>
              <label style={{ display: "flex", alignItems: "center", gap: "8px", marginBottom: "8px", cursor: "pointer", fontSize: "0.9rem" }}>
                <input
                  type="checkbox"
                  checked={excelGuncelleKolonlar.gsm}
                  onChange={e => setExcelGuncelleKolonlar(prev => ({ ...prev, gsm: e.target.checked }))}
                  style={{ width: "16px", height: "16px" }}
                />
                GSM No
              </label>
              <label style={{ display: "flex", alignItems: "center", gap: "8px", marginBottom: "8px", cursor: "pointer", fontSize: "0.9rem" }}>
                <input
                  type="checkbox"
                  checked={excelGuncelleKolonlar.adres}
                  onChange={e => setExcelGuncelleKolonlar(prev => ({ ...prev, adres: e.target.checked }))}
                  style={{ width: "16px", height: "16px" }}
                />
                Mernis Adresi
              </label>
              <label style={{ display: "flex", alignItems: "center", gap: "8px", marginBottom: "8px", cursor: "pointer", fontSize: "0.9rem" }}>
                <input
                  type="checkbox"
                  checked={excelGuncelleKolonlar.dogumTarihi}
                  onChange={e => setExcelGuncelleKolonlar(prev => ({ ...prev, dogumTarihi: e.target.checked }))}
                  style={{ width: "16px", height: "16px" }}
                />
                Doğum Tarihi
              </label>
              <label style={{ display: "flex", alignItems: "center", gap: "8px", marginBottom: "8px", cursor: "pointer", fontSize: "0.9rem" }}>
                <input
                  type="checkbox"
                  checked={excelGuncelleKolonlar.dogumYeri}
                  onChange={e => setExcelGuncelleKolonlar(prev => ({ ...prev, dogumYeri: e.target.checked }))}
                  style={{ width: "16px", height: "16px" }}
                />
                Doğum Yeri
              </label>
              <label style={{ display: "flex", alignItems: "center", gap: "8px", marginBottom: "20px", cursor: "pointer", fontSize: "0.9rem" }}>
                <input
                  type="checkbox"
                  checked={excelGuncelleKolonlar.medeniHali}
                  onChange={e => setExcelGuncelleKolonlar(prev => ({ ...prev, medeniHali: e.target.checked }))}
                  style={{ width: "16px", height: "16px" }}
                />
                Medeni Hali
              </label>

              <p style={{ fontWeight: "bold", fontSize: "0.88rem", marginBottom: "8px", color: "#333" }}>Güncelleme yöntemi?</p>
              <label style={{ display: "flex", alignItems: "center", gap: "8px", marginBottom: "8px", cursor: "pointer", fontSize: "0.9rem" }}>
                <input
                  type="radio"
                  name="guncellemeYontemi"
                  value="uzerineYaz"
                  checked={excelGuncelleYontem === "uzerineYaz"}
                  onChange={() => setExcelGuncelleYontem("uzerineYaz")}
                  style={{ width: "16px", height: "16px" }}
                />
                <span>Mevcut verinin üzerine yaz <span style={{ color: "#e53935", fontSize: "0.8rem" }}>(varsayılan)</span></span>
              </label>
              <label style={{ display: "flex", alignItems: "center", gap: "8px", marginBottom: "24px", cursor: "pointer", fontSize: "0.9rem" }}>
                <input
                  type="radio"
                  name="guncellemeYontemi"
                  value="yaninaEkle"
                  checked={excelGuncelleYontem === "yaninaEkle"}
                  onChange={() => setExcelGuncelleYontem("yaninaEkle")}
                  style={{ width: "16px", height: "16px" }}
                />
                <span>Eski verinin yanına ekle <span style={{ color: "#555", fontSize: "0.8rem" }}>(eskiDeğer / yeniDeğer)</span></span>
              </label>

              <div style={{ display: "flex", gap: "12px", justifyContent: "flex-end" }}>
                <button
                  className="dugme"
                  style={{ background: "#e0e0e0", color: "#333" }}
                  onClick={() => {
                    setExcelGuncelleModal(false);
                    setOkunanExcelVerisi([]);
                    if (excelGuncelleInputRef.current) excelGuncelleInputRef.current.value = null;
                  }}
                >İptal</button>
                <button
                  className="dugme dugme--onay"
                  onClick={excelGuncelleUygula}
                >Uygula</button>
              </div>
            </div>
          </div>
        )}
      </div>

      <div style={{ marginTop: "1rem", display: "flex", gap: "1rem", alignItems: "center", flexWrap: "wrap" }}>
        <button
          className="dugme dugme--onay"
          onClick={excelOlarakIndir}
          disabled={disaAktarimListesi.length === 0 || disaAktarimListesi[0].Bilgi != null}
        >
          Excel Olarak İndir
        </button>
        <button
          className="dugme dugme--onay"
          style={{ background: "#217346" }}
          onClick={illereGoreExcelIndir}
          disabled={disaAktarimListesi.length === 0 || disaAktarimListesi[0].Bilgi != null}
        >
          İllere Göre Excel İndir (ZIP)
        </button>
        <button
          className="dugme dugme--onay"
          style={{ background: "#2b5797" }}
          onClick={() => wordOlarakIndir(false)}
          disabled={disaAktarimListesi.length === 0 || disaAktarimListesi[0].Bilgi != null}
        >
          İllere Göre Word İndir (ZIP)
        </button>
        <button
          className="dugme dugme--onay"
          style={{ background: "#d9534f" }}
          onClick={() => wordOlarakIndir(true)}
          disabled={disaAktarimListesi.length === 0 || disaAktarimListesi[0].Bilgi != null}
          title="Büyük dosyalarda Array Buffer bellek hatası alıyorsanız bu seçeneği kullanın."
        >
          Ayrı Ayrı İndir (Hata İçin)
        </button>
        <button
          className="dugme dugme--onay"
          style={{ background: "#f39c12", color: "#fff" }}
          onClick={handleKisiKartiAc}
          disabled={disaAktarimListesi.length === 0 || disaAktarimListesi[0].Bilgi != null}
        >
          Kişi Kartı Oluştur
        </button>
        <button
          className="dugme dugme--onay"
          style={{ background: "#8e44ad", color: "#fff" }}
          onClick={handleSunumModalAc}
          disabled={disaAktarimListesi.length === 0 || disaAktarimListesi[0].Bilgi != null}
        >
          Sunum Hazırla
        </button>
        <label style={{ display: "flex", alignItems: "center", gap: "8px", cursor: "pointer", marginLeft: "auto", fontSize: "0.95rem" }}>
          <input 
            type="checkbox" 
            checked={mukerrerBireDusur} 
            onChange={(e) => setMukerrerBireDusur(e.target.checked)} 
            style={{ width: "18px", height: "18px" }}
          />
          Word'de Mükerrerleri 1'e Düşür
        </label>
      </div>

      {kisiKartiModalAcik && (
        <div style={{
          position: "fixed", inset: 0, zIndex: 9999,
          background: "rgba(15, 23, 42, 0.6)", 
          backdropFilter: "blur(4px)",
          display: "flex", alignItems: "center", justifyContent: "center",
          padding: "20px"
        }}>
          <div style={{ 
             background: "#ffffff", padding: "32px", borderRadius: "16px", 
             maxWidth: "540px", width: "100%", maxHeight: "90vh", overflowY: "auto",
             boxShadow: "0 20px 25px -5px rgba(0, 0, 0, 0.1), 0 10px 10px -5px rgba(0, 0, 0, 0.04)",
             textAlign: "left"
          }}>
            <h3 style={{ marginTop: 0, marginBottom: "24px", fontSize: "1.5rem", color: "#1e293b", fontWeight: "600", borderBottom: "2px solid #f1f5f9", paddingBottom: "12px" }}>
              Kişi Kartı Oluştur
            </h3>
            
            <div style={{ marginBottom: "24px" }}>
              <label style={{ fontWeight: "600", display: "block", marginBottom: "12px", color: "#475569", fontSize: "0.95rem" }}>Çıktı Formatı</label>
              <div style={{ display: "flex", gap: "12px" }}>
                <label style={{ 
                   flex: 1, display: "flex", alignItems: "center", justifyContent: "center", gap: "8px", 
                   cursor: "pointer", padding: "12px", borderRadius: "10px", 
                   border: kisiKartiFormat === "word" ? "2px solid #3b82f6" : "2px solid #e2e8f0",
                   background: kisiKartiFormat === "word" ? "#eff6ff" : "#ffffff",
                   color: kisiKartiFormat === "word" ? "#1d4ed8" : "#64748b",
                   fontWeight: "600", transition: "all 0.2s"
                }}>
                  <input 
                    type="radio" 
                    name="kisiKartiFormat" 
                    value="word" 
                    checked={kisiKartiFormat === "word"} 
                    onChange={() => setKisiKartiFormat("word")} 
                    style={{ display: "none" }}
                  /> 
                  <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M4 4h16c1.1 0 2 .9 2 2v12c0 1.1-.9 2-2 2H4c-1.1 0-2-.9-2-2V6c0-1.1.9-2 2-2z"></path><polyline points="22,6 12,13 2,6"></polyline></svg>
                  Word Formatı
                </label>
                <label style={{ 
                   flex: 1, display: "flex", alignItems: "center", justifyContent: "center", gap: "8px", 
                   cursor: "pointer", padding: "12px", borderRadius: "10px", 
                   border: kisiKartiFormat === "excel" ? "2px solid #10b981" : "2px solid #e2e8f0",
                   background: kisiKartiFormat === "excel" ? "#ecfdf5" : "#ffffff",
                   color: kisiKartiFormat === "excel" ? "#047857" : "#64748b",
                   fontWeight: "600", transition: "all 0.2s"
                }}>
                  <input 
                    type="radio" 
                    name="kisiKartiFormat" 
                    value="excel" 
                    checked={kisiKartiFormat === "excel"} 
                    onChange={() => setKisiKartiFormat("excel")} 
                    style={{ display: "none" }}
                  /> 
                  <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"></path><polyline points="14 2 14 8 20 8"></polyline><line x1="8" y1="13" x2="16" y2="13"></line><line x1="8" y1="17" x2="16" y2="17"></line><polyline points="10 9 9 9 8 9"></polyline></svg>
                  Excel Formatı
                </label>
              </div>
            </div>

            <div style={{ marginBottom: "32px" }}>
               <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: "12px" }}>
                  <label style={{ fontWeight: "600", color: "#475569", fontSize: "0.95rem", margin: 0 }}>Dahil Edilecek Sütunlar</label>
                  <span style={{ fontSize: "0.8rem", color: "#94a3b8", fontWeight: "500" }}>İstemediğiniz alanları çıkarın</span>
               </div>
               
               <div style={{ 
                  display: "grid", gridTemplateColumns: "1fr 1fr", gap: "8px", 
                  background: "#f8fafc", padding: "16px", border: "1px solid #e2e8f0", borderRadius: "12px" 
               }}>
                  {Object.keys(kisiKartiKolonlar).map(key => (
                     <label key={key} style={{ 
                        display: "flex", alignItems: "center", gap: "10px", cursor: "pointer", 
                        fontSize: "0.9rem", color: "#334155", padding: "8px 10px", 
                        borderRadius: "8px", transition: "background 0.2s" 
                     }}
                     onMouseEnter={e => e.currentTarget.style.background = "#e2e8f0"}
                     onMouseLeave={e => e.currentTarget.style.background = "transparent"}
                     >
                        <input 
                           type="checkbox" 
                           checked={kisiKartiKolonlar[key]} 
                           onChange={(e) => setKisiKartiKolonlar(prev => ({ ...prev, [key]: e.target.checked }))}
                           style={{ width: "18px", height: "18px", accentColor: "#3b82f6", cursor: "pointer" }}
                        />
                        <span style={{ userSelect: "none", fontWeight: "500" }}>{key}</span>
                     </label>
                  ))}
               </div>
            </div>

            <div style={{ display: "flex", gap: "12px", justifyContent: "flex-end", borderTop: "2px solid #f1f5f9", paddingTop: "24px" }}>
               <button 
                  style={{ 
                     background: "transparent", color: "#64748b", border: "1px solid #cbd5e1", 
                     padding: "12px 24px", borderRadius: "10px", fontWeight: "600", cursor: "pointer",
                     transition: "all 0.2s"
                  }} 
                  onMouseEnter={e => { e.currentTarget.style.background = "#f1f5f9"; e.currentTarget.style.color = "#334155"; }}
                  onMouseLeave={e => { e.currentTarget.style.background = "transparent"; e.currentTarget.style.color = "#64748b"; }}
                  onClick={() => setKisiKartiModalAcik(false)}
               >
                  Vazgeç
               </button>
               <button 
                  style={{ 
                     background: kisiKartiFormat === "excel" ? "#10b981" : "#3b82f6", 
                     color: "#ffffff", border: "none", 
                     padding: "12px 28px", borderRadius: "10px", fontWeight: "600", cursor: "pointer",
                     boxShadow: kisiKartiFormat === "excel" ? "0 4px 12px rgba(16, 185, 129, 0.3)" : "0 4px 12px rgba(59, 130, 246, 0.3)",
                     transition: "all 0.2s", display: "flex", alignItems: "center", gap: "8px"
                  }} 
                  onMouseEnter={e => e.currentTarget.style.transform = "translateY(-2px)"}
                  onMouseLeave={e => e.currentTarget.style.transform = "translateY(0)"}
                  onClick={() => {
                     if (kisiKartiFormat === "excel") kisiKartiExcelIndir();
                     else kisiKartiWordIndir();
                  }}
               >
                 <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"></path><polyline points="7 10 12 15 17 10"></polyline><line x1="12" y1="15" x2="12" y2="3"></line></svg>
                 Oluştur ve İndir
               </button>
            </div>
          </div>
        </div>
      )}

      {sunumModalAcik && (
        <div style={{
          position: "fixed", inset: 0, zIndex: 9999,
          background: "rgba(15, 23, 42, 0.6)", 
          backdropFilter: "blur(4px)",
          display: "flex", alignItems: "center", justifyContent: "center",
          padding: "20px"
        }}>
          <div style={{ 
             background: "#ffffff", padding: "32px", borderRadius: "16px", 
             maxWidth: "540px", width: "100%", maxHeight: "90vh", overflowY: "auto",
             boxShadow: "0 20px 25px -5px rgba(0, 0, 0, 0.1), 0 10px 10px -5px rgba(0, 0, 0, 0.04)",
             textAlign: "left"
          }}>
            <h3 style={{ marginTop: 0, marginBottom: "24px", fontSize: "1.5rem", color: "#1e293b", fontWeight: "600", borderBottom: "2px solid #f1f5f9", paddingBottom: "12px" }}>
              Sunum Hazırla
            </h3>
            
            <div style={{ marginBottom: "24px" }}>
              <label style={{ fontWeight: "600", display: "block", marginBottom: "12px", color: "#475569", fontSize: "0.95rem" }}>
                Giriş Slaytı Metni
              </label>
              <textarea
                value={sunumGirisMetni}
                onChange={(e) => setSunumGirisMetni(e.target.value)}
                rows={5}
                style={{ width: "100%", padding: "12px", borderRadius: "8px", border: "1px solid #cbd5e1", fontSize: "1rem", color: "#334155", resize: "vertical" }}
                placeholder="Genel bir anlatım veya özet bilgi girin..."
              />
            </div>

            <div style={{ marginBottom: "32px" }}>
               <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: "12px" }}>
                  <label style={{ fontWeight: "600", color: "#475569", fontSize: "0.95rem", margin: 0 }}>Dahil Edilecek Sütunlar</label>
                  <span style={{ fontSize: "0.8rem", color: "#94a3b8", fontWeight: "500" }}>İstemediğiniz alanları çıkarın</span>
               </div>
               
               <div style={{ 
                  display: "grid", gridTemplateColumns: "1fr 1fr", gap: "8px", 
                  background: "#f8fafc", padding: "16px", border: "1px solid #e2e8f0", borderRadius: "12px" 
               }}>
                  {Object.keys(sunumKolonlar).map(key => (
                     <label key={key} style={{ 
                        display: "flex", alignItems: "center", gap: "10px", cursor: "pointer", 
                        fontSize: "0.9rem", color: "#334155", padding: "8px 10px", 
                        borderRadius: "8px", transition: "background 0.2s" 
                     }}
                     onMouseEnter={e => e.currentTarget.style.background = "#e2e8f0"}
                     onMouseLeave={e => e.currentTarget.style.background = "transparent"}
                     >
                        <input 
                           type="checkbox" 
                           checked={sunumKolonlar[key]} 
                           onChange={(e) => setSunumKolonlar(prev => ({ ...prev, [key]: e.target.checked }))}
                           style={{ width: "18px", height: "18px", accentColor: "#3b82f6", cursor: "pointer" }}
                        />
                        <span style={{ userSelect: "none", fontWeight: "500" }}>{key}</span>
                     </label>
                  ))}
               </div>
            </div>

            <div style={{ display: "flex", gap: "12px", justifyContent: "flex-end", borderTop: "2px solid #f1f5f9", paddingTop: "24px" }}>
               <button 
                  style={{ 
                     background: "transparent", color: "#64748b", border: "1px solid #cbd5e1", 
                     padding: "12px 24px", borderRadius: "10px", fontWeight: "600", cursor: "pointer",
                     transition: "all 0.2s"
                  }} 
                  onMouseEnter={e => { e.currentTarget.style.background = "#f1f5f9"; e.currentTarget.style.color = "#334155"; }}
                  onMouseLeave={e => { e.currentTarget.style.background = "transparent"; e.currentTarget.style.color = "#64748b"; }}
                  onClick={() => setSunumModalAcik(false)}
               >
                  Vazgeç
               </button>
               <button 
                  style={{ 
                     background: "#8e44ad", 
                     color: "#ffffff", border: "none", 
                     padding: "12px 28px", borderRadius: "10px", fontWeight: "600", cursor: "pointer",
                     boxShadow: "0 4px 12px rgba(142, 68, 173, 0.3)",
                     transition: "all 0.2s", display: "flex", alignItems: "center", gap: "8px"
                  }} 
                  onMouseEnter={e => e.currentTarget.style.transform = "translateY(-2px)"}
                  onMouseLeave={e => e.currentTarget.style.transform = "translateY(0)"}
                  onClick={sunumOlustur}
               >
                 <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"></path><polyline points="7 10 12 15 17 10"></polyline><line x1="12" y1="15" x2="12" y2="3"></line></svg>
                 Oluştur ve İndir
               </button>
            </div>
          </div>
        </div>
      )}

      {disaAktarimListesi.length > 0 && !disaAktarimListesi[0].Bilgi && (
        <div style={{ marginTop: "1.25rem", padding: "15px", background: "#eef4fb", border: "1px solid #c5d9ed", borderRadius: "8px" }}>
          <strong style={{ display: "block", marginBottom: "10px", fontSize: "0.98rem" }}>
            Tek Word Belgesi (Tüm İller)
          </strong>
          <p style={{ margin: "0 0 12px", fontSize: "0.9rem", color: "#444" }}>
            Tüm illeri tek bir Word dosyasında birleştirir. Her il başlığı altında o ile ait kişiler listelenir. Büyük dosyalarda ZIP yerine bu seçenek daha hızlı ve güvenlidir.
          </p>
          <div style={{ display: "flex", gap: "1.5rem", alignItems: "center", flexWrap: "wrap" }}>
            <label style={{ display: "flex", alignItems: "center", gap: "6px", cursor: "pointer", fontSize: "0.95rem" }}>
              <input
                type="radio"
                checked={tekWordSiralama === "sayi"}
                onChange={() => setTekWordSiralama("sayi")}
              />
              Kişi Sayısına Göre (Çoktan Aza)
            </label>
            <label style={{ display: "flex", alignItems: "center", gap: "6px", cursor: "pointer", fontSize: "0.95rem" }}>
              <input
                type="radio"
                checked={tekWordSiralama === "alfabetik"}
                onChange={() => setTekWordSiralama("alfabetik")}
              />
              Alfabetik Sırala
            </label>
            <label style={{ display: "flex", alignItems: "center", gap: "6px", cursor: "pointer", fontSize: "0.95rem" }}>
              <input
                type="radio"
                checked={tekWordSiralama === "orijinal"}
                onChange={() => setTekWordSiralama("orijinal")}
              />
              Sadece Güncelle (İl Oluşturmadan)
            </label>
            <button
              className="dugme dugme--onay"
              style={{ background: "#1a6b3c", marginLeft: "auto" }}
              onClick={tekWordOlarakIndir}
              disabled={yukleniyor}
            >
              Tek Word İndir
            </button>
          </div>
        </div>
      )}

      {yukleniyor && (
        <p style={{ marginTop: "1rem" }}>
          {islemMesaji || "Dosya işleniyor, lütfen bekleyin…"}
        </p>
      )}

      {veriListesi.length > 0 && !veriListesi[0].Bilgi && genelFiltreliListe.some(v => v.isDuplicate && !v.isSilinmis) && (
        <div style={{ marginTop: "1.5rem", padding: "15px", background: "#fcf8e3", border: "1px solid #faebcc", borderRadius: "8px", color: "#8a6d3b", display: "flex", justifyContent: "space-between", alignItems: "center", flexWrap: "wrap", gap: "10px" }}>
          <span>
            <strong>Uyarı:</strong> Tabloda {genelFiltreliListe.filter(v => v.isDuplicate && !v.isSilinmis).length} adet aktif mükerrer kayıt (aynı TCKN/YKN'ye sahip) bulundu.
          </span>
          <div style={{ display: "flex", gap: "10px" }}>
            <button 
              className="dugme dugme--onay" 
              style={{ background: mukerrerGruplu ? "#6c757d" : "#f0ad4e", color: "white", margin: 0, padding: "8px 16px", fontSize: "0.95rem" }}
              onClick={() => setMukerrerGruplu(!mukerrerGruplu)}
              title="Mükerrer olanları alt alta gelecek şekilde en üste getirir."
            >
              {mukerrerGruplu ? "Gruplamayı İptal Et" : "Mükerrerleri Grupla (Gör)"}
            </button>
            <button 
              className="dugme dugme--onay" 
              style={{ background: "#d9534f", margin: 0, padding: "8px 16px", fontSize: "0.95rem" }}
              onClick={() => {
                 setVeriListesi(eskiListe => eskiListe.map(v => v.isExtraDuplicate ? { ...v, isSilinmis: true } : v));
              }}
              title="Her mükerrer gruptan sadece 1 kişiyi bırakır, diğerlerini listeden çıkarır."
            >
              (Otomatik) Fazlalıkları Çıkar
            </button>
          </div>
        </div>
      )}

      {veriListesi.length > 0 && !veriListesi[0].Bilgi && (
        <div style={{ marginTop: "1.5rem", display: "flex", gap: "1rem", alignItems: "center", background: "#f8f9fa", padding: "10px 15px", borderRadius: "8px", border: "1px solid #ddd", flexWrap: "wrap" }}>
           <div style={{ display: "flex", alignItems: "center", gap: "10px" }}>
             <strong style={{ fontSize: "0.95rem" }}>Yaş Filtresi:</strong>
             <input 
               type="number" 
               placeholder="Min" 
               value={yasFiltreMin}
               onChange={e => setYasFiltreMin(e.target.value)}
               style={{ padding: "6px", width: "70px", borderRadius: "4px", border: "1px solid #ccc" }}
             />
             <span>-</span>
             <input 
               type="number" 
               placeholder="Max" 
               value={yasFiltreMax}
               onChange={e => setYasFiltreMax(e.target.value)}
               style={{ padding: "6px", width: "70px", borderRadius: "4px", border: "1px solid #ccc" }}
             />
           </div>

           {mevcutRenkler.length > 0 && (
             <div style={{ display: "flex", alignItems: "center", gap: "10px", borderLeft: "1px solid #ccc", paddingLeft: "15px", flexWrap: "wrap" }}>
               <strong style={{ fontSize: "0.95rem" }}>Yazı Rengi:</strong>
               {mevcutRenkler.map(renk => (
                 <label key={renk} style={{ display: "flex", alignItems: "center", gap: "6px", cursor: "pointer", fontSize: "0.9rem" }}>
                   <input 
                     type="checkbox"
                     checked={seciliRenkler.includes(renk)}
                     onChange={(e) => {
                       if (e.target.checked) setSeciliRenkler([...seciliRenkler, renk]);
                       else setSeciliRenkler(seciliRenkler.filter(r => r !== renk));
                     }}
                   />
                   <span style={{
                     display: "inline-block", width: 12, height: 12, borderRadius: "50%",
                     background: renk === "Siyah (Varsayılan)" ? "black" : (renk === "Kırmızı" ? "red" : (renk === "Mavi" ? "blue" : (renk === "Yeşil" ? "green" : renk)))
                   }}></span>
                   {renk}
                 </label>
               ))}
             </div>
           )}

           {(yasFiltreMin !== "" || yasFiltreMax !== "" || seciliRenkler.length > 0 || seciliIl || adresFiltresiAcik || binaFiltresiAcik || gsmFiltresiAcik || paraTransferFiltresi || telegramDevilFiltresi || ikisiBirdenFiltresi) && (
             <button
               onClick={() => {
                 setYasFiltreMin("");
                 setYasFiltreMax("");
                 setSeciliRenkler([]);
                 setSeciliIl(null);
                 setAdresFiltresiAcik(false);
                 setBinaFiltresiAcik(false);
                 setGsmFiltresiAcik(false);
                 setParaTransferFiltresi(false);
                 setTelegramDevilFiltresi(false);
                 setIkisiBirdenFiltresi(false);
               }}
               style={{
                 background: "#dc3545",
                 color: "white",
                 border: "none",
                 padding: "6px 14px",
                 borderRadius: "4px",
                 cursor: "pointer",
                 fontSize: "0.88rem",
                 fontWeight: "bold",
                 whiteSpace: "nowrap"
               }}
               title="Yaş, renk, il, adres ve içerik filtrelerinin tümünü sıfırlar"
             >
               ✕ Tüm Filtreleri Temizle
             </button>
           )}

           <span style={{ fontSize: "0.85rem", color: "#666", marginLeft: "auto" }}>
             (Şu an {disaAktarimListesi.length} kişi aktif, {tamFiltreliListe.length - disaAktarimListesi.length} kişi pasif, {new Set(disaAktarimListesi.map(k => k["TCKN/YKN"])).size} benzersiz kişi)
           </span>
        </div>
      )}

      {veriListesi.length > 0 && !veriListesi[0].Bilgi && (ayniAdresGruplari.length > 0 || ayniBinaGruplari.length > 0) && (
        <div style={{ marginTop: "1rem", display: "flex", gap: "1rem", alignItems: "center", background: "#e8f4f8", padding: "10px 15px", borderRadius: "8px", border: "1px solid #bce8f1", flexWrap: "wrap" }}>
          <strong style={{ color: "#31708f", fontSize: "0.95rem" }}>Adres/Bina Analizi:</strong>
          
          {ayniAdresGruplari.length > 0 && (
            <button 
              onClick={() => { setAdresFiltresiAcik(!adresFiltresiAcik); setBinaFiltresiAcik(false); setGsmFiltresiAcik(false); }}
              style={{ background: adresFiltresiAcik ? "#31708f" : "white", color: adresFiltresiAcik ? "white" : "#31708f", border: "1px solid #31708f", padding: "6px 12px", borderRadius: "4px", cursor: "pointer", fontSize: "0.9rem" }}
            >
              Aynı Adreste Oturanlar ({ayniAdresGruplari.reduce((sum, g) => sum + g.length, 0)} kişi)
            </button>
          )}

          {ayniBinaGruplari.length > 0 && (
            <button 
              onClick={() => { setBinaFiltresiAcik(!binaFiltresiAcik); setAdresFiltresiAcik(false); setGsmFiltresiAcik(false); }}
              style={{ background: binaFiltresiAcik ? "#31708f" : "white", color: binaFiltresiAcik ? "white" : "#31708f", border: "1px solid #31708f", padding: "6px 12px", borderRadius: "4px", cursor: "pointer", fontSize: "0.9rem" }}
            >
              Aynı Binada Oturanlar ({ayniBinaGruplari.reduce((sum, g) => sum + g.length, 0)} kişi)
            </button>
          )}

          {veriListesi.filter(k => !k.isSilinmis && k.isGsmDuplicate).length > 0 && (
            <button 
              onClick={() => { setGsmFiltresiAcik(!gsmFiltresiAcik); setAdresFiltresiAcik(false); setBinaFiltresiAcik(false); }}
              style={{ background: gsmFiltresiAcik ? "#31708f" : "white", color: gsmFiltresiAcik ? "white" : "#31708f", border: "1px solid #31708f", padding: "6px 12px", borderRadius: "4px", cursor: "pointer", fontSize: "0.9rem" }}
            >
              Aynı GSM Kullananlar ({veriListesi.filter(k => !k.isSilinmis && k.isGsmDuplicate).length} kişi)
            </button>
          )}
        </div>
      )}

      {veriListesi.length > 0 && !veriListesi[0].Bilgi && (() => {
        const paraCount = veriListesi.filter(k => !k.isSilinmis && k.hasParaTransfer).length;
        const telCount  = veriListesi.filter(k => !k.isSilinmis && k.hasTelegramDevil).length;
        const ikisiCount = veriListesi.filter(k => !k.isSilinmis && k.hasParaTransfer && k.hasTelegramDevil).length;
        const ayniResimCount = veriListesi.filter(k => !k.isSilinmis && k.isFotoDuplicate).length;
        if (paraCount === 0 && telCount === 0 && ayniResimCount === 0) return null;
        return (
          <div style={{ marginTop: "1rem", display: "flex", gap: "10px", alignItems: "center", background: "#fdf3f8", padding: "10px 15px", borderRadius: "8px", border: "1px solid #e0b4d0", flexWrap: "wrap" }}>
            <strong style={{ color: "#8b1a4a", fontSize: "0.95rem" }}>İçerik Filtresi:</strong>

            {paraCount > 0 && (
              <button
                onClick={() => {
                  const yeni = !paraTransferFiltresi;
                  setParaTransferFiltresi(yeni);
                  if (yeni) { setTelegramDevilFiltresi(false); setIkisiBirdenFiltresi(false); }
                }}
                style={{
                  background: paraTransferFiltresi ? "#8b1a4a" : "white",
                  color: paraTransferFiltresi ? "white" : "#8b1a4a",
                  border: "1px solid #8b1a4a",
                  padding: "6px 12px", borderRadius: "4px", cursor: "pointer", fontSize: "0.9rem"
                }}
                title="Belge içinde banka transferi tablosu veya para transferi ibaresi geçen şahıslar"
              >
                💸 Para Transferi Olanlar ({paraCount} kişi)
              </button>
            )}

            {telCount > 0 && (
              <button
                onClick={() => {
                  const yeni = !telegramDevilFiltresi;
                  setTelegramDevilFiltresi(yeni);
                  if (yeni) { setParaTransferFiltresi(false); setIkisiBirdenFiltresi(false); }
                }}
                style={{
                  background: telegramDevilFiltresi ? "#1a3a8b" : "white",
                  color: telegramDevilFiltresi ? "white" : "#1a3a8b",
                  border: "1px solid #1a3a8b",
                  padding: "6px 12px", borderRadius: "4px", cursor: "pointer", fontSize: "0.9rem"
                }}
                title="Belge içinde Telegram veya Devil kullanıcı adı/hesabı geçen şahıslar"
              >
                📱 Telegram / Devil Olanlar ({telCount} kişi)
              </button>
            )}

            {ikisiCount > 0 && (
              <button
                onClick={() => {
                  const yeni = !ikisiBirdenFiltresi;
                  setIkisiBirdenFiltresi(yeni);
                  if (yeni) { setParaTransferFiltresi(false); setTelegramDevilFiltresi(false); setAyniResimFiltresi(false); }
                }}
                style={{
                  background: ikisiBirdenFiltresi ? "#5b4a00" : "white",
                  color: ikisiBirdenFiltresi ? "white" : "#5b4a00",
                  border: "1px solid #5b4a00",
                  padding: "6px 12px", borderRadius: "4px", cursor: "pointer", fontSize: "0.9rem",
                  fontWeight: "bold"
                }}
                title="Hem para transferi tablosu hem de Telegram/Devil ibaresi geçen şahıslar"
              >
                🎯 Her İkisi de Olanlar ({ikisiCount} kişi)
              </button>
            )}

            {(paraTransferFiltresi || telegramDevilFiltresi || ikisiBirdenFiltresi) && (
              <button
                onClick={() => { setParaTransferFiltresi(false); setTelegramDevilFiltresi(false); setIkisiBirdenFiltresi(false); }}
                style={{ background: "#ccc", color: "#333", border: "none", padding: "6px 12px", borderRadius: "4px", cursor: "pointer", fontSize: "0.9rem" }}
              >
                ✕ Filtreyi Kaldır
              </button>
            )}
          </div>
        );
      })()}

      {genelFiltreliListe.length > 0 && !genelFiltreliListe[0].Bilgi && (
        <div style={{ marginTop: "1.5rem", border: "1px solid #ddd", borderRadius: "8px", overflow: "hidden" }}>
          <div 
            style={{ padding: "10px 15px", background: "#f8f9fa", cursor: "pointer", display: "flex", justifyContent: "space-between", alignItems: "center", fontWeight: "bold" }}
            onClick={() => setIstatistikAcik(!istatistikAcik)}
          >
            <span>İl İstatistikleri (Filtreye Uyan Aktif: {disaAktarimListesi.length} Kişi, {ilIstatistikleri.length} İl)</span>
            <span>{istatistikAcik ? "▲ Kapat" : "▼ Aç"}</span>
          </div>
          
          {istatistikAcik && (
            <div style={{ padding: "15px", borderTop: "1px solid #ddd" }}>
              <div style={{ marginBottom: "15px", display: "flex", gap: "15px" }}>
                <label style={{ display: "flex", alignItems: "center", gap: "5px", cursor: "pointer" }}>
                  <input type="radio" checked={istatistikSiralama === "sayi"} onChange={() => setIstatistikSiralama("sayi")} />
                  Kişi Sayısına Göre (Çoktan Aza)
                </label>
                <label style={{ display: "flex", alignItems: "center", gap: "5px", cursor: "pointer" }}>
                  <input type="radio" checked={istatistikSiralama === "alfabetik"} onChange={() => setIstatistikSiralama("alfabetik")} />
                  Alfabetik Sırala
                </label>
              </div>
              
              <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill, minmax(150px, 1fr))", gap: "10px" }}>
                {ilIstatistikleri.map(item => (
                  <div 
                    key={item.il} 
                    onClick={() => setSeciliIl(seciliIl === item.il ? null : item.il)}
                    title="Bu ile filtrelemek için tıklayın"
                    style={{ 
                      padding: "8px 12px", 
                      background: seciliIl === item.il ? "#d9edf7" : "#eef2f5", 
                      border: seciliIl === item.il ? "1px solid #bce8f1" : "1px solid transparent",
                      borderRadius: "6px", 
                      display: "flex", 
                      justifyContent: "space-between", 
                      alignItems: "center",
                      cursor: "pointer",
                      boxShadow: seciliIl === item.il ? "0 0 5px rgba(0,0,0,0.1)" : "none"
                    }}
                  >
                    <span style={{ fontSize: "0.95rem" }}>{item.il}</span>
                    <strong style={{ background: "#2b5797", color: "white", padding: "2px 8px", borderRadius: "12px", fontSize: "0.85rem" }}>{item.sayi}</strong>
                  </div>
                ))}
              </div>
            </div>
          )}
        </div>
      )}

      {tamFiltreliListe.length > 0 && (
        <div style={{ marginTop: "2rem", overflowX: "auto" }}>
          {seciliIl && (
             <div style={{ marginBottom: "10px", padding: "10px", background: "#d9edf7", color: "#31708f", borderRadius: "6px", display: "flex", justifyContent: "space-between", alignItems: "center" }}>
                <span>Şu anda <strong>{seciliIl}</strong> iline ait aktif {disaAktarimListesi.length} kişi isme göre alfabetik listelenmektedir.</span>
                <button onClick={() => setSeciliIl(null)} style={{ background: "transparent", border: "1px solid #31708f", color: "#31708f", padding: "4px 8px", borderRadius: "4px", cursor: "pointer" }}>Filtreyi Temizle</button>
             </div>
          )}
          <table className="tablo" style={{ width: "100%", borderCollapse: "collapse", whiteSpace: "nowrap" }}>
            <thead>
              <tr>
                {Object.keys(tamFiltreliListe[0]).filter(k => k !== "Ham Metin" && k !== "isDuplicate" && k !== "isExtraDuplicate" && k !== "Orijinal Doğum Tarihi" && k !== "isSilinmis" && k !== "FotoHash" && k !== "isFotoDuplicate" && k !== "isGsmDuplicate" && k !== "duplicateGsms").map((baslik, i) => (
                  <th key={i} style={{ border: "1px solid #ddd", padding: "8px", background: "#f2f2f2" }}>
                    {baslik === "hasParaTransfer" ? "Para Transferi" : baslik === "hasTelegramDevil" ? "Telegram Yazışması" : baslik === "Yaş" ? "Yaş (18 Kasım 2025)" : baslik}
                  </th>
                ))}
                {gsmSonuc && (
                  <th style={{ border: "1px solid #ddd", padding: "8px", background: "#ede7f6", color: "#4a148c", fontWeight: "bold", textAlign: "center", whiteSpace: "nowrap" }}>
                    📱 Tel. İncelemesi Eşleşme
                  </th>
                )}
                <th style={{ border: "1px solid #ddd", padding: "8px", background: "#f2f2f2", textAlign: "center" }}>İşlem</th>
              </tr>
            </thead>
            <tbody>
              {tamFiltreliListe.map((satir, i) => (
                <tr key={i} style={
                  satir.isSilinmis ? { backgroundColor: "#f5f5f5", color: "#999", opacity: 0.8 } 
                  : (satir.isDuplicate ? { backgroundColor: mukerrerRenkHaritasi[satir["TCKN/YKN"]] || "#ffebee" } : {})
                }>
                  {Object.entries(satir).filter(([k]) => k !== "Ham Metin" && k !== "isDuplicate" && k !== "isExtraDuplicate" && k !== "Orijinal Doğum Tarihi" && k !== "isSilinmis" && k !== "FotoHash" && k !== "isFotoDuplicate" && k !== "isGsmDuplicate" && k !== "duplicateGsms").map(([k, deger], j) => (
                    <td key={j} style={{ border: "1px solid #ddd", padding: "8px", textDecoration: satir.isSilinmis ? "line-through" : "none",
                      ...(k === "hasParaTransfer" && deger === true ? { color: "#1a6b3c", fontWeight: "bold" } : {}),
                      ...(k === "hasTelegramDevil" && deger === true ? { color: "#1a3a8b", fontWeight: "bold" } : {}),
                      ...(k === "Fotoğraf" ? { textAlign: "center", minWidth: "80px" } : {})
                    }}>
                      {k === "Fotoğraf" ? (
                         deger ? (
                           <div style={{ display: "flex", flexDirection: "column", alignItems: "center", gap: "4px" }}>
                             <img src={deger} alt="Şahıs Foto" style={{ width: "60px", height: "auto", borderRadius: "4px", border: satir.isFotoDuplicate ? "2px solid red" : "1px solid #ccc" }} />
                             {satir.isFotoDuplicate && <span style={{ color: "red", fontSize: "0.75rem", fontWeight: "bold" }}>⚠ Aynı Resim</span>}
                           </div>
                         ) : <span style={{ color: "#aaa", fontSize: "0.8rem" }}>Yok</span>
                      ) : (k === "hasParaTransfer") ? (deger ? "Var" : "Yok") : (k === "hasTelegramDevil") ? (deger ? `Var (${deger})` : "Yok") : (k === "GSM NO") ? (
                         deger !== "Veri Bulunamadı" && satir.isGsmDuplicate ? (
                            <span style={{ display: "flex", flexDirection: "column", gap: "4px" }}>
                              {deger.split(",").map(n => n.trim()).map((num, idx) => {
                                 const isDup = satir.duplicateGsms.includes(num);
                                 let bgCol = "transparent";
                                 let txtCol = "inherit";
                                 let border = "none";
                                 if (isDup) {
                                    let hash = 0;
                                    for (let i = 0; i < num.length; i++) {
                                       hash = num.charCodeAt(i) + ((hash << 5) - hash);
                                    }
                                    const hue = Math.abs(hash) % 360;
                                    bgCol = `hsl(${hue}, 70%, 85%)`;
                                    txtCol = `hsl(${hue}, 80%, 25%)`;
                                    border = `1px solid hsl(${hue}, 70%, 70%)`;
                                 }
                                 return (
                                    <span key={idx} style={isDup ? { color: txtCol, fontWeight: "bold", background: bgCol, border: border, padding: "2px 6px", borderRadius: "4px", display: "inline-block", fontSize: "0.85rem", textAlign: "center" } : { fontSize: "0.85rem" }}>
                                       {num}{isDup && " ⚠"}
                                    </span>
                                 );
                              })}
                            </span>
                         ) : deger
                      ) : deger}
                    </td>
                  ))}
                  {gsmSonuc && (() => {
                    // Bu kişinin Ad Soyad değerini bul
                    const adSoyad = satir["Ad Soyad"] || "";
                    // gsmSonuc içinde bu kişiye ait tüm eşleşmeleri bul
                    const kisiEslesmeler = gsmSonuc.eslesenSatirlar
                      .filter(r => r._eslesme.wordAd === adSoyad)
                      .map(r => r._eslesme.eslesenKok);
                    const benzersizKokler = [...new Set(kisiEslesmeler)];
                    if (benzersizKokler.length === 0) {
                      return (
                        <td style={{ border: "1px solid #ddd", padding: "8px", textAlign: "center", color: "#bbb", fontSize: "0.8rem" }}>—</td>
                      );
                    }
                    return (
                      <td style={{ border: "1px solid #ddd", padding: "6px 8px", background: "#f3e5f5" }}>
                        <div style={{ display: "flex", flexDirection: "column", gap: "4px" }}>
                          {benzersizKokler.map((kok, ki) => (
                            <span key={ki} style={{
                              display: "inline-block",
                              background: "#6a1b9a",
                              color: "white",
                              fontFamily: "monospace",
                              fontSize: "0.82rem",
                              fontWeight: "bold",
                              padding: "2px 8px",
                              borderRadius: "4px",
                              letterSpacing: "0.5px"
                            }}>
                              ✅ 0{kok}
                            </span>
                          ))}
                          <span style={{ fontSize: "0.72rem", color: "#7b1fa2", marginTop: "2px" }}>
                            {kisiEslesmeler.length} satır eşleşti
                          </span>
                        </div>
                      </td>
                    );
                  })()}
                  <td style={{ border: "1px solid #ddd", padding: "8px", textAlign: "center", width: "90px" }}>
                     <button 
                       onClick={() => toggleSilDurumu(satir["Sıra Numarası"])}
                       style={{ 
                         background: satir.isSilinmis ? "#5cb85c" : "#d9534f", 
                         color: "white", 
                         border: "none", 
                         padding: "6px 12px", 
                         borderRadius: "4px", 
                         cursor: "pointer", 
                         fontSize: "0.85rem",
                         opacity: 1
                       }}
                       title={satir.isSilinmis ? "Kişiyi listeye tekrar dahil et" : "Kişiyi pasife al (indirmelerden çıkar)"}
                     >
                       {satir.isSilinmis ? "Geri Al" : "Çıkar"}
                     </button>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}
    </section>

    <section className="kart" style={{ marginTop: "2rem" }}>
      <h2>Sadece Excel'den İllere Göre ZIP Oluştur</h2>
      <p className="bilgi">
        Word dosyası kullanmadan, içerisine adres ve il bilgileri eklenmiş mevcut şahıs listesi (Excel) dosyasını yükleyerek illere göre gruplandırılmış Excel dosyalarını (ZIP formatında) topluca indirebilirsiniz. 
      </p>
      <div style={{ marginTop: "1rem", background: "#f8f9fa", padding: "15px", borderRadius: "8px", border: "1px solid #ddd" }}>
        <label style={{ display: "block", fontSize: "0.85rem", marginBottom: "4px", fontWeight: "bold", color: "#444" }}>Excel Dosyası Yükle (.xlsx, .xls)</label>
        <input
          type="file"
          accept=".xlsx, .xls"
          onChange={handleSadeceExcelIlGrupla}
          disabled={sadeceExcelYukleniyor}
        />
        {sadeceExcelYukleniyor && <span style={{ marginLeft: "10px", color: "#2b5797", fontWeight: "bold" }}>İşleniyor, lütfen bekleyin...</span>}
      </div>
    </section>

    <section className="kart" style={{ marginTop: "2rem" }}>
      <h2>Gelen / Giden Para Akışı Analizi</h2>
      <p className="bilgi">
        Excel dosyanızdaki "Gelen" ve "Giden" sayfalarını dilerseniz <strong>Word'deki şüpheli listesiyle</strong> eşleştirebilir, dilerseniz de <strong>kendi içinde</strong> (havale/EFT ağı) analiz edebilirsiniz.
      </p>

      {/* Analiz Türü Seçimi */}
      <div style={{ marginBottom: "15px", display: "flex", gap: "20px", alignItems: "center", background: "#f1f8ff", padding: "12px 16px", borderRadius: "8px", border: "1px solid #cce5ff" }}>
        <label style={{ cursor: "pointer", display: "flex", alignItems: "center", gap: "6px", fontWeight: gelenGidenAnalizTuru === "word" ? "bold" : "normal", color: "#004085" }}>
          <input type="radio" name="analizTuru" value="word" checked={gelenGidenAnalizTuru === "word"} onChange={() => { setGelenGidenAnalizTuru("word"); setGelenGidenSonuc(null); setGelenGidenOnizleme(null); }} />
          Word Listesi ile Excel'i Karşılaştır
        </label>
        <label style={{ cursor: "pointer", display: "flex", alignItems: "center", gap: "6px", fontWeight: gelenGidenAnalizTuru === "excel" ? "bold" : "normal", color: "#004085" }}>
          <input type="radio" name="analizTuru" value="excel" checked={gelenGidenAnalizTuru === "excel"} onChange={() => { setGelenGidenAnalizTuru("excel"); setGelenGidenSonuc(null); setGelenGidenOnizleme(null); }} />
          Sadece Excel'in Gelen ve Giden Sayfalarını Eşleştir
        </label>
      </div>

      {/* Ön Şart: Word yüklü mü? */}
      {gelenGidenAnalizTuru === "word" && veriListesi.filter(v => !v.isSilinmis).length === 0 ? (
        <div style={{ padding: "20px", background: "#fff3cd", border: "1px solid #ffeeba", borderRadius: "8px", color: "#856404", marginTop: "15px" }}>
          <strong>⚠️ Dikkat:</strong> İşleme başlamak için lütfen önce sayfanın en üstünden <strong>Word dosyanızı yükleyin</strong> ve şüpheli listesini oluşturun. Veya yukarıdan analiz türünü değiştirin.
        </div>
      ) : (
        <>
          {/* ADIM 1: Dosya yükleme */}
          <div style={{ marginTop: "1rem", background: "#f8f9fa", padding: "15px", borderRadius: "8px", border: "1px solid #ddd" }}>
            <label style={{ display: "block", fontSize: "0.85rem", marginBottom: "4px", fontWeight: "bold", color: "#444" }}>
              Analiz Edilecek Excel Dosyası (.xlsx, .xls)
            </label>
            <div style={{ fontSize: "0.8rem", color: "#666", marginBottom: "10px" }}>
              {gelenGidenAnalizTuru === "word" ? (
                <>Word'den alınan <strong>{veriListesi.filter(v => !v.isSilinmis).length}</strong> kişi ile karşılaştırılacaktır.</>
              ) : (
                <>Sadece Gelen ve Giden sayfalarındaki kişiler kendi aralarında çapraz karşılaştırılacaktır.</>
              )}
            </div>
            <input
              ref={gelenGidenInputRef}
              type="file"
              accept=".xlsx, .xls"
              disabled={gelenGidenYukleniyor}
              onChange={async (e) => {
                const dosya = e.target.files[0];
                if (!dosya) return;
                setGelenGidenYukleniyor(true);
                setGelenGidenHata("");
                setGelenGidenSonuc(null);
                setGelenGidenOnizleme(null);
                try {
                  const buf = await dosyaArrayBufferOku(dosya);
                  const wb = XLSX.read(new Uint8Array(buf), { type: "array" });

                  // Gelen ve Giden sayfalarını bul
                  const gelenAdi = wb.SheetNames.find(n => n.trim().toLocaleLowerCase("tr-TR") === "gelen");
                  const gidenAdi = wb.SheetNames.find(n => n.trim().toLocaleLowerCase("tr-TR") === "giden");

                  if (!gelenAdi || !gidenAdi) {
                    const bulunan = wb.SheetNames.join(", ");
                    setGelenGidenHata(`"Gelen" ve/veya "Giden" adlı sayfa bulunamadı.\nMevcut sayfalar: ${bulunan}`);
                    return;
                  }

                  const gelenJson = XLSX.utils.sheet_to_json(wb.Sheets[gelenAdi], { defval: "", raw: false });
                  const gidenJson = XLSX.utils.sheet_to_json(wb.Sheets[gidenAdi], { defval: "", raw: false });

                  if (gelenJson.length === 0 || gidenJson.length === 0) {
                    setGelenGidenHata("Gelen veya Giden sayfası boş.");
                    return;
                  }

                  const gelenKeys = Object.keys(gelenJson[0]);
                  const gidenKeys = Object.keys(gidenJson[0]);

                  // Akıllı ön-seçim: veri tarama ile 11 haneli sayı kolonunu bul
                  const tcknOnerisi = (json, keys, isGelen) => {
                    const zorunluKey = isGelen ? "BORCLU_VKN_TCKN" : "ALACAKLI_VKN_TCKN";
                    const kesinK = keys.find(k => k.trim().toLocaleUpperCase("tr-TR") === zorunluKey);
                    if (kesinK) return kesinK;

                    let en = null, enSkor = 0;
                    for (const k of keys) {
                      const skor = json.slice(0, 50).filter(r => {
                        const v = r[k] ? r[k].toString().trim().replace(/\D/g, "") : "";
                        return v.length === 11;
                      }).length;
                      if (skor > enSkor) { enSkor = skor; en = k; }
                    }
                    if (enSkor >= 2) return en;
                    const kb = (k) => k.replace(/\s+/g, "").toLocaleLowerCase("tr-TR");
                    return keys.find(k => kb(k).includes("tckn")) || keys.find(k => kb(k).includes("kimlik")) || keys.find(k => kb(k).includes("ykn")) || keys.find(k => kb(k).includes("tc")) || "";
                  };

                  const adOnerisi = (json, keys, tcknKey, isGelen) => {
                    const zorunluKey = isGelen ? "BORCLU_ADI_SOYADI" : "ALACAKLI_ADI_SOYADI";
                    const kesinK = keys.find(k => k.trim().toLocaleUpperCase("tr-TR") === zorunluKey);
                    if (kesinK) return kesinK;

                    const kb = (k) => k.replace(/\s+/g, "").toLocaleLowerCase("tr-TR");
                    return keys.find(k => kb(k).includes("adsoyad") && k !== tcknKey) || keys.find(k => kb(k).includes("soyad") && k !== tcknKey) || keys.find(k => kb(k).includes("isim") && k !== tcknKey) || keys.find(k => kb(k).includes("unvan") && k !== tcknKey) || keys.find(k => {
                      if (k === tcknKey) return false;
                      return json.slice(0, 10).some(r => {
                        const v = r[k]?.toString().trim() || "";
                        return v.length > 2 && /[a-zA-ZğüşıöçĞÜŞİÖÇ]/.test(v);
                      });
                    }) || "";
                  };

                  const gelenTcknOneri = tcknOnerisi(gelenJson, gelenKeys, true);
                  const gidenTcknOneri = tcknOnerisi(gidenJson, gidenKeys, false);

                  setGelenGidenOnizleme({
                    gelenAdi, gidenAdi,
                    gelenKeys, gidenKeys,
                    gelenJson, gidenJson,
                    secilenGelenTckn: gelenTcknOneri || "",
                    secilenGidenTckn: gidenTcknOneri || "",
                    secilenGelenAd: adOnerisi(gelenJson, gelenKeys, gelenTcknOneri, true) || "",
                    secilenGidenAd: adOnerisi(gidenJson, gidenKeys, gidenTcknOneri, false) || "",
                  });
                } catch (err) {
                  console.error(err);
                  setGelenGidenHata("Dosya okunurken hata oluştu: " + err.message);
                } finally {
                  setGelenGidenYukleniyor(false);
                  if (gelenGidenInputRef.current) gelenGidenInputRef.current.value = null;
                }
              }}
            />
            {gelenGidenYukleniyor && <span style={{ marginLeft: "10px", color: "#2b5797", fontWeight: "bold" }}>Dosya okunuyor...</span>}
          </div>

          {gelenGidenHata && (
            <div style={{ marginTop: "1rem", padding: "12px 16px", background: "#fdecea", border: "1px solid #f5c6cb", borderRadius: "6px", color: "#721c24", whiteSpace: "pre-wrap" }}>
              ⚠️ {gelenGidenHata}
            </div>
          )}

          {/* ADIM 2: Sütun seçimi */}
          {gelenGidenOnizleme && !gelenGidenSonuc && (() => {
            const oz = gelenGidenOnizleme;
            const BOS = "(Kullanma)";
            const selectStyle = { padding: "6px 10px", borderRadius: "6px", border: "1px solid #bbb", fontSize: "0.88rem", width: "100%", background: "#fff" };
            return (
              <div style={{ marginTop: "1.5rem", background: "#fff8e1", border: "1px solid #ffe082", borderRadius: "10px", padding: "20px" }}>
                <h3 style={{ margin: "0 0 14px 0", fontSize: "1rem", color: "#5d4037" }}>
                  📋 Adım 2: Sütunları Doğrulayın ve "Analiz Et" Butonuna Basın
                </h3>
                <p style={{ fontSize: "0.83rem", color: "#795548", marginBottom: "16px" }}>
                  Eşleştirme kişilerin <strong>TCKN</strong>'si üzerinden yapılır (öncelikli); TCKN bulunamazsa <strong>Ad/Soyad</strong> kullanılır.
                </p>

                <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: "24px" }}>
                  {/* GELEN sayfası sütunları */}
                  <div style={{ background: "#e3f2fd", borderRadius: "8px", padding: "14px" }}>
                    <div style={{ fontWeight: "bold", color: "#1565c0", marginBottom: "12px", fontSize: "0.95rem" }}>
                      📥 "{oz.gelenAdi}" Sayfası ({oz.gelenJson.length} satır)
                    </div>
                    <label style={{ display: "block", fontSize: "0.82rem", fontWeight: "bold", marginBottom: "4px" }}>TCKN / Kimlik Numarası Sütunu:</label>
                    <select style={selectStyle} value={oz.secilenGelenTckn} onChange={e => setGelenGidenOnizleme(prev => ({ ...prev, secilenGelenTckn: e.target.value }))}>
                      <option value="">{BOS}</option>
                      {oz.gelenKeys.map(k => <option key={k} value={k}>{k} — örn: {oz.gelenJson[0]?.[k] ?? ""}</option>)}
                    </select>
                    <label style={{ display: "block", fontSize: "0.82rem", fontWeight: "bold", marginTop: "10px", marginBottom: "4px" }}>Ad / Soyad Sütunu:</label>
                    <select style={selectStyle} value={oz.secilenGelenAd} onChange={e => setGelenGidenOnizleme(prev => ({ ...prev, secilenGelenAd: e.target.value }))}>
                      <option value="">{BOS}</option>
                      {oz.gelenKeys.map(k => <option key={k} value={k}>{k} — örn: {oz.gelenJson[0]?.[k] ?? ""}</option>)}
                    </select>
                  </div>

                  {/* GİDEN sayfası sütunları */}
                  <div style={{ background: "#e8f5e9", borderRadius: "8px", padding: "14px" }}>
                    <div style={{ fontWeight: "bold", color: "#2e7d32", marginBottom: "12px", fontSize: "0.95rem" }}>
                      📤 "{oz.gidenAdi}" Sayfası ({oz.gidenJson.length} satır)
                    </div>
                    <label style={{ display: "block", fontSize: "0.82rem", fontWeight: "bold", marginBottom: "4px" }}>TCKN / Kimlik Numarası Sütunu:</label>
                    <select style={selectStyle} value={oz.secilenGidenTckn} onChange={e => setGelenGidenOnizleme(prev => ({ ...prev, secilenGidenTckn: e.target.value }))}>
                      <option value="">{BOS}</option>
                      {oz.gidenKeys.map(k => <option key={k} value={k}>{k} — örn: {oz.gidenJson[0]?.[k] ?? ""}</option>)}
                    </select>
                    <label style={{ display: "block", fontSize: "0.82rem", fontWeight: "bold", marginTop: "10px", marginBottom: "4px" }}>Ad / Soyad Sütunu:</label>
                    <select style={selectStyle} value={oz.secilenGidenAd} onChange={e => setGelenGidenOnizleme(prev => ({ ...prev, secilenGidenAd: e.target.value }))}>
                      <option value="">{BOS}</option>
                      {oz.gidenKeys.map(k => <option key={k} value={k}>{k} — örn: {oz.gidenJson[0]?.[k] ?? ""}</option>)}
                    </select>
                  </div>
                </div>

                <div style={{ marginTop: "20px", display: "flex", gap: "12px", justifyContent: "flex-end" }}>
                  <button
                    style={{ padding: "8px 18px", borderRadius: "6px", border: "1px solid #bbb", background: "#eee", color: "#555", cursor: "pointer" }}
                    onClick={() => { setGelenGidenOnizleme(null); setGelenGidenHata(""); }}
                  >İptal</button>
                  <button
                    style={{ padding: "10px 28px", borderRadius: "6px", border: "none", background: "#d32f2f", color: "white", fontWeight: "bold", fontSize: "1rem", cursor: "pointer" }}
                    onClick={() => {
                      const { gelenJson, gidenJson, gelenAdi, gidenAdi, secilenGelenTckn, secilenGidenTckn, secilenGelenAd, secilenGidenAd } = gelenGidenOnizleme;

                      // Fonksiyonel hücre temizleme (Sayı/Metin uyuşmazlığını önler)
                      const normalTC = (val) => val ? val.toString().trim().replace(/\D/g, "") : "";
                      const normalAd = (val) => val ? val.toString().trim().toLocaleLowerCase("tr-TR") : "";

                      const ikisindeDe = [], sadecGelen = [], sadecGiden = [], hicbirindeYok = [];

                      if (gelenGidenAnalizTuru === "word") {
                        // Word listesi üzerinden döngü
                        const islenecekKisiler = veriListesi.filter(v => !v.isSilinmis);
                        
                        // Excel verilerini hızlı arama için Map'e al
                        const gelenMapi = new Map();
                        gelenJson.forEach(satir => {
                          const tc = secilenGelenTckn ? normalTC(satir[secilenGelenTckn]) : "";
                          const ad = secilenGelenAd ? normalAd(satir[secilenGelenAd]) : "";
                          if (tc.length >= 10) { if (!gelenMapi.has(tc)) gelenMapi.set(tc, []); gelenMapi.get(tc).push(satir); }
                          if (ad.length > 2) { if (!gelenMapi.has(ad)) gelenMapi.set(ad, []); gelenMapi.get(ad).push(satir); }
                        });

                        const gidenMapi = new Map();
                        gidenJson.forEach(satir => {
                          const tc = secilenGidenTckn ? normalTC(satir[secilenGidenTckn]) : "";
                          const ad = secilenGidenAd ? normalAd(satir[secilenGidenAd]) : "";
                          if (tc.length >= 10) { if (!gidenMapi.has(tc)) gidenMapi.set(tc, []); gidenMapi.get(tc).push(satir); }
                          if (ad.length > 2) { if (!gidenMapi.has(ad)) gidenMapi.set(ad, []); gidenMapi.get(ad).push(satir); }
                        });

                        islenecekKisiler.forEach(kisi => {
                          const wordTC = normalTC(kisi["TCKN/YKN"]);
                          const wordAd = normalAd(kisi["Ad Soyad"]);
                          const orijinalAd = kisi["Ad Soyad"] || "—";
                          const orijinalTC = kisi["TCKN/YKN"] || "—";

                          let gelenSatirlar = [];
                          let gidenSatirlar = [];

                          if (wordTC.length >= 10) {
                            if (gelenMapi.has(wordTC)) gelenSatirlar = gelenMapi.get(wordTC);
                            if (gidenMapi.has(wordTC)) gidenSatirlar = gidenMapi.get(wordTC);
                          }
                          if (gelenSatirlar.length === 0 && wordAd.length > 2 && gelenMapi.has(wordAd)) {
                            gelenSatirlar = gelenMapi.get(wordAd);
                          }
                          if (gidenSatirlar.length === 0 && wordAd.length > 2 && gidenMapi.has(wordAd)) {
                            gidenSatirlar = gidenMapi.get(wordAd);
                          }

                          const sonucObj = {
                            "Ad Soyad": orijinalAd,
                            "TCKN / YKN": orijinalTC,
                            "Gelen Kayıt Sayısı": gelenSatirlar.length,
                            "Giden Kayıt Sayısı": gidenSatirlar.length,
                            _wordAd: wordAd, _wordTC: wordTC
                          };

                          if (gelenSatirlar.length > 0 && gidenSatirlar.length > 0) ikisindeDe.push(sonucObj);
                          else if (gelenSatirlar.length > 0) sadecGelen.push(sonucObj);
                          else if (gidenSatirlar.length > 0) sadecGiden.push(sonucObj);
                          else hicbirindeYok.push(sonucObj);
                        });

                        setGelenGidenSonuc({
                          analizTuru: "word",
                          ikisindeDe, sadecGelen, sadecGiden, hicbirindeYok,
                          gelenSayfaAdi: gelenAdi, gidenSayfaAdi: gidenAdi,
                          gelenToplamSatir: gelenJson.length, gidenToplamSatir: gidenJson.length,
                          wordToplamKisi: islenecekKisiler.length,
                          secilenGelenTckn, secilenGidenTckn, secilenGelenAd, secilenGidenAd,
                        });

                      } else {
                        // Sadece Excel Kendi İçinde
                        const anahtarOlustur = (satir, tcknKey, adKey) => {
                          const tc = tcknKey ? normalTC(satir[tcknKey]) : "";
                          if (tc.length >= 10) return tc;
                          const ad = adKey ? normalAd(satir[adKey]) : "";
                          return ad;
                        };

                        const gMapi = new Map();
                        gelenJson.forEach(satir => {
                          const anahtar = anahtarOlustur(satir, secilenGelenTckn, secilenGelenAd);
                          if (!anahtar) return;
                          if (!gMapi.has(anahtar)) gMapi.set(anahtar, []);
                          gMapi.get(anahtar).push(satir);
                        });

                        const gidenMapi2 = new Map();
                        gidenJson.forEach(satir => {
                          const anahtar = anahtarOlustur(satir, secilenGidenTckn, secilenGidenAd);
                          if (!anahtar) return;
                          if (!gidenMapi2.has(anahtar)) gidenMapi2.set(anahtar, []);
                          gidenMapi2.get(anahtar).push(satir);
                        });

                        for (const [anahtar, satirlar] of gMapi) {
                          const adGosteri = secilenGelenAd ? satirlar[0][secilenGelenAd] || "—" : "—";
                          const tcGosteri = secilenGelenTckn ? satirlar[0][secilenGelenTckn] || "—" : "—";
                          const gidenSatirlar = gidenMapi2.get(anahtar);
                          
                          const sonucObj = {
                             "Ad Soyad": adGosteri,
                             "TCKN / YKN": tcGosteri,
                             "Gelen Kayıt Sayısı": satirlar.length,
                             "Giden Kayıt Sayısı": gidenSatirlar ? gidenSatirlar.length : 0
                          };

                          if (gidenSatirlar) {
                            ikisindeDe.push(sonucObj);
                          } else {
                            sadecGelen.push(sonucObj);
                          }
                        }

                        for (const [anahtar, satirlar] of gidenMapi2) {
                          if (!gMapi.has(anahtar)) {
                            const adGosteri = secilenGidenAd ? satirlar[0][secilenGidenAd] || "—" : "—";
                            const tcGosteri = secilenGidenTckn ? satirlar[0][secilenGidenTckn] || "—" : "—";
                            sadecGiden.push({
                               "Ad Soyad": adGosteri,
                               "TCKN / YKN": tcGosteri,
                               "Gelen Kayıt Sayısı": 0,
                               "Giden Kayıt Sayısı": satirlar.length
                            });
                          }
                        }

                        // İsme göre sırala
                        const sirala = (arr) => arr.sort((a, b) => (a["Ad Soyad"] || "").localeCompare(b["Ad Soyad"] || "", "tr-TR"));
                        sirala(ikisindeDe); sirala(sadecGelen); sirala(sadecGiden);

                        setGelenGidenSonuc({
                          analizTuru: "excel",
                          ikisindeDe, sadecGelen, sadecGiden, hicbirindeYok: [],
                          gelenSayfaAdi: gelenAdi, gidenSayfaAdi: gidenAdi,
                          gelenToplamSatir: gelenJson.length, gidenToplamSatir: gidenJson.length,
                          wordToplamKisi: gMapi.size + gidenMapi2.size,
                          secilenGelenTckn, secilenGidenTckn, secilenGelenAd, secilenGidenAd,
                        });
                      }

                      setGelenGidenFiltre("ikisindeDe");
                    }}
                  >🔍 Analiz Et</button>
                </div>
              </div>
            );
          })()}

          {/* ADIM 3: Sonuçlar */}
          {gelenGidenSonuc && (() => {
            const s = gelenGidenSonuc;
            const gosterilen =
              gelenGidenFiltre === "ikisindeDe" ? s.ikisindeDe :
              gelenGidenFiltre === "sadeceGelen" ? s.sadecGelen :
              gelenGidenFiltre === "sadeceGiden" ? s.sadecGiden :
              s.hicbirindeYok;

            const excelIndir = async () => {
              try {
                const wbOut = new ExcelJS.Workbook();
                const ekSayfa = (baslik, satirlar, kolonlar) => {
                  const ws = wbOut.addWorksheet(baslik.substring(0, 31));
                  if (satirlar.length === 0) return;
                  ws.columns = kolonlar.map(k => ({ header: k, key: k, width: Math.max(k.length + 4, 20) }));
                  ws.getRow(1).font = { bold: true };
                  ws.getRow(1).fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFD9E1F2" } };
                  satirlar.forEach(satir => {
                    const row = {};
                    kolonlar.forEach(k => { row[k] = satir[k] ?? ""; });
                    ws.addRow(row);
                  });
                };
                ekSayfa("Her İkisinde de Var", s.ikisindeDe, ["Ad Soyad", "TCKN / YKN", "Gelen Kayıt Sayısı", "Giden Kayıt Sayısı"]);
                ekSayfa("Sadece Gelen", s.sadecGelen, ["Ad Soyad", "TCKN / YKN", "Gelen Kayıt Sayısı"]);
                ekSayfa("Sadece Giden", s.sadecGiden, ["Ad Soyad", "TCKN / YKN", "Giden Kayıt Sayısı"]);
                if (s.analizTuru === "word") {
                  ekSayfa("Hiçbirinde Yok", s.hicbirindeYok, ["Ad Soyad", "TCKN / YKN"]);
                }
                const buf = await wbOut.xlsx.writeBuffer();
                const blob = new Blob([buf], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
                const link = document.createElement("a");
                link.href = URL.createObjectURL(blob);
                link.download = s.analizTuru === "word" ? `Word_Excel_Eslesmesi.xlsx` : `Gelen_Giden_Kesisim.xlsx`;
                document.body.appendChild(link);
                link.click();
                document.body.removeChild(link);
                setTimeout(() => URL.revokeObjectURL(link.href), 1000);
              } catch (err) { alert("Excel indirme hatası: " + err.message); }
            };

            return (
              <div style={{ marginTop: "1.5rem" }}>
                {/* Özet bilgi */}
                <div style={{ background: "#f5f5f5", borderRadius: "8px", padding: "10px 16px", fontSize: "0.82rem", color: "#555", marginBottom: "16px" }}>
                  <strong>İşlem Özeti:</strong> {s.analizTuru === "word" ? `Word dosyasındaki ${s.wordToplamKisi} kişi Excel ile karşılaştırıldı.` : "Excel dosyası Gelen ve Giden sayfaları kendi içinde eşleştirildi."}
                  <button
                    onClick={() => { setGelenGidenSonuc(null); setGelenGidenOnizleme(null); }}
                    style={{ marginLeft: "16px", padding: "3px 10px", borderRadius: "4px", border: "1px solid #bbb", background: "#eee", cursor: "pointer", fontSize: "0.8rem" }}
                  >↩ Yeni Excel Dosyası Yükle</button>
                </div>

                {/* Özet Kartları */}
                <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(140px, 1fr))", gap: "10px", marginBottom: "1.5rem" }}>
                  <div style={{ background: "linear-gradient(135deg, #d32f2f, #e57373)", color: "white", borderRadius: "10px", padding: "12px", textAlign: "center", boxShadow: "0 3px 10px rgba(211,47,47,0.25)" }}>
                    <div style={{ fontSize: "1.8rem", fontWeight: "bold" }}>{s.ikisindeDe.length}</div>
                    <div style={{ fontSize: "0.8rem", marginTop: "4px", opacity: 0.92 }}>💰 Hem Alan Hem Gönderen</div>
                  </div>
                  <div style={{ background: "linear-gradient(135deg, #1565c0, #42a5f5)", color: "white", borderRadius: "10px", padding: "12px", textAlign: "center", boxShadow: "0 3px 10px rgba(21,101,192,0.25)" }}>
                    <div style={{ fontSize: "1.8rem", fontWeight: "bold" }}>{s.sadecGelen.length}</div>
                    <div style={{ fontSize: "0.8rem", marginTop: "4px", opacity: 0.92 }}>📥 Sadece Para Alan</div>
                  </div>
                  <div style={{ background: "linear-gradient(135deg, #2e7d32, #66bb6a)", color: "white", borderRadius: "10px", padding: "12px", textAlign: "center", boxShadow: "0 3px 10px rgba(46,125,50,0.25)" }}>
                    <div style={{ fontSize: "1.8rem", fontWeight: "bold" }}>{s.sadecGiden.length}</div>
                    <div style={{ fontSize: "0.8rem", marginTop: "4px", opacity: 0.92 }}>📤 Sadece Para Gönderen</div>
                  </div>
                  {s.analizTuru === "word" && (
                    <div style={{ background: "linear-gradient(135deg, #757575, #9e9e9e)", color: "white", borderRadius: "10px", padding: "12px", textAlign: "center", boxShadow: "0 3px 10px rgba(117,117,117,0.25)" }}>
                      <div style={{ fontSize: "1.8rem", fontWeight: "bold" }}>{s.hicbirindeYok.length}</div>
                      <div style={{ fontSize: "0.8rem", marginTop: "4px", opacity: 0.92 }}>❌ Excel'de Kaydı Olmayan</div>
                    </div>
                  )}
                </div>

                {/* Filtre Butonları */}
                <div style={{ display: "flex", gap: "8px", flexWrap: "wrap", marginBottom: "1rem", alignItems: "center" }}>
                  <button onClick={() => setGelenGidenFiltre("ikisindeDe")} style={{ padding: "8px 12px", borderRadius: "6px", cursor: "pointer", fontWeight: "bold", fontSize: "0.85rem", background: gelenGidenFiltre === "ikisindeDe" ? "#d32f2f" : "#fff", color: gelenGidenFiltre === "ikisindeDe" ? "white" : "#d32f2f", border: "2px solid #d32f2f" }}>
                    💰 İkisinde De ({s.ikisindeDe.length})
                  </button>
                  <button onClick={() => setGelenGidenFiltre("sadeceGelen")} style={{ padding: "8px 12px", borderRadius: "6px", cursor: "pointer", fontWeight: "bold", fontSize: "0.85rem", background: gelenGidenFiltre === "sadeceGelen" ? "#1565c0" : "#fff", color: gelenGidenFiltre === "sadeceGelen" ? "white" : "#1565c0", border: "2px solid #1565c0" }}>
                    📥 Sadece Gelen ({s.sadecGelen.length})
                  </button>
                  <button onClick={() => setGelenGidenFiltre("sadeceGiden")} style={{ padding: "8px 12px", borderRadius: "6px", cursor: "pointer", fontWeight: "bold", fontSize: "0.85rem", background: gelenGidenFiltre === "sadeceGiden" ? "#2e7d32" : "#fff", color: gelenGidenFiltre === "sadeceGiden" ? "white" : "#2e7d32", border: "2px solid #2e7d32" }}>
                    📤 Sadece Giden ({s.sadecGiden.length})
                  </button>
                  {s.analizTuru === "word" && (
                    <button onClick={() => setGelenGidenFiltre("hicbiri")} style={{ padding: "8px 12px", borderRadius: "6px", cursor: "pointer", fontWeight: "bold", fontSize: "0.85rem", background: gelenGidenFiltre === "hicbiri" ? "#757575" : "#fff", color: gelenGidenFiltre === "hicbiri" ? "white" : "#757575", border: "2px solid #757575" }}>
                      ❌ Hiçbiri ({s.hicbirindeYok.length})
                    </button>
                  )}
                  <button onClick={excelIndir} style={{ padding: "8px 16px", borderRadius: "6px", cursor: "pointer", fontWeight: "bold", fontSize: "0.9rem", background: "#f57f17", color: "white", border: "2px solid #f57f17", marginLeft: "auto" }}>
                    📊 Tümünü Excel İndir
                  </button>
                </div>

                {/* Tablo */}
                {gosterilen.length > 0 ? (
                  <div style={{ overflowX: "auto", border: "1px solid #ddd", borderRadius: "8px" }}>
                    <table className="tablo" style={{ width: "100%", borderCollapse: "collapse" }}>
                      <thead>
                        <tr>
                          <th style={{ border: "1px solid #ddd", padding: "10px 12px", background: "#f2f2f2", textAlign: "left" }}>Sıra</th>
                          <th style={{ border: "1px solid #ddd", padding: "10px 12px", background: "#f2f2f2", textAlign: "left" }}>Ad Soyad</th>
                          <th style={{ border: "1px solid #ddd", padding: "10px 12px", background: "#f2f2f2", textAlign: "left" }}>TCKN / YKN</th>
                          {["ikisindeDe", "sadeceGelen"].includes(gelenGidenFiltre) && (
                            <th style={{ border: "1px solid #ddd", padding: "10px 12px", background: "#e3f2fd", textAlign: "center" }}>📥 Gelen Kayıt</th>
                          )}
                          {["ikisindeDe", "sadeceGiden"].includes(gelenGidenFiltre) && (
                            <th style={{ border: "1px solid #ddd", padding: "10px 12px", background: "#e8f5e9", textAlign: "center" }}>📤 Giden Kayıt</th>
                          )}
                        </tr>
                      </thead>
                      <tbody>
                        {gosterilen.map((satir, idx) => (
                          <tr key={idx} style={{ background: idx % 2 === 0 ? "#fff" : "#fafafa" }}>
                            <td style={{ border: "1px solid #ddd", padding: "8px 12px", color: "#888", fontSize: "0.85rem" }}>{idx + 1}</td>
                            <td style={{ border: "1px solid #ddd", padding: "8px 12px", fontWeight: "bold", color: "#333" }}>
                              {satir["Ad Soyad"]}
                            </td>
                            <td style={{ border: "1px solid #ddd", padding: "8px 12px", fontFamily: "monospace", fontSize: "0.95rem" }}>
                              {satir["TCKN / YKN"]}
                            </td>
                            {["ikisindeDe", "sadeceGelen"].includes(gelenGidenFiltre) && (
                              <td style={{ border: "1px solid #ddd", padding: "8px 12px", textAlign: "center", background: "#f3f8ff" }}>
                                <strong style={{ color: "#1565c0" }}>{satir["Gelen Kayıt Sayısı"]}</strong>
                              </td>
                            )}
                            {["ikisindeDe", "sadeceGiden"].includes(gelenGidenFiltre) && (
                              <td style={{ border: "1px solid #ddd", padding: "8px 12px", textAlign: "center", background: "#f3fff4" }}>
                                <strong style={{ color: "#2e7d32" }}>{satir["Giden Kayıt Sayısı"]}</strong>
                              </td>
                            )}
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                ) : (
                  <div style={{ padding: "20px", textAlign: "center", color: "#888", background: "#fafafa", borderRadius: "8px", border: "1px solid #eee" }}>
                    Bu kategoride eşleşen kişi bulunamadı.
                  </div>
                )}
              </div>
            );
          })()}
        </>
      )}
    </section>

        {/* GSM ANALİZİ BÖLÜMÜ */}
    <section className="kart" style={{ marginTop: "2rem" }}>
      <h2>📱 GSM Numarası Analizi</h2>
      <p className="bilgi">
        Şüpheli listesinde yer alan <strong>GSM Numaralarını</strong>, yükleyeceğiniz Excel dosyasındaki ilgili sütunda esnek olarak arar. Başında sıfır olması, boşluklu yazılması veya aynı hücrede birden fazla numara olması eşleşmeyi engellemez.
      </p>

      {/* Analiz Türü Seçimi */}
      <div style={{ marginBottom: "15px", display: "flex", gap: "20px", alignItems: "center", background: "#f3e5f5", padding: "12px 16px", borderRadius: "8px", border: "1px solid #ce93d8" }}>
        <label style={{ cursor: "pointer", display: "flex", alignItems: "center", gap: "6px", fontWeight: gsmAnalizTuru === "word" ? "bold" : "normal", color: "#4a148c" }}>
          <input type="radio" name="gsmAnalizTuru" value="word" checked={gsmAnalizTuru === "word"} onChange={() => { setGsmAnalizTuru("word"); setGsmSonuc(null); setGsmOnizleme(null); setGsmKaynakOnizleme(null); setGsmHata(""); setGsmKaynakHata(""); }} />
          Word Listesi ile Karşılaştır
        </label>
        <label style={{ cursor: "pointer", display: "flex", alignItems: "center", gap: "6px", fontWeight: gsmAnalizTuru === "excel" ? "bold" : "normal", color: "#4a148c" }}>
          <input type="radio" name="gsmAnalizTuru" value="excel" checked={gsmAnalizTuru === "excel"} onChange={() => { setGsmAnalizTuru("excel"); setGsmSonuc(null); setGsmOnizleme(null); setGsmKaynakOnizleme(null); setGsmHata(""); setGsmKaynakHata(""); }} />
          İki Excel Dosyasını Karşılaştır
        </label>
      </div>

      {gsmAnalizTuru === "word" && veriListesi.filter(v => !v.isSilinmis).length === 0 ? (
        <div style={{ padding: "20px", background: "#fff3cd", border: "1px solid #ffeeba", borderRadius: "8px", color: "#856404", marginTop: "15px" }}>
          <strong>⚠️ Dikkat:</strong> İşleme başlamak için lütfen önce sayfanın en üstünden <strong>Word dosyanızı yükleyin</strong>.
        </div>
      ) : gsmAnalizTuru === "excel" && !gsmKaynakOnizleme ? (
        <div style={{ marginTop: "1rem", background: "#f8f9fa", padding: "15px", borderRadius: "8px", border: "1px solid #ddd" }}>
          <label style={{ display: "block", fontSize: "0.85rem", marginBottom: "4px", fontWeight: "bold", color: "#444" }}>
            1. Şüpheli Listesi Excel Dosyası (Kaynak) Yükle
          </label>
          <input
            ref={gsmKaynakInputRef}
            type="file"
            accept=".xlsx, .xls"
            disabled={gsmKaynakYukleniyor}
            onChange={async (e) => {
              const dosya = e.target.files[0];
              if (!dosya) return;
              setGsmKaynakYukleniyor(true);
              setGsmKaynakHata("");
              try {
                const buf = await dosyaArrayBufferOku(dosya);
                const wb = XLSX.read(new Uint8Array(buf), { type: "array" });
                const sayfaAdi = wb.SheetNames[0];
                const json = XLSX.utils.sheet_to_json(wb.Sheets[sayfaAdi], { defval: "", raw: false });
                if (json.length === 0) { setGsmKaynakHata("Yüklenen kaynak Excel boş."); return; }
                const keys = Object.keys(json[0]);
                const kb = (k) => k.replace(/\s+/g, "").toLocaleLowerCase("tr-TR");
                
                let onerilenAd = keys.find(k => kb(k).includes("ad") && kb(k).includes("soyad")) || keys.find(k => kb(k).includes("isim")) || keys[0];
                let onerilenGsm = keys.find(k => kb(k).includes("telefon")) || keys.find(k => kb(k).includes("gsm")) || keys.find(k => kb(k).includes("iletisim")) || keys.find(k => kb(k).includes("numara")) || keys[1] || keys[0];

                setGsmKaynakOnizleme({
                  sayfaAdi, json, keys,
                  secilenAdKolonu: onerilenAd,
                  secilenGsmKolonu: onerilenGsm
                });
              } catch (err) {
                setGsmKaynakHata("Dosya okunurken hata oluştu: " + err.message);
              } finally {
                setGsmKaynakYukleniyor(false);
                if (gsmKaynakInputRef.current) gsmKaynakInputRef.current.value = null;
              }
            }}
          />
          {gsmKaynakYukleniyor && <span style={{ marginLeft: "10px", color: "#2b5797", fontWeight: "bold" }}>Kaynak dosya okunuyor...</span>}
          {gsmKaynakHata && <div style={{ marginTop: "10px", color: "#721c24", fontWeight: "bold" }}>⚠️ {gsmKaynakHata}</div>}
        </div>
      ) : (
        <>
          {gsmAnalizTuru === "excel" && gsmKaynakOnizleme && (
             <div style={{ padding: "12px", background: "#e8f5e9", border: "1px solid #a5d6a7", borderRadius: "8px", marginTop: "1rem", display: "flex", justifyContent: "space-between", alignItems: "center" }}>
                <div>
                  <strong>✅ 1. Adım Tamamlandı:</strong> "{gsmKaynakOnizleme.sayfaAdi}" ({gsmKaynakOnizleme.json.length} satır) kaynak olarak yüklendi.<br/>
                  <span style={{ fontSize: "0.85rem", color: "#2e7d32" }}>Şimdi lütfen aranacak (hedef) Excel dosyasını aşağıya yükleyin.</span>
                </div>
                <button onClick={() => setGsmKaynakOnizleme(null)} style={{ padding: "6px 12px", borderRadius: "6px", cursor: "pointer" }}>↩ Değiştir</button>
             </div>
          )}

          <div style={{ marginTop: "1rem", background: "#f8f9fa", padding: "15px", borderRadius: "8px", border: "1px solid #ddd" }}>
            <label style={{ display: "block", fontSize: "0.85rem", marginBottom: "4px", fontWeight: "bold", color: "#444" }}>
              {gsmAnalizTuru === "excel" ? "2. İçinde Telefon Numaraları Aranan Excel Dosyası (Hedef)" : "İçinde Telefon Numaraları Aranan Excel Dosyası (.xlsx, .xls)"}
            </label>
            <input
              ref={gsmInputRef}
              type="file"
              accept=".xlsx, .xls"
              disabled={gsmYukleniyor}
              onChange={async (e) => {
                const dosya = e.target.files[0];
                if (!dosya) return;
                setGsmYukleniyor(true);
                setGsmHata("");
                setGsmSonuc(null);
                setGsmOnizleme(null);
                try {
                  const buf = await dosyaArrayBufferOku(dosya);
                  const wb = XLSX.read(new Uint8Array(buf), { type: "array" });
                  const sayfaAdi = wb.SheetNames[0];
                  const json = XLSX.utils.sheet_to_json(wb.Sheets[sayfaAdi], { defval: "", raw: false });
                  if (json.length === 0) {
                    setGsmHata("Yüklenen Excel dosyası boş.");
                    return;
                  }
                  const keys = Object.keys(json[0]);
                  
                  const kb = (k) => k.replace(/\s+/g, "").toLocaleLowerCase("tr-TR");
                  let onerilenGsm = keys.find(k => kb(k).includes("telefon")) || keys.find(k => kb(k).includes("gsm")) || keys.find(k => kb(k).includes("iletisim")) || keys.find(k => kb(k).includes("numara")) || keys.find(k => kb(k).includes("posta")) || keys[0];

                  setGsmOnizleme({
                    sayfaAdi, json, keys,
                    secilenGsmKolonu: onerilenGsm
                  });
                } catch (err) {
                  setGsmHata("Dosya okunurken hata oluştu: " + err.message);
                } finally {
                  setGsmYukleniyor(false);
                  if (gsmInputRef.current) gsmInputRef.current.value = null;
                }
              }}
            />
            {gsmYukleniyor && <span style={{ marginLeft: "10px", color: "#2b5797", fontWeight: "bold" }}>Dosya okunuyor...</span>}
          </div>

          {gsmHata && (
            <div style={{ marginTop: "1rem", padding: "12px 16px", background: "#fdecea", border: "1px solid #f5c6cb", borderRadius: "6px", color: "#721c24", whiteSpace: "pre-wrap" }}>
              ⚠️ {gsmHata}
            </div>
          )}

          {gsmOnizleme && !gsmSonuc && (() => {
            const oz = gsmOnizleme;
            const selectStyle = { padding: "6px 10px", borderRadius: "6px", border: "1px solid #bbb", fontSize: "0.88rem", width: "100%", background: "#fff" };
            return (
              <div style={{ marginTop: "1.5rem", background: "#f3e5f5", border: "1px solid #ce93d8", borderRadius: "10px", padding: "20px" }}>
                <h3 style={{ margin: "0 0 14px 0", fontSize: "1rem", color: "#4a148c" }}>
                  📋 Sütunları Seçin ve Analiz Edin
                </h3>

                {gsmAnalizTuru === "excel" && gsmKaynakOnizleme && (
                  <div style={{ background: "#fff", borderRadius: "8px", padding: "14px", marginBottom: "14px", border: "1px solid #ccc" }}>
                    <h4 style={{ margin: "0 0 10px 0", color: "#2e7d32" }}>📥 Kaynak (Şüpheli) Excel Ayarları</h4>
                    <label style={{ display: "block", fontSize: "0.82rem", fontWeight: "bold", marginBottom: "4px" }}>Ad Soyad Sütunu:</label>
                    <select style={selectStyle} value={gsmKaynakOnizleme.secilenAdKolonu} onChange={e => setGsmKaynakOnizleme(prev => ({ ...prev, secilenAdKolonu: e.target.value }))}>
                      {gsmKaynakOnizleme.keys.map(k => <option key={k} value={k}>{k} — örn: {gsmKaynakOnizleme.json[0]?.[k] ?? ""}</option>)}
                    </select>
                    
                    <label style={{ display: "block", fontSize: "0.82rem", fontWeight: "bold", marginTop: "10px", marginBottom: "4px" }}>Telefon / GSM Sütunu:</label>
                    <select style={selectStyle} value={gsmKaynakOnizleme.secilenGsmKolonu} onChange={e => setGsmKaynakOnizleme(prev => ({ ...prev, secilenGsmKolonu: e.target.value }))}>
                      {gsmKaynakOnizleme.keys.map(k => <option key={k} value={k}>{k} — örn: {gsmKaynakOnizleme.json[0]?.[k] ?? ""}</option>)}
                    </select>
                  </div>
                )}

                <div style={{ background: "#fff", borderRadius: "8px", padding: "14px", border: "1px solid #ccc" }}>
                  <h4 style={{ margin: "0 0 10px 0", color: "#1565c0" }}>🔍 Hedef (Aranan) Excel Ayarları</h4>
                  <label style={{ display: "block", fontSize: "0.82rem", fontWeight: "bold", marginBottom: "4px" }}>Telefon Numaralarının Bulunduğu Excel Sütunu:</label>
                  <select style={selectStyle} value={oz.secilenGsmKolonu} onChange={e => setGsmOnizleme(prev => ({ ...prev, secilenGsmKolonu: e.target.value }))}>
                    <option value="TÜM SÜTUNLARDA ARA" style={{ fontWeight: "bold", color: "#d32f2f" }}>🔍 Tüm Sütunlarda Ara (Genel Tarama)</option>
                    {oz.keys.map(k => <option key={k} value={k}>{k} — örn: {oz.json[0]?.[k] ?? ""}</option>)}
                  </select>
                </div>

                <div style={{ marginTop: "20px", display: "flex", gap: "12px", justifyContent: "flex-end" }}>
                  <button
                    style={{ padding: "8px 18px", borderRadius: "6px", border: "1px solid #bbb", background: "#eee", color: "#555", cursor: "pointer" }}
                    onClick={() => { setGsmOnizleme(null); setGsmHata(""); }}
                  >İptal</button>
                  <button
                    style={{ padding: "10px 28px", borderRadius: "6px", border: "none", background: "#6a1b9a", color: "white", fontWeight: "bold", fontSize: "1rem", cursor: "pointer" }}
                    onClick={() => {
                      const { json, keys, secilenGsmKolonu } = gsmOnizleme;
                      const getGsmRoots = (str) => {
                        if (!str) return [];
                        const ham = str.toString();
                        const roots = [];

                        /**
                         * Türk GSM numarası tespiti — geniş format desteği:
                         *   0533 160 62 00      boşluklu yerel
                         *   05331606200         bitişik yerel (0'lı)
                         *   5331606200          bitişik yerel (0'sız)
                         *   0533-160-62-00      tireli yerel
                         *   +905331606200       uluslararası +90 öneki
                         *   +90 533 160 62 00   uluslararası +90 + boşluklu
                         *   905331606200        uluslararası 90 öneki
                         *   90 533 160 62 00    uluslararası 90 + boşluklu
                         *   905331606200@s.w.net WhatsApp ID formatı
                         *
                         * Strateji: Metni olası numara başlangıçlarına göre parçalara ayır,
                         * her parçadan ayırıcıları (boşluk/tire/nokta/parantez) sıyır,
                         * geri kalan rakamları normalize et, 10 haneli 5XXXXXXXXX kökü al.
                         */

                        // Aşama 1: Rakamlar arasında boşluk/tire/parantez/nokta olabilen
                        //          yerel ve uluslararası format yakalama.
                        //          [\s.\-()]* ile ayırıcılara izin ver.
                        const genel = /(?:\+?\s*9\s*0[\s.\-()])?\s*(0?\s*5(?:[\s.\-()]*\d){9})/g;
                        let m;
                        while ((m = genel.exec(ham)) !== null) {
                          const sadeceSayilar = m[1].replace(/\D/g, "");
                          let kok = sadeceSayilar.startsWith("0")
                            ? sadeceSayilar.substring(1)
                            : sadeceSayilar;
                          if (kok.length === 10 && kok.startsWith("5")) roots.push(kok);
                        }

                        // Aşama 2: +90 veya 90 önekinin hemen ardından gelen (0'sız) numaralar
                        //          Örn: +905331606200, 905332649366, +90 533 160 62 00
                        const intl = /(?:\+\s*90|(?<!\d)90)[\s.\-()]*(5(?:[\s.\-()]*\d){9})/g;
                        while ((m = intl.exec(ham)) !== null) {
                          const kok = m[1].replace(/\D/g, "");
                          if (kok.length === 10 && kok.startsWith("5")) roots.push(kok);
                        }

                        // Aşama 3: WhatsApp/Telegram "@" formatı
                        //          Örn: 905331606200@s.whatsapp.net
                        const at = /(?:\+?90)?(5\d{9})@/g;
                        while ((m = at.exec(ham)) !== null) {
                          const kok = m[1];
                          if (kok.length === 10 && kok.startsWith("5")) roots.push(kok);
                        }

                        return [...new Set(roots)];
                      };

                      let islenecekKisiler = [];
                      if (gsmAnalizTuru === "word") {
                         islenecekKisiler = veriListesi.filter(v => !v.isSilinmis).map(kisi => ({
                            ad: kisi["Ad Soyad"] || "—",
                            gsmHam: kisi["GSM NO"] || "—"
                         }));
                      } else {
                         islenecekKisiler = gsmKaynakOnizleme.json.map(satir => ({
                            ad: satir[gsmKaynakOnizleme.secilenAdKolonu] || "—",
                            gsmHam: satir[gsmKaynakOnizleme.secilenGsmKolonu] || "—"
                         }));
                      }
                      
                      const wordGsmMap = new Map(); // root => Array of { Word Ad Soyad, Orijinal Numaralar }
                      islenecekKisiler.forEach(kisi => {
                        const roots = getGsmRoots(kisi.gsmHam);
                        roots.forEach(r => {
                          if (!wordGsmMap.has(r)) wordGsmMap.set(r, []);
                          wordGsmMap.get(r).push({
                            "Word Ad Soyad": kisi.ad,
                            "Word'deki Tüm Numaralar": kisi.gsmHam
                          });
                        });
                      });

                      const eslesenSatirlar = [];

                      json.forEach((satir, idx) => {
                        let aranacakMetin = "";
                        if (secilenGsmKolonu === "TÜM SÜTUNLARDA ARA") {
                           aranacakMetin = Object.values(satir).join(" ");
                        } else {
                           aranacakMetin = satir[secilenGsmKolonu];
                        }
                        const excelRoots = getGsmRoots(aranacakMetin);
                        let matchedInfo = null;
                        let matchedRoot = null;

                        for (const er of excelRoots) {
                          if (wordGsmMap.has(er)) {
                            matchedRoot = er;
                            matchedInfo = wordGsmMap.get(er)[0]; // Ilk eslesen kisiyi al
                            break;
                          }
                        }

                        if (matchedInfo) {
                          eslesenSatirlar.push({
                            "_eslesme": {
                              wordAd: matchedInfo["Word Ad Soyad"],
                              wordGSM: matchedInfo["Word'deki Tüm Numaralar"],
                              eslesenKok: matchedRoot
                            },
                            ...satir
                          });
                        }
                      });

                      setGsmSonuc({
                        eslesenSatirlar,
                        excelKolonlari: keys,
                        toplamWordKisi: islenecekKisiler.length,
                        toplamExcelSatir: json.length,
                        sayfaAdi: oz.sayfaAdi
                      });
                    }}
                  >🔍 Analiz Et</button>
                </div>
              </div>
            );
          })()}

          {gsmSonuc && (() => {
            const s = gsmSonuc;

            const excelIndir = async () => {
              try {
                const wbOut = new ExcelJS.Workbook();
                const ws = wbOut.addWorksheet("Eşleşen GSMler");
                if (s.eslesenSatirlar.length === 0) return;
                
                const gosterilecekKolonlar = ["Eşleşen Şüpheli (Kaynak)", "Kaynak Kaydındaki Numaralar", "Eşleşen Kök", ...s.excelKolonlari];
                ws.columns = gosterilecekKolonlar.map(k => ({ header: k, key: k, width: Math.max(k.length + 4, 15) }));
                ws.getRow(1).font = { bold: true };
                ws.getRow(1).fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFF3E5F5" } };
                
                s.eslesenSatirlar.forEach(satir => {
                  const row = {
                    "Eşleşen Şüpheli (Kaynak)": satir._eslesme.wordAd,
                    "Kaynak Kaydındaki Numaralar": satir._eslesme.wordGSM,
                    "Eşleşen Kök": satir._eslesme.eslesenKok,
                  };
                  s.excelKolonlari.forEach(k => { row[k] = satir[k] ?? ""; });
                  ws.addRow(row);
                });

                const buf = await wbOut.xlsx.writeBuffer();
                const blob = new Blob([buf], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
                const link = document.createElement("a");
                link.href = URL.createObjectURL(blob);
                link.download = `GSM_Eslesme_Sonuclari_${new Date().getTime()}.xlsx`;
                document.body.appendChild(link);
                link.click();
                document.body.removeChild(link);
                setTimeout(() => URL.revokeObjectURL(link.href), 1000);
              } catch (err) { alert("Excel indirme hatası: " + err.message); }
            };

            return (
              <div style={{ marginTop: "1.5rem" }}>
                <div style={{ background: "#f5f5f5", borderRadius: "8px", padding: "10px 16px", fontSize: "0.82rem", color: "#555", marginBottom: "16px", display: "flex", justifyContent: "space-between", alignItems: "center" }}>
                  <div>
                    {(() => {
                      const benzersizKisiler = new Set(s.eslesenSatirlar.map(r => r._eslesme.wordAd)).size;
                      return (
                        <>
                          <strong>İşlem Özeti:</strong> Kaynaktaki <strong>{s.toplamWordKisi}</strong> kişinin GSM numaraları, Hedefteki <strong>{s.toplamExcelSatir}</strong> satır ile karşılaştırıldı.{" "}
                          <strong>{s.eslesenSatirlar.length}</strong> satırda eşleşme bulundu
                          {s.eslesenSatirlar.length > 0 && (
                            <> (<strong style={{ color: "#6a1b9a" }}>{benzersizKisiler} benzersiz kişi</strong>)</>
                          )}.
                        </>
                      );
                    })()}
                  </div>
                  <button
                    onClick={() => { setGsmSonuc(null); setGsmOnizleme(null); }}
                    style={{ padding: "3px 10px", borderRadius: "4px", border: "1px solid #bbb", background: "#eee", cursor: "pointer", fontSize: "0.8rem" }}
                  >↩ Yeni Dosya İle Analiz Et</button>
                </div>

                <div style={{ display: "flex", justifyContent: "flex-end", marginBottom: "10px" }}>
                  <button onClick={excelIndir} style={{ padding: "8px 16px", borderRadius: "6px", cursor: "pointer", fontWeight: "bold", fontSize: "0.9rem", background: "#6a1b9a", color: "white", border: "2px solid #6a1b9a" }}>
                    📊 Tüm Tabloyu Excel İndir
                  </button>
                </div>

                {s.eslesenSatirlar.length > 0 ? (
                  <div style={{ overflowX: "auto", border: "1px solid #ddd", borderRadius: "8px", background: "#fff", maxWidth: "100%" }}>
                    <table className="tablo" style={{ width: "100%", borderCollapse: "collapse", whiteSpace: "nowrap" }}>
                      <thead>
                        <tr>
                          <th style={{ border: "1px solid #ddd", padding: "10px 12px", background: "#f3e5f5", textAlign: "left", position: "sticky", left: 0, zIndex: 2 }}>Eşleşen Şüpheli (Kaynak)</th>
                          <th style={{ border: "1px solid #ddd", padding: "10px 12px", background: "#f3e5f5", textAlign: "left", position: "sticky", left: "180px", zIndex: 2 }}>Eşleşen Kök</th>
                          {s.excelKolonlari.map(k => (
                            <th key={k} style={{ border: "1px solid #ddd", padding: "10px 12px", background: "#f2f2f2", textAlign: "left" }}>{k}</th>
                          ))}
                        </tr>
                      </thead>
                      <tbody>
                        {s.eslesenSatirlar.map((satir, idx) => (
                          <tr key={idx} style={{ background: idx % 2 === 0 ? "#fff" : "#fafafa" }}>
                            <td style={{ border: "1px solid #ddd", padding: "8px 12px", fontWeight: "bold", color: "#4a148c", position: "sticky", left: 0, zIndex: 1, background: idx % 2 === 0 ? "#fff" : "#fafafa" }}>
                              {satir._eslesme.wordAd}
                            </td>
                            <td style={{ border: "1px solid #ddd", padding: "8px 12px", fontFamily: "monospace", fontSize: "0.95rem", color: "#8e24aa", position: "sticky", left: "180px", zIndex: 1, background: idx % 2 === 0 ? "#fff" : "#fafafa" }}>
                              {satir._eslesme.eslesenKok}
                            </td>
                            {s.excelKolonlari.map(k => (
                              <td key={k} style={{ border: "1px solid #ddd", padding: "8px 12px", color: "#333", fontSize: "0.85rem" }}>
                                {satir[k]}
                              </td>
                            ))}
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                ) : (
                  <div style={{ padding: "20px", textAlign: "center", color: "#888", background: "#fafafa", borderRadius: "8px", border: "1px solid #eee" }}>
                    Aranan numaralar ile eşleşen hiçbir hedef kaydı bulunamadı.
                  </div>
                )}
              </div>
            );
          })()}
        </>
      )}
    </section>
    </>
  );
}