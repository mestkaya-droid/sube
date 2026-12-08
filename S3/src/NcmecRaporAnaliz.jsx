import { s3Storage } from "./s3Storage.js";
import React, { useState, useRef, useCallback, useEffect, useMemo } from "react";
import {
  SYNC_ANAHTAR_NCMEC_ARSIV,
  SYNC_ANAHTAR_IP_TALEP_OPERATORLER,
  SYNC_ANAHTAR_NCMEC_MATBU_SABLONLAR
} from "./syncArsivAnahtarlari.js";
import {
  ORIJINAL_FORMAT_ID,
  AKTIF_FORMAT_YEREL_ANAHTAR,
  buroAmiriYetkiliMi,
  matbuSablonVeritabaniOku,
  matbuSablonVeritabaniKaydet,
  sablonMetniDoldur,
  metinBicimParcalari,
  bolumAltMatbuParagraflariGetir,
  formatliDosyaYorumuOlustur,
  formatliSonucMetniOlustur,
  espKurumBilgisiCoz
} from "./ncmecMatbuSablonHelper.js";
import NcmecMatbuSablonModal from "./NcmecMatbuSablonModal.jsx";
import { pdfjsLib } from "./pdfHelper.js";
import {
  Document, Packer, Paragraph, TextRun, Table as DocxTable, TableRow, TableCell,
  WidthType, BorderStyle, VerticalAlign, AlignmentType, ImageRun, ShadingType,
  Footer, PageNumber, TableLayoutType
} from "docx";

// Word tablolarında sütun genişliklerinin Word tarafından içeriğe göre yeniden
// hesaplanmasını (otomatik sığdırma) engellemek için sabit düzen (fixed layout) uygulanır.
// Böylece önizlemedeki sütun oranları Word'de birebir korunur.
class Table extends DocxTable {
  constructor(opts = {}) {
    super(opts && opts.columnWidths && !opts.layout ? { layout: TableLayoutType.FIXED, ...opts } : opts);
  }
}
import {
  OZET_BASLIK_TR, OZET_GIRIS_TR, OZET_NOT_TR,
  NCMEC_TANITIM_TR, BOLUM_A_BASLIK_TR, BOLUM_A_ACIKLAMA_TR, BOLUM_A_KAPANIS_TR,
  BOLUM_B_BASLIK_TR, BOLUM_B_KUTU_TR, BOLUM_B_ACIKLAMA_BASLIK_TR,
  BOLUM_B_GEO_LOOKUP_TR, BOLUM_B_GEO_NOT_TR, BOLUM_B_DECONF_BASLIK_TR,
  BOLUM_B_DECONF_NOT_TR, BOLUM_B_KAPANIS_TR,
  BOLUM_C_BASLIK_TR, BOLUM_C_KUTU_TR, BOLUM_C_DIPNOT_TR, BOLUM_C_ILETISIM_TR,
  AY_ADLARI_TR, olayTuruTr, rolTr, tabloBaslikTr, kolonBaslikTr, etiketTr,
  espSektorKodTr, loginTurTr, dogrulandiTr, tahminiKonumTr
} from "./ncmecDictionary.js";
import { sayfaTablolariniTespitEt } from "./ncmecTableDetector.js";

// ─── Yardımcı dönüşüm fonksiyonları ─────────────────────────────────────────

// MM-DD-YYYY → DD/MM/YYYY
function tarihCevir(str) {
  if (!str) return str;
  const m = str.match(/^(\d{2})-(\d{2})-(\d{4})$/);
  if (m) return `${m[2]}/${m[1]}/${m[3]}`;
  return str;
}

// "HH:MM:SS" → +3 saat ekle
function saatEkle3(saatStr) {
  const m = saatStr.match(/^(\d{2}):(\d{2}):(\d{2})$/);
  if (!m) return saatStr;
  let s = parseInt(m[1]) + 3;
  if (s >= 24) s -= 24;
  return `${String(s).padStart(2, "0")}:${m[2]}:${m[3]}`;
}

// "MM-DD-YYYY HH:MM:SS UTC" veya "January 8, 2024 at 20:12:25 UTC" → "DD/MM/YYYY HH:MM:SS TSİ"
// Tarihten önce/sonra gelen metin (kullanıcı adı, ID vb.) korunur, sadece tarih kısmı değiştirilir.
// UTC bileşenlerini +3 saat ekleyerek TSİ biçimine çevirir (gün/ay/yıl taşmasını doğru yönetir)
function tsiBicim(y, mo, d, h, mi, s) {
  const t = new Date(Date.UTC(y, mo - 1, d, h + 3, mi, s));
  const p = (n) => String(n).padStart(2, "0");
  return `${p(t.getUTCDate())}/${p(t.getUTCMonth() + 1)}/${t.getUTCFullYear()} ${p(t.getUTCHours())}:${p(t.getUTCMinutes())}:${p(t.getUTCSeconds())} TSİ`;
}

function utcToTsi(str) {
  if (!str) return str;
  let s = String(str);
  if (/\bTSİ\b/i.test(s) && !/\bUTC\b/i.test(s)) return s;

  // 1) YYYY-MM-DD HH:mm:ss (UTC veya Z veya etiketsiz)
  s = s.replace(/(?<!\d)(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})[T\s]+(\d{1,2}):(\d{2}):(\d{2})(?:\.\d+)?(?:\s*UTC|\s*Z)?(?!\s*TSİ)/gi, (match, y, mo, d, h, mi, sec) => {
    return tsiBicim(+y, +mo, +d, +h, +mi, +sec);
  });

  // 2) MM-DD-YYYY HH:mm:ss (UTC veya Z)
  s = s.replace(/(?<!\d)(\d{2})[-/.](\d{2})[-/.](\d{4})[T\s]+(\d{2}):(\d{2}):(\d{2})(?:\.\d+)?(?:\s*UTC|\s*Z)(?!\s*TSİ)/gi, (match, mo, d, y, h, mi, sec) => {
    return tsiBicim(+y, +mo, +d, +h, +mi, +sec);
  });

  // 3) Month DD, YYYY at HH:mm:ss UTC
  const aylar = {
    january: 1, february: 2, march: 3, april: 4, may: 5, june: 6,
    july: 7, august: 8, september: 9, october: 10, november: 11, december: 12
  };
  s = s.replace(/([A-Za-z]+)\s+(\d{1,2}),\s+(\d{4})\s+at\s+(\d{1,2}):(\d{2}):(\d{2})\s*UTC(?!\s*TSİ)/gi, (match, mon, d, y, h, mi, sec) => {
    const ay = aylar[mon.toLowerCase()];
    if (!ay) return match;
    return tsiBicim(+y, ay, +d, +h, +mi, +sec);
  });

  return s;
}

const utcMetniniTsiYap = utcToTsi;



function espSatirCevir(str) {
  if (!str) return "";
  return str
    .replace(/^Business\s+Address\s*:?/i, "İş Adresi:")
    .replace(/\bBusiness\s+Address\s*:/gi, "İş Adresi:")
    .replace(/\bFacebook\s+Reporting\b/gi, "Facebook Raporlama")
    .replace(/\bInstagram\s+Reporting\b/gi, "Instagram Raporlama")
    .replace(/\b([A-Za-z0-9_.-]+)\s+Reporting\b/g, "$1 Raporlama");
}

function tocBaslikCevir(str) {
  if (!str) return "";
  let s = str.trim();

  // Section ana başlıkları (ör. Section A: Reported Information)
  const secM = s.match(/^Section\s+([A-Z]):\s*(.*)$/i);
  if (secM) {
    const harf = secM[1].toUpperCase();
    const rest = secM[2].trim();
    let restTr = rest;
    if (/Reported\s+Information/i.test(rest)) restTr = "Bildirilen Bilgiler";
    else if (/Automated\s+Information\s+Added\s+by\s+NCMEC\s+Systems/i.test(rest)) restTr = "NCMEC Sistemleri Tarafından Eklenen Otomatik Bilgiler";
    else if (/Additional\s+Information\s+Provided\s+by\s+NCMEC/i.test(rest)) restTr = "NCMEC Tarafından Sağlanan Ek Bilgiler";
    else if (/Law\s+Enforcement\s+Contact\s+Information/i.test(rest)) restTr = "Kolluk Temas Bilgileri";
    return `Bölüm ${harf}: ${restTr}`;
  }

  // Alt maddeler
  if (/^Reporting\s+Electronic\s+Service\s+Provider/i.test(s)) return "Bildirim Yapan Elektronik Servis Sağlayıcı (ESP)";
  if (/^Relevant\s+Terms\s+of\s+Service/i.test(s)) return "İlgili Hizmet Şartları (Relevant Terms of Service)";
  if (/^Company\s+Information/i.test(s)) return "Şirket Bilgileri (Company Information)";
  if (/^Incident\s+Information/i.test(s)) return "Olay Bilgileri";
  if (/^Chat(?:\s*[\/\-]\s*Instant(?:\s+Messaging)?)?(?:\s*[:#]|$)/i.test(s)) return "Sohbet / Anlık Mesajlaşma";
  if (/^Child\s+Victim/i.test(s)) return "Çocuk Mağdur";
  if (/^Recipient/i.test(s)) return "Alıcı";
  if (/^Suspect/i.test(s)) return "Şüpheli";
  if (/^Additional\s+Information\s+Submitted/i.test(s)) return "Bildirim Yapan ESP Tarafından Sunulan Ek Bilgiler";
  if (/^Uploaded\s+File\s+Information/i.test(s)) return "Yüklenen Dosya Bilgileri";
  if (/^Explanation\s+of\s+Automated\s+Information/i.test(s)) return "Otomatik Bilgilerin Açıklaması (alfabetik sırayla)";
  if (/^Further\s+Information\s+on\s+Uploaded\s+Files/i.test(s)) return "Yüklenen Dosyalar Hakkında Ek Bilgi";
  if (/^(?:IP\s+)?Geo-Lookup\s*\(Suspect\)/i.test(s)) return "IP Coğrafi Konum Tespiti (Şüpheli)";
  if (/^(?:IP\s+)?Geo-Lookup\s*\(Child\s+Victim\)/i.test(s)) return "IP Coğrafi Konum Tespiti (Çocuk Mağdur)";
  if (/^(?:IP\s+)?Geo-Lookup\s*\(Recipient\)/i.test(s)) return "IP Coğrafi Konum Tespiti (Alıcı)";
  if (/^(?:IP\s+)?Geo-Lookup\s*\(Uploaded\s+Files\)/i.test(s)) return "IP Coğrafi Konum Tespiti (Yüklenen Dosyalar)";
  if (/^Phone\s+Number\s+Geo-Lookup/i.test(s)) return "Telefon Numarası Coğrafi Konum Tespiti (Çocuk Mağdur)";
  if (/^Auto\s+Refer/i.test(s)) return "Otomatik Sevk (Auto Refer)";
  if (/^External\s+Deconfliction/i.test(s)) return "Dış Kurum Çakışma / Eşleşme Sorgulaması (External Deconfliction)";
  if (/^Deconfliction/i.test(s)) return "Çatışma Giderme (Deconfliction)";
  if (/^NCMEC\s+Note\s*#?(\d+)/i.test(s)) {
    const num = s.match(/\d+/)?.[0] || "1";
    return `NCMEC Notu #${num}`;
  }
  if (/^Turkish\s+National\s+Police/i.test(s)) return "Türk Polis Teşkilatı";
  if (/^Philippine\s+Dept\.\s+of\s+Justice\s*-\s*Office\s+of\s+Cybercrime/i.test(s)) return "Filipinler Adalet Bakanlığı - Siber Suçlar Ofisi";
  if (/^Cyber\s+Police\s+Centre\s*-\s*Bangladesh/i.test(s)) return "Bangladeş Siber Polis Merkezi";
  if (/^Webpage\/URL/i.test(s)) return "Web Sayfası / URL";
  if (/^Reporter/i.test(s)) return "Bildiren Kişi / Şikayetçi";
  if (/^Files\s+Not\s+Viewed\s+by\s+NCMEC/i.test(s)) return "NCMEC Tarafından Görüntülenmeyen Dosyalar";
  if (/^Law\s+Enforcement/i.test(s)) return "Kolluk Kuvvetleri";

  return s;
}

/**
 * ESP Şirket Bilgileri (Company Information) metnini kurumsal adli Türkçeye çevirir.
 */
function companyInfoCevir(rawText) {
  if (!rawText) return "";

  // Google standart şirket bilgilendirme ve adli süreç açıklaması
  if (/apparent\s+child\s+sexual\s+abuse\s+material|18\s+USC\s+2256|transparencyreport\.google/i.test(rawText)) {
    const p1 = "Bu CyberTip ihbarının Bölüm A'sında bildirilen şüpheli çocuk cinsel istismarı materyali, Bölüm A'da tanımlanan Google hesabı bünyesinde tespit edilmiş ve ABD yasaları uyarınca Ulusal Kayıp ve İstismara Uğramış Çocuklar Merkezi'ne (NCMEC) bildirilmiştir. Google, 18 USC 2256 sayılı federal yasal tanım uyarınca şüpheli çocuk cinsel istismarı materyalini tespit eder ve bildirir. Google'ın şüpheli çocuk cinsel istismarı materyalini nasıl tespit ettiği ve bildirdiği hakkında daha fazla bilgi aşağıdaki bağlantılarda yer almaktadır:\n• https://transparencyreport.google.com/child-sexual-abuse-material/reporting?hl=en\n• https://support.google.com/transparencyreport/answer/10330933\n• https://protectingchildren.google/#fighting-abuse-on-our-own-platform-and-services";

    const p2 = "Kullanıcı adı, telefon numarası, doğum tarihi ve kurtarma e-posta adresi gibi hesap bilgileri kullanıcı tarafından Google'a sağlanmakta olup mevcut olduğunda NCMEC'e iletilmektedir. Bu bilgiler zaman içinde değişebilir ve/veya kullanıcının beyan ettiği hatalı verileri yansıtabilir; bağımsız olarak araştırılmalı ve teyit edilmelidir. Giriş (login) IP adresleri ve bildirilen şüpheli materyalin yükleme (upload) IP adresi gibi hesap kullanım kayıtları Google tarafından günlüğe kaydedilir ve mevcut olduğunda NCMEC'e bildirilir. Genel olarak bir raporda yükleme IP'si yer almıyorsa, bu durum Google'ın rapor anında bu bilgiye erişememesinden kaynaklanıyor olabilir. Google'ın elinde yükleme IP kaydı bulunduğu ölçüde, geçerli adli süreçlere yanıt olarak ifşa edilebilir. İhbarda bildirilen hesaplar işlem sürecinde devre dışı bırakılmış olabilir veya olmayabilir. NCMEC'e bildirilen içerikler ABD yasalarına uygun olarak muhafaza edilmektedir ve geçerli adli süreç kapsamında temin edilebilir. Google'ın ürün ve hizmetleriyle ilişkili çeşitli veri türleri için hangi adli sürecin gerekli olduğu hakkında ayrıntılı bilgiye Şeffaflık Raporu'ndan (Transparency Report) ulaşılabilir:\n• http://www.google.com/transparencyreport/userdatarequests/legalprocess/\nGoogle'dan ek veri talep edilmesi durumunda adli yazışmalarda bu rapor ve ilgili CyberTip numaralarının belirgin şekilde belirtilmesi gerekmektedir.";

    const p3 = "Bu CyberTip ihbarında yer alan \"Dosya Şirket Tarafından İncelendi mi?\" (Was File Reviewed by Company?) başlığı kapsamında: Google \"Evet\" (Yes) yanıtını verdiğinde, bildirilen dosya içeriğinin CyberTip gönderimi ile eş zamanlı olarak veya hemen öncesinde bir Google denetçisi tarafından görüntülendiği anlamına gelir. Google \"Hayır\" (No) yanıtını verdiğinde, dosya içeriğinin rapor oluşturulurken eş zamanlı incelenmediği, ancak geçmişte bir Google denetçisinin özet değeri (hash/dijital parmak izi) bildirilen görüntüyle eşleşen bir dosyayı incelediği ve çocuk pornografisi içerdiğini belirlediği anlamına gelir. Özellikle video içerikleri için Google \"Evet\" belirttiğinde, dosya içeriğinin açık CSAM içerdiğini doğrulamak amacıyla bir Google denetçisi tarafından incelendiği ve bu bilginin \"ek bilgiler\" alanında da yer alacağı anlamına gelir.";

    const p4 = "Bu CyberTip'te bildirilen çocuk cinsel istismarı materyali, Bölüm A'daki \"Raporlayan ESP Tarafından Sunulan Ek Bilgiler\" altında tanımlanan Google ürününde tespit edilmiştir. Bildirilen her dosya için yükleme IP bilgisi, dosyanın ilgili ürüne yüklendiği tarih ve saati gösterebilir.";

    const p5 = "Google Fotoğraflar ve Google Drive ürünleri bünyesinde tespit edilen içerikler için dosyalardaki EXIF verileri videolardan ayrılarak ayrı bir şekilde saklanabilir ve mevcut olduğunda NCMEC'e iletilir.";

    const p6 = "İki veya daha fazla dosyanın aynı hesap içinde aynı dosya adına sahip olması durumunda karışıklığı önlemek için \"Yüklenen Dosya Bilgileri\" bölümünde \"Dosya Adı\" (Filename) olarak benzersiz bir tanımlayıcı atanır. Tespit anındaki orijinal dosya adı ise \"Yüklenen Dosya Bilgileri\" bölümünde \"Dosyayla İlişkili Orijinal Dosya Adı\" (Original Filename Associated with File) olarak listelenir.";

    const p7 = "Google Fotoğraflar veya Google Drive'da bulunan şüpheli çocuk cinsel istismarı materyali, dosya bildirilen Google hesabı tarafından yüklendikten sonra tespit edilmiş ve NCMEC'e bildirilmiştir. Mevcut olduğunda bildirilen dosyanın yüklenmesinde kullanılan zaman, tarih ve IP adresi her dosya için Dosya Bilgileri'nde sunulmaktadır.\nGoogle'ın çevrim içi çocuk cinsel istismarı materyali ile nasıl mücadele ettiğine dair ek bilgilere aşağıdaki bağlantıdan erişilebilir:\n• https://support.google.com/transparencyreport/answer/10330933?hl=en#zippy=";

    return [p1, p2, p3, p4, p5, p6, p7].join("\n\n");
  }

  // Genel temizleme
  return rawText
    .replace(/CyberTipline\s+Report\s+\d+\s*\|\s*\d+/gi, "")
    .replace(/This\s+Report\s+is\s+provided\s+solely\s+for\s+informational\s+purposes[^\n]*/gi, "")
    .replace(/Please\s+treat\s+all\s+information[^\n]*/gi, "")
    .replace(/\n{3,}/g, "\n\n")
    .trim();
}

// ─── PDF metin çıkarma ────────────────────────────────────────────────────────

function itemsToLines(items) {
  // Metin bloklarını yukarıdan aşağıya (Y azalan) ve soldan sağa (X artan) sırala
  const sorted = [...items].sort((a, b) => {
    const yA = Math.round(a.transform[5]);
    const yB = Math.round(b.transform[5]);
    if (Math.abs(yA - yB) > 3) return yB - yA;
    return (a.transform[4] || 0) - (b.transform[4] || 0);
  });
  const satirlar = [];
  let mevcutSatir = "";
  let oncekiY = null;
  let oncekiXEnd = null;
  for (const item of sorted) {
    if (!("str" in item)) continue;
    const y = Math.round(item.transform[5]);
    const x = item.transform[4] || 0;
    const w = item.width || 0;
    if (oncekiY !== null && Math.abs(y - oncekiY) > 3) {
      if (mevcutSatir.trim()) satirlar.push(mevcutSatir);
      mevcutSatir = item.str;
    } else {
      if (
        mevcutSatir &&
        item.str &&
        !mevcutSatir.endsWith(" ") &&
        !item.str.startsWith(" ") &&
        oncekiXEnd !== null &&
        x - oncekiXEnd > 2
      ) {
        mevcutSatir += " ";
      }
      mevcutSatir += item.str;
    }
    oncekiY = y;
    oncekiXEnd = x + w;
  }
  if (mevcutSatir.trim()) satirlar.push(mevcutSatir);
  return satirlar;
}

async function pdfdenMetinCikar(dosya) {
  const arrayBuffer = await dosya.arrayBuffer();
  const pdf = await pdfjsLib.getDocument({
    data: new Uint8Array(arrayBuffer),
    useWorkerFetch: false, isEvalSupported: false, useSystemFonts: true
  }).promise;
  let tumMetin = "";
  const tumTablolar = [];

  for (let i = 1; i <= pdf.numPages; i++) {
    const page = await pdf.getPage(i);
    const vp = page.getViewport({ scale: 1.0 });
    const content = await page.getTextContent();
    const rawItems = content.items.filter(it => "str" in it && it.str !== "");

    // Sayfadaki tabloları evrensel koordinat analiziyle tespit et
    try {
      const sayfaTablolari = sayfaTablolariniTespitEt(rawItems);
      if (sayfaTablolari && sayfaTablolari.length > 0) {
        sayfaTablolari.forEach((tb, tbIdx) => {
          tumTablolar.push({
            id: `tablo_p${i}_${tbIdx + 1}`,
            sayfaNo: i,
            ...tb
          });
        });
      }
    } catch (_) {}

    // ESP bölümü iki sütunlu (Sol: Submitter, Sağ: Point of Contact) olduğu için
    // aynı Y koordinatındaki sol ve sağ sütun metinlerinin birbirine karışmasını önle
    const espBasItem = rawItems.find(it =>
      /Reporting\s+Electronic\s+Service\s+Provider|^ESP\s+Information|^Electronic\s+Service\s+Provider\s+Information/i.test(it.str.trim())
    );
    const hasSubmitterItem = rawItems.some(it => /Submitter/i.test(it.str));

    if (espBasItem && hasSubmitterItem) {
      const espY = espBasItem.transform[5];
      const sonrakiBasCandidates = rawItems.filter(it =>
        it.transform[5] < espY - 5 &&
        /^(Company\s+Information|Relevant\s+Terms\s+of\s+Service|Incident\s+Information|Child\s+Victim|Suspect|Additional\s+Information)/i.test(it.str.trim())
      );
      const bitisY = sonrakiBasCandidates.length > 0
        ? Math.max(...sonrakiBasCandidates.map(it => it.transform[5]))
        : -Infinity;
      const midX = vp.width * 0.45;

      const ustItems = [];
      const espSolItems = [];
      const espSagItems = [];
      const altItems = [];

      for (const it of rawItems) {
        const y = it.transform[5];
        const x = it.transform[4] || 0;
        if (y > espY + 2) {
          ustItems.push(it);
        } else if (y <= espY + 2 && y > bitisY + 2 && it !== espBasItem) {
          if (x < midX) espSolItems.push(it);
          else espSagItems.push(it);
        } else if (it !== espBasItem) {
          altItems.push(it);
        }
      }

      const sayfaSatirlari = [
        ...itemsToLines(ustItems),
        espBasItem.str.trim(),
        ...itemsToLines(espSolItems),
        ...itemsToLines(espSagItems),
        ...itemsToLines(altItems),
      ];
      tumMetin += sayfaSatirlari.join("\n") + "\n\n";
    } else {
      const satirlar = itemsToLines(rawItems);
      tumMetin += satirlar.join("\n") + "\n\n";
    }
  }
  return { tumMetin, tumTablolar };
}

// ─── PDF bölüm görüntüleri yakalama ──────────────────────────────────────────

// Canvas'ın altındaki gereksiz saf beyaz / boş alanı kırparak çerçeveyi içerik hizasına çeker
function trimCanvasBottom(canvas, minContentPadding = 8) {
  if (!canvas || canvas.height <= 30) return canvas;
  const W = canvas.width;
  const H = canvas.height;
  const ctx = canvas.getContext("2d");
  let imgData;
  try {
    imgData = ctx.getImageData(0, 0, W, H).data;
  } catch (_) {
    return canvas;
  }

  // Aşağıdan yukarıya tara: içerik (koyu/renkli piksel) bulunan son satırı bul
  // Kenardaki dikey çerçeve kalıntılarını hariç tutmak için %4 ile %96 arasını tara
  const xStart = Math.max(1, Math.round(W * 0.04));
  const xEnd = Math.min(W - 2, Math.round(W * 0.96));
  let lastContentY = -1;

  for (let y = H - 1; y >= 0; y--) {
    let rowHasContent = false;
    for (let x = xStart; x < xEnd; x++) {
      const idx = (y * W + x) * 4;
      const r = imgData[idx];
      const g = imgData[idx + 1];
      const b = imgData[idx + 2];
      const a = imgData[idx + 3];
      // Şeffaf olmayan ve saf beyazdan (<238) belirgin şekilde farklı piksel içeriktir
      if (a > 50 && (r < 238 || g < 238 || b < 238)) {
        rowHasContent = true;
        break;
      }
    }
    if (rowHasContent) {
      lastContentY = y;
      break;
    }
  }

  if (lastContentY < 0) return canvas;

  // Hedef yükseklik: son içerik satırı + boşluk payı
  const targetH = Math.min(H, lastContentY + minContentPadding + 1);

  // Eğer en az 10 piksel boşluk tasarrufu sağlanıyorsa kırp
  if (H - targetH >= 10 && targetH >= 30) {
    const trimmed = document.createElement("canvas");
    trimmed.width = W;
    trimmed.height = targetH;
    trimmed.getContext("2d").drawImage(canvas, 0, 0, W, targetH, 0, 0, W, targetH);
    return trimmed;
  }
  return canvas;
}

async function pdfBolumlerYakala(dosya) {
  const bolumler = {
    header: null,
    execSummary: null,
    disclaimer: null,
    toc: null,
    tocItems: [],
    sectionAIntro: null,
    esp: null,
    termsOfService: null,
    companyInfo: null,
    incident: null,
    webpage: null,
    chat: null,
    additionalInfo: null,
    uploadedFileCrops: [],
    sectionAConcludes: null,
    childVictims: [],
    recipients: [],
    reporters: [],
    suspects: [],
    // Şahıs ekran alıntılarındaki satır grupları (IP / Konum / Ek Bilgi) bant konumları — resimle aynı sırada
    sahisBantlari: { suspects: [], childVictims: [], recipients: [], reporters: [] },
    sectionB: [],
    secBIntro: null,
    secBExplanation: null,
    secBFurtherInfo: null,
    secBUploadedFileInfo: null,
    secBFilesCat: null,
    secBSuspectIp: null,
    secBVictimIp: null,
    secBRecipientIp: null,
    secBUploadedFilesIp: null,
    secBVictimPhone: null,
    secBAutoRefer: null,
    secBExternalDeconf: null,
    secBDeconfliction: null,
    secBConcludes: null,
    sectionC: null,
    secCIntro: null,
    secCFilesNotViewed: null,
    secCNote1: null,
    secCNotes: [],
    secCConcludes: null,
    sectionD: null,
  };

  try {
    const ab = await dosya.arrayBuffer();
    const pdf = await pdfjsLib.getDocument({
      data: new Uint8Array(ab),
      useWorkerFetch: false, isEvalSupported: false, useSystemFonts: true
    }).promise;

    const scale = 2.0;
    const PAD = 8 * scale;
    let lastSuspectCanvas = null;
    let lastSuspectStripMinX = null;
    let lastSuspectBands = null;
    let lastVictimBands = null;
    let lastVictimCanvas = null;
    let lastVictimStripMinX = null;
    let lastVictimTarget = null;
    let lastAddInfoCanvas = null;
    let lastAddInfoStripMinX = null;
    let lastUploadedFileCanvas = null;
    let lastUploadedFileStripMinX = null;
    let lastCompanyInfoCanvas = null;
    let lastCompanyInfoStripMinX = null;
    let lastConcludesCanvas = null;
    let lastDeconfP7Canvas = null;
    let lastSuspectIpCanvas = null;
    let lastAutoReferCanvas = null;
    let lastExtDeconfCanvas = null;
    let lastExecCanvas = null;
    let inSectionA = false;
    let inSectionBOrLater = false;
    let inSectionC = false;
    let activeSecCNote = null;

    for (let pageNum = 1; pageNum <= pdf.numPages; pageNum++) {
      const page = await pdf.getPage(pageNum);
      const vp = page.getViewport({ scale });
      const pageH = vp.height;
      const content = await page.getTextContent();

      const rawSortedItems = content.items
        .filter(i => i.str && i.str.trim())
        .map(i => ({
          text: i.str.trim(),
          pdfX: i.transform[4] || 0,
          pdfW: i.width || (i.str.trim().length * 4.5),
          canvasY: pageH - (i.transform[5] * scale),
        }))
        .sort((a, b) => {
          if (Math.abs(a.canvasY - b.canvasY) > 2.5 * scale) return a.canvasY - b.canvasY;
          return a.pdfX - b.pdfX;
        });

      // Aynı yatay satırda (Y farkı <= 2.5*scale) birbirine bitişik (X boşluğu < 28 PDF birimi) parçaları birleştir
      // Böylece sol sütun etiketi ile sağ sütun değeri ayrı kalırken, parçalanmış kırmızı başlıklar ve kapanış cümleleri tam eşleşir
      const items = [];
      for (const cur of rawSortedItems) {
        const prev = items[items.length - 1];
        if (
          prev &&
          Math.abs(cur.canvasY - prev.canvasY) <= 2.5 * scale &&
          cur.pdfX >= prev.pdfX &&
          (cur.pdfX - (prev.pdfX + prev.pdfW)) < 28
        ) {
          prev.text = `${prev.text} ${cur.text}`.replace(/\s+/g, " ").trim();
          prev.pdfW = Math.max(prev.pdfW, (cur.pdfX + cur.pdfW) - prev.pdfX);
        } else {
          items.push({ ...cur });
        }
      }

      let footerY = pageH;
      for (const item of items) {
        if (/This\s+Report\s+is\s+provided/i.test(item.text) || /Please\s+treat\s+all\s+information/i.test(item.text)) {
          if (item.canvasY < footerY) footerY = item.canvasY;
        }
      }

      // ── Yönetici Özeti ve NCMEC bilgilendirme notu (1. sayfa + olası 2. sayfa taşması) ──
      if (!bolumler.execSummary || !bolumler.disclaimer || lastExecCanvas) {
        const execItem  = items.find(i => /^Executive\s+Summary$/i.test(i.text));
        const incNote   = items.find(i => /^NCMEC\s+Incident\s+Type\s+is\s+based/i.test(i.text));
        const discStart = items.find(i => /^The\s+National\s+Center\s+for\s+Missing/i.test(i.text));
        const discEnd   = items.find(i => /accuracy\s+of\s+the\s+information\s+submitted/i.test(i.text));
        const execSingleOk = !bolumler.execSummary && execItem && incNote && incNote.canvasY > execItem.canvasY;
        const execMultiStart = !bolumler.execSummary && execItem && !incNote;
        const execMultiCont = !!(lastExecCanvas && incNote);
        const discOk = !bolumler.disclaimer && discStart && discEnd && discEnd.canvasY >= discStart.canvasY;
        if (execSingleOk || execMultiStart || execMultiCont || discOk) {
          const ozCanvas = document.createElement("canvas");
          ozCanvas.width = vp.width;
          ozCanvas.height = pageH;
          await page.render({ canvasContext: ozCanvas.getContext("2d"), viewport: vp }).promise;
          const kesCanvas = (top, bot) => {
            const t = Math.max(0, Math.round(top));
            const h = Math.max(40, Math.min(pageH, Math.round(bot)) - t);
            const x0 = Math.round(30 * scale);
            const w = Math.round(vp.width - 2 * x0);
            const c = document.createElement("canvas");
            c.width = w; c.height = Math.min(h, pageH - t);
            c.getContext("2d").drawImage(ozCanvas, x0, t, w, c.height, 0, 0, w, c.height);
            return c;
          };
          if (execSingleOk) {
            bolumler.execSummary = kesCanvas(execItem.canvasY - 26 * scale, incNote.canvasY + 6 * scale).toDataURL("image/png");
          } else if (execMultiStart) {
            const botY = discStart && discStart.canvasY > execItem.canvasY ? (discStart.canvasY - 14 * scale) : (footerY - 8 * scale);
            lastExecCanvas = kesCanvas(execItem.canvasY - 26 * scale, botY);
            bolumler.execSummary = lastExecCanvas.toDataURL("image/png");
          } else if (execMultiCont) {
            const contItems = items.filter(i => i.canvasY <= incNote.canvasY && !/CyberTipline\s+Report/i.test(i.text));
            if (contItems.length > 0) {
              const contCanvas = kesCanvas(contItems[0].canvasY - 12 * scale, incNote.canvasY + 6 * scale);
              const combExec = document.createElement("canvas");
              combExec.width = lastExecCanvas.width;
              combExec.height = lastExecCanvas.height + contCanvas.height;
              const eCtx = combExec.getContext("2d");
              eCtx.drawImage(lastExecCanvas, 0, 0);
              eCtx.drawImage(contCanvas, 0, lastExecCanvas.height);
              bolumler.execSummary = combExec.toDataURL("image/png");
            }
            lastExecCanvas = null;
          }
          if (discOk) {
            bolumler.disclaimer = kesCanvas(discStart.canvasY - 14 * scale, discEnd.canvasY + 8 * scale).toDataURL("image/png");
          }
        }
      }

      // ── İçindekiler tablosu (TOC - Section A-D) ──
      if (!bolumler.toc) {
        const secAItem = items.find(i => /^Section\s+A:/i.test(i.text));
        const hasContentsOrSecB = items.some(i => /^Contents$/i.test(i.text)) || items.some(i => /^Section\s+B:/i.test(i.text));
        if (secAItem && hasContentsOrSecB) {
          const sonTocItem = [...items].reverse().find(i =>
            i.canvasY > secAItem.canvasY &&
            (
              /Turkish\s+National\s+Police/i.test(i.text) ||
              /Law\s+Enforcement/i.test(i.text) ||
              /Section\s+[C-D]:/i.test(i.text) ||
              /^\d{1,2}$/.test(i.text)
            ) &&
            !/This\s+Report\s+is\s+provided/i.test(i.text) &&
            !/Please\s+treat/i.test(i.text)
          );

          if (sonTocItem && sonTocItem.canvasY > secAItem.canvasY) {
            const tocCanvas = document.createElement("canvas");
            tocCanvas.width = vp.width;
            tocCanvas.height = pageH;
            await page.render({ canvasContext: tocCanvas.getContext("2d"), viewport: vp }).promise;

            const t = Math.max(0, Math.round(secAItem.canvasY - 14 * scale));
            const b = Math.min(pageH, Math.round(sonTocItem.canvasY + 16 * scale));
            const h = Math.max(40, b - t);
            const x0 = Math.round(25 * scale);
            const w = Math.round(vp.width - 2 * x0);

            const c = document.createElement("canvas");
            c.width = w;
            c.height = Math.min(h, pageH - t);
            c.getContext("2d").drawImage(tocCanvas, x0, t, w, c.height, 0, 0, w, c.height);
            bolumler.toc = c.toDataURL("image/png");

            // TOC maddelerini çıkar
            const rows = {};
            for (const it of content.items) {
              if (!it.str || !it.str.trim()) continue;
              const yVal = Math.round(it.transform[5]);
              if (yVal < 80 || yVal > 720) continue;
              if (/^Contents$/i.test(it.str.trim())) continue;
              let foundKey = Object.keys(rows).find(k => Math.abs(k - yVal) <= 4);
              if (!foundKey) {
                foundKey = yVal;
                rows[foundKey] = [];
              }
              rows[foundKey].push({ text: it.str.trim(), x: Math.round(it.transform[4]) });
            }
            const sortedY = Object.keys(rows).map(Number).sort((a, b) => b - a);
            const extracted = [];
            for (const y of sortedY) {
              const rItems = rows[y].sort((a, b) => a.x - b.x);
              const lastItem = rItems[rItems.length - 1];
              const hasSayfa = rItems.length > 1 && /^\d+$/.test(lastItem.text);
              const sayfa = hasSayfa ? lastItem.text : "";
              const titleEn = hasSayfa
                ? rItems.slice(0, -1).map(i => i.text).join(" ")
                : rItems.map(i => i.text).join(" ");
              const isSection = /^Section\s+[A-Z]:/i.test(titleEn);
              extracted.push({
                isSection,
                titleEn,
                titleTr: tocBaslikCevir(titleEn),
                sayfa,
              });
            }
            if (extracted.length > 0) bolumler.tocItems = extracted;
          }
        }
      }

      // ── İçindekiler tablosu (TOC) ve Bölüm A/B Sınır Takibi ──
      const hasExecSummaryOnPage = items.some(i => /^Executive\s+Summary$/i.test(i.text));
      const isTOCPage = (items.some(i => /^Section\s+A:/i.test(i.text)) && items.some(i => /^Section\s+B:/i.test(i.text))) ||
                        items.some(i => /^Contents$/i.test(i.text));

      if (!isTOCPage && items.some(i =>
        /^Section\s+[B-D]:/i.test(i.text) ||
        /^Explanation\s+of\s+Automated/i.test(i.text) ||
        /^(?:IP\s+)?Geo-Lookup\s*\(/i.test(i.text) ||
        /^Phone\s+Number\s+Geo-Lookup/i.test(i.text) ||
        /^Deconfliction\b/i.test(i.text)
      )) {
        inSectionBOrLater = true;
        inSectionA = false;
      }

      if (!inSectionA && !inSectionBOrLater && !isTOCPage && !hasExecSummaryOnPage) {
        if (items.some(i =>
          /^Section\s+A:\s*(?:Reported|Electronic)/i.test(i.text) ||
          /Reporting\s+Electronic\s+Service\s+Provider|^ESP\s+Information|^Electronic\s+Service\s+Provider\s+Information/i.test(i.text)
        )) {
          inSectionA = true;
        }
      }

      if (!isTOCPage) {
        // ── Bölüm A: Bildirilen Bilgiler (Section A: Reported Information) ──
        if (!bolumler.sectionAIntro) {
          const secAIntroItem = items.find(i => /^Section\s+A:\s*(?:Reported|Electronic\s+Service\s+Provider)/i.test(i.text));
          const lastBoxItem = items.find(i => /initiative\s+of\s+the\s+Reporting/i.test(i.text) || /undertaken\s+at\s+the\s+initiative/i.test(i.text) || /voluntary\s+and\s+undertaken/i.test(i.text));
          if (secAIntroItem && lastBoxItem && lastBoxItem.canvasY > secAIntroItem.canvasY) {
            const secACanvas = document.createElement("canvas");
            secACanvas.width = vp.width;
            secACanvas.height = pageH;
            await page.render({ canvasContext: secACanvas.getContext("2d"), viewport: vp }).promise;

            const t = Math.max(0, Math.round(secAIntroItem.canvasY - 14 * scale));
            const b = Math.min(pageH, Math.round(lastBoxItem.canvasY + 16 * scale));
            const h = Math.max(40, b - t);
            const x0 = Math.round(25 * scale);
            const w = Math.round(vp.width - 2 * x0);

            const c = document.createElement("canvas");
            c.width = w; c.height = Math.min(h, pageH - t);
            c.getContext("2d").drawImage(secACanvas, x0, t, w, c.height, 0, 0, w, c.height);
            bolumler.sectionAIntro = c.toDataURL("image/png");
          }
        }

        // ── Ek Bilgiler (Additional Information) sayfa devamı (Sayfa 5 mesajları) ──
        // Sayfa 4'te başlayan "Additional Information Submitted by the Reporting ESP" bölümü
        // Sayfa 5'teki mesajlaşmalar ile devam eder ve "Uploaded File Information" / "This concludes Section A" / Section B'ye kadar uzanır
        if (lastAddInfoCanvas) {
          const firstUpFileOnPage = !inSectionBOrLater
            ? items.find(i => i.pdfX > 180 && /^Uploaded\s+File\s+Information$/i.test(i.text))
            : null;
          const conclItemOnPage = items.find(i => /This\s+concludes\s+Section\s+A/i.test(i.text));
          const secBItemOnPage = items.find(i => /^Section\s+B:/i.test(i.text));
          const limitItem = [firstUpFileOnPage, conclItemOnPage, secBItemOnPage]
            .filter(Boolean)
            .sort((a, b) => a.canvasY - b.canvasY)[0] || null;

          const addItemsOnPage = items.filter(i =>
            (!limitItem || i.canvasY < limitItem.canvasY - PAD) &&
            !/CyberTipline\s+Report/i.test(i.text) &&
            !/Contents/i.test(i.text) &&
            !/This\s+Report\s+is\s+provided/i.test(i.text) &&
            !/Please\s+treat/i.test(i.text) &&
            !/^Section\s+[A-D]/i.test(i.text)
          );

          if (addItemsOnPage.length > 0) {
            const tamCanvasAdd = document.createElement("canvas");
            tamCanvasAdd.width = vp.width;
            tamCanvasAdd.height = pageH;
            await page.render({ canvasContext: tamCanvasAdd.getContext("2d"), viewport: vp }).promise;

            const topAddY = Math.min(...addItemsOnPage.map(i => i.canvasY));
            const tAddCont = Math.max(0, Math.round(topAddY - PAD * 1.2));
            const bAddCont = limitItem
              ? Math.min(pageH, Math.round(limitItem.canvasY - PAD * 1.5))
              : Math.min(pageH, Math.round(footerY - PAD * 1.5));
            const hAddCont = bAddCont - tAddCont;

            if (hAddCont > 12) {
              const addContCanvas = document.createElement("canvas");
              addContCanvas.width = lastAddInfoCanvas.width;
              addContCanvas.height = hAddCont;
              addContCanvas.getContext("2d").drawImage(
                tamCanvasAdd, lastAddInfoStripMinX || Math.round(25 * scale), tAddCont, addContCanvas.width, hAddCont,
                0, 0, addContCanvas.width, hAddCont
              );

              const combinedAddCanvas = document.createElement("canvas");
              combinedAddCanvas.width = lastAddInfoCanvas.width;
              combinedAddCanvas.height = lastAddInfoCanvas.height + hAddCont;
              const combAddCtx = combinedAddCanvas.getContext("2d");
              combAddCtx.drawImage(lastAddInfoCanvas, 0, 0);
              combAddCtx.drawImage(addContCanvas, 0, lastAddInfoCanvas.height);

              const trimmedAdd = limitItem ? trimCanvasBottom(combinedAddCanvas, 8) : combinedAddCanvas;
              bolumler.additionalInfo = trimmedAdd.toDataURL("image/png");
              if (!limitItem) {
                lastAddInfoCanvas = combinedAddCanvas;
              } else {
                lastAddInfoCanvas = null;
              }
            }
          }
          if (limitItem) lastAddInfoCanvas = null;
        }

        // ── Bölüm A Kapanış Notu (This concludes Section A - Resim 3) ──
        if (!bolumler.sectionAConcludes) {
          const concludesAItem = items.find(i => /This\s+concludes\s+Section\s+A/i.test(i.text));
          if (concludesAItem) {
            const secAConcCanvas = document.createElement("canvas");
            secAConcCanvas.width = vp.width;
            secAConcCanvas.height = pageH;
            await page.render({ canvasContext: secAConcCanvas.getContext("2d"), viewport: vp }).promise;

            const tConc = Math.max(0, Math.round(concludesAItem.canvasY - 14 * scale));
            const bConc = Math.min(pageH, Math.round(footerY - 6 * scale));
            const hConc = Math.max(40, bConc - tConc);
            const x0Conc = Math.round(25 * scale);
            const wConc = Math.round(vp.width - 2 * x0Conc);

            const cConc = document.createElement("canvas");
            cConc.width = wConc;
            cConc.height = Math.min(hConc, pageH - tConc);
            cConc.getContext("2d").drawImage(secAConcCanvas, x0Conc, tConc, wConc, cConc.height, 0, 0, wConc, cConc.height);
            lastConcludesCanvas = cConc;
            bolumler.sectionAConcludes = cConc.toDataURL("image/png");
          }
        } else if (lastConcludesCanvas) {
          // Sayfa 6'da olası devam satırı: "the Reporting Person or Reporting ESP."
          const endSatir = items.find(i => /the\s+Reporting\s+Person\s+or\s+Reporting\s+ESP/i.test(i.text));
          if (endSatir) {
            const secAEndCanvas = document.createElement("canvas");
            secAEndCanvas.width = vp.width;
            secAEndCanvas.height = pageH;
            await page.render({ canvasContext: secAEndCanvas.getContext("2d"), viewport: vp }).promise;

            const tEnd = Math.max(0, Math.round(endSatir.canvasY - 10 * scale));
            const bEnd = Math.min(pageH, Math.round(endSatir.canvasY + 22 * scale));
            const hEnd = Math.max(20, bEnd - tEnd);
            const x0End = Math.round(25 * scale);
            const wEnd = Math.round(vp.width - 2 * x0End);

            const endCanvas = document.createElement("canvas");
            endCanvas.width = lastConcludesCanvas.width;
            endCanvas.height = hEnd;
            endCanvas.getContext("2d").drawImage(secAEndCanvas, x0End, tEnd, wEnd, hEnd, 0, 0, wEnd, hEnd);

            const combConc = document.createElement("canvas");
            combConc.width = lastConcludesCanvas.width;
            combConc.height = lastConcludesCanvas.height + hEnd;
            const combCtx = combConc.getContext("2d");
            combCtx.drawImage(lastConcludesCanvas, 0, 0);
            combCtx.drawImage(endCanvas, 0, lastConcludesCanvas.height);

            bolumler.sectionAConcludes = combConc.toDataURL("image/png");
            lastConcludesCanvas = null;
          }
        }

        const secBItem = items.find(i => /^Section\s+B:\s*Automated/i.test(i.text) || /^Section\s+B:/i.test(i.text));
        const concludesB = items.find(i => /This\s+concludes\s+Section\s+B/i.test(i.text));
        const hasSecBContent = items.some(i =>
          /^Section\s+B:/i.test(i.text) ||
          /^Explanation\s+of\s+Automated/i.test(i.text) ||
          /^Further\s+Information\s+on\s+Uploaded\s+Files/i.test(i.text) ||
          /^Files\s+and\s+Categorization/i.test(i.text) ||
          /^(?:IP\s+)?Geo-Lookup\s*\(/i.test(i.text) ||
          /^Phone\s+Number\s+Geo-Lookup/i.test(i.text) ||
          /^Auto\s+Refer\b/i.test(i.text) ||
          /^External\s+Deconfliction\b/i.test(i.text) ||
          /^Deconfliction\b/i.test(i.text) ||
          /This\s+concludes\s+Section\s+B/i.test(i.text)
        );

        if (hasSecBContent) {
          const secBCanvas = document.createElement("canvas");
          secBCanvas.width = vp.width;
          secBCanvas.height = pageH;
          await page.render({ canvasContext: secBCanvas.getContext("2d"), viewport: vp }).promise;

          const kesSecB = (topY, botY, minPad = 8) => {
            const t = Math.max(0, Math.round(topY));
            const b = Math.min(pageH, Math.round(botY));
            const h = Math.max(20, b - t);
            const x0 = Math.round(25 * scale);
            const w = Math.round(vp.width - 2 * x0);
            const c = document.createElement("canvas");
            c.width = w; c.height = h;
            c.getContext("2d").drawImage(secBCanvas, x0, t, w, h, 0, 0, w, h);
            return trimCanvasBottom(c, minPad);
          };

          const isSecBHeadingAfter = (txt) =>
            /^(?:(?:IP\s+)?Geo-Lookup\s*\(|Phone\s+Number\s+Geo-Lookup|External\s+Deconfliction\b|Deconfliction\b|Further\s+Information|Uploaded\s+File|Files\s+and\s+Categorization|Auto\s+Refer\b)/i.test(txt) ||
            /This\s+concludes\s+Section\s+B/i.test(txt);

          const isSecBHeadingNoUploaded = (txt) =>
            /^(?:(?:IP\s+)?Geo-Lookup\s*\(|Phone\s+Number\s+Geo-Lookup|External\s+Deconfliction\b|Deconfliction\b|Files\s+and\s+Categorization|Auto\s+Refer\b)/i.test(txt) ||
            /This\s+concludes\s+Section\s+B/i.test(txt);

          const explItem = items.find(i => /^Explanation\s+of\s+Automated\s+Information/i.test(i.text));
          const furtherInfoItem = items.find(i => /^Further\s+Information\s+on\s+Uploaded\s+Files/i.test(i.text));
          const filesCatItem = items.find(i => /^Files\s+and\s+Categorization/i.test(i.text));
          const suspectIpItem = items.find(i => /^(?:IP\s+)?Geo-Lookup\s*\(Suspect\)/i.test(i.text));
          const victimIpItem = items.find(i => /^(?:IP\s+)?Geo-Lookup\s*\(Child\s+Victim\)/i.test(i.text));
          const recipientIpItem = items.find(i => /^(?:IP\s+)?Geo-Lookup\s*\(Recipient\)/i.test(i.text));
          const uploadedFilesIpItem = items.find(i => /^(?:IP\s+)?Geo-Lookup\s*\(Uploaded\s+Files\)/i.test(i.text));
          const victimPhoneItem = items.find(i => /^Phone\s+Number\s+Geo-Lookup/i.test(i.text));
          const autoReferItem = items.find(i => /^Auto\s+Refer\b/i.test(i.text));
          const extDeconfItem = items.find(i => /^External\s+Deconfliction\b/i.test(i.text));
          const deconfItem = items.find(i => /^Deconfliction$/i.test(i.text));

          // 1) Section B Giriş (Section B Intro: Kırmızı başlık + Upon receipt kutusu + Date)
          if (secBItem && !bolumler.secBIntro) {
            const botIntro = explItem ? (explItem.canvasY - 10 * scale) : (footerY - 8 * scale);
            bolumler.secBIntro = kesSecB(secBItem.canvasY - 14 * scale, botIntro).toDataURL("image/png");
          }

          // 2) Otomatik Bilgilerin Açıklaması (Explanation: Gri Şerit Başlık + Metin)
          if (explItem && !bolumler.secBExplanation) {
            const nextHeadingAfterExpl = items.find(i =>
              i.canvasY > explItem.canvasY + 18 * scale && isSecBHeadingAfter(i.text)
            );
            const botExpl = nextHeadingAfterExpl ? (nextHeadingAfterExpl.canvasY - 10 * scale) : (footerY - 8 * scale);
            bolumler.secBExplanation = kesSecB(explItem.canvasY - 10 * scale, botExpl).toDataURL("image/png");
          }

          // 2b) Yüklenen Dosyalar Hakkında Ek Bilgi (Further Information on Uploaded Files)
          if (furtherInfoItem && !bolumler.secBFurtherInfo) {
            const nextAfterFurther = items.find(i =>
              i.canvasY > furtherInfoItem.canvasY + 20 * scale && isSecBHeadingNoUploaded(i.text)
            );
            const botFurther = nextAfterFurther ? (nextAfterFurther.canvasY - 10 * scale) : (footerY - 8 * scale);
            bolumler.secBFurtherInfo = kesSecB(furtherInfoItem.canvasY - 10 * scale, botFurther).toDataURL("image/png");
          } else if (!furtherInfoItem && !bolumler.secBFurtherInfo && !bolumler.secBUploadedFileInfo) {
            const secBUpFileItem = items.find(i => i.pdfX > 180 && /^Uploaded\s+File\s+Information$/i.test(i.text));
            if (secBUpFileItem) {
              const nextAfterSecBUp = items.find(i =>
                i.canvasY > secBUpFileItem.canvasY + 15 * scale && isSecBHeadingNoUploaded(i.text)
              );
              const botSecBUp = nextAfterSecBUp ? (nextAfterSecBUp.canvasY - 10 * scale) : (footerY - 8 * scale);
              bolumler.secBUploadedFileInfo = kesSecB(secBUpFileItem.canvasY - 10 * scale, botSecBUp).toDataURL("image/png");
            }
          }

          // 2c) Dosyalar ve Sınıflandırma (Files and Categorization)
          if (filesCatItem && !bolumler.secBFilesCat) {
            const nextAfterCat = items.find(i =>
              i.canvasY > filesCatItem.canvasY + 15 * scale && isSecBHeadingNoUploaded(i.text)
            );
            const botCat = nextAfterCat ? (nextAfterCat.canvasY - 10 * scale) : (footerY - 8 * scale);
            bolumler.secBFilesCat = kesSecB(filesCatItem.canvasY - 10 * scale, botCat).toDataURL("image/png");
          }

          // 3) IP Coğrafi Konum Tespiti (Şüpheli) — Geo-Lookup (Suspect: Gri Şerit Başlık + Tablo)
          if (suspectIpItem && !bolumler.secBSuspectIp) {
            const nextAfterSuspectIp = items.find(i =>
              i.canvasY > suspectIpItem.canvasY + 15 * scale && isSecBHeadingNoUploaded(i.text)
            );
            const suspIpEnd = nextAfterSuspectIp ? (nextAfterSuspectIp.canvasY - 10 * scale) : (footerY - 8 * scale);
            const suspCanvasCur = kesSecB(suspectIpItem.canvasY - 10 * scale, suspIpEnd);
            bolumler.secBSuspectIp = suspCanvasCur.toDataURL("image/png");
            if (!nextAfterSuspectIp) {
              lastSuspectIpCanvas = suspCanvasCur;
            }
          } else if (lastSuspectIpCanvas) {
            const firstHeadingOnNextPage = items.find(i => isSecBHeadingNoUploaded(i.text));
            const ipContItems = items.filter(i =>
              (!firstHeadingOnNextPage || i.canvasY < firstHeadingOnNextPage.canvasY - 8 * scale) &&
              !/^CyberTipline\s+Report/i.test(i.text) &&
              !/^This\s+Report\s+is\s+provided/i.test(i.text) &&
              !/^Please\s+treat/i.test(i.text)
            );
            if (ipContItems.length > 0 && (!firstHeadingOnNextPage || ipContItems[0].canvasY < firstHeadingOnNextPage.canvasY - 12 * scale)) {
              const tCont = Math.max(0, Math.round(ipContItems[0].canvasY - 10 * scale));
              const bCont = firstHeadingOnNextPage ? (firstHeadingOnNextPage.canvasY - 10 * scale) : (footerY - 8 * scale);
              if (bCont > tCont + 15) {
                const contCanvas = kesSecB(tCont, bCont);
                const combSusp = document.createElement("canvas");
                combSusp.width = lastSuspectIpCanvas.width;
                combSusp.height = lastSuspectIpCanvas.height + contCanvas.height;
                const sCtx = combSusp.getContext("2d");
                sCtx.drawImage(lastSuspectIpCanvas, 0, 0);
                sCtx.drawImage(contCanvas, 0, lastSuspectIpCanvas.height);
                bolumler.secBSuspectIp = combSusp.toDataURL("image/png");
              }
            }
            lastSuspectIpCanvas = null;
          }

          // 4) IP Coğrafi Konum Tespiti (Çocuk Mağdur) — Geo-Lookup (Child Victim: Gri Şerit Başlık + Tablo)
          if (victimIpItem && !bolumler.secBVictimIp) {
            const nextAfterVictimIp = items.find(i =>
              i.canvasY > victimIpItem.canvasY + 15 * scale && isSecBHeadingNoUploaded(i.text)
            );
            const vicIpEnd = nextAfterVictimIp ? (nextAfterVictimIp.canvasY - 10 * scale) : (footerY - 8 * scale);
            bolumler.secBVictimIp = kesSecB(victimIpItem.canvasY - 10 * scale, vicIpEnd).toDataURL("image/png");
          }

          // 4b) IP Coğrafi Konum Tespiti (Alıcı) — Geo-Lookup (Recipient: Gri Şerit Başlık + Tablo)
          if (recipientIpItem && !bolumler.secBRecipientIp) {
            const nextAfterRecipientIp = items.find(i =>
              i.canvasY > recipientIpItem.canvasY + 15 * scale && isSecBHeadingNoUploaded(i.text)
            );
            const recIpEnd = nextAfterRecipientIp ? (nextAfterRecipientIp.canvasY - 10 * scale) : (footerY - 8 * scale);
            bolumler.secBRecipientIp = kesSecB(recipientIpItem.canvasY - 10 * scale, recIpEnd).toDataURL("image/png");
          }

          // 4c) IP Coğrafi Konum Tespiti (Yüklenen Dosyalar) — Geo-Lookup (Uploaded Files: Gri Şerit Başlık + Tablo)
          if (uploadedFilesIpItem && !bolumler.secBUploadedFilesIp) {
            const nextAfterUpIp = items.find(i =>
              i.canvasY > uploadedFilesIpItem.canvasY + 15 * scale && isSecBHeadingNoUploaded(i.text)
            );
            const upIpEnd = nextAfterUpIp ? (nextAfterUpIp.canvasY - 10 * scale) : (footerY - 8 * scale);
            bolumler.secBUploadedFilesIp = kesSecB(uploadedFilesIpItem.canvasY - 10 * scale, upIpEnd).toDataURL("image/png");
          }

          // 5) Telefon Numarası Coğrafi Konum Tespiti (Çocuk Mağdur) — Phone Number Geo-Lookup (Child Victim: Gri Şerit Başlık + Tablo)
          if (victimPhoneItem && !bolumler.secBVictimPhone) {
            const nextAfterPhone = items.find(i =>
              i.canvasY > victimPhoneItem.canvasY + 15 * scale && isSecBHeadingNoUploaded(i.text)
            );
            const phoneEnd = nextAfterPhone ? (nextAfterPhone.canvasY - 10 * scale) : (footerY - 8 * scale);
            bolumler.secBVictimPhone = kesSecB(victimPhoneItem.canvasY - 10 * scale, phoneEnd).toDataURL("image/png");
          }

          // 5b) Otomatik Sevk (Auto Refer)
          if (autoReferItem && !bolumler.secBAutoRefer) {
            const nextAfterAuto = items.find(i =>
              i.canvasY > autoReferItem.canvasY + 15 * scale && isSecBHeadingNoUploaded(i.text)
            );
            const autoEnd = nextAfterAuto ? (nextAfterAuto.canvasY - 10 * scale) : (footerY - 8 * scale);
            const autoCanvasCur = kesSecB(autoReferItem.canvasY - 10 * scale, autoEnd);
            bolumler.secBAutoRefer = autoCanvasCur.toDataURL("image/png");
            if (!nextAfterAuto && !concludesB) {
              lastAutoReferCanvas = autoCanvasCur;
            }
          } else if (lastAutoReferCanvas) {
            const firstHeadingOnNextPage = items.find(i => isSecBHeadingNoUploaded(i.text));
            const autoContItems = items.filter(i =>
              (!firstHeadingOnNextPage || i.canvasY < firstHeadingOnNextPage.canvasY - 8 * scale) &&
              !/^CyberTipline\s+Report/i.test(i.text) &&
              !/^This\s+Report\s+is\s+provided/i.test(i.text) &&
              !/^Please\s+treat/i.test(i.text)
            );
            if (autoContItems.length > 0 && (!firstHeadingOnNextPage || autoContItems[0].canvasY < firstHeadingOnNextPage.canvasY - 10 * scale)) {
              const tCont = Math.max(0, Math.round(autoContItems[0].canvasY - 10 * scale));
              const bCont = firstHeadingOnNextPage ? (firstHeadingOnNextPage.canvasY - 10 * scale) : (footerY - 8 * scale);
              if (bCont > tCont + 12) {
                const contCanvas = kesSecB(tCont, bCont);
                const combAuto = document.createElement("canvas");
                combAuto.width = lastAutoReferCanvas.width;
                combAuto.height = lastAutoReferCanvas.height + contCanvas.height;
                const aCtx = combAuto.getContext("2d");
                aCtx.drawImage(lastAutoReferCanvas, 0, 0);
                aCtx.drawImage(contCanvas, 0, lastAutoReferCanvas.height);
                bolumler.secBAutoRefer = combAuto.toDataURL("image/png");
              }
            }
            lastAutoReferCanvas = null;
          }

          // 5c) Dış Kurum Eşleşme Sorgulaması (External Deconfliction)
          if (extDeconfItem && !bolumler.secBExternalDeconf) {
            const nextAfterExt = items.find(i =>
              i.canvasY > extDeconfItem.canvasY + 15 * scale && isSecBHeadingNoUploaded(i.text)
            );
            const extEnd = nextAfterExt ? (nextAfterExt.canvasY - 10 * scale) : (footerY - 8 * scale);
            const extCanvasCur = kesSecB(extDeconfItem.canvasY - 10 * scale, extEnd);
            bolumler.secBExternalDeconf = extCanvasCur.toDataURL("image/png");
            if (!nextAfterExt && !concludesB) {
              lastExtDeconfCanvas = extCanvasCur;
            }
          } else if (lastExtDeconfCanvas) {
            const firstHeadingOnNextPage = items.find(i => isSecBHeadingNoUploaded(i.text));
            const extContItems = items.filter(i =>
              (!firstHeadingOnNextPage || i.canvasY < firstHeadingOnNextPage.canvasY - 8 * scale) &&
              !/^CyberTipline\s+Report/i.test(i.text) &&
              !/^This\s+Report\s+is\s+provided/i.test(i.text) &&
              !/^Please\s+treat/i.test(i.text)
            );
            if (extContItems.length > 0 && (!firstHeadingOnNextPage || extContItems[0].canvasY < firstHeadingOnNextPage.canvasY - 10 * scale)) {
              const tCont = Math.max(0, Math.round(extContItems[0].canvasY - 10 * scale));
              const bCont = firstHeadingOnNextPage ? (firstHeadingOnNextPage.canvasY - 10 * scale) : (footerY - 8 * scale);
              if (bCont > tCont + 12) {
                const contCanvas = kesSecB(tCont, bCont);
                const combExt = document.createElement("canvas");
                combExt.width = lastExtDeconfCanvas.width;
                combExt.height = lastExtDeconfCanvas.height + contCanvas.height;
                const eCtx = combExt.getContext("2d");
                eCtx.drawImage(lastExtDeconfCanvas, 0, 0);
                eCtx.drawImage(contCanvas, 0, lastExtDeconfCanvas.height);
                bolumler.secBExternalDeconf = trimCanvasBottom(combExt, 8).toDataURL("image/png");
              }
            }
            lastExtDeconfCanvas = null;
          }

          // 6) Deconfliction
          if (deconfItem) {
            const deconfEnd = concludesB ? (concludesB.canvasY - 10 * scale) : (footerY - 8 * scale);
            const deconfCanvasCurrent = kesSecB(deconfItem.canvasY - 10 * scale, deconfEnd);
            if (!concludesB) {
              lastDeconfP7Canvas = deconfCanvasCurrent;
              bolumler.secBDeconfliction = deconfCanvasCurrent.toDataURL("image/png");
            } else {
              if (lastDeconfP7Canvas) {
                const combDeconf = document.createElement("canvas");
                combDeconf.width = lastDeconfP7Canvas.width;
                combDeconf.height = lastDeconfP7Canvas.height + deconfCanvasCurrent.height;
                const cCtx = combDeconf.getContext("2d");
                cCtx.drawImage(lastDeconfP7Canvas, 0, 0);
                cCtx.drawImage(deconfCanvasCurrent, 0, lastDeconfP7Canvas.height);
                bolumler.secBDeconfliction = trimCanvasBottom(combDeconf, 8).toDataURL("image/png");
                lastDeconfP7Canvas = null;
              } else {
                bolumler.secBDeconfliction = deconfCanvasCurrent.toDataURL("image/png");
              }
            }
          } else if (concludesB && lastDeconfP7Canvas) {
            // Deconfliction önceki sayfada başlayıp bu sayfada concludesB'ye kadar uzanıyorsa
            const deconfP8TopItem = items.find(i =>
              !/^CyberTipline\s+Report|^Page\s+\d+|^http|^This\s+Report\s+is\s+provided|^Please\s+treat/i.test(i.text) &&
              i.canvasY > 28 * scale &&
              i.canvasY < concludesB.canvasY - 4 * scale
            );
            if (deconfP8TopItem) {
              const cropDeconfP8 = kesSecB(deconfP8TopItem.canvasY - 14 * scale, concludesB.canvasY - 10 * scale);
              const combDeconf = document.createElement("canvas");
              combDeconf.width = lastDeconfP7Canvas.width;
              combDeconf.height = lastDeconfP7Canvas.height + cropDeconfP8.height;
              const cCtx = combDeconf.getContext("2d");
              cCtx.drawImage(lastDeconfP7Canvas, 0, 0);
              cCtx.drawImage(cropDeconfP8, 0, lastDeconfP7Canvas.height);
              bolumler.secBDeconfliction = trimCanvasBottom(combDeconf, 8).toDataURL("image/png");
            }
            lastDeconfP7Canvas = null;
          }

          // 7) This concludes Section B
          if (concludesB && !bolumler.secBConcludes) {
            bolumler.secBConcludes = kesSecB(concludesB.canvasY - 10 * scale, concludesB.canvasY + 28 * scale).toDataURL("image/png");
          }

          // Section B tam sayfa görseli (geriye dönük uyumluluk)
          const tAll = secBItem ? Math.max(0, Math.round(secBItem.canvasY - 14 * scale)) : 25 * scale;
          const bAll = concludesB ? Math.min(pageH, Math.round(concludesB.canvasY + 28 * scale)) : Math.min(pageH, Math.round(footerY - 8 * scale));
          bolumler.sectionB.push(kesSecB(tAll, bAll).toDataURL("image/png"));
        }

        // ── Bölüm C: NCMEC Ek Bilgileri (Section C — Çok Sayfalı ve Çoklu NCMEC Note #1/#2 Desteği) ──
        const secCItem = items.find(i => /^Section\s+C:\s*Additional/i.test(i.text) || /^Section\s+C:/i.test(i.text));
        const secDItemOnPage = items.find(i => /^Section\s+D:\s*Law/i.test(i.text) || /^Section\s+D:/i.test(i.text));
        if (secCItem) inSectionC = true;

        if (inSectionC) {
          const secCCanvas = document.createElement("canvas");
          secCCanvas.width = vp.width;
          secCCanvas.height = pageH;
          await page.render({ canvasContext: secCCanvas.getContext("2d"), viewport: vp }).promise;

          const kesSecC = (topY, botY) => {
            const t = Math.max(0, Math.round(topY));
            const b = Math.min(pageH, Math.round(botY));
            const h = Math.max(20, b - t);
            const x0 = Math.round(25 * scale);
            const w = Math.round(vp.width - 2 * x0);
            const c = document.createElement("canvas");
            c.width = w; c.height = h;
            c.getContext("2d").drawImage(secCCanvas, x0, t, w, h, 0, 0, w, h);
            return trimCanvasBottom(c, 8);
          };

          const maxSecCY = secDItemOnPage ? secDItemOnPage.canvasY : pageH;
          const noteItems = items.filter(i => i.canvasY < maxSecCY && /^NCMEC\s+Note\s*#\d+/i.test(i.text));
          const filesNotViewedItem = items.find(i => i.canvasY < maxSecCY && /^(?:Uploaded\s+File\s+Information|Files\s+(?:Not\s+)?Viewed\s+by\s+NCMEC)/i.test(i.text));
          const concludesCItem = items.find(i => i.canvasY < maxSecCY && /This\s+concludes\s+Section\s+C/i.test(i.text));
          const contactBoxCItem = items.find(i => i.canvasY < maxSecCY && /^If\s+you\s+need\s+further\s+information\s+regarding/i.test(i.text));

          // 1) Bölüm C Giriş ve İşlem Detayları (Section C Intro)
          if (secCItem && !bolumler.secCIntro) {
            const nextHeadingSecC = [filesNotViewedItem, ...noteItems, concludesCItem, contactBoxCItem]
              .filter(x => x && x.canvasY > secCItem.canvasY + 10 * scale)
              .sort((a, b) => a.canvasY - b.canvasY)[0];
            if (nextHeadingSecC) {
              bolumler.secCIntro = kesSecC(secCItem.canvasY - 14 * scale, nextHeadingSecC.canvasY - 10 * scale).toDataURL("image/png");
            } else {
              bolumler.secCIntro = kesSecC(secCItem.canvasY - 14 * scale, footerY - 8 * scale).toDataURL("image/png");
            }
            if (!bolumler.sectionC) {
              bolumler.sectionC = kesSecC(secCItem.canvasY - 14 * scale, footerY - 8 * scale).toDataURL("image/png");
            }
          }

          // 1b) Önceki sayfadan devam eden NCMEC Note #N varsa bu sayfanın üst kısmını birleştir
          if (!secCItem && activeSecCNote) {
            const firstHeadingOnPage = [filesNotViewedItem, ...noteItems, concludesCItem, contactBoxCItem, secDItemOnPage]
              .filter(Boolean)
              .sort((a, b) => a.canvasY - b.canvasY)[0];
            const contItems = items.filter(i =>
              (!firstHeadingOnPage || i.canvasY < firstHeadingOnPage.canvasY - 8 * scale) &&
              !/^CyberTipline\s+Report/i.test(i.text) &&
              !/^This\s+Report\s+is\s+provided/i.test(i.text) &&
              !/^Please\s+treat/i.test(i.text)
            );
            if (contItems.length > 0) {
              const tCont = Math.max(0, Math.round(contItems[0].canvasY - 10 * scale));
              const bCont = firstHeadingOnPage ? (firstHeadingOnPage.canvasY - 10 * scale) : (footerY - 8 * scale);
              if (bCont > tCont + 15) {
                const contCanvas = kesSecC(tCont, bCont);
                const combNote = document.createElement("canvas");
                combNote.width = activeSecCNote.canvas.width;
                combNote.height = activeSecCNote.canvas.height + contCanvas.height;
                const nCtx = combNote.getContext("2d");
                nCtx.drawImage(activeSecCNote.canvas, 0, 0);
                nCtx.drawImage(contCanvas, 0, activeSecCNote.canvas.height);
                const combDataUrl = combNote.toDataURL("image/png");
                if (bolumler.secCNotes[activeSecCNote.index]) {
                  bolumler.secCNotes[activeSecCNote.index].imgSrc = combDataUrl;
                }
                if (activeSecCNote.no === "1") {
                  bolumler.secCNote1 = combDataUrl;
                }
                activeSecCNote.canvas = combNote;
              }
            }
            if (firstHeadingOnPage) {
              activeSecCNote = null;
            }
          }

          // 2) Yüklenen Dosya Bilgileri (Files Viewed / Files Not Viewed by NCMEC)
          if (filesNotViewedItem && !bolumler.secCFilesNotViewed) {
            const nextAfterFnv = [...noteItems, concludesCItem, contactBoxCItem, secDItemOnPage]
              .filter(x => x && x.canvasY > filesNotViewedItem.canvasY + 12 * scale)
              .sort((a, b) => a.canvasY - b.canvasY)[0];
            const botFiles = nextAfterFnv ? (nextAfterFnv.canvasY - 10 * scale) : (footerY - 8 * scale);
            bolumler.secCFilesNotViewed = kesSecC(filesNotViewedItem.canvasY - 12 * scale, botFiles).toDataURL("image/png");
          }

          // 3) NCMEC Notları (NCMEC Note #1, NCMEC Note #2, vb.)
          for (const nItem of noteItems) {
            const noteNo = nItem.text.match(/#(\d+)/)?.[1] || String(bolumler.secCNotes.length + 1);
            const nextAfterNote = [...noteItems, filesNotViewedItem, concludesCItem, contactBoxCItem, secDItemOnPage]
              .filter(x => x && x.canvasY > nItem.canvasY + 12 * scale)
              .sort((a, b) => a.canvasY - b.canvasY)[0];
            const botNote = nextAfterNote ? (nextAfterNote.canvasY - 10 * scale) : (footerY - 8 * scale);
            const noteCanvas = kesSecC(nItem.canvasY - 10 * scale, botNote);
            const noteDataUrl = noteCanvas.toDataURL("image/png");
            bolumler.secCNotes.push({ no: noteNo, imgSrc: noteDataUrl });
            if (noteNo === "1" && !bolumler.secCNote1) {
              bolumler.secCNote1 = noteDataUrl;
            }
            if (!nextAfterNote) {
              activeSecCNote = { no: noteNo, canvas: noteCanvas, index: bolumler.secCNotes.length - 1 };
            } else {
              activeSecCNote = null;
            }
          }

          // 4) Bölüm C Kapanış ve İletişim Bilgileri (This concludes Section C + Çerçeveli İletişim Kutusu)
          if (concludesCItem && !bolumler.secCConcludes) {
            const botConclC = secDItemOnPage && secDItemOnPage.canvasY > concludesCItem.canvasY
              ? (secDItemOnPage.canvasY - 10 * scale)
              : (footerY - 8 * scale);
            bolumler.secCConcludes = kesSecC(concludesCItem.canvasY - 10 * scale, botConclC).toDataURL("image/png");
            inSectionC = false;
            activeSecCNote = null;
          }

          if (secDItemOnPage) {
            inSectionC = false;
            activeSecCNote = null;
          }
        }

        // ── Bölüm D: Kolluk Temas Bilgileri (Section D) ──
        if (!bolumler.sectionD) {
          const secDItem = items.find(i => /^Section\s+D:\s*Law/i.test(i.text) || /^Section\s+D:/i.test(i.text));
          if (secDItem) {
            const secDCanvas = document.createElement("canvas");
            secDCanvas.width = vp.width;
            secDCanvas.height = pageH;
            await page.render({ canvasContext: secDCanvas.getContext("2d"), viewport: vp }).promise;
            const t = Math.max(0, Math.round(secDItem.canvasY - 14 * scale));
            const b = Math.min(pageH, Math.round(footerY - 8 * scale));
            const h = Math.max(40, b - t);
            const x0 = Math.round(25 * scale);
            const w = Math.round(vp.width - 2 * x0);
            const c = document.createElement("canvas");
            c.width = w; c.height = Math.min(h, pageH - t);
            c.getContext("2d").drawImage(secDCanvas, x0, t, w, c.height, 0, 0, w, c.height);
            bolumler.sectionD = trimCanvasBottom(c, 8).toDataURL("image/png");
          }
        }
      }

      let headerTop = null, headerBot = null;
      let espTop = null, termsOfServiceTop = null, companyInfoTop = null, incidentTop = null, webpageTop = null, chatTop = null, additionalInfoTop = null;
      const childVictimTops = [], suspectTops = [], recipientTops = [], reporterTops = [], uploadedFileTops = [];
      const conclAOnPage = items.find(i => /This\s+concludes\s+Section\s+A/i.test(i.text));
      // footerY sayfa başında hesaplandı

      // ── 1. Geçiş: İçindekiler (TOC) satırlarını tespit et ──
      // Bir satırda sayfa numarası (1-2 haneli sayı) var ve aynı Y'de başka metin varsa → TOC satırı
      const tocYSet = new Set();
      for (const numItem of items) {
        if (/^\d{1,2}$/.test(numItem.text)) {
          // Bu Y koordinatında başka bir item var mı kontrol et
          const esYakın = items.some(other =>
            other !== numItem &&
            Math.abs(other.canvasY - numItem.canvasY) < 6 &&
            other.text.length > 5
          );
          if (esYakın) tocYSet.add(Math.round(numItem.canvasY));
        }
      }
      // TOC satırındaki Y'leri ve komşu Y'leri (±5 piksel) kapsayan kontrol
      const isTocSatiri = (canvasY) => {
        const yR = Math.round(canvasY);
        for (const ty of tocYSet) {
          if (Math.abs(yR - ty) <= 5) return true;
        }
        return false;
      };

      // ── 2. Geçiş: Gerçek bölüm başlıklarını bul ──
      const isSecBOrLater = inSectionBOrLater || items.some(i =>
        /^Section\s+[B-D]:/i.test(i.text) ||
        /This\s+concludes\s+Section\s+[B-D]/i.test(i.text) ||
        /^Deconfliction\b/i.test(i.text) ||
        /^IP\s+Geo-Lookup/i.test(i.text)
      );

      for (const item of items) {
        const t = item.text;

        // TOC satırındaki başlıkları atla
        if (isTocSatiri(item.canvasY)) continue;

        // Altbilgileri tespit et ve sınırı güncelle
        if (/This\s+Report\s+is\s+provided/i.test(t) || /Please\s+treat\s+all\s+information/i.test(t)) {
           if (item.canvasY < footerY) footerY = item.canvasY;
           continue;
        }

        if (!bolumler.header && pageNum === 1) {
          if (headerTop === null && /CyberTipline|Cyber\s+Tipline/i.test(t)) {
            // Header için ekstra üst boşluk: metnin üstündeki çizgi/border dahil olsun
            headerTop = Math.max(0, item.canvasY - PAD * 5);
          }
          if (headerBot === null && /Except\s+for\s+times/i.test(t)) {
            headerBot = item.canvasY + PAD * 3;
          }
        }

        // Bölüm A başlıkları yalnızca Bölüm A sayfalarından (TOC ve Bölüm B-D hariç) alınır
        if (inSectionA && !isTOCPage && !isSecBOrLater) {
          if (conclAOnPage && item.canvasY >= conclAOnPage.canvasY) continue;
          if (espTop === null && /Reporting\s+Electronic\s+Service\s+Provider|^ESP\s+Information|^Electronic\s+Service\s+Provider\s+Information/i.test(t)) {
            espTop = Math.max(0, item.canvasY - PAD * 2);
          }
          if (termsOfServiceTop === null && item.pdfX > 150 && /^(?:Relevant\s+)?Terms\s+of\s+Service$/i.test(t)) {
            termsOfServiceTop = Math.max(0, item.canvasY - PAD * 2);
          }
          if (companyInfoTop === null && item.pdfX > 150 && /^Company\s+Information$/i.test(t)) {
            companyInfoTop = Math.max(0, item.canvasY - PAD * 2);
          }
          if (incidentTop === null && /^Incident\s+Information(?:\s*[:#]|$)/i.test(t)) {
            incidentTop = Math.max(0, item.canvasY - PAD * 2);
          }
          if (webpageTop === null && /^Webpage(?:\s*\/\s*URL)?(?:\s*[:#]|$)/i.test(t)) {
            webpageTop = Math.max(0, item.canvasY - PAD * 2);
          }
          if (chatTop === null && /^Chat(?:\s*[\/\-]\s*Instant(?:\s+Messaging)?)?(?:\s*[:#]|$)/i.test(t)) {
            chatTop = Math.max(0, item.canvasY - PAD * 2);
          }
          if (additionalInfoTop === null && item.pdfX > 150 && (
            /^Additional\s+Information\s+Submitted/i.test(t) ||
            /Submitted\s+by\s+the\s+Reporting\s+ESP/i.test(t)
          )) {
            additionalInfoTop = Math.max(0, item.canvasY - PAD * 2);
          }
          if (item.pdfX > 180 && /^Uploaded\s+File\s+Information$/i.test(t)) {
            uploadedFileTops.push(Math.max(0, item.canvasY - PAD * 2));
          }
          if (item.pdfX > 180 && /^(?:Child\s+Victim|Victim)(?:\s*[:#\d]|$)/i.test(t)) childVictimTops.push(Math.max(0, item.canvasY - PAD * 2));
          if (item.pdfX > 180 && /^Recipient(?:\s*[:#\d]|$)/i.test(t)) recipientTops.push(Math.max(0, item.canvasY - PAD * 2));
          if (item.pdfX > 180 && /^Reporter(?:\s*[:#\d]|$)/i.test(t)) reporterTops.push(Math.max(0, item.canvasY - PAD * 2));
          if (item.pdfX > 180 && /^Suspect(?:\s*[:#\d]|$)/i.test(t) && !/Suspect\s+IP|Suspect\s+Geo/i.test(t)) suspectTops.push(Math.max(0, item.canvasY - PAD * 2));
        }
      }

      const tumBaslar = [];
      if (headerTop !== null)         tumBaslar.push({ type: "header", y: headerTop, bot: headerBot });
      if (espTop !== null)            tumBaslar.push({ type: "esp", y: espTop });
      if (termsOfServiceTop !== null) tumBaslar.push({ type: "termsOfService", y: termsOfServiceTop });
      if (companyInfoTop !== null)    tumBaslar.push({ type: "companyInfo", y: companyInfoTop });
      if (incidentTop !== null)       tumBaslar.push({ type: "incident", y: incidentTop });
      if (webpageTop !== null)        tumBaslar.push({ type: "webpage", y: webpageTop });
      if (chatTop !== null)           tumBaslar.push({ type: "chat", y: chatTop });
      if (additionalInfoTop !== null) tumBaslar.push({ type: "additionalInfo", y: additionalInfoTop });
      uploadedFileTops.forEach(y =>   tumBaslar.push({ type: "uploadedFile", y }));
      childVictimTops.forEach(y =>    tumBaslar.push({ type: "childVictim", y }));
      recipientTops.forEach(y =>      tumBaslar.push({ type: "recipient", y }));
      reporterTops.forEach(y =>       tumBaslar.push({ type: "reporter", y }));
      suspectTops.forEach(y =>        tumBaslar.push({ type: "suspect", y }));
      tumBaslar.sort((a, b) => a.y - b.y);

      const secBOrLaterOnPage = items.find(i => /^Section\s+[B-D]:/i.test(i.text));
      const hardStopCandidates = [];
      if (tumBaslar.length > 0) hardStopCandidates.push(tumBaslar[0].y);
      if (conclAOnPage) hardStopCandidates.push(conclAOnPage.canvasY - PAD * 1.2);
      if (secBOrLaterOnPage) hardStopCandidates.push(secBOrLaterOnPage.canvasY - PAD * 1.2);
      if (isSecBOrLater) hardStopCandidates.push(0);
      const hasHardStop = hardStopCandidates.length > 0;
      const cutoffY = hasHardStop ? Math.min(...hardStopCandidates) : (footerY - PAD * 1.5);

      const hasPendingContinuation = !!(lastSuspectCanvas || lastVictimCanvas || lastUploadedFileCanvas || lastCompanyInfoCanvas);
      if (tumBaslar.length === 0 && !hasPendingContinuation) continue;

      const tamCanvas = document.createElement("canvas");
      tamCanvas.width = vp.width;
      tamCanvas.height = pageH;
      await page.render({ canvasContext: tamCanvas.getContext("2d"), viewport: vp }).promise;

      // ── Şüpheli (Suspect) sayfa taşması / devamı kontrolü ──
      if (lastSuspectCanvas) {
        const suspectItemsOnPage = items.filter(i =>
          i.canvasY < cutoffY - PAD * 0.5 &&
          !/CyberTipline\s+Report/i.test(i.text) &&
          !/Contents/i.test(i.text) &&
          !/This\s+Report\s+is\s+provided/i.test(i.text) &&
          !/Please\s+treat/i.test(i.text) &&
          !/^Section\s+[A-D]/i.test(i.text)
        );
        if (suspectItemsOnPage.length > 0) {
          const topItemY = Math.min(...suspectItemsOnPage.map(i => i.canvasY));
          const tCont = Math.max(0, Math.round(topItemY - PAD * 1.2));
          const bCont = hasHardStop
            ? Math.min(pageH, Math.round(cutoffY - PAD * 0.3))
            : Math.min(pageH, Math.round(footerY - PAD * 1.5));
          const hCont = bCont - tCont;
          if (hCont > 20) {
            const contCanvas = document.createElement("canvas");
            contCanvas.width = lastSuspectCanvas.width;
            contCanvas.height = hCont;
            contCanvas.getContext("2d").drawImage(
              tamCanvas, lastSuspectStripMinX || Math.round(25 * scale), tCont, contCanvas.width, hCont,
              0, 0, contCanvas.width, hCont
            );

            const combinedCanvas = document.createElement("canvas");
            if (lastSuspectBands) {
              const ipOff = lastSuspectBands.filter((b) => b.grupTuru === "ip").length;
              sahisBantDevamiEkle(lastSuspectBands, sahisEtiketleriCikar(items, tCont, bCont, ipOff), tCont, lastSuspectCanvas.height);
            }
            combinedCanvas.width = lastSuspectCanvas.width;
            combinedCanvas.height = lastSuspectCanvas.height + hCont;
            const combCtx = combinedCanvas.getContext("2d");
            combCtx.drawImage(lastSuspectCanvas, 0, 0);
            combCtx.drawImage(contCanvas, 0, lastSuspectCanvas.height);

            if (bolumler.suspects.length > 0) {
              const tr = hasHardStop ? trimCanvasBottom(combinedCanvas, 8) : combinedCanvas;
              bolumler.suspects[bolumler.suspects.length - 1] = tr.toDataURL("image/png");
            }
            if (!hasHardStop) {
              lastSuspectCanvas = combinedCanvas;
            } else {
              lastSuspectCanvas = null;
            }
          } else {
            if (hasHardStop) lastSuspectCanvas = null;
          }
        } else {
          if (hasHardStop) lastSuspectCanvas = null;
        }
      }

      // ── Çocuk Mağdur / Alıcı / Bildiren (Child Victim / Recipient / Reporter) sayfa taşması / devamı kontrolü ──
      if (lastVictimCanvas) {
        const vicItemsOnPage = items.filter(i =>
          i.canvasY < cutoffY - PAD * 0.5 &&
          !/CyberTipline\s+Report/i.test(i.text) &&
          !/Contents/i.test(i.text) &&
          !/This\s+Report\s+is\s+provided/i.test(i.text) &&
          !/Please\s+treat/i.test(i.text) &&
          !/^Section\s+[A-D]/i.test(i.text)
        );
        if (vicItemsOnPage.length > 0) {
          const topItemY = Math.min(...vicItemsOnPage.map(i => i.canvasY));
          const tCont = Math.max(0, Math.round(topItemY - PAD * 1.2));
          const bCont = hasHardStop
            ? Math.min(pageH, Math.round(cutoffY - PAD * 0.3))
            : Math.min(pageH, Math.round(footerY - PAD * 1.5));
          const hCont = bCont - tCont;
          if (hCont > 20) {
            const contCanvas = document.createElement("canvas");
            contCanvas.width = lastVictimCanvas.width;
            contCanvas.height = hCont;
            contCanvas.getContext("2d").drawImage(
              tamCanvas, lastVictimStripMinX || Math.round(25 * scale), tCont, contCanvas.width, hCont,
              0, 0, contCanvas.width, hCont
            );

            const combinedCanvas = document.createElement("canvas");
            if (lastVictimBands) {
              const ipOff = lastVictimBands.filter((b) => b.grupTuru === "ip").length;
              sahisBantDevamiEkle(lastVictimBands, sahisEtiketleriCikar(items, tCont, bCont, ipOff), tCont, lastVictimCanvas.height);
            }
            combinedCanvas.width = lastVictimCanvas.width;
            combinedCanvas.height = lastVictimCanvas.height + hCont;
            const combCtx = combinedCanvas.getContext("2d");
            combCtx.drawImage(lastVictimCanvas, 0, 0);
            combCtx.drawImage(contCanvas, 0, lastVictimCanvas.height);

            const targetArr = bolumler[lastVictimTarget || "childVictims"];
            if (targetArr && targetArr.length > 0) {
              const tr = hasHardStop ? trimCanvasBottom(combinedCanvas, 8) : combinedCanvas;
              targetArr[targetArr.length - 1] = tr.toDataURL("image/png");
            }
            if (!hasHardStop) {
              lastVictimCanvas = combinedCanvas;
            } else {
              lastVictimCanvas = null;
              lastVictimTarget = null;
            }
          } else {
            if (hasHardStop) { lastVictimCanvas = null; lastVictimTarget = null; }
          }
        } else {
          if (hasHardStop) { lastVictimCanvas = null; lastVictimTarget = null; }
        }
      }

      // ── Yüklenen Dosya Bilgileri (Uploaded File Information) sayfa taşması / devamı kontrolü ──
      if (lastUploadedFileCanvas) {
        const upFileItemsOnPage = items.filter(i =>
          i.canvasY < cutoffY - PAD * 0.5 &&
          !/CyberTipline\s+Report/i.test(i.text) &&
          !/Contents/i.test(i.text) &&
          !/This\s+Report\s+is\s+provided/i.test(i.text) &&
          !/Please\s+treat/i.test(i.text) &&
          !/^Section\s+[A-D]/i.test(i.text)
        );
        if (upFileItemsOnPage.length > 0) {
          const topItemY = Math.min(...upFileItemsOnPage.map(i => i.canvasY));
          const tCont = Math.max(0, Math.round(topItemY - PAD * 1.2));
          const bCont = hasHardStop
            ? Math.min(pageH, Math.round(cutoffY - PAD * 0.3))
            : Math.min(pageH, Math.round(footerY - PAD * 1.5));
          const hCont = bCont - tCont;
          if (hCont > 20) {
            const contCanvas = document.createElement("canvas");
            contCanvas.width = lastUploadedFileCanvas.width;
            contCanvas.height = hCont;
            contCanvas.getContext("2d").drawImage(
              tamCanvas, lastUploadedFileStripMinX || Math.round(25 * scale), tCont, contCanvas.width, hCont,
              0, 0, contCanvas.width, hCont
            );

            const combinedCanvas = document.createElement("canvas");
            combinedCanvas.width = lastUploadedFileCanvas.width;
            combinedCanvas.height = lastUploadedFileCanvas.height + hCont;
            const combCtx = combinedCanvas.getContext("2d");
            combCtx.drawImage(lastUploadedFileCanvas, 0, 0);
            combCtx.drawImage(contCanvas, 0, lastUploadedFileCanvas.height);

            if (bolumler.uploadedFileCrops.length > 0) {
              const tr = hasHardStop ? trimCanvasBottom(combinedCanvas, 8) : combinedCanvas;
              bolumler.uploadedFileCrops[bolumler.uploadedFileCrops.length - 1] = tr.toDataURL("image/png");
            }
            if (!hasHardStop) {
              lastUploadedFileCanvas = combinedCanvas;
            } else {
              lastUploadedFileCanvas = null;
            }
          } else {
            if (hasHardStop) lastUploadedFileCanvas = null;
          }
        } else {
          if (hasHardStop) lastUploadedFileCanvas = null;
        }
      }

      // ── Şirket Bilgileri (Company Information) sayfa taşması / devamı kontrolü ──
      if (lastCompanyInfoCanvas) {
        const compItemsOnPage = items.filter(i =>
          i.canvasY < cutoffY - PAD * 0.5 &&
          !/CyberTipline\s+Report/i.test(i.text) &&
          !/Contents/i.test(i.text) &&
          !/This\s+Report\s+is\s+provided/i.test(i.text) &&
          !/Please\s+treat/i.test(i.text) &&
          !/^Section\s+[A-D]/i.test(i.text)
        );
        if (compItemsOnPage.length > 0) {
          const topItemY = Math.min(...compItemsOnPage.map(i => i.canvasY));
          const tCont = Math.max(0, Math.round(topItemY - PAD * 1.2));
          const bCont = hasHardStop
            ? Math.min(pageH, Math.round(cutoffY - PAD * 0.3))
            : Math.min(pageH, Math.round(footerY - PAD * 1.5));
          const hCont = bCont - tCont;
          if (hCont > 20) {
            const contCanvas = document.createElement("canvas");
            contCanvas.width = lastCompanyInfoCanvas.width;
            contCanvas.height = hCont;
            contCanvas.getContext("2d").drawImage(
              tamCanvas, lastCompanyInfoStripMinX || Math.round(25 * scale), tCont, contCanvas.width, hCont,
              0, 0, contCanvas.width, hCont
            );

            const combinedCanvas = document.createElement("canvas");
            combinedCanvas.width = lastCompanyInfoCanvas.width;
            combinedCanvas.height = lastCompanyInfoCanvas.height + hCont;
            const combCtx = combinedCanvas.getContext("2d");
            combCtx.drawImage(lastCompanyInfoCanvas, 0, 0);
            combCtx.drawImage(contCanvas, 0, lastCompanyInfoCanvas.height);

            const tr = hasHardStop ? trimCanvasBottom(combinedCanvas, 8) : combinedCanvas;
            bolumler.companyInfo = tr.toDataURL("image/png");

            if (!hasHardStop) {
              lastCompanyInfoCanvas = combinedCanvas;
            } else {
              lastCompanyInfoCanvas = null;
            }
          } else {
            if (hasHardStop) lastCompanyInfoCanvas = null;
          }
        } else {
          if (hasHardStop) lastCompanyInfoCanvas = null;
        }
      }

      for (let i = 0; i < tumBaslar.length; i++) {
        const sec = tumBaslar[i];
        const next = tumBaslar[i + 1];
        const hasConclBelow = !!(conclAOnPage && conclAOnPage.canvasY > sec.y);

        const cropTop = Math.max(0, Math.round(sec.y));
        let cropBot;
        if (sec.type === "header" && sec.bot !== null) {
          cropBot = Math.min(pageH, Math.round(sec.bot));
        } else if (next) {
          cropBot = Math.min(pageH, Math.round(next.y - PAD / 2));
        } else if (hasConclBelow) {
          cropBot = Math.min(pageH, Math.round(conclAOnPage.canvasY - PAD * 1.2));
        } else {
          // Son bölüm için sayfa sonuna kadar değil, altbilgiye (footerY) kadar al
          cropBot = Math.min(pageH, Math.round(footerY - PAD * 1.5));
        }

        const cropH = Math.max(24, cropBot - cropTop);
        const kCanvas = document.createElement("canvas");
        kCanvas.width = vp.width;
        kCanvas.height = Math.min(cropH, pageH - cropTop);
        kCanvas.getContext("2d").drawImage(
          tamCanvas, 0, cropTop, vp.width, kCanvas.height,
          0, 0, vp.width, kCanvas.height
        );

        // ── X ekseninde gri şerit sınırlarına göre kırpma ──
        // Görüntünün üst kısmındaki gri şeridin (başlık barının) yatay sınırlarını
        // piksel taramasıyla buluyoruz; boş kenar boşluklarını temizliyoruz.
        // Kırpılan bölüm kısa olduğunda (ör. sayfa sonundaki başlık barı) en az 60*scale piksel taranır.
        const gCtxX = kCanvas.getContext("2d");
        const gDataX = gCtxX.getImageData(0, 0, kCanvas.width, kCanvas.height).data;
        const gW = kCanvas.width;
        const maxScanX = Math.min(kCanvas.height, Math.max(Math.round(60 * scale), Math.round(kCanvas.height * 0.25)));
        let stripMinX = gW, stripMaxX = 0;
        let foundStrip = false;
        for (let row = 0; row < maxScanX; row++) {
          let grayCount = 0;
          for (let col = 0; col < gW; col++) {
            const idx = (row * gW + col) * 4;
            const r = gDataX[idx], g = gDataX[idx + 1], b = gDataX[idx + 2];
            if (Math.abs(r - g) < 35 && Math.abs(g - b) < 35 && r > 80 && r < 245) grayCount++;
          }
          // Bu satır gri şerit mi? (%40+ piksel gri ise)
          if (grayCount / gW > 0.4) {
            foundStrip = true;
            // Bu satırdaki gri piksellerin X sınırlarını kaydet
            for (let col = 0; col < gW; col++) {
              const idx = (row * gW + col) * 4;
              const r = gDataX[idx], g = gDataX[idx + 1], b = gDataX[idx + 2];
              if (Math.abs(r - g) < 35 && Math.abs(g - b) < 35 && r > 80 && r < 245) {
                if (col < stripMinX) stripMinX = col;
                if (col > stripMaxX) stripMaxX = col;
              }
            }
          } else if (foundStrip) {
            break; // Gri şerit bitti, sonrasını tarama
          }
        }

        let finalCanvas = kCanvas;
        if (foundStrip && stripMinX < stripMaxX) {
          const cropW = stripMaxX - stripMinX + 1;
          finalCanvas = document.createElement("canvas");
          finalCanvas.width = cropW;
          finalCanvas.height = kCanvas.height;
          finalCanvas.getContext("2d").drawImage(
            kCanvas, stripMinX, 0, cropW, kCanvas.height,
            0, 0, cropW, kCanvas.height
          );
        }

        // Bölüm sınırları (cropTop/cropBot) zaten doğru hesaplanıyor.

        const isMultiPageCandidate = ["childVictim", "recipient", "reporter", "suspect", "additionalInfo", "uploadedFile", "companyInfo"].includes(sec.type) && !next && !hasConclBelow;
        finalCanvas = trimCanvasBottom(finalCanvas, isMultiPageCandidate ? 4 : 8);

        const dataUrl = finalCanvas.toDataURL("image/png");
        const kisiBantlari = ["childVictim", "recipient", "reporter", "suspect"].includes(sec.type)
          ? sahisBantlariOlustur(sahisEtiketleriCikar(items, cropTop, cropTop + kCanvas.height, 0), cropTop)
          : null;

        if      (sec.type === "header"         && !bolumler.header)         bolumler.header = dataUrl;
        else if (sec.type === "esp"            && !bolumler.esp)            bolumler.esp = dataUrl;
        else if (sec.type === "termsOfService" && !bolumler.termsOfService) bolumler.termsOfService = dataUrl;
        else if (sec.type === "companyInfo"    && !bolumler.companyInfo) {
          bolumler.companyInfo = dataUrl;
          if (!next && !hasConclBelow) {
            lastCompanyInfoCanvas = finalCanvas;
            lastCompanyInfoStripMinX = (foundStrip && stripMinX < stripMaxX) ? stripMinX : Math.round(25 * scale);
          } else {
            lastCompanyInfoCanvas = null;
          }
        }
        else if (sec.type === "incident"       && !bolumler.incident)       bolumler.incident = dataUrl;
        else if (sec.type === "webpage"        && !bolumler.webpage)        bolumler.webpage = dataUrl;
        else if (sec.type === "chat"           && !bolumler.chat)           bolumler.chat = dataUrl;
        else if (sec.type === "additionalInfo" && !bolumler.additionalInfo) {
          bolumler.additionalInfo = dataUrl;
          if (!next && !hasConclBelow) {
            lastAddInfoCanvas = finalCanvas;
            lastAddInfoStripMinX = (foundStrip && stripMinX < stripMaxX) ? stripMinX : Math.round(25 * scale);
          } else {
            lastAddInfoCanvas = null;
          }
        }
        else if (sec.type === "uploadedFile") {
          bolumler.uploadedFileCrops.push(dataUrl);
          if (!next && !hasConclBelow) {
            lastUploadedFileCanvas = finalCanvas;
            lastUploadedFileStripMinX = (foundStrip && stripMinX < stripMaxX) ? stripMinX : Math.round(25 * scale);
          } else {
            lastUploadedFileCanvas = null;
          }
        }
        else if (sec.type === "childVictim") {
          bolumler.childVictims.push(dataUrl);
          bolumler.sahisBantlari.childVictims.push(kisiBantlari);
          lastVictimBands = kisiBantlari;
          if (!next && !hasConclBelow) {
            lastVictimCanvas = finalCanvas;
            lastVictimTarget = "childVictims";
            lastVictimStripMinX = (foundStrip && stripMinX < stripMaxX) ? stripMinX : Math.round(25 * scale);
          } else {
            lastVictimCanvas = null;
            lastVictimTarget = null;
          }
        }
        else if (sec.type === "recipient") {
          bolumler.recipients.push(dataUrl);
          bolumler.sahisBantlari.recipients.push(kisiBantlari);
          lastVictimBands = kisiBantlari;
          if (!next && !hasConclBelow) {
            lastVictimCanvas = finalCanvas;
            lastVictimTarget = "recipients";
            lastVictimStripMinX = (foundStrip && stripMinX < stripMaxX) ? stripMinX : Math.round(25 * scale);
          } else {
            lastVictimCanvas = null;
            lastVictimTarget = null;
          }
        }
        else if (sec.type === "reporter") {
          bolumler.reporters.push(dataUrl);
          bolumler.sahisBantlari.reporters.push(kisiBantlari);
          lastVictimBands = kisiBantlari;
          if (!next && !hasConclBelow) {
            lastVictimCanvas = finalCanvas;
            lastVictimTarget = "reporters";
            lastVictimStripMinX = (foundStrip && stripMinX < stripMaxX) ? stripMinX : Math.round(25 * scale);
          } else {
            lastVictimCanvas = null;
            lastVictimTarget = null;
          }
        }
        else if (sec.type === "suspect") {
          bolumler.suspects.push(dataUrl);
          bolumler.sahisBantlari.suspects.push(kisiBantlari);
          lastSuspectBands = kisiBantlari;
          if (!next && !hasConclBelow) {
            lastSuspectCanvas = finalCanvas;
            lastSuspectStripMinX = (foundStrip && stripMinX < stripMaxX) ? stripMinX : Math.round(25 * scale);
          } else {
            lastSuspectCanvas = null;
          }
        }
      }

      if (conclAOnPage) {
        inSectionA = false;
      }
    }
  } catch (e) {
    console.warn("PDF bölüm yakalama hatası:", e);
  }

  return bolumler;
}

// ─── Kişi parse yardımcısı ───────────────────────────────────────────────────

function kisiParse(satirlar, baslangic, bitis) {
  const kisi = {
    ad: "", telefon: "", dogumTarihi: "", dogumTarihiTr: "",
    yaklasikYas: "", eposta: "", ekranAdi: "", espId: "",
    espGrupId: "",
    espGrupAciklama: "",
    oncekiRaporlar: "",
    profilBio: "",
    sonKonumBilgisi: "",
    profilUrl: "", ipAdresi: "", ipTurTr: "", ipPort: "", ipTarihTsi: "",
    tahminiKonum: "",
    digerIpler: [],
    ekBilgiler: "",
    hesapOlaylari: [],
    cihazlar: [],
    cihazlarDetay: []
  };
  const blok = satirlar.slice(baslangic, bitis);
  let bekleEventOlay = null;
  let curDevice = null;
  let aktifIpEntry = null;

  const ipKaydet = (entry) => {
    if (!entry || !entry.ip) return;
    const ip = entry.ip.trim();
    const turTr = loginTurTr(entry.turTr || "Diğer");
    const port = (entry.port || "").trim();
    const tarihTsi = (entry.tarihTsi || "").trim();

    if (!kisi.ipAdresi) {
      kisi.ipAdresi = ip;
      kisi.ipTurTr = turTr;
      kisi.ipPort = port;
      kisi.ipTarihTsi = tarihTsi;
    } else {
      const ipZatenVar = kisi.digerIpler.some(x => x.ip === ip && (x.port || "") === port && (x.tarihTsi || "") === tarihTsi && (x.turTr || "") === turTr);
      const anaIleAyni = (kisi.ipAdresi === ip && (kisi.ipPort || "") === port && (kisi.ipTarihTsi || "") === tarihTsi && (kisi.ipTurTr || "") === turTr);
      if (!ipZatenVar && !anaIleAyni) {
        kisi.digerIpler.push({ ip, turTr, port, tarihTsi });
      }
    }
  };

  const flushIp = () => {
    if (aktifIpEntry) {
      ipKaydet(aktifIpEntry);
      aktifIpEntry = null;
    }
  };

  const cihazKaydet = (dev) => {
    if (!dev) return;
    if (!dev.type && !dev.manu && !dev.androidId && !dev.hardwareId) return;

    const dStr = (dev.manu ? dev.manu.toUpperCase() + " " : "") + (dev.type || "") + (dev.osVer ? ` (Android ${dev.osVer})` : "");
    if (dStr && !kisi.cihazlar.includes(dStr)) kisi.cihazlar.push(dStr);

    let operator = dev.operator || "";
    if (!operator && dev.userAgent) {
      const mCr = dev.userAgent.match(/FBCR\/([^;\]]+)/i);
      if (mCr) operator = mCr[1].trim();
    }

    let uygulama = dev.uygulama || "";
    if (!uygulama && dev.userAgent) {
      if (/com\.facebook\.orca|Orca-Android/i.test(dev.userAgent)) uygulama = "Facebook Messenger";
      else if (/com\.facebook\.katana|FBAN\/FB4A/i.test(dev.userAgent)) uygulama = "Facebook Ana Uygulama";
      else if (/com\.instagram\.android/i.test(dev.userAgent)) uygulama = "Instagram";
      else if (/WhatsApp/i.test(dev.userAgent)) uygulama = "WhatsApp";
    }

    const detayObj = {
      osType: dev.osType || "Android",
      osVer: dev.osVer || "",
      type: dev.type || "",
      manu: dev.manu || "",
      active: dev.active !== undefined ? dev.active : "",
      androidId: dev.androidId || "",
      hardwareId: dev.hardwareId || "",
      isTablet: dev.isTablet !== undefined ? dev.isTablet : "",
      userAgent: dev.userAgent || "",
      ilkGorulme: dev.ilkGorulme || "",
      sonGorulme: dev.sonGorulme || "",
      operator: operator,
      uygulama: uygulama
    };

    const exists = kisi.cihazlarDetay.some(x =>
      ((x.androidId && x.androidId === detayObj.androidId) ||
        (x.hardwareId && x.hardwareId === detayObj.hardwareId) ||
        (x.type === detayObj.type && x.osVer === detayObj.osVer && !x.androidId && !detayObj.androidId)) &&
      (x.ilkGorulme || "") === (detayObj.ilkGorulme || "") &&
      (x.sonGorulme || "") === (detayObj.sonGorulme || "")
    );
    if (!exists) {
      kisi.cihazlarDetay.push(detayObj);
    }
  };

  for (let idx = 0; idx < blok.length; idx++) {
    let s = blok[idx];

    // Altbilgi ve başlık gürültülerini atla
    if (/^This Report is provided solely/i.test(s)) continue;
    if (/^Please treat all information/i.test(s)) continue;
    if (/^CyberTipline Report \d+/i.test(s)) continue;

    // ── ESP Group Identifier ────────────────────────────────────────────
    const mGroup = s.match(/ESP\s+Group\s+Identifier(?:\s*[\-–—]\s*([^:\d]+))?[:\s]*(\d+)/i);
    if (mGroup) {
      flushIp();
      kisi.espGrupId = mGroup[2].trim();
      if (mGroup[1]) {
        const rawDesc = mGroup[1].trim();
        if (/possible/i.test(rawDesc)) {
          kisi.espGrupAciklama = "Çevrimiçi ÇİS (Çocuk Cinsel İstismarı) Grubu İle Olası İltisak";
        } else {
          kisi.espGrupAciklama = rawDesc;
        }
      }
      continue;
    }

    // ── Prior CT Reports ────────────────────────────────────────────────
    const mPrior = s.match(/^Prior\s+CT\s+Reports?[:\s]+(.+)/i);
    if (mPrior && !kisi.oncekiRaporlar) {
      flushIp();
      kisi.oncekiRaporlar = mPrior[1].trim();
      continue;
    }

    // ── Cihaz (Device) Bilgileri ────────────────────────────────────────
    if (/^Device:\s*$/i.test(s)) {
      flushIp();
      if (curDevice) cihazKaydet(curDevice);
      curDevice = {};
      continue;
    }
    if (curDevice) {
      const mOsType = s.match(/^OS\s+Type:\s*(.+)/i);      if (mOsType) { curDevice.osType = mOsType[1].trim(); continue; }
      const mOs = s.match(/^OS\s+Version:\s*(.+)/i);        if (mOs) { curDevice.osVer = mOs[1].trim(); continue; }
      const mType = s.match(/^Device\s+Type:\s*(.+)/i);     if (mType) { curDevice.type = mType[1].trim(); continue; }
      const mManu = s.match(/^Manufacturer:\s*(.+)/i);      if (mManu) { curDevice.manu = mManu[1].trim(); continue; }
      const mAct = s.match(/^Active:\s*(.+)/i);             if (mAct) { curDevice.active = mAct[1].trim(); continue; }
      const mAndId = s.match(/^Android\s+ID:\s*(.+)/i);     if (mAndId) { curDevice.androidId = mAndId[1].trim(); continue; }
      const mHwId = s.match(/^Hardware\s+ID(?:\s*\(IMEI\))?:\s*(.+)/i); if (mHwId) { curDevice.hardwareId = mHwId[1].trim(); continue; }
      const mTab = s.match(/^Is\s+Tablet:\s*(.+)/i);        if (mTab) { curDevice.isTablet = mTab[1].trim(); continue; }
      const mFirst = s.match(/^First\s+Seen(?:\s+Time)?:\s*(.+)/i); if (mFirst) { curDevice.ilkGorulme = utcToTsi(mFirst[1].trim()); continue; }
      const mLast = s.match(/^Last\s+Seen(?:\s+Time)?:\s*(.+)/i);   if (mLast) { curDevice.sonGorulme = utcToTsi(mLast[1].trim()); continue; }
      const mUa = s.match(/^User\s+Agent:\s*(.+)/i);        if (mUa) { curDevice.userAgent = mUa[1].trim(); continue; }

      // User Agent çok satırlı devam ediyorsa
      if (curDevice.userAgent && (/^\[FBAN/i.test(s) || /^Dalvik/i.test(s) || /FBPN\//i.test(s) || /FBCR\//i.test(s) || /FBBD\//i.test(s) || /^v8a:/i.test(s) || /^Android;/i.test(s) || /^vodafone/i.test(s) || /^turkcell/i.test(s) || /^turk\s*telekom/i.test(s))) {
        curDevice.userAgent += " " + s.trim();
        continue;
      }

      if (/^(?:Recipient|Suspect|Child\s+Victim|Additional\s+Information|Estimated\s+Location|Last\s+Location|Profile\s+Bio|IP\s+Address|Name|Date\s+of\s+Birth)/i.test(s)) {
        cihazKaydet(curDevice);
        curDevice = null;
      }
    }

    const nextLine = blok[idx + 1] ? blok[idx + 1].trim() : '';

    // ── Ad ──────────────────────────────────────────────────────────────
    let m = s.match(/^(?:Name|Ad[ıi])[:\s]+(.+)/i);
    if (!m && /^(?:Name|Ad[ıi]):?\s*$/i.test(s) && nextLine && !nextLine.includes(':')) {
      m = [s, nextLine];
    }
    if (m && !kisi.ad) {
      flushIp();
      const val = m[1].trim();
      if (!/No\s+match/i.test(val) && val) {
        kisi.ad = val;
      }
      continue;
    }

    // ── Telefon / Mobile Phone ──
    m = s.match(/^(?:Mobile\s+Phone|Mobile\s+Number|Phone|Telephone|Telefon|Cep\s+Telefonu)[:\s]+(.+)/i);
    if (!m && /^(?:Mobile\s+Phone|Mobile\s+Number|Phone|Telephone|Telefon|Cep\s+Telefonu):?\s*$/i.test(s) && nextLine && !nextLine.includes(':')) {
      m = [s, nextLine];
    }
    if (m) {
      flushIp();
      const val = m[1].trim();
      if (!/No\s+match/i.test(val) && val) {
        const cev = dogrulandiTr(val);
        if (!kisi.telefon) kisi.telefon = cev;
        else if (!kisi.telefon.includes(cev)) kisi.telefon += ", " + cev;
      }
      continue;
    }

    // ── Doğum Tarihi ────────────────────────────────────────────────────
    m = s.match(/^(?:Date\s+of\s+Birth|DOB|Do[ğg]um\s+Tarihi)[:\s]+(.+)/i);
    if (!m && /^(?:Date\s+of\s+Birth|DOB|Do[ğg]um\s+Tarihi):?\s*$/i.test(s) && nextLine && !nextLine.includes(':')) {
      m = [s, nextLine];
    }
    if (m && !kisi.dogumTarihi && m[1].trim()) {
      flushIp();
      const val = m[1].trim();
      if (!/No\s+match/i.test(val) && val) {
        kisi.dogumTarihi = val;
        kisi.dogumTarihiTr = tarihCevir(val);
      }
      continue;
    }

    // ── Yaklaşık Yaş ────────────────────────────────────────────────────
    m = s.match(/^(?:Approximate\s+Age|Age|Yakla[şs][ıi]k\s+Ya[şs]|Ya[şs])[:\s]+(.+)/i);
    if (!m && /^(?:Approximate\s+Age|Age|Yakla[şs][ıi]k\s+Ya[şs]|Ya[şs]):?\s*$/i.test(s) && nextLine && !nextLine.includes(':')) {
      m = [s, nextLine];
    }
    if (m && !kisi.yaklasikYas && m[1].trim()) {
      flushIp();
      const val = m[1].trim();
      if (!/No\s+match/i.test(val) && val) {
        kisi.yaklasikYas = val;
      }
      continue;
    }

    // ── E-posta ─────────────────────────────────────────────────────────
    m = s.match(/^(?:Email\s+Address|Email|E-mail|E-posta)[:\s]+(.+)/i);
    if (!m && /^(?:Email\s+Address|Email|E-mail|E-posta):?\s*$/i.test(s) && nextLine && !nextLine.includes(':')) {
      m = [s, nextLine];
    }
    if (m) {
      flushIp();
      const val = m[1].trim();
      if (!/@egm\.gov\.tr/i.test(val) && !/^Address:?$/i.test(val) && !/No\s+match/i.test(val) && val) {
        const cev = dogrulandiTr(val);
        if (!kisi.eposta) kisi.eposta = cev;
        else if (!kisi.eposta.includes(cev)) kisi.eposta += ", " + cev;
      }
      continue;
    }

    // ── Ekran Adı ───────────────────────────────────────────────────────
    m = s.match(/^(?:Screen\/User\s+Name|Screen\s+Name|User\s+Name|Username|Display\s+Name|Account\s+Name|Ekran\s+(?:Kullan[ıi]c[ıi]\s+)?Ad[ıi])[:\s]+(.+)/i);
    if (!m && /^(?:Screen\/User\s+Name|Screen\s+Name|User\s+Name|Username|Display\s+Name|Account\s+Name):?\s*$/i.test(s) && nextLine && !nextLine.includes(':')) {
      m = [s, nextLine];
    }
    if (m && !kisi.ekranAdi && m[1].trim()) {
      flushIp();
      const val = m[1].trim();
      if (!/No\s+match/i.test(val) && val) {
        kisi.ekranAdi = val;
      }
      continue;
    }

    // ── ESP User ID ─────────────────────────────────────────────────────
    m = s.match(/^(?:ESP\s+User\s+ID|User\s+ID|Account\s+ID|ESP\s+Identifier|ESP\s+Kullan[ıi]c[ıi]\s+Kimli[ğg]i)[:\s]+(.+)/i);
    if (!m && /^(?:ESP\s+User\s+ID|User\s+ID|Account\s+ID|ESP\s+Identifier):?\s*$/i.test(s) && nextLine && !nextLine.includes(':')) {
      m = [s, nextLine];
    }
    if (m && !kisi.espId) {
      flushIp();
      const val = m[1].trim();
      if (!/No\s+match/i.test(val) && val) {
        kisi.espId = val;
      }
      continue;
    }

    // ── Profil Biyografisi (Profile Bio) ────────────────────────────────
    m = s.match(/^(?:Profile\s+Bio|Profil\s+Biyografisi)[:\s]+(.+)/i);
    if (!m && /^(?:Profile\s+Bio|Profil\s+Biyografisi):?\s*$/i.test(s) && nextLine && !nextLine.includes(':')) {
      m = [s, nextLine];
      idx++;
    }
    if (m && !kisi.profilBio && m[1].trim()) {
      flushIp();
      const val = m[1].trim();
      if (!/No\s+match/i.test(val) && val) {
        kisi.profilBio = val;
      }
      continue;
    }

    // ── Son Konum (Last Location) ───────────────────────────────────────
    if (/^Last\s+Location:?\s*(.*)$/i.test(s)) {
      flushIp();
      const locFirst = s.replace(/^Last\s+Location:?\s*/i, "").trim();
      const locLines = locFirst ? [locFirst] : [];
      while (idx + 1 < blok.length) {
        const ln = blok[idx + 1].trim();
        if (
          !ln ||
          /^(?:Last\s+Location\s+provides|device\.?$|Longitude:|Latitude:|Timestamp:)/i.test(ln)
        ) {
          if (ln) locLines.push(ln);
          idx++;
        } else {
          break;
        }
      }
      const locJoined = locLines.join(" ");
      const lonM = locJoined.match(/Longitude:\s*([^\s]+)/i);
      const latM = locJoined.match(/Latitude:\s*([^\s]+)/i);
      const tsM = locJoined.match(/Timestamp:\s*(\d{4}-\d{2}-\d{2}\s+\d{2}:\d{2}:\d{2}\s*UTC|\d{2}-\d{2}-\d{4}\s+\d{2}:\d{2}:\d{2}\s*UTC)/i);
      const hasAciklama = /Last\s+Location\s+provides\s+the\s+most\s+recent\s+location/i.test(locJoined);
      const konumSatirlari = [];
      if (hasAciklama) {
        konumSatirlari.push("Son Konum: Hesap sahibinin cihazından alınan en güncel konum bilgisini gösterir.");
      } else {
        konumSatirlari.push("Son Konum:");
      }
      if (lonM) konumSatirlari.push(`Boylam (Longitude): ${lonM[1]}`);
      if (latM) konumSatirlari.push(`Enlem (Latitude): ${latM[1]}`);
      if (tsM) konumSatirlari.push(`Zaman Damgası: ${utcToTsi(tsM[1])}`);
      const konumMetni = konumSatirlari.join("\n");
      if (!kisi.sonKonumBilgisi) kisi.sonKonumBilgisi = konumMetni;
      continue;
    }

    // ── Profil URL ──────────────────────────────────────────────────────
    m = s.match(/^(?:Profile\s+URL|Profil\s+URL)[:\s]*(https?:\/\/\S+|\S.+)/i);
    if (!m && /^(?:Profile\s+URL|Profil\s+URL):?\s*$/i.test(s) && nextLine && /https?:\/\//i.test(nextLine)) {
      m = [s, nextLine];
    }
    if (m && !kisi.profilUrl && m[1].trim()) {
      flushIp();
      const val = m[1].trim();
      if (!/No\s+match/i.test(val) && val) {
        kisi.profilUrl = val;
      }
      continue;
    }

    // ── Tahmini Konum ───────────────────────────────────────────────────
    m = s.match(/^(?:Estimated\s+Location|Tahmini\s+Konum)[:\s]+(.+)/i);
    if (!m && /^(?:Estimated\s+Location|Tahmini\s+Konum):?\s*$/i.test(s) && nextLine && !nextLine.includes(':')) {
      m = [s, nextLine];
    }
    if (m && !kisi.tahminiKonum && m[1].trim()) {
      flushIp();
      const val = m[1].trim();
      if (!/No\s+match/i.test(val) && val) {
        kisi.tahminiKonum = tahminiKonumTr(val);
      }
      continue;
    }

    // ── Hesap Olayları (PasswordChangeEvent, PasswordResetEvent, PhoneNumberChangeEvent, EmailConfirmEvent, EmailAddEvent, DeviceAddedEvent) ──
    const sClean = s.replace(/^Additional\s+Information:\s*/i, "");
    const mEv = sClean.match(/^(?:Password\s*Change\s*Event|Password\s*Reset\s*Event|Phone\s*Number\s*Change\s*Event|Email\s*Confirm\s*Event|Email\s*Add\s*Event|Device\s*Added\s*Event)/i);
    if (mEv) {
      flushIp();
      bekleEventOlay = mEv[0];
      continue;
    }
    if (bekleEventOlay) {
      if (/^Ip:\s*/i.test(s)) {
        continue;
      }
      const tm = s.match(/Timestamp:\s*(.+)/i);
      if (tm) {
        let evTr = bekleEventOlay;
        if (/Password\s*Change/i.test(evTr)) evTr = "Şifre Değişikliği";
        else if (/Password\s*Reset/i.test(evTr)) evTr = "Şifre Sıfırlama";
        else if (/Phone/i.test(evTr)) evTr = "Telefon Numarası Değişikliği";
        else if (/Email\s*Confirm/i.test(evTr)) evTr = "E-posta Onayı";
        else if (/Email/i.test(evTr)) evTr = "E-posta Ekleme";
        else if (/Device/i.test(evTr)) evTr = "Cihaz Ekleme";
        kisi.hesapOlaylari.push({ olay: evTr, zaman: utcToTsi(tm[1].trim()) });
        bekleEventOlay = null;
        continue;
      }
      bekleEventOlay = null;
    }

    // ── Ek Bilgiler (Additional Information) ──
    m = s.match(/^(?:Additional\s+Information|Ek\s+Bilgiler)[:\s]*(.*)/i);
    if (m && !/(?:Password|Phone\s*Number|Device\s*Added|Email\s*Add|Email\s*Confirm)/i.test(m[1])) {
      flushIp();
      const ekParts = [];
      if (m[1] && m[1].trim()) ekParts.push(m[1].trim());
      while (idx + 1 < blok.length) {
        const nxt = blok[idx + 1].trim();
        if (
          !nxt ||
          /^(?:Name|Ad[ıi]|Phone|Mobile(?:\s+Phone|\s+Number)?|Telephone|Telefon|Cep\s+Telefonu|Date\s+of\s+Birth|DOB|Do[ğg]um\s+Tarihi|Approximate\s+Age|Age|Ya[şs]|Email(?:\s+Address)?|E-mail|E-posta|Screen(?:\/User)?\s+Name|User\s+Name|Username|Display\s+Name|Account\s+Name|ESP\s+User\s+ID|User\s+ID|Account\s+ID|ESP\s+Identifier|ESP\s+Group(?:\s+Identifier)?|Prior\s+CT(?:\s+Reports?)?|Profile\s+Bio|Profil\s+Biyografisi|Profile\s+URL|Profil\s+URL|Last\s+Location|Son\s+Konum|IP\s+Address|IP\s+Adresi|Port(?:\s+Number|\s+Numaras[ıi])?|Estimated\s+Location|Tahmini\s+Konum|Device|Additional\s+Information|Ek\s+Bilgiler)\s*:/i.test(nxt) ||
          /^(?:Password\s*Change\s*Event|Password\s*Reset\s*Event|Phone\s*Number\s*Change\s*Event|Email\s*Confirm\s*Event|Email\s*Add\s*Event|Device\s*Added\s*Event)\b/i.test(nxt) ||
          /^(?:Suspect|Child\s+Victim|Victim|Recipient|Reporter|Person\s+of\s+Interest|Şüpheli|Çocuk\s+Ma[ğg]dur|Al[ıi]c[ıi]|Bildiren)(?:\s*[:#\d]|$)/i.test(nxt) ||
          /^\d{1,3}\.\d{1,3}\.\d{1,3}\.\d{1,3}\b/.test(nxt) ||
          /^This\s+Report\s+is\s+provided/i.test(nxt) ||
          /^Please\s+treat\s+all\s+information/i.test(nxt) ||
          /^CyberTipline\s+Report\s+\d+/i.test(nxt)
        ) {
          break;
        }
        ekParts.push(nxt);
        idx++;
      }
      let rawEk = "";
      for (const part of ekParts) {
        const p = part.replace(/\s+/g, " ").trim();
        if (!p) continue;
        if (!rawEk) {
          rawEk = p;
        } else if (
          /[.!?]$/.test(rawEk) ||
          /^(?:The\s+(?:account|reported|user)\b|IP\s+address\s+data\b|Meta\s+uses\b|Activity\s+on\s+the\s+platform\b|Snap\s+Inc\b|Google\s+became\b|Last\s+seen\s+IP\b|Email:|Phone:)/.test(p)
        ) {
          rawEk += "\n" + p;
        } else {
          rawEk += " " + p;
        }
      }
      if (rawEk) {
        const cevEk = ekBilgilerTr(dogrulandiTr(rawEk));
        if (!kisi.ekBilgiler) kisi.ekBilgiler = cevEk;
        else if (!kisi.ekBilgiler.includes(cevEk)) kisi.ekBilgiler += "\n" + cevEk;
      }
      continue;
    }

    // ── Port Satırı: Tek başına "Port: 32092" veya "Port 32092" veya "Port: 32092 06-04-2025 19:46:28 UTC" ──
    const mPortOnly = s.match(/^(?:Port|Port\s+Number|Port\s+Numaras[ıi])[:\s]+(\d+)\s*(.*)/i);
    if (mPortOnly) {
      const portNum = mPortOnly[1];
      const rest = (mPortOnly[2] || "").trim();
      let restTsi = "";
      const restDateM = rest.match(/(\d{2}-\d{2}-\d{4}\s+\d{2}:\d{2}:\d{2}\s*UTC|\d{4}-\d{2}-\d{2}[T\s]\d{2}:\d{2}:\d{2}(?:\.\d+)?(?:Z|\s*UTC)?)/i);
      if (restDateM) {
        restTsi = utcToTsi(restDateM[1]);
      } else if (rest && !/Port/i.test(rest) && /\d{2}:\d{2}/.test(rest)) {
        restTsi = utcToTsi(rest);
      }

      if (aktifIpEntry) {
        aktifIpEntry.port = portNum;
        if (restTsi && !aktifIpEntry.tarihTsi) aktifIpEntry.tarihTsi = restTsi;
      } else if (kisi.digerIpler && kisi.digerIpler.length > 0) {
        const sonIp = kisi.digerIpler[kisi.digerIpler.length - 1];
        if (!sonIp.port) sonIp.port = portNum;
        if (restTsi && !sonIp.tarihTsi) sonIp.tarihTsi = restTsi;
      } else if (kisi.ipAdresi && !kisi.ipPort) {
        kisi.ipPort = portNum;
        if (restTsi && !kisi.ipTarihTsi) kisi.ipTarihTsi = restTsi;
      }
      continue;
    }

    // ── IP Adresi: etiketli satır ───────
    m = s.match(/^(?:IP\s+Address|IP\s+Adresi)\s*:\s*(.+)/i) || s.match(/^(?:IP\s+Address|IP\s+Adresi)\s+(\d{1,3}(?:\.\d{1,3}){3}\b.*|No\s+match.*)/i);
    if (m) {
      flushIp();
      const ipStr = m[1].trim();
      if (/No\s+match\s+results/i.test(ipStr)) {
        continue;
      }

      let curPort = "";
      const portM = ipStr.match(/Port[:\s]+(\d+)/i);
      if (portM) curPort = portM[1];

      const ipM = ipStr.match(/^(\d{1,3}\.\d{1,3}\.\d{1,3}\.\d{1,3})(?::(\d{2,5}))?\s*(?:\(([^)]+)\))?\s*(?:at\s+)?(.*)/i);
      if (ipM) {
        const curIp = ipM[1];
        if (!curPort && ipM[2]) curPort = ipM[2];
        const curTur = loginTurTr(ipM[3] || "Other");
        const rest = (ipM[4] || "").trim();
        let curTsi = "";
        const restDateM = rest.match(/(\d{2}-\d{2}-\d{4}\s+\d{2}:\d{2}:\d{2}\s*UTC|\d{4}-\d{2}-\d{2}[T\s]\d{2}:\d{2}:\d{2}(?:\.\d+)?(?:Z|\s*UTC)?)/i);
        if (restDateM) {
          curTsi = utcToTsi(restDateM[1]);
        } else if (rest && !/Port/i.test(rest) && /\d{2}:\d{2}/.test(rest)) {
          curTsi = utcToTsi(rest);
        }
        aktifIpEntry = { ip: curIp, turTr: curTur, port: curPort, tarihTsi: curTsi };
      } else if (/^\d{1,3}\.\d{1,3}\.\d{1,3}\.\d{1,3}/.test(ipStr)) {
        const simpleIpM = ipStr.match(/^(\d{1,3}\.\d{1,3}\.\d{1,3}\.\d{1,3})(?::(\d{2,5}))?/);
        const curIp = simpleIpM ? simpleIpM[1] : ipStr;
        if (!curPort && simpleIpM?.[2]) curPort = simpleIpM[2];
        aktifIpEntry = { ip: curIp, turTr: "Diğer", port: curPort, tarihTsi: "" };
      }
      continue;
    }

    // ── Doğrudan IP ile başlayan etiketsiz satırlar ──
    const mDirectIp = s.match(/^(\d{1,3}\.\d{1,3}\.\d{1,3}\.\d{1,3})(?::(\d{2,5}))?\s*(?:\(([^)]+)\))?\s*(?:at\s+)?(.*)/i);
    if (mDirectIp && !/^Device:/i.test(s) && !/^Hardware/i.test(s)) {
      flushIp();
      const dIp = mDirectIp[1];
      let dPort = mDirectIp[2] || "";
      const portInS = s.match(/Port[:\s]+(\d+)/i);
      if (portInS) dPort = portInS[1];
      const dTur = loginTurTr(mDirectIp[3] || "Other");
      const dRest = (mDirectIp[4] || "").trim();
      let dTsi = "";
      const restDateM = dRest.match(/(\d{2}-\d{2}-\d{4}\s+\d{2}:\d{2}:\d{2}\s*UTC|\d{4}-\d{2}-\d{2}[T\s]\d{2}:\d{2}:\d{2}(?:\.\d+)?(?:Z|\s*UTC)?)/i);
      if (restDateM) {
        dTsi = utcToTsi(restDateM[1]);
      } else if (dRest && !/Port/i.test(dRest) && /\d{2}:\d{2}/.test(dRest)) {
        dTsi = utcToTsi(dRest);
      }
      aktifIpEntry = { ip: dIp, turTr: dTur, port: dPort, tarihTsi: dTsi };
      continue;
    }

    // ── Aktif IP için Tarih / Zaman Damgası satırı ──
    if (aktifIpEntry) {
      const dateM = s.match(/(?:(?:Date\/Timestamp|Timestamp|Date|Tarih)[:\s]*)?(\d{2}-\d{2}-\d{4}\s+\d{2}:\d{2}:\d{2}\s*UTC|\d{4}-\d{2}-\d{2}[T\s]\d{2}:\d{2}:\d{2}(?:\.\d+)?(?:Z|\s*UTC)?)/i);
      if (dateM) {
        aktifIpEntry.tarihTsi = utcToTsi(dateM[1]);
        continue;
      }
    }
  }
  flushIp();
  if (curDevice) {
    cihazKaydet(curDevice);
    curDevice = null;
  }
  return kisi;
}

function olayZamaniAciklamasiTr(str) {
  if (!str) return "";
  let s = str.replace(/\s+/g, " ").trim();
  s = s.replace(/Date\/Time equals when CSAM was uploaded to ([^.]+)'s servers\.\s*If the user uploaded multiple pieces of CSAM the date\/time will equal the most recent CSAM upload\.?/gi,
    "Tarih/Saat, CSAM'ın $1 sunucularına yüklendiği zamana eşittir. Kullanıcı birden fazla CSAM parçası yüklediyse, tarih/saat en son CSAM yüklemesine eşit olacaktır.");
  s = s.replace(/Date\/Time equals when CSAM was uploaded to ([^.]+)\.?/gi,
    "Tarih/Saat, CSAM'ın $1 sunucularına yüklendiği zamana eşittir.");
  s = s.replace(/If the user uploaded multiple pieces of CSAM the date\/time will equal the most recent CSAM upload\.?/gi,
    "Kullanıcı birden fazla CSAM parçası yüklediyse, tarih/saat en son CSAM yüklemesine eşit olacaktır.");
  return s;
}

function dosyaEkBilgiMetinCevir(txt) {
  if (!txt) return "";
  return openCloseTr(String(txt))
    .replace(/^Info\s+from\s+file:?\s*$/gim, "Dosyadan alınan bilgi:")
    .replace(/^Sent\s+in\s+product:\s*(.+)$/gim, "Üründe gönderildi: $1")
    .replace(/Whenever\s+a\s+user\s+uploads\s+any\s+image\s+to\s+this\s+service[\s\S]*?known\s+legal\s+prohibition\./gi,
      "Bir kullanıcı bu hizmete herhangi bir görsel yüklediğinde, bu görseli sınırlı bir süre boyunca bir görsel havuzunda saklarız. Bu görsel daha sonra tekrar paylaşılmaya çalışılırsa, sonraki girişim yeni bir kopyanın saklanmasıyla sonuçlanmaz; bunun yerine orijinal olarak yüklenen ve saklanan görsele bir işaretçi (pointer) oluşturur. Bu süreç, paylaşılan içeriğin niteliğinden veya konusundan bağımsız olarak mevcuttur. Bu kullanıcının çocukların cinsel istismarı materyali (CSAM) paylaşmaya çalıştığını fark ettik; çünkü içerik, daha önce bir kullanıcı bildirimi veya bilinen herhangi bir yasal yasağa tabi olmayan proaktif tespit yoluyla CSAM olarak belirlediğimiz orijinal olarak yüklenen görsele işaret ediyordu.")
    .replace(/With\s+respect\s+to\s+the\s+section\s+["“']?Was\s+File\s+Reviewed\s+by\s+Company\?["”']?,\s*when\s+Meta\s+responds\s+["“']?Yes["”']?[\s\S]*?submitted\s+to\s+NCMEC\./gi,
      "\"Dosya Şirket Tarafından İncelendi mi?\" bölümüne ilişkin olarak; Meta \"Evet\" yanıtı verdiğinde bu, dosya içeriğinin NCMEC'e sunulmasıyla eşzamanlı olarak veya hemen öncesinde Meta'daki bir çalışan veya yüklenici tarafından görüntülendiği anlamına gelir.")
    .replace(/For\s+video\s+files,\s*when\s+Meta\s+responds\s+["“']?Yes["”']?\s*to\s+the\s+section\s+["“']?Did\s+Reporting\s+ESP\s+view\s+entire\s+contents\s+of\s+uploaded\s+file\?["”']?,[\s\S]*?submitted\s+to\s+NCMEC\./gi,
      "Video dosyaları için Meta, \"Raporlama ESP'si yüklenen dosyanın tüm içeriğini görüntüledi mi?\" bölümüne \"Evet\" yanıtı verdiğinde bu, dosya içeriğinin (veya bu içeriğin bir kısmının ya da ilgili bir küçük resmin) NCMEC'e sunulmasıyla eşzamanlı olarak veya hemen öncesinde Meta'daki bir çalışan veya yüklenici tarafından görüntülendiği anlamına gelir.")
    .replace(/When\s+Meta\s+responds\s+["“']?No["”']?\s+it\s+means\s+that\s+while\s+the\s+contents[\s\S]*?hash\s+of\s+the\s+reported\s+content\s+and\s+determined\s+it\s+contained\s+[^\n.]+\./gi,
      "Meta \"Hayır\" yanıtı verdiğinde bu, dosya içeriğinin (veya bir kısmının ya da ilgili bir küçük resmin) NCMEC'e sunulmasıyla eşzamanlı olarak veya hemen öncesinde incelenmediği, ancak geçmişte Meta'daki en az bir çalışan veya yüklenicinin, bildirilen içeriğin özet (hash) değeriyle eşleşen bir dosyayı görüntülediği ve görünürde çocuk istismarı materyali içerdiğini tespit ettiği anlamına gelir.")
    .replace(/For\s+video\s+files,\s*when\s+Meta\s+responds\s+["“”'’]?Yes["“”'’]?\s+it\s+means\s+the\s+entire\s+contents\s+of\s+the\s+file\s+were\s+viewed[\s\S]*?entirety\s+of\s+the\s+reported\s+content\.?/gi,
      "Video dosyaları için; Meta \"Evet\" yanıtı verdiğinde bu, dosya içeriğinin tamamının, dosyanın NCMEC'e sunulmasıyla eşzamanlı olarak veya hemen öncesinde Meta'daki bir çalışan ya da yüklenici tarafından görüntülendiği anlamına gelir. Meta \"Hayır\" yanıtı verdiğinde ise bu, dosya içeriğinin NCMEC'e sunulmasıyla eşzamanlı olarak veya hemen öncesinde incelenmediği; ancak geçmişte Meta'daki en az bir çalışan veya yüklenicinin bir dosyayı inceleyerek yasa dışı suça konu materyal içerdiğini tespit ettiği ve söz konusu dosyanın özet (hash) değerinin, bildirilen içeriğin ihlal oluşturan bir bölümüyle veya tamamıyla eşleştiği anlamına gelir.")
    .replace(/For\s+video\s+files,\s*when\s+Meta\s+responds\s+["“”'’]?Yes["“”'’]?\s+it\s+means\s+the\s+entire\s+contents\s+of\s+the\s+file\s+were\s+viewed[\s\S]*?submitted\s+to\s+NCMEC\.?/gi,
      "Video dosyaları için Meta \"Evet\" yanıtı verdiğinde bu, dosya içeriğinin tamamının NCMEC'e sunulmasıyla eşzamanlı olarak veya hemen öncesinde Meta'daki bir çalışan veya yüklenici tarafından görüntülendiği anlamına gelir.")
    .replace(/When\s+Meta\s+responds\s+["“”'’]?No["“”'’]?\s+it\s+means\s+that\s+while\s+the\s+contents[\s\S]*?entirety\s+of\s+the\s+reported\s+content\.?/gi,
      "Meta \"Hayır\" yanıtı verdiğinde ise bu, dosya içeriğinin NCMEC'e sunulmasıyla eşzamanlı olarak veya hemen öncesinde incelenmediği; ancak geçmişte Meta'daki en az bir çalışan veya yüklenicinin bir dosyayı inceleyerek yasa dışı suça konu materyal içerdiğini tespit ettiği ve söz konusu dosyanın özet (hash) değerinin, bildirilen içeriğin ihlal oluşturan bir bölümüyle veya tamamıyla eşleştiği anlamına gelir.")
    .replace(/Because\s+the\s+media\s+reported\s+was\s+shared[\s\S]*?available\s+for\s+this\s+media\./gi,
      "Bildirilen medya paylaşıldığı ve orijinal bir yükleme olmadığı için, bu medya için kullanılabilir bir yükleme IP adresi bulunmamaktadır.")
    .replace(/^File['’]?s\s+unique\s+ESP\s+Identifier:\s*(.+)$/gim, "Dosyanın benzersiz ESP Tanımlayıcısı: $1")
    .replace(/^Image['’]?s\s+unique\s+ESP\s+identifier:\s*(.+)$/gim, "Görüntünün benzersiz ESP tanımlayıcısı: $1")
    .replace(/^Messenger\s+Thread\s+Name:\s*(.+)$/gim, "Messenger Konuşma Adı: $1")
    .replace(/^Messenger\s+Thread\s+ID:\s*(.+)$/gim, "Messenger Konuşma Kimliği: $1")
    .replace(/^Instagram\s+Thread\s+Name:\s*(.+)$/gim, "Instagram Konuşma Adı: $1")
    .replace(/^Instagram\s+Thread\s+ID:\s*(.+)$/gim, "Instagram Konuşma Kimliği: $1")
    .replace(/^Uploaded\s+([A-Za-z]+\s+\d{1,2},\s+\d{4}\s+at\s+[\d:]+\s+UTC)$/gim, (_, dt) => `${utcToTsi(dt)} tarihinde yüklendi`)
    .replace(/This is the profile picture for the account\s*(\d+)/gi, "$1 numaralı hesabın profil resmi")
    .replace(/This\s+image\s+was\s+uploaded\s+because\s+it\s+was\s+sent\s+two\s+messages\s+after\s+Child\s+Exploitation\s+Imagery\s*\(CEI\):?/gi, "Bu görüntü, Çocuk İstismarı Görüntüsünden (CEI) iki mesaj sonra gönderildiği için yüklenmiştir:")
    .replace(/This\s+image\s+was\s+uploaded\s+because\s+it\s+was\s+sent\s+immediately\s+before\s+Child\s+Exploitation\s+Imagery\s*\(CEI\):?/gi, "Bu görüntü, Çocuk İstismarı Görüntüsünden (CEI) hemen önce gönderildiği için yüklenmiştir:")
    .replace(/This\s+image\s+was\s+uploaded\s+because\s+it\s+was\s+sent\s+immediately\s+after\s+Child\s+Exploitation\s+Imagery\s*\(CEI\):?/gi, "Bu görüntü, Çocuk İstismarı Görüntüsünden (CEI) hemen sonra gönderildiği için yüklenmiştir:")
    .replace(/Uploaded\s+by:\s*/gi, "Yükleyen: ")
    .replace(/Relation\s+to\s+CEI:\s*Sent\s+two\s+messages\s+after\s+the\s+CEI\s+was\s+uploaded/gi, "CEI ile İlişkisi: CEI yüklendikten iki mesaj sonra gönderildi")
    .replace(/Relation\s+to\s+CEI:\s*Sent\s+immediately\s+before\s+the\s+CEI\s+was\s+uploaded/gi, "CEI ile İlişkisi: CEI yüklenmeden hemen önce gönderildi")
    .replace(/Relation\s+to\s+CEI:\s*Sent\s+immediately\s+after\s+the\s+CEI\s+was\s+uploaded/gi, "CEI ile İlişkisi: CEI yüklendikten hemen sonra gönderildi")
    .replace(/CEI['’]?s\s+NCMEC\s+ID:\s*/gi, "CEI NCMEC Kimliği: ")
    .replace(/The\s+following\s+messages\s+were\s+sent\s+immediately\s+preceding\s+and\s+following\s+the\s+uploaded\s+(?:CEI|CSAM):/gi, "Yüklenen materyalin hemen öncesinde ve sonrasında aşağıdaki mesajlar gönderilmiştir:")
    .replace(/\(([A-Za-z]+\s+\d{1,2},\s+\d{4}\s+at\s+\d{1,2}:\d{2}:\d{2}\s+UTC)\)/gi, (_, dt) => `(${utcToTsi(dt)})`)
    .replace(/\bThis\s+image\s+was\s+uploaded\b/gi, "Bu görüntü yüklendi")
    .replace(/\bPIN_REPIN\b/g, "Pin Yeniden Kaydetme (PIN_REPIN)")
    .replace(/\bMethod:\s*IN_APP_BROWSER\b/gi, "Yöntem: Uygulama İçi Tarayıcı (IN_APP_BROWSER)")
    .replace(/\bBoard\s+name:\s*/gi, "Pano Adı: ")
    .replace(/\bBoard\s+id:\s*/gi, "Pano Kimliği: ")
    .replace(/\bBoard\s+is\s+a\s+collaborative\s+board\.?/gi, "Pano ortak çalışma panosudur.")
    .replace(/\bPinner\s+is\s+collaborative\s+board\s+owner\.?/gi, "Pinleyen kişi ortak çalışma panosunun sahibidir.")
    .replace(/^Video['’]?s\s+unique\s+ESP\s+identifier:\s*(.+)$/gim, "Videonun benzersiz ESP tanımlayıcısı: $1")
    .replace(/^WhatsApp\s+Thread\s+ID:\s*(.+)$/gim, "WhatsApp Konuşma Kimliği: $1")
    .replace(/^Original\s+File\s*name:\s*(.+)$/gim, "Orijinal Dosya Adı: $1")
    .replace(/^File\s+Size:\s*(.+)$/gim, "Dosya Boyutu: $1")
    .replace(/^Caption:\s*(.+)$/gim, "Açıklama / Başlık: $1")
    .replace(/This\s+is\s+the\s+profile\s+photo\s+for\s+the\s+account\s*(\d+)/gi, "$1 numaralı hesabın profil fotoğrafı");
}

// ─── PDF parse ────────────────────────────────────────────────────────────────

function ncmecPdfParse(metin, tumTablolar = []) {
  const satirlar = metin.split("\n").map(s => s.trim()).filter(Boolean);
  const veri = {
    raporNo: "",
    oncelikSeviyesi: "",
    ncmecAlisTarihi: "",
    tocMaddeleri: [],
    hasSectionAIntro: /The\s+following\s+information\s+was\s+submitted\s+to\s+the\s+CyberTipline\s+by\s+the\s+Reporting\s+Person/i.test(metin),
    hasSectionAConcludes: /This\s+concludes\s+Section\s+A/i.test(metin),
    esp: { gonderen: "", gondenici: "", kolluktemas: "", iletisim: "", adres: "", hizmetSartlari: "", companyInfo: "", companyInfoTr: "" },
    olay: { tur: "", turTr: "", tarihTsi: "", zamanAciklamasi: "", zamanAciklamasiTr: "", url: "" },
    sohbet: null,
    sahislar: [],
    cocukMagdurlar: [],
    supheliler: [],
    mesajlasmalar: [],
    dosyalar: [],
    yuklenenDosyaSayisi: "",
    espDosyaIncelemeNotu: "",
    espMedyaPaylasimNotu: "",
    urunAdi: "",
    additionalMetin: "",
    ekBilgiAciklamaTr: "",
    ekBilgiGirisTr: "",
    ekBilgiTeknikKisitNotuTr: "",
    sectionB: null,
    sectionC: null,
    sectionD: null,
    hamMetin: metin,
    tumTablolar: tumTablolar || [],
    dinamikTablolar: [],
  };

  // Dinamik olarak keşfedilen tabloları sınıflandır ve bilinmeyenleri ayıkla
  if (Array.isArray(tumTablolar) && tumTablolar.length > 0) {
    tumTablolar.forEach((tb) => {
      const bStr = (tb.kolonBasliklariEn || []).join(" ").toLowerCase();
      const isKnown = /ip\s+address|query\s+number|phone\s+number|deconfliction|total\s+uploaded|categorization|not\s+viewed|auto\s+refer/i.test(bStr);
      if (!isKnown && tb.satirlar?.length > 0) {
        veri.dinamikTablolar.push({
          ...tb,
          baslikTr: tabloBaslikTr(tb.baslik || `Ek Veri Tablosu (Sayfa ${tb.sayfaNo})`)
        });
      }
    });
  }

  // İçindekiler (TOC) metin tabanlı yedek ayrıştırma
  {
    const contentsIdx = metin.indexOf("Contents");
    if (contentsIdx !== -1) {
      const secAIdx = metin.indexOf("Section A:", contentsIdx);
      if (secAIdx !== -1) {
        const bolumSonu = metin.indexOf("CyberTipline Report", secAIdx);
        const tocMetin = bolumSonu !== -1 ? metin.slice(secAIdx, bolumSonu) : metin.slice(secAIdx, secAIdx + 1500);
        const lines = tocMetin.split("\n").map(l => l.trim()).filter(Boolean);
        const maddeler = [];
        for (const l of lines) {
          if (/^Contents$/i.test(l)) continue;
          const m = l.match(/^(.*?)(?:\s+(\d{1,2}))$/);
          if (m) {
            const rawTitle = m[1].trim();
            const sayfa = m[2];
            const isSec = /^Section\s+[A-Z]:/i.test(rawTitle);
            maddeler.push({
              isSection: isSec,
              titleEn: rawTitle,
              titleTr: tocBaslikCevir(rawTitle),
              sayfa,
            });
          }
        }
        if (maddeler.length > 0) veri.tocMaddeleri = maddeler;
      }
    }
  }

  // Rapor numarası
  for (const s of satirlar) {
    const m  = s.match(/(\d{7,10})\s*[Nn]umaral[ıi]/);            if (m)  { veri.raporNo = m[1];  break; }
    const m2 = s.match(/Siber [İI]pucu Raporu\s+(\d+)/i);         if (m2) { veri.raporNo = m2[1]; break; }
    const m3 = s.match(/CyberTipline\s+Report\s+(\d{7,10})/i);    if (m3) { veri.raporNo = m3[1]; break; }
    const m4 = s.match(/Cyber\s+Tipline\s+Report\s+(\d{7,10})/i); if (m4) { veri.raporNo = m4[1]; break; }
  }

  // Öncelik seviyesi
  {
    const m = metin.match(/[Öö]ncelik\s+Seviyesi\s*[:\s]+([A-Z])/);
    if (m) veri.oncelikSeviyesi = m[1];
    else {
      const m2 = metin.match(/Priority\s+Level\s*[:\-]?\s*([A-Z])/i);
      if (m2) veri.oncelikSeviyesi = m2[1];
    }
  }

  // Yönetici Özeti bloğunu (Executive Summary) izole et (1 veya 2 sayfaya yayılsa bile NCMEC Incident Type is based... satırında biter)
  const execStartIdx = metin.search(/Executive\s+Summary/i);
  const incNoteMatch = execStartIdx >= 0
    ? metin.slice(execStartIdx).match(/NCMEC\s+Incident\s+Type\s+is\s+based[^\n\r]*/i)
    : null;
  const execMetin = execStartIdx >= 0
    ? (incNoteMatch ? metin.slice(execStartIdx, execStartIdx + incNoteMatch.index + incNoteMatch[0].length) : metin.slice(execStartIdx, execStartIdx + 2500))
    : "";

  // Yönetici Özeti – Olay Türü
  {
    const m = (execMetin || metin).match(/Incident\s+Type\s*:\s*([^\n\r]+(?:\r?\n[ \t]*Files Not Reviewed by NCMEC[^\n\r]*)?)/i);
    if (m) veri.ozetOlayTuru = m[1].replace(/\r?\n\s*/g, " ").trim();
  }

  // Yönetici Özeti – Tablolar (Yalnızca Executive Summary içinde gerçekten mevcut olan tabloları ve satırları çıkar)
  if (
    execMetin && (
      /Summary\s+of\s+ESP\s+Reported\s+Suspect\s+Information/i.test(execMetin) ||
      /Summary\s+of\s+ESP\s+Reported\s+Files/i.test(execMetin) ||
      /Summary\s+of\s+NCMEC\s+File\s+Categorizations/i.test(execMetin) ||
      /Total\s+Uploaded\s+Files/i.test(execMetin)
    )
  ) {
    const hasSuspectSummaryTable = /Summary\s+of\s+ESP\s+Reported\s+Suspect\s+Information/i.test(execMetin);
    const hasEspTable = /Summary\s+of\s+ESP\s+Reported\s+Files/i.test(execMetin);
    const hasNcmecTable = /Summary\s+of\s+NCMEC\s+File\s+Categorizations/i.test(execMetin);
    const hasIndustryClass = /ESP\s+(?:Reporter|Submitter)\s+Industry\s+Classification/i.test(execMetin);

    const ozet = {
      varMi: true,
      toplamDosya: null,
      hasSuspectSummaryTable,
      suspectSummaryRows: [],
      childVictimChecked: false,
      ekBilgiNotuTr: null,
      hasEspTable,
      hasNcmecTable,
      espOzet: { siniflandirma: [] },
      ncmecOzet: { siniflandirma: [], baglamSiniflandirma: [] },
      dipnotTr: null
    };

    if (hasSuspectSummaryTable) {
      const mR1 = execMetin.match(/Phone\s+Number(\s*✓)?\s+Email\s+Address(\s*✓)?/i);
      const mR2 = execMetin.match(/Verified(\s*✓)?\s+Verified(\s*✓)?/i);
      const mR3 = execMetin.match(/ESP\s+User\s+Identifier(\s*✓)?\s+Device\s+ID(\s*✓)?/i);
      const mR4 = execMetin.match(/Profile\s+URL(\s*✓)?\s+Date\/Timestamp\(s\)(\s*✓)?/i);
      const mR5 = execMetin.match(/Upload\s+IP\s+Address\(es\)(\s*✓)?\s+Login\s+IP\s+Address\(es\)(\s*✓)?/i);
      const mR6 = execMetin.match(/Date\/Timestamp\(s\)(\s*✓)?\s+Date\/Timestamp\(s\)(\s*✓)?/i);
      const mR7 = execMetin.match(/Port\s+number\(s\)(\s*✓)?\s+Port\s+number\(s\)(\s*✓)?/i);
      const mR8 = execMetin.match(/Residential\s+IP\(s\)(\s*✓)?\s+Residential\s+IP\(s\)(\s*✓)?/i);
      const mR9 = execMetin.match(/Wireless\s+IP\(s\)(\s*✓)?\s+Wireless\s+IP\(s\)(\s*✓)?/i);

      ozet.suspectSummaryRows = [
        { solLabel: "Telefon Numarası (Phone Number)", solIndent: false, solCheck: !!mR1?.[1], sagLabel: "E-posta Adresi (Email Address)", sagIndent: false, sagCheck: !!mR1?.[2] },
        { solLabel: "Doğrulanmış (Verified)", solIndent: true, solCheck: !!mR2?.[1], sagLabel: "Doğrulanmış (Verified)", sagIndent: true, sagCheck: !!mR2?.[2] },
        { solLabel: "ESP Kullanıcı Kimliği (ESP User Identifier)", solIndent: false, solCheck: !!mR3?.[1], sagLabel: "Cihaz Kimliği (Device ID)", sagIndent: false, sagCheck: !!mR3?.[2] },
        { solLabel: "Profil URL'si (Profile URL)", solIndent: false, solCheck: !!mR4?.[1], sagLabel: "Tarih/Zaman Damgası (Date/Timestamp(s))", sagIndent: true, sagCheck: !!mR4?.[2] },
        { solLabel: "Yükleme IP Adres(ler)i (Upload IP Address(es))", solIndent: false, solCheck: !!mR5?.[1], sagLabel: "Giriş IP Adres(ler)i (Login IP Address(es))", sagIndent: false, sagCheck: !!mR5?.[2] },
        { solLabel: "Tarih/Zaman Damgası (Date/Timestamp(s))", solIndent: true, solCheck: !!mR6?.[1], sagLabel: "Tarih/Zaman Damgası (Date/Timestamp(s))", sagIndent: true, sagCheck: !!mR6?.[2] },
        { solLabel: "Port Numara(lar)ı (Port number(s))", solIndent: true, solCheck: !!mR7?.[1], sagLabel: "Port Numara(lar)ı (Port number(s))", sagIndent: true, sagCheck: !!mR7?.[2] },
        { solLabel: "Konut/Ev IP'si (Residential IP(s))", solIndent: true, solCheck: !!mR8?.[1], sagLabel: "Konut/Ev IP'si (Residential IP(s))", sagIndent: true, sagCheck: !!mR8?.[2] },
        { solLabel: "Kablosuz IP (Wireless IP(s))", solIndent: true, solCheck: !!mR9?.[1], sagLabel: "Kablosuz IP (Wireless IP(s))", sagIndent: true, sagCheck: !!mR9?.[2] },
      ];

      ozet.childVictimChecked = /Child\s+Victim\s+✓/i.test(execMetin);
      if (/Additional\s+reported\s+information\s+may\s+be\s+included/i.test(execMetin)) {
        ozet.ekBilgiNotuTr = "Burada özetlenmeyen ek bildirilen bilgiler raporda yer alıyor olabilir.";
      }
    }

    const mTot = execMetin.match(/Total\s+Uploaded\s+Files\s*:\s*(\d+)/i);
    if (mTot) ozet.toplamDosya = mTot[1];

    const mTotEsp = execMetin.match(/Total\s+Uploaded\s+Files\s+(\d+)/i);
    if (mTotEsp) ozet.espOzet.toplamYuklenen = mTotEsp[1];

    const mViewed = execMetin.match(/Viewed\s+by\s+ESP\s+(\d+)/i);
    if (mViewed) ozet.espOzet.espIncelenen = mViewed[1];

    const mPub = execMetin.match(/Publicly\s+Available\s+(\d+)/i);
    if (mPub) ozet.espOzet.kamuyaAcik = mPub[1];

    // Yalnızca "ESP Reporter/Submitter Industry Classification" başlığı varsa sektör sınıflandırmasını ekle
    if (hasIndustryClass) {
      const indIdx = execMetin.search(/ESP\s+(?:Reporter|Submitter)\s+Industry\s+Classification/i);
      const afterInd = execMetin.slice(indIdx);
      const mBMatches = [...afterInd.matchAll(/\b([A-B][1-2])\s+(\d+)\b/g)];
      for (const mB of mBMatches) {
        ozet.espOzet.siniflandirma.push({
          kod: mB[1],
          kodAciklama: espSektorKodTr(mB[1]),
          adet: mB[2]
        });
      }
    }

    // Yalnızca "Summary of NCMEC File Categorizations" tablosu varsa NCMEC sınıflandırmalarını ekle
    if (hasNcmecTable) {
      const mAcp = execMetin.match(/Apparent\s+Child\s+Pornography\s+(\d+)/i);
      if (mAcp) {
        ozet.ncmecOzet.siniflandirma.push({
          baslikEn: "Apparent Child Pornography",
          baslikTr: "Açık Çocuk Pornografisi (Apparent Child Pornography)",
          adet: mAcp[1]
        });
      }
      const mCp = execMetin.match(/CP\s*\(Unconfirmed\)\s+(\d+)/i);
      if (mCp) {
        ozet.ncmecOzet.siniflandirma.push({
          baslikEn: "CP (Unconfirmed)",
          baslikTr: olayTuruTr("CP (Unconfirmed)"),
          adet: mCp[1]
        });
      }
      const mClothed = execMetin.match(/Child\s+Clothed\s+(\d+)/i);
      if (mClothed) {
        ozet.ncmecOzet.siniflandirma.push({
          baslikEn: "Child Clothed",
          baslikTr: "Çocuk Görüntüsü (Giyinik)",
          adet: mClothed[1]
        });
      }
      const mExpl = execMetin.match(/Exploitative\s+(\d+)/i);
      if (mExpl) {
        ozet.ncmecOzet.baglamSiniflandirma.push({
          baslikEn: "Exploitative",
          baslikTr: "İstismar Amaçlı (Exploitative)",
          adet: mExpl[1]
        });
      }
    }

    if (/Not\s+all\s+files\s+will\s+have\s+categorizations/i.test(execMetin)) {
      ozet.dipnotTr = "Tüm dosyaların sınıflandırması bulunmayabilir ve bazı dosyalar birden fazla sınıflandırmaya sahip olabilir.";
    }

    veri.execSummaryOzet = ozet;
  }

  // NCMEC alış tarihi
  {
    const mt = metin.match(/(\d{1,2}\/\d{1,2}\/\d{4}\s+[\d:]+\s*TS[İI])/i);
    if (mt) veri.ncmecAlisTarihi = mt[1];
    else {
      const mr = metin.match(/Received\s+by\s+NCMEC\s+on\s+(\d{2})-(\d{2})-(\d{4})\s+(\d{2}):(\d{2}):(\d{2})\s+UTC/i);
      if (mr) {
        veri.ncmecAlisTarihi = tsiBicim(+mr[3], +mr[1], +mr[2], +mr[4], +mr[5], +mr[6]);
      }
    }
  }

  // ── ESP bilgileri ──────────────────────────────────────────────────────────
  {
    let submitterSatirlar = [];
    let pocSatirlar = [];

    const stopPat = `(?:Company\\s+Information|Relevant\\s+Terms\\s+of\\s+Service|Incident\\s+Information|Child\\s+Victim|Suspect|Additional\\s+Information|Priority\\s+Level|Received\\s+by\\s+NCMEC)`;

    // 1) Yan yana / alt alta Submitter ve Point of Contact başlıkları ve ardından gelen değerler
    // (Örn. Submitter:\nPoint of Contact for Law Enforcement:\nGoogle\nGoogle Reviewer...)
    const stackedHdrM = metin.match(new RegExp(`Submitter\\s*:\\s*(?:\\r?\\n\\s*)+Point\\s+of\\s+Contact\\s+for\\s+Law\\s+Enforcement[:\\s]*\\n([\\s\\S]*?)(?=\\n\\s*${stopPat})`, "i"));

    if (stackedHdrM) {
      const rawLines = stackedHdrM[1].split("\n").map(s => s.trim()).filter(Boolean);
      const pocStart = rawLines.findIndex(s => /^(?:Email:|Business\s+Email:|https?:\/\/|USlawenforcement|records@|lawenforcement@)/i.test(s));
      if (pocStart !== -1) {
        submitterSatirlar = rawLines.slice(0, pocStart);
        pocSatirlar = rawLines.slice(pocStart);
      } else {
        submitterSatirlar = rawLines;
      }
    } else {
      // 2) Normal ayrı bloklar
      const submitterM = metin.match(new RegExp(`\\bSubmitter\\s*:\\s*\\n([\\s\\S]*?)(?=\\n\\s*(?:Point\\s+of\\s+Contact|${stopPat}))`, "i"));
      if (submitterM) {
        submitterSatirlar = submitterM[1].split("\n").map(s => s.trim()).filter(Boolean);
      }

      const pocM = metin.match(new RegExp(`Point\\s+of\\s+Contact\\s+for\\s+Law\\s+Enforcement[:\\s]*\\n([\\s\\S]*?)(?=\\n\\s*${stopPat})`, "i"));
      if (pocM) {
        pocSatirlar = pocM[1].split("\n").map(s => s.trim()).filter(Boolean);
      }
    }

    // 3) Yedek durum: Eğer Submitter hala boş ve POC doluysa
    if (submitterSatirlar.length === 0 && pocSatirlar.length > 0) {
      const urlIdx = pocSatirlar.findIndex(s => /https?:\/\/|Business\s+Email|Email:|@/i.test(s));
      if (urlIdx > 0) {
        submitterSatirlar = pocSatirlar.slice(0, urlIdx);
        pocSatirlar = pocSatirlar.slice(urlIdx);
      }
    }

    // Temizleme: Eğer Company Information veya Submitter/POC etiketleri satırlar arasına sızmışsa temizle
    submitterSatirlar = submitterSatirlar.filter(s => !/^(?:Submitter|Point\s+of\s+Contact|Company\s+Information)/i.test(s));
    pocSatirlar = pocSatirlar.filter(s => !/^(?:Submitter|Point\s+of\s+Contact|Company\s+Information)/i.test(s));

    // Kırık URL satırlarını birleştir (örn. http://...userdatarequest + s/legalprocess/)
    for (let i = 0; i < pocSatirlar.length; i++) {
      if (i > 0 && /^[a-z0-9_\-\/]+\/?$/i.test(pocSatirlar[i]) && /https?:\/\//i.test(pocSatirlar[i - 1])) {
        pocSatirlar[i - 1] = pocSatirlar[i - 1] + pocSatirlar[i];
        pocSatirlar.splice(i, 1);
        i--;
      }
    }

    const isPocContaminated = (s) => /CyberTipline\s+Report|This\s+Report\s+is\s+provided|apparent\s+child\s+sexual\s+abuse|extent\s+of\s+confirming|Google\s+identifies|Google\s+provides|Google\s+account|18\s+USC\s+2256|EXIF\s+data|Uploaded\s+File\s+Information|Original\s+Filename/i.test(s);
    pocSatirlar = pocSatirlar.filter(s => !isPocContaminated(s));
    submitterSatirlar = submitterSatirlar.filter(s => !isPocContaminated(s));

    if (submitterSatirlar.length > 0) {
      const cevrilmis = submitterSatirlar.map(espSatirCevir);
      veri.esp.gondenici = cevrilmis[0];
      veri.esp.adres = cevrilmis.slice(1).join("\n");
      const platSatir = submitterSatirlar.find(s => /Instagram|Facebook|TikTok|Twitter|X\s+Corp|Snapchat|Snap\s+Inc|Meta|Google|Microsoft|OneDrive|Skype|Yahoo|Apple|iCloud|Dropbox|MEGA|Cloudflare|Amazon|Yandex|Discord|WhatsApp|Telegram|Pinterest|Reddit|Threads|YouTube|Twitch/i.test(s));
      veri.esp.gonderen = platSatir || cevrilmis[0];
    }

    if (pocSatirlar.length > 0) {
      const temasList = [];
      for (const s of pocSatirlar) {
        const mBizMail = s.match(/^(?:Business\s+Email|Email)[:\s]+(.+)/i);
        if (mBizMail) {
          const mailVal = mBizMail[1].trim();
          if (!veri.esp.iletisim) veri.esp.iletisim = mailVal;
          temasList.push("E-posta: " + mailVal);
        } else if (/https?:\/\/|@\S+\.\S+/i.test(s)) {
          if (!veri.esp.iletisim) veri.esp.iletisim = s;
          temasList.push(s);
        } else if (s.length > 2) {
          temasList.push(s);
        }
      }
      if (temasList.length > 0) veri.esp.kolluktemas = temasList.join("\n");
    }

    // Yedek: iletisim hâlâ boşsa
    if (!veri.esp.iletisim) {
      for (const s of satirlar) {
        if (/help\.(instagram|facebook|tiktok)\.|@.+\.(com|org)|https?:\/\//i.test(s)) {
          veri.esp.iletisim = s.replace(/^Business\s+Email[:\s]+/i, "").trim(); break;
        }
      }
    }

    // 3) İlgili Hizmet Şartları (Relevant Terms of Service)
    const tosM = metin.match(/Relevant\s+Terms\s+of\s+Service\s*\n([\s\S]*?)(?=\n\s*(?:Company\s+Information|Incident\s+Information|Child\s+Victim|Suspect|Additional\s+Information|Uploaded\s+File\s+Information|Section\s+B))/i);
    if (tosM) {
      const rawTos = tosM[1].replace(/\n+/g, " ").replace(/\s+/g, " ").trim();
      if (/Do\s+not\s+organize,\s+promote,\s+or\s+engage\s+in\s+any\s+illegal\s+content\s+or\s+activity/i.test(rawTos)) {
        veri.esp.hizmetSartlari = "Çocuk cinsel istismarı gibi yasa dışı içerik veya faaliyetleri organize etmeyin, teşvik etmeyin veya bunlara katılmayın. (" + rawTos + ")";
      } else if (/Legal\s+and\s+Acceptable\s+Use\.\s*You\s+must\s+access\s+and\s+use\s+our\s+Services\s+only\s+for\s+legal/i.test(rawTos)) {
        veri.esp.hizmetSartlari = "Yasal ve Kabul Edilebilir Kullanım: Hizmetlerimize yalnızca yasal, yetkilendirilmiş ve kabul edilebilir amaçlarla erişmeli ve bunları kullanmalısınız. Hizmetlerimizi, sizin veya başkalarının; (a) WhatsApp'ın, kullanıcılarımızın veya başkalarının yasal, gizlilik, tanıtım, fikri mülkiyet veya diğer haklarını ihlal etmesi, suistimal etmesi veya çiğnemesi; (b) yasa dışı, müstehcen, karalayıcı, tehdit edici, korkutucu, taciz edici, nefret dolu, ırksal veya etnik açıdan saldırgan olan ya da yasa dışı veya uygunsuz davranışları kışkırtan/teşvik eden ya da şiddet içeren suçları desteklemek, çocukları veya başkalarını tehlikeye atmak/istismar etmek veya zararı koordine etmek dahil başka şekillerde uygunsuz olan içerikleri göndermesi veya başka şekilde iletmesi şeklindeki yollarla kullanmayacaksınız (veya başkalarının kullanmasına yardımcı olmayacaksınız). (" + rawTos + ")";
      } else {
        veri.esp.hizmetSartlari = rawTos;
      }
    }

    // 4) Şirket Bilgileri (Company Information) — Bölüm A Ayrıştırması
    const espIdx = metin.indexOf("Reporting Electronic Service Provider (ESP)");
    const secAIndex = espIdx !== -1 ? metin.indexOf("Reporting Electronic Service Provider (ESP)", espIdx + 50) : -1;
    const targetMetin = secAIndex !== -1 ? metin.slice(secAIndex) : metin;

    const compM = targetMetin.match(/Company\s+Information\s*\n([\s\S]*?)(?=\n\s*(?:Incident\s+Information|Child\s+Victim|Suspect|Additional\s+Information|Uploaded\s+File\s+Information|Section\s+B))/i);
    if (compM) {
      veri.esp.companyInfo = compM[1].trim();
      veri.esp.companyInfoTr = companyInfoCevir(veri.esp.companyInfo);
    }
  }


  // ── Olay Bilgileri (Incident Information) — Bölüm A Ayrıştırması ──
  {
    const incMatches = [...metin.matchAll(/\bIncident\s+Information\b/gi)];
    const realInc = incMatches.length > 0 ? incMatches[incMatches.length - 1] : null;
    let incBlock = "";
    if (realInc) {
      const after = metin.slice(realInc.index);
      const stopM = after.search(/\n\s*(?:Child\s+Victim|Suspect|Recipient|Reporter|Section\s+B)/i);
      incBlock = stopM !== -1 ? after.slice(0, stopM) : after.slice(0, 1500);
    }

    // 1. Olay Türü (Incident Type / Primary Incident Type)
    let mTur = incBlock ? incBlock.match(/(?:Primary\s+)?Incident\s+Type[:\s]*\n?\s*([^\n\r]+)/i) : null;
    if (!mTur) {
      mTur = metin.match(/(?:Primary\s+)?Incident\s+Type[:\s]*\n?\s*([^\n\r]+)/i);
    }
    if (mTur && mTur[1].trim() && !/^(?:Incident\s+Time|Webpage|URL|Chat)/i.test(mTur[1].trim())) {
      veri.olay.tur = mTur[1].trim();
      veri.olay.turTr = olayTuruTr(mTur[1].trim());
    }

    // 2. Olay Tarihi (Incident Time)
    let mTime = incBlock ? incBlock.match(/Incident\s+Time[:\s]*\n?\s*([0-9]{2}-[0-9]{2}-[0-9]{4}\s+[0-9]{2}:[0-9]{2}:[0-9]{2}(?:\s+UTC)?|[^\n\r]+)/i) : null;
    if (!mTime) {
      mTime = metin.match(/Incident\s+Time[:\s]*\n?\s*([0-9]{2}-[0-9]{2}-[0-9]{4}\s+[0-9]{2}:[0-9]{2}:[0-9]{2}(?:\s+UTC)?|[^\n\r]+)/i);
    }
    if (mTime && mTime[1].trim() && !/^(?:Webpage|URL|Chat|Description)/i.test(mTime[1].trim())) {
      veri.olay.tarihTsi = utcToTsi(mTime[1].trim());
    }

    // 3. Olay Zamanı Açıklaması (Description of Incident Time)
    let mDesc = incBlock ? incBlock.match(/Description\s+of\s+Incident\s+Time[:\s]*([\s\S]*?)(?=(?:Webpage|URL|Chat\b|Child\s+Victim|Suspect|Section|$))/i) : null;
    if (!mDesc) {
      mDesc = metin.match(/Description\s+of\s+Incident\s+Time[:\s]*([\s\S]*?)(?=(?:Webpage|URL|Chat\b|Child\s+Victim|Suspect|Section|$))/i);
    }
    if (mDesc && mDesc[1].trim()) {
      const raw = mDesc[1].replace(/\n+/g, " ").trim();
      veri.olay.zamanAciklamasi = raw;
      veri.olay.zamanAciklamasiTr = olayZamaniAciklamasiTr(raw);
    }

    // 4. Web Sayfası / URL (Webpage/URL -> URL)
    let mUrl = incBlock ? (
      incBlock.match(/Webpage(?:\s*\/\s*URL)?[\s\S]*?\bURL[:\s]*\s*(https?:\/\/[^\s\n\r]+)/i) ||
      incBlock.match(/(?:^|\n)\s*URL[:\s]*\s*(https?:\/\/[^\s\n\r]+)/i)
    ) : null;
    if (!mUrl) {
      mUrl = metin.match(/Webpage(?:\s*\/\s*URL)?[\s\S]*?\bURL[:\s]*\s*(https?:\/\/[^\s\n\r]+)/i) ||
             metin.match(/(?:^|\n)\s*URL[:\s]*\s*(https?:\/\/[^\s\n\r]+)/i);
    }
    if (mUrl && mUrl[1].trim()) {
      veri.olay.url = mUrl[1].trim();
    }

    // 5. Sohbet / Anlık Mesajlaşma (Chat/Instant Messaging)
    let mServis = incBlock ? incBlock.match(/Chat\s+Service\/IM\s+Client[:\s]*\n?\s*([^\n\r]+)/i) : null;
    let mOda = incBlock ? incBlock.match(/Chat\s+Room\s+Name[:\s]*\n?\s*([^\n\r]+)/i) : null;
    if (!mServis) mServis = metin.match(/Chat\s+Service\/IM\s+Client[:\s]*\n?\s*([^\n\r]+)/i);
    if (!mOda) mOda = metin.match(/Chat\s+Room\s+Name[:\s]*\n?\s*([^\n\r]+)/i);
    if (mServis || mOda) {
      veri.sohbet = {
        servis: mServis ? mServis[1].trim() : "",
        oda: mOda ? mOda[1].trim() : ""
      };
    }
  }

  // ── Şahıslar (Çocuk Mağdur, Alıcı, Şüpheli, Bildiren Kişi) Bölüm A Ayrıştırması ──
  {
    let incidentIdx = -1;
    for (let idx = satirlar.length - 1; idx >= 0; idx--) {
      if (/^Incident\s+Information(?:\s*[:#]|$)/i.test(satirlar[idx])) {
        incidentIdx = idx;
        break;
      }
    }
    const aramaBasIdx = incidentIdx !== -1 ? incidentIdx : 0;
    let secASonIdx = -1;
    for (let idx = aramaBasIdx; idx < satirlar.length; idx++) {
      const s = satirlar[idx];
      if (
        /^Section\s+B:\s*Automated/i.test(s) ||
        /^Section\s+B\b/i.test(s) ||
        /^Explanation\s+of\s+Automated/i.test(s) ||
        /^Section\s+[C-D]:/i.test(s)
      ) {
        secASonIdx = idx;
        break;
      }
    }
    const secASatirlari = secASonIdx !== -1 ? satirlar.slice(aramaBasIdx, secASonIdx) : satirlar.slice(aramaBasIdx);

    // Blok bitiş tespiti için güçlü stop deseni
    const BLOK_BITIS = /^(Suspect(?:\s*[:#\d]|$)|Child\s+Victim(?:\s*[:#\d]|$)|Recipient(?:\s*[:#\d]|$)|Reporter(?:\s*[:#\d]|$)|Person\s+of\s+Interest|Victim(?:\s*[:#\d]|$)|Chat(?:\s*[\/\-]\s*Instant|\s+Messaging)?(?:\s*[:#]|$)|ESP\s+Information|Incident\s+Information|Additional\s+Information\s+Submitted|Uploaded\s+File\s+Information|Şüpheli|Çocuk\s+Ma[ğg]dur|Al[ıi]c[ıi]|Bildiren|Section\s+[A-D]|This\s+concludes|Deconfliction|IP\s+Geo-Lookup|Phone\s+Number\s+Geo-Lookup|Law\s+Enforcement)/i;
    let i = 0;
    while (i < secASatirlari.length) {
      const line = secASatirlari[i];
      const isSuspect = /^Suspect(?:\s*[:#\d]|$)/i.test(line) || /^[Şş][üu]pheli(?:\s*[:#\d]|$)/i.test(line);
      const isCM = /^(?:Child\s+Victim|Victim)(?:\s*[:#\d]|$)/i.test(line) || /^Çocuk\s+Ma[ğg]dur(?:\s*[:#\d]|$)/i.test(line);
      const isRec = /^Recipient(?:\s*[:#\d]|$)/i.test(line) || /^Al[ıi]c[ıi](?:\s*[:#\d]|$)/i.test(line);
      const isReporter = /^Reporter(?:\s*[:#\d]|$)/i.test(line) || /^Bildiren(?:\s*[:#\d]|$)/i.test(line);
      const isPersonOfInterest = /^Person\s+of\s+Interest(?:\s*[:#\d]|$)/i.test(line);

      if (isSuspect || isCM || isRec || isReporter || isPersonOfInterest) {
        let bitis = secASatirlari.length;
        for (let j = i + 1; j < secASatirlari.length; j++) {
          if (BLOK_BITIS.test(secASatirlari[j])) { bitis = j; break; }
        }
        const blok = secASatirlari.slice(i + 1, bitis);
        const alanSayisi = blok.filter(s =>
          /^(Name|Phone|Mobile|Date of Birth|Approximate Age|Email|Screen|ESP User ID|ESP Group Identifier|Prior CT Reports|User ID|Profile Bio|Profile URL|Last Location|IP Address|Estimated Location|Adı|Telefon|Doğum|Yaklaşık|E-posta|Ekran|Profil|Son Konum|IP Adresi|Tahmini)/i.test(s)
        ).length;

        if (alanSayisi >= 1 || blok.some(s => /^(?:Name|Ad[ıi]|Screen\/User Name|Screen Name|User Name|Username|Profile URL|ESP User ID|User ID)[:\s]/i.test(s))) {
          const parsedKisi = kisiParse(secASatirlari, i + 1, bitis);
          parsedKisi.orijinalBaslik = line;
          const numM = line.match(/#\s*(\d+)/);
          const numStr = numM ? ` (#${numM[1]})` : "";
          if (isSuspect) {
            parsedKisi.rol = "Şüpheli";
            parsedKisi.baslikTr = `Şüpheli${numStr} — Suspect`;
            parsedKisi.tur = "suspect";
            parsedKisi.idxInRole = veri.supheliler.length;
            veri.supheliler.push(parsedKisi);
          } else if (isRec) {
            parsedKisi.rol = "Alıcı";
            parsedKisi.baslikTr = numM ? `Alıcı (#${numM[1]}) — Recipient` : "Alıcı — Recipient";
            parsedKisi.tur = "recipient";
            parsedKisi.idxInRole = (veri.alicilar || []).length;
            veri.alicilar = veri.alicilar || [];
            veri.alicilar.push(parsedKisi);
          } else if (isReporter) {
            parsedKisi.rol = "Bildiren Kişi";
            parsedKisi.baslikTr = `Bildiren Kişi${numStr} — Reporter`;
            parsedKisi.tur = "reporter";
            parsedKisi.idxInRole = (veri.bildirenler || []).length;
            veri.bildirenler = veri.bildirenler || [];
            veri.bildirenler.push(parsedKisi);
          } else if (isPersonOfInterest) {
            parsedKisi.rol = "İlgili Şahıs";
            parsedKisi.baslikTr = `İlgili Şahıs${numStr} — Person of Interest`;
            parsedKisi.tur = "person_of_interest";
            parsedKisi.idxInRole = (veri.ilgiliSahislar || []).length;
            veri.ilgiliSahislar = veri.ilgiliSahislar || [];
            veri.ilgiliSahislar.push(parsedKisi);
          } else {
            parsedKisi.rol = "Çocuk Mağdur";
            parsedKisi.baslikTr = `Çocuk Mağdur${numStr} — Child Victim`;
            parsedKisi.tur = "victim";
            parsedKisi.idxInRole = veri.cocukMagdurlar.length;
            veri.cocukMagdurlar.push(parsedKisi);
          }
          veri.sahislar.push(parsedKisi);
        }
        i = bitis;
      } else {
        i++;
      }
    }
  }

  // Mesajlaşmalar – satır satır parse (regex+düzleştirme yerine)
  // Mesajlaşmalar – yalnızca Bölüm A (Section A) içinden satır satır parse
  // Sayfa geçişlerindeki alt/üst bilgileri atlayarak bölünen parantez içi {...} ifadeleri birleştirir
  {
    const matchesBForMsg = [...metin.matchAll(/Section\s+B:\s*Automated\s+Information/gi)];
    const realBForMsg = matchesBForMsg.length > 0 ? matchesBForMsg[matchesBForMsg.length - 1] : null;
    const matchesCForMsg = [...metin.matchAll(/Section\s+C:\s*Additional\s+Information/gi)];
    const realCForMsg = matchesCForMsg.length > 0 ? matchesCForMsg[matchesCForMsg.length - 1] : null;
    const msgEndIdx = realBForMsg ? realBForMsg.index : (realCForMsg ? realCForMsg.index : metin.length);
    const secAMsgText = metin.slice(0, msgEndIdx);

    const satirlar = secAMsgText.split("\n").map(s => s.trim()).filter(Boolean);
    let i = 0;
    while (i < satirlar.length) {
      const s = satirlar[i];
      // Timestamp bracket: satır "[... UTC ...]" veya "[... UTC ...] Open" şeklinde
      const baslikM = s.match(/^\[([^\]]*UTC[^\]]*)\](.*)/i);
      // Snapchat / ISO Timestamp formatı: "balabskdjdnnd (Reported) 2024-10-20T11:47:33.174Z: Mesaj" veya "pankekspankeks 2024-10-20T11:48:49.003Z: Mesaj"
      const baslikM2 = !baslikM ? s.match(/^([A-Za-z0-9_.-]+)\s*(?:\((Reported|Suspect|Victim|Reporter)\))?\s+(\d{4}-\d{2}-\d{2}[T\s]\d{2}:\d{2}:\d{2}(?:\.\d+)?(?:Z|\s*UTC)?)\s*:\s*(.*)$/i) : null;

      if (baslikM || baslikM2) {
        let donusturulmus = "";
        let satirIcerik = "";
        if (baslikM) {
          const baslikRaw = baslikM[1].trim();
          satirIcerik = baslikM[2].trim();
          donusturulmus = utcToTsi(baslikRaw);
        } else {
          const kAdi = baslikM2[1].trim();
          const rol = baslikM2[2] ? baslikM2[2].toLowerCase() : "";
          const rolTr = rol === "reported" ? "(Bildirilen / Şüpheli)" : (rol === "suspect" ? "(Şüpheli)" : (rol === "victim" ? "(Mağdur)" : (rol === "reporter" ? "(Bildiren)" : "")));
          const tsiZaman = utcToTsi(baslikM2[3].trim());
          donusturulmus = `${kAdi}${rolTr ? " " + rolTr : ""} — ${tsiZaman}`;
          satirIcerik = baslikM2[4].trim();
        }
        const icerikParcalar = [];
        if (satirIcerik) icerikParcalar.push(satirIcerik);
        // Sonraki satırları icerik olarak topla; sayfa alt/üst bilgilerini atla:
        let j = i + 1;
        while (j < satirlar.length) {
          const sonraki = satirlar[j];
          if (/^\[[^\]]*UTC/i.test(sonraki)) break;           // Sonraki timestamp
          if (/^[A-Za-z0-9_.-]+\s*(?:\((?:Reported|Suspect|Victim|Reporter)\))?\s+\d{4}-\d{2}-\d{2}[T\s]\d{2}:\d{2}:\d{2}/i.test(sonraki)) break; // Sonraki ISO timestamp
          // Sayfa alt/üst bilgisi satırları mesajı bölmesin, atlayıp sonraki sayfadan devam etsin:
          if (/^CyberTipline\s+Report\b/i.test(sonraki) ||
              /^This\s+Report\s+is\s+provided/i.test(sonraki) ||
              /^Please\s+treat\s+all\s+information/i.test(sonraki)) {
            j++;
            continue;
          }
          if (/^This\s+concludes\s+Section/i.test(sonraki)) break; // Bölüm A Kapanış Notu
          if (/^This\s+concludes/i.test(sonraki)) break;
          if (/^All of the information/i.test(sonraki)) break;
          if (/^The information appearing/i.test(sonraki)) break;
          if (/^the\s+Reporting\s+Person\s+or\s+Reporting\s+ESP/i.test(sonraki)) break;
          if (/^Below are excerpts/i.test(sonraki)) break;
          if (/^Section [A-D]\b/i.test(sonraki)) break;
          if (/^Explanation\s+of\s+Automated/i.test(sonraki)) break;
          if (/^IP\s+Geo-Lookup/i.test(sonraki)) break;
          if (/^Deconfliction\b/i.test(sonraki)) break;
          if (/^Uploaded\s+File\s+Information/i.test(sonraki)) break;
          if (/^Sent\s+in\s+product:/i.test(sonraki)) break;
          icerikParcalar.push(sonraki);
          j++;
        }
        i = j;
        let tamIcerik = icerikParcalar.join(" ").trim();
        // Cümle veya parça içine "This concludes Section..." veya "All of the information in this section..." sızdıysa kesin olarak temizle
        const stopIdx = tamIcerik.search(/This\s+concludes\s+Section|All\s+of\s+the\s+information\s+in\s+this\s+section|the\s+Reporting\s+Person\s+or\s+Reporting\s+ESP/i);
        if (stopIdx >= 0) {
          tamIcerik = tamIcerik.slice(0, stopIdx).trim();
        }
        veri.mesajlasmalar.push({ baslik: donusturulmus, icerik: openCloseTr(tamIcerik) });
      } else {
        i++;
      }
    }
  }

  // Additional Information metnini ham olarak al (mesajlar dahil) — Bölüm A içindeki gerçek bölümden al (İçindekiler TOC hariç)
  const secAStartIdx = metin.indexOf("The following information was submitted to the CyberTipline");
  const secAMetin = secAStartIdx !== -1 ? metin.slice(secAStartIdx) : metin;

  {
    const aiIdx = secAMetin.search(/(?:^|\n)\s*Additional\s+Information\s+Submitted/i);
    if (aiIdx >= 0) {
      veri.additionalMetin = secAMetin.slice(aiIdx);
    }
  }

  // Ürün adı (Sent in product)
  {
    const m = secAMetin.match(/Sent in product[:\s]+(.+)/i) || secAMetin.match(/[Üü]r[üu]nde G[öo]nderildi[:\s]+(.+)/i);
    if (m) veri.urunAdi = m[1].trim();
  }

  // Ek Bilgiler açıklama metni ve konuşma alıntıları giriş satırı
  {
    const mAciklama = secAMetin.match(/(This\s+Standard\s+Manual\s+Report\s+details[\s\S]*?)(?=Below\s+are\s+excerpts|\n\s*\[|CyberTipline)/i) ||
                      secAMetin.match(/(This\s+content\s+is\s+being\s+reported\s+because[\s\S]*?)(?=Sent\s+in\s+product|This\s+concludes\s+Section|CyberTipline)/i);
    if (mAciklama) {
      const raw = mAciklama[1].replace(/\n+/g, " ").trim();
      veri.ekBilgiAciklamaTr = additionalAciklamaTr(raw);
    }

    const mGiris = secAMetin.match(/(Below\s+are\s+excerpts\s+of\s+conversations\s+between[\s\S]*?)(?=\n\s*\[|\n\s*[A-Za-z0-9_.-]+\s*(?:\((?:Reported|Suspect|Victim|Reporter)\))?\s+\d{4}-\d{2}-\d{2}|CyberTipline)/i);
    if (mGiris) {
      const raw = mGiris[1].replace(/\n+/g, " ").trim();
      veri.ekBilgiGirisTr = excerptsGirisTr(raw);
    }

    // Standart regex ile bulunamadıysa (örneğin Google veya Snapchat "Special note:", "Age context", "Reporter Comments" vb. serbest yapıdaysa):
    if (!veri.ekBilgiAciklamaTr) {
      const aiBasMatch = secAMetin.match(/(?:^|\n)\s*Additional\s+Information\s+Submitted\s+by\s+the\s+Reporting\s+ESP\s*\n([\s\S]*?)(?=(?:^|\n)\s*(?:This\s+concludes\s+Section|Uploaded\s+File\s+Information|Section\s+[B-D]:|Explanation\s+of\s+Automated|$))/i);
      if (aiBasMatch && aiBasMatch[1]) {
        let aiGovde = aiBasMatch[1].trim();
        // Varsa giriş cümlesini temizle
        if (mGiris && mGiris[0]) {
          aiGovde = aiGovde.replace(mGiris[0], "").trim();
        }
        // Varsa konuşma/chat mesajlarının başladığı yere kadar olan kısmı açıklama olarak al
        const ilkMesajIdx = aiGovde.search(/(?:\n|^)\s*(?:\[[^\]]*UTC[^\]]*\]|[A-Za-z0-9_.-]+\s*(?:\((?:Reported|Suspect|Victim|Reporter)\))?\s+\d{4}-\d{2}-\d{2}[T\s]\d{2}:\d{2}:\d{2})/i);
        let aciklamaMetni = ilkMesajIdx >= 0 ? aiGovde.slice(0, ilkMesajIdx).trim() : aiGovde;
        // Sent in product satırını ve alt/üst sayfa bilgilerini temizle
        aciklamaMetni = aciklamaMetni.replace(/Sent\s+in\s+product[:\s]+[^\n\r]+/gi, "");
        aciklamaMetni = aciklamaMetni.replace(/CyberTipline\s+Report\s+\d+(\s*\|\s*\S+)?/gi, "").replace(/This\s+Report\s+is\s+provided[^\n\r]*/gi, "").replace(/Please\s+treat\s+all\s+information[^\n\r]*/gi, "").trim();

        // Eğer sadece bir sayfa numarası kalmışsa (örn. "3"), boşalt
        if (/^\d{1,2}$/.test(aciklamaMetni)) {
          aciklamaMetni = "";
        }

        if (aciklamaMetni) {
          veri.ekBilgiAciklamaTr = additionalAciklamaTr(aciklamaMetni);
        }
      }
    }

    if (/NCMEC\s+is\s+unable\s+to\s+display\s+the\s+characters\s+in\s+the\s+text\s+below\s+due\s+to\s+technical\s+limitations/i.test(metin)) {
      veri.ekBilgiTeknikKisitNotuTr = "NCMEC, teknik kısıtlamalar nedeniyle aşağıdaki metinde yer alan karakterleri görüntüleyememektedir. (NCMEC is unable to display the characters in the text below due to technical limitations.)";
    }
  }

  // ── Yüklenen Dosyalar (Uploaded File Information) ve ESP Notları ──
  {
    const matchesBForFile = [...metin.matchAll(/Section\s+B:\s*Automated\s+Information/gi)];
    const realBForFile = matchesBForFile.length > 0 ? matchesBForFile[matchesBForFile.length - 1] : null;
    const secAFileText = realBForFile ? metin.slice(0, realBForFile.index) : metin;

    const mNumFiles = secAFileText.match(/Number\s+of\s+uploaded\s+files[:\s]+(\d+)/i);
    if (mNumFiles) {
      veri.yuklenenDosyaSayisi = mNumFiles[1].trim();
    }

    const dosyalar = [];
    const fileBlocks = secAFileText.split(/Uploaded\s+File\s+Information/i);
    for (let bIdx = 1; bIdx < fileBlocks.length; bIdx++) {
      const blk = fileBlocks[bIdx];
      const fnM = blk.match(/Filename[:\s]+([\s\S]*?)(?=MD5[:\s])/i);
      const md5M = blk.match(/MD5[:\s]+([a-f0-9]{32})/i);
      if (fnM && md5M) {
        const dosyaAdi = fnM[1].replace(/\s+/g, "").trim();
        const md5 = md5M[1].trim();
        if (!dosyalar.some(d => d.md5 === md5)) {
          let cat = "";
          const catM = blk.match(/Image\s+Categorization\s+by\s+ESP[:\s]+([^\n\r]+)/i);
          if (catM) cat = catM[1].trim();

          const origFnM = blk.match(/Original\s+Filename\s+Associated\s+with\s+File[:\s]+([^\n\r]+)/i);
          const orijinalDosyaAdi = origFnM ? origFnM[1].trim() : "";

          const pdnaM = blk.match(/Original\s+Binary\s+Hash\s+of\s+File\s*\(pdna\)[:\s]+([^\n\r]+)/i);
          const pdnaHash = pdnaM ? pdnaM[1].trim() : "";

          const evetHayirCevir = (v) => {
            const s = String(v || "").trim().toLowerCase();
            if (s === "yes") return "Evet";
            if (s === "no") return "Hayır";
            return "(Şirket Tarafından Bilgi Verilmedi)";
          };

          const exifM = blk.match(/Did\s+Reporting\s+ESP\s+view\s+the\s+EXIF\s+of\s+uploaded\s+file\??\s*[:\s]*([^\n\r]+)/i);
          const exifGoruntuleme = exifM ? evetHayirCevir(exifM[1]) : "";

          let orijinalUrl = "";
          const origUrlM = blk.match(/Original\s+URL\s+Where\s+File\s+was\s+Located[:\s]+([\s\S]*?)(?=\n\s*(?:Additional\s+Information|Source\s+Information|Uploaded\s+File\s+Information|This\s+concludes\s+Section|Section\s+B)|$)/i);
          if (origUrlM) {
            orijinalUrl = origUrlM[1]
              .split("\n")
              .map(l => l.trim())
              .filter(l => l && !/^CyberTipline\s+Report\b/i.test(l) && !/^This\s+Report\s+is\s+provided/i.test(l) && !/^Please\s+treat\s+all\s+information/i.test(l))
              .join("");
          }

          let ekTr = "";
          const ekFullM = blk.match(/Additional\s+Information[:\s]+([\s\S]*?)(?=Source\s+Information:|Uploaded\s+File\s+Information|This\s+concludes\s+Section|Section\s+B:|$)/i);
          if (ekFullM) {
            const temizSatirlar = ekFullM[1]
              .split("\n")
              .map(l => l.trim())
              .filter(l => l &&
                !/^CyberTipline\s+Report\b/i.test(l) &&
                !/^This\s+Report\s+is\s+provided/i.test(l) &&
                !/^Please\s+treat\s+all\s+information/i.test(l)
              );

            // Tek satırlık meta verileri koru, uzun açıklama paragraflarını kendi içinde birleştir
            const tekSatirKalibi = /^(?:Info\s+from\s+file:?|Sent\s+in\s+product:|File['’]?s\s+unique\s+ESP\s+Identifier:|Image['’]?s\s+unique\s+ESP\s+identifier:|Messenger\s+Thread\s+(?:Name|ID):|Instagram\s+Thread\s+(?:Name|ID):|Uploaded\s+[A-Z][a-z]+\s+\d|Uploaded\s+by:|Relation\s+to\s+CEI:|CEI['’]?s\s+NCMEC\s+ID:|Board\s+(?:name|id):|Method:|PIN_REPIN|\[\d{2}-\d{2}-\d{4})/i;
            const yeniParagrafBaslangici = /^(?:Whenever\s+a\s+user\s+uploads|With\s+respect\s+to\s+the\s+section|For\s+video\s+files,\s*when\s+Meta\s+responds|When\s+Meta\s+responds|Because\s+the\s+media\s+reported|This\s+is\s+the\s+profile\s+picture|This\s+image\s+was\s+uploaded|The\s+following\s+messages|\([A-Z][a-z]+\s+\d{1,2},\s+\d{4}\s+at\s+\d{1,2}:\d{2}:\d{2}\s+UTC\))/i;

            const bloklar = [];
            let aktifParagraf = [];
            const paragrafKapat = () => {
              if (aktifParagraf.length > 0) {
                bloklar.push({ tip: "paragraf", metin: aktifParagraf.join(" ") });
                aktifParagraf = [];
              }
            };

            for (const st of temizSatirlar) {
              if (tekSatirKalibi.test(st)) {
                paragrafKapat();
                bloklar.push({ tip: "satir", metin: st });
              } else if (yeniParagrafBaslangici.test(st)) {
                paragrafKapat();
                aktifParagraf.push(st);
              } else {
                aktifParagraf.push(st);
              }
            }
            paragrafKapat();

            const dosyaMetinCevir = dosyaEkBilgiMetinCevir;

            // Blokları İngilizce orijinalindeki boşluk yapısına uygun şekilde birleştir
            const ciktiParcalar = [];
            for (let b = 0; b < bloklar.length; b++) {
              const cevrilmis = dosyaMetinCevir(bloklar[b].metin);
              if (b > 0) {
                const onceki = bloklar[b - 1];
                // "Info from file:" ile "Sent in product:", "Messenger Thread Name:" ile "Messenger Thread ID:" veya ardışık (Tarih) sohbet satırları alt alta boşluksuz, diğer bloklar arasında 1 boş satır
                const grupIci =
                  (/^Info\s+from\s+file/i.test(onceki.metin) && /^Sent\s+in\s+product/i.test(bloklar[b].metin)) ||
                  (/Thread\s+Name:/i.test(onceki.metin) && /Thread\s+ID:/i.test(bloklar[b].metin)) ||
                  (/^\([A-Z][a-z]+\s+\d{1,2},\s+\d{4}/i.test(onceki.metin) && /^\([A-Z][a-z]+\s+\d{1,2},\s+\d{4}/i.test(bloklar[b].metin));
                ciktiParcalar.push(grupIci ? "\n" : "\n\n");
              }
              ciktiParcalar.push(cevrilmis);
            }
            ekTr = ciktiParcalar.join("");
          }

          const kaynakBilgileri = [];
          const srcM = blk.match(/Source\s+Information:\s*\n([\s\S]*?)(?=Uploaded\s+File\s+Information|This\s+concludes\s+Section|Section\s+B|$)/i);
          if (srcM) {
            const srcLines = srcM[1].split("\n").map(l => l.trim()).filter(l =>
              l &&
              !/^Type\s+Value\s+Event/i.test(l) &&
              !/^CyberTipline\s+Report\b/i.test(l) &&
              !/^This\s+Report\s+is\s+provided/i.test(l) &&
              !/^Please\s+treat\s+all\s+information/i.test(l)
            );
            for (const sl of srcLines) {
              const ipRowM = sl.match(/^(IP\s+Address)\s+(\S+)\s+(Upload|Login|Registration|Other)\s+(.+)$/i);
              if (ipRowM) {
                const evRaw = ipRowM[3].trim();
                const evTr = /^Upload$/i.test(evRaw) ? "Yükleme" : loginTurTr(evRaw);
                kaynakBilgileri.push({
                  turTr: "IP Adresi",
                  deger: ipRowM[2].trim(),
                  olayTr: evTr,
                  tarihTsi: utcToTsi(ipRowM[4].trim())
                });
              }
            }
          }

          const viewM = blk.match(/Did\s+Reporting\s+ESP\s+view\s+entire\s+contents\s+of\s+uploaded\s+file\??\s*[:\s]*([^\n\r]+)/i);
          const espGoruntuleme = viewM ? evetHayirCevir(viewM[1]) : "";

          const pubM = blk.match(/Were\s+entire\s+contents\s+of\s+uploaded\s+file\s+publicly\s+available\??\s*[:\s]*([^\n\r]+)/i);
          const kamuAcik = pubM ? evetHayirCevir(pubM[1]) : "";

          const dateM = blk.match(/Uploaded\s+([A-Za-z]+\s+\d{1,2},\s+\d{4}\s+at\s+[\d:]+\s+UTC)/i);
          const yuklemeTarihi = dateM ? utcToTsi(dateM[1]) : "";

          const threadNameM = blk.match(/Messenger\s+Thread\s+Name[:\s]+([^\n\r]+)/i);
          const threadIdM = blk.match(/Messenger\s+Thread\s+ID[:\s]+([^\n\r]+)/i);
          const espFileIdM = blk.match(/File['’]?s\s+unique\s+ESP\s+Identifier[:\s]+([^\n\r]+)/i);

          dosyalar.push({
            dosyaAdi,
            md5,
            orijinalDosyaAdi,
            pdnaHash,
            siniflandirma: cat,
            ekBilgi: ekTr,
            espGoruntuleme,
            exifGoruntuleme,
            kamuAcik,
            orijinalUrl,
            kaynakBilgileri,
            yuklemeTarihi,
            yuklemeTarihiTsi: yuklemeTarihi,
            threadName: threadNameM ? threadNameM[1].trim() : "",
            threadAdi: threadNameM ? threadNameM[1].trim() : "",
            threadId: threadIdM ? threadIdM[1].trim() : "",
            espFileId: espFileIdM ? espFileIdM[1].trim() : "",
            espDosyaId: espFileIdM ? espFileIdM[1].trim() : "",
            fileViewedTr: espGoruntuleme
          });
        }
      }
    }
    if (dosyalar.length > 0) veri.dosyalar = dosyalar;

    // Meta / ESP Özel Açıklamaları
    const mReview = metin.match(/With\s+respect\s+to\s+the\s+section\s+["']?Was\s+File\s+Reviewed\s+by\s+Company\?["']?[\s\S]*?(?=Because\s+the\s+media|File['’]?s\s+unique|Uploaded\s+File|\n\n)/i);
    if (mReview) {
      veri.espDosyaIncelemeNotu = "«Dosya Şirket Tarafından İncelendi mi?» bölümüne ilişkin olarak; Meta «Evet» yanıtı verdiğinde bu, dosya içeriğinin NCMEC'e sunulmasıyla eşzamanlı olarak veya hemen öncesinde bir şirket çalışanı veya yetkili personel tarafından incelendiği anlamına gelir. Meta «Hayır» yanıtı verdiğinde bu, dosya içeriğinin NCMEC'e sunulması sırasında incelenmediğini, ancak geçmişte en az bir yetkili personelin, bildirilen içeriğin hash değeriyle eşleşen bir dosyayı incelediğini ve şüpheli materyal içerdiğini tespit ettiği anlamına gelir.";
    }
    const mShared = metin.match(/Because\s+the\s+media\s+reported\s+was\s+shared\s+and\s+was\s+not\s+an\s+original\s+upload[\s\S]*?(?=File['’]?s\s+unique|Messenger\s+Thread|\n\n)/i);
    if (mShared) {
      veri.espMedyaPaylasimNotu = "Bildirilen medya paylaşıldığı ve orijinal bir içerik yüklemesi olmadığı için, bu medya için kullanılabilir bir yükleme IP adresi bulunmamaktadır.";
    }
  }

  // ── Bölüm B: Otomatik Bilgiler (Section B: Geo-Lookup & Deconfliction) ──
  {
    // Sayfa 2'deki İçindekiler (TOC) tablosunu atla; gerçek Bölüm B'yi (son eşleşmeyi) hedefle
    const matchesB = [...metin.matchAll(/Section\s+B:\s*Automated\s+Information/gi)];
    const realB = matchesB.length > 0 ? matchesB[matchesB.length - 1] : null;
    if (realB) {
      const matchesC = [...metin.matchAll(/Section\s+C:\s*Additional\s+Information/gi)];
      const realC = matchesC.length > 0 ? matchesC[matchesC.length - 1] : null;
      const secBEndIdx = realC ? realC.index : -1;
      const secBText = secBEndIdx !== -1 ? metin.slice(realB.index, secBEndIdx) : metin.slice(realB.index);
      const bObj = {
        pdfTarihTsi: "",
        supheliIpler: [],
        magdurIpler: [],
        aliciIpler: [],
        yuklenenDosyaIpler: [],
        magdurTelefon: null,
        autoRefer: null,
        externalDeconfliction: null,
        dosyaSiniflandirma: [],
        furtherInfo: null,
        hasFileTagsNote: /File\s+Tag\(s\):\s*Automated\s+file\s+categorization/i.test(secBText),
        deconfliction: []
      };

      const pdfDateM = secBText.match(/Date\s+PDF\s+Generated:\s*([^\n]+)/i);
      if (pdfDateM) {
        bObj.pdfTarihTsi = utcToTsi(pdfDateM[1].trim());
      }

      // Auto Refer
      const autoReferM = secBText.match(/Auto\s+Refer\s*\n\s*Date:\s*([^\n]+)\s*\n([\s\S]*?)(?=External\s+Deconfliction|Deconfliction|This\s+concludes\s+Section\s+B)/i);
      if (autoReferM) {
        let arMetin = "Bildirilen bilgilerin, NCMEC'in CyberTipline sistemine güvenli bir bağlantı kurmuş yetkili bir kolluk kuvvetinin bulunduğu yabancı bir ülkeye ait olduğu anlaşılmaktadır. Yürürlükteki NCMEC politikası uyarınca bu rapor, olası değerlendirme, soruşturma ve/veya kovuşturma amacıyla ilgili uluslararası kolluk kuvvetine (Türk Polis Teşkilatı) otomatik olarak sevk edilecektir. Kolluk kuvvetleri, nasıl bir işlem yapılacağına karar vermeden önce bu raporla ilişkili tüm bilgileri ve yüklenen dosyaları incelemelidir.";
        if (/ecuassistance@ncmec\.org/i.test(autoReferM[2])) {
          arMetin += " Bu raporla ilgili daha fazla bilgi talep eden kolluk kuvvetleri ecuassistance@ncmec.org adresine talepte bulunmalıdır.";
        }
        bObj.autoRefer = {
          tarihTsi: utcToTsi(autoReferM[1].trim()),
          metinTr: arMetin
        };
      }

      // External Deconfliction
      const extDeconfM = secBText.match(/External\s+Deconfliction\s*\n([\s\S]*?)(?=\n\s*Deconfliction\b|This\s+concludes\s+Section\s+B|$)/i);
      if (extDeconfM) {
        const extLines = extDeconfM[1].split("\n").map(l => l.trim()).filter(l =>
          l &&
          !/^CyberTipline\s+Report/i.test(l) &&
          !/^This\s+Report\s+is\s+provided/i.test(l) &&
          !/^Please\s+treat\s+all\s+information/i.test(l)
        );
        const extRows = [];
        const extIntroLines = [];
        let tabloBasladi = false;
        for (const el of extLines) {
          if (/^Identifier\s+Value\s+Match\s+Source/i.test(el)) {
            tabloBasladi = true;
            continue;
          }
          const rowM = el.match(/^(IP\s+Address|Email(?:\s+Address)?|Phone(?:\s+Number)?|ESP\s+User\s+ID|Username|Screen\s+Name|File\s+Hash|MD5)\s+(\S+)\s+(.+)$/i);
          if (rowM) {
            tabloBasladi = true;
            let idTr = rowM[1];
            if (/^IP\s+Address$/i.test(idTr)) idTr = "IP Adresi (IP Address)";
            else if (/Email/i.test(idTr)) idTr = "E-posta (Email)";
            else if (/Phone/i.test(idTr)) idTr = "Telefon (Phone)";
            else if (/ESP\s+User\s+ID/i.test(idTr)) idTr = "ESP Kullanıcı Kimliği";
            else if (/Username|Screen/i.test(idTr)) idTr = "Kullanıcı Adı";
            else if (/File\s+Hash|MD5/i.test(idTr)) idTr = "Dosya Özeti (MD5)";

            let kaynakTr = rowM[3].trim();
            if (/^Child\s+Rescue\s+Coalition$/i.test(kaynakTr)) {
              kaynakTr = "Çocuk Kurtarma Koalisyonu (Child Rescue Coalition)";
            }
            extRows.push({
              tanimlayici: idTr,
              deger: rowM[2].trim(),
              kaynak: kaynakTr
            });
          } else if (!tabloBasladi) {
            extIntroLines.push(el);
          }
        }

        const rawExtIntro = extIntroLines.join(" ").replace(/\s+/g, " ").trim();
        const standartExtIntroTr =
          "Bu raporda yer alan aşağıdaki değer(ler) için harici bir sistemde eşleşme tespit edilmiştir. Ek bilgi için lütfen doğrudan ilgili eşleşme kaynağıyla iletişime geçiniz. Eşleşme kaynağının iletişim bilgilerine ihtiyacınız varsa 1-800-843-5678 numaralı telefondan NCMEC ile iletişime geçiniz.";

        let extIntroTr = standartExtIntroTr;
        if (rawExtIntro) {
          const crcM = rawExtIntro.match(
            /The\s+below\s+identifier(?:s|\(s\))?\s+appears?\s+to\s+match\s+to\s+Child\s+Rescue\s+Coalition\s+data\s+within\s+the\s+past\s+(\d+)\s+days\.\s*Please\s+contact\s+a\s+Child\s+Rescue\s+Coalition\s+user\s+within\s+your\s+agency\s+for\s+assistance\.\s*Alternatively,\s*please\s+contact\s+([^\s]+?)(?:\.(?=\s)|\.?$)\s*(?:and\s+provide\s+the\s+IPs?\s+and\s+timestamps?\s+within\s+your\s+email\.?)?/i
          );
          if (crcM) {
            const gunSayisi = crcM[1];
            const epostaAdresi = crcM[2].replace(/\.$/, "");
            extIntroTr = `Aşağıdaki tanımlayıcının son ${gunSayisi} gün içerisindeki Çocuk Kurtarma Koalisyonu (Child Rescue Coalition) verileriyle eşleştiği görülmektedir. Yardım için lütfen kurumunuz bünyesindeki bir Child Rescue Coalition kullanıcısı ile iletişime geçiniz. Alternatif olarak, lütfen ${epostaAdresi} e-posta adresine başvurarak e-postanızda ilgili IP adreslerini ve zaman damgalarını belirtiniz.`;
          } else if (/external\s+system|1-800-843-5678|contact\s+the\s+match\s+source\s+directly/i.test(rawExtIntro)) {
            extIntroTr = standartExtIntroTr;
          } else {
            extIntroTr = rawExtIntro;
          }
        }

        bObj.externalDeconfliction = {
          introTr: extIntroTr,
          rows: extRows
        };
      }

      // Files and Categorization
      const filesCatM = secBText.match(/Files\s+and\s+Categorization\s*\n\s*Filename\s+MD5\s+Categorization\s*\n([\s\S]*?)(?=(?:IP\s+)?Geo-Lookup\s*\(|Auto\s+Refer|External\s+Deconfliction|Deconfliction)/i);
      if (filesCatM) {
        const catRows = [];
        const lines = filesCatM[1].split("\n").map(l => l.trim()).filter(Boolean);
        for (const l of lines) {
          const m = l.match(/([a-f0-9]{32})\s+(\S+)\s+(.+)/i) || l.match(/(\S+)\s+([a-f0-9]{32})\s+(.+)/i);
          if (m) {
            let md5 = /^[a-f0-9]{32}$/i.test(m[1]) ? m[1] : m[2];
            let dosya = /^[a-f0-9]{32}$/i.test(m[1]) ? m[2] : m[1];
            let cat = m[3].trim();
            const matchedFile = (veri.dosyalar || []).find(d => d.md5 === md5);
            if (matchedFile && matchedFile.dosyaAdi) {
              dosya = matchedFile.dosyaAdi;
            }
            catRows.push({
              dosyaAdi: dosya,
              md5,
              kategori: cat
                .replace(/Apparent\s+Child\s+Pornography/i, "Açık Çocuk Pornografisi (Apparent Child Pornography)")
                .replace(/CP\s*\(Unconfirmed\)/i, "CP (Doğrulanmamış Çocuk Pornografisi — CP Unconfirmed)")
                .replace(/Child\s+Clothed/i, "Çocuk Görüntüsü (Giyinik — Child Clothed)")
            });
          }
        }
        if (catRows.length > 0) bObj.dosyaSiniflandirma = catRows;
      }

      // Further Information on Uploaded Files
      const furtherM = secBText.match(/Further\s+Information\s+on\s+Uploaded\s+Files([\s\S]*?)(?=Uploaded\s+File\s+Information|Files\s+and\s+Categorization|(?:IP\s+)?Geo-Lookup\s*\()/i);
      if (furtherM) {
        const catCountM = furtherM[1].match(/Number\s+of\s+uploaded\s+files\s+in\s+each\s+categorization\s+category:\s*\n?\s*([^\n\r]+)/i);
        bObj.furtherInfo = {
          kategoriDagilimi: catCountM ? catCountM[1].trim() : "B1: 1"
        };
      }

      // Evrensel IP Geo-Lookup Tablo Ayrıştırıcısı (Geo-Lookup / IP Geo-Lookup: Suspect, Child Victim, Recipient, Uploaded Files)
      const parseGeoLookupRows = (rawBlock) => {
        if (!rawBlock) return [];
        const cleaned = rawBlock
          .split("\n")
          .map(l => l.trim())
          .filter(l => l &&
            !/^CyberTipline\s+Report/i.test(l) &&
            !/^This\s+Report\s+is\s+provided/i.test(l) &&
            !/^Please\s+treat\s+all\s+information/i.test(l) &&
            !/^IP\s+Address\s+Country/i.test(l) &&
            !/^Area\s+Code\s+Code/i.test(l) &&
            !/^Code\s+Code$/i.test(l)
          );

        const rows = [];
        let cur = "";
        for (const line of cleaned) {
          const isIpv4Start = /^\d{1,3}(?:\.\d{1,3}){3}\b/.test(line);
          const isIpv6FirstLine = /^[0-9a-fA-F]{1,4}:[0-9a-fA-F:]+\s+[A-Z]{2}\b/.test(line);
          if (isIpv4Start || isIpv6FirstLine) {
            if (cur) rows.push(cur);
            cur = line;
          } else if (cur) {
            cur += " " + line;
          }
        }
        if (cur) rows.push(cur);

        const ulkeMap = {
          TR: "TR (Türkiye)",
          US: "US (ABD)",
          GB: "GB (Birleşik Krallık)",
          PH: "PH (Filipinler)",
          IQ: "IQ (Irak)",
          BD: "BD (Bangladeş)",
          DE: "DE (Almanya)",
          NL: "NL (Hollanda)"
        };

        const results = [];
        for (const r of rows) {
          let flat = r.replace(/\s+/g, " ").trim();
          let ip = "";
          const v4 = flat.match(/^(\d{1,3}(?:\.\d{1,3}){3})\b/);
          if (v4) {
            ip = v4[1];
            flat = flat.slice(ip.length).trim();
          } else {
            const tokens = flat.split(" ");
            const ipParts = [tokens[0]];
            const restTokens = [];
            for (let i = 1; i < tokens.length; i++) {
              if (/^:?[0-9a-fA-F]{0,4}:[0-9a-fA-F:]+$/.test(tokens[i])) {
                ipParts.push(tokens[i]);
              } else {
                restTokens.push(tokens[i]);
              }
            }
            ip = ipParts.join("");
            flat = restTokens.join(" ");
          }

          const tokens = flat.split(/\s+/);
          const ulkeKodu = tokens[0] && /^[A-Z]{2}$/.test(tokens[0]) ? tokens[0] : (flat.match(/\b([A-Z]{2})\b/)?.[1] || "—");
          const ulke = ulkeMap[ulkeKodu] || ulkeKodu;

          let bolge = "—";
          if (tokens[1] && /^(\d{2}|[A-Z]{1,3})$/.test(tokens[1]) && !/^(TR|US|GB|PH|IQ|BD|DE|NL)$/.test(tokens[1])) {
            bolge = tokens[1];
          }

          const latM = flat.match(/(-?\d{1,3}\.\d+)\s*\//);
          let enlemBoylam = "—";
          let beforeLat = flat;
          let afterLat = "";
          if (latM) {
            beforeLat = flat.slice(0, latM.index).trim();
            const rem = flat.slice(latM.index + latM[0].length);
            const lonM = rem.match(/(-?\d{1,3}\.\d+)/);
            if (lonM) {
              enlemBoylam = `${latM[1]} / ${lonM[1]}`;
              afterLat = (rem.slice(0, lonM.index) + " " + rem.slice(lonM.index + lonM[0].length)).replace(/\s+/g, " ").trim();
            } else {
              afterLat = rem.trim();
            }
          }

          const postaM = beforeLat.match(/\b(\d{4,5})\b/);
          const postaKodu = postaM ? postaM[1] : "—";

          let cityTokens = beforeLat.split(/\s+/);
          if (cityTokens[0] === ulkeKodu) cityTokens.shift();
          if (bolge !== "—" && cityTokens[0] === bolge) cityTokens.shift();
          if (postaKodu !== "—") {
            const pIdx = cityTokens.indexOf(postaKodu);
            if (pIdx !== -1) cityTokens = cityTokens.slice(0, pIdx);
          }
          let sehir = cityTokens.join(" ").replace(/^[-—\s]+|[-—\s]+$/g, "") || "—";
          if (sehir !== "—") {
            sehir = sehir
              .replace(/\bIzmir\b/gi, "İzmir")
              .replace(/\bIstanbul\b/gi, "İstanbul")
              .replace(/\bMecitozu\b/gi, "Mecitözü")
              .replace(/\bAdapazar\b/gi, "Adapazarı (Sakarya)")
              .replace(/\bBalkesir\b/gi, "Balıkesir")
              .replace(/\bMagnesia ad\b/gi, "Manisa")
              .replace(/\bProvince\b/gi, "İli");
            if (ulkeKodu === "TR" && !/İli|İlçesi/i.test(sehir)) {
              sehir += " İli";
            }
          } else if (ulkeKodu === "TR" && enlemBoylam !== "—") {
            const [lat, lon] = enlemBoylam.split("/").map(x => parseFloat(x.trim()));
            if (lat >= 40.8 && lat <= 41.3 && lon >= 28.5 && lon <= 29.5) sehir = "İstanbul İli";
            else if (lat >= 39.7 && lat <= 40.2 && lon >= 32.5 && lon <= 33.1) sehir = "Ankara İli";
            else if (lat >= 40.1 && lat <= 40.5 && lon >= 36.3 && lon <= 36.8) sehir = "Tokat İli";
          }

          let metropol = "—";
          if (/Washington/i.test(beforeLat)) metropol = "Washington, DC (Hagerstown)";

          let tip = "—";
          const tipM = afterLat.match(/\b(cellular|residential|wireless|broadband|hosting|mobile)\b/i);
          if (tipM) {
            const rawTip = tipM[1].toLowerCase();
            const tipTrMap = {
              cellular: "Hücresel / Mobil (Cellular)",
              mobile: "Mobil (Mobile)",
              residential: "Sabit / Konut İnterneti (Residential)",
              wireless: "Kablosuz (Wireless)",
              broadband: "Genişbant (Broadband)",
              hosting: "Sunucu / Barındırma (Hosting)"
            };
            tip = tipTrMap[rawTip] || tipM[1];
            afterLat = (afterLat.slice(0, tipM.index) + " " + afterLat.slice(tipM.index + tipM[0].length)).replace(/\s+/g, " ").trim();
          }

          afterLat = afterLat.replace(/\b(Province|Sipylum)\b/gi, "").replace(/\s+/g, " ").trim();
          let isp = afterLat.replace(/^[-—\s]+|[-—\s]+$/g, "") || "—";
          isp = isp
            .replace(/\s*\/\s*/g, " / ")
            .replace(/\bTurk\s+Telekom\b/gi, "Türk Telekom");

          results.push({
            ip,
            ulke,
            bolge,
            sehir,
            metropol,
            postaKodu,
            alanKodu: "—",
            enlemBoylam,
            isp,
            tip
          });
        }
        return results;
      };

      const geoRegex = /(?:IP\s+)?Geo-Lookup\s*\((Suspect|Child\s+Victim|Recipient|Uploaded\s+Files)\)([\s\S]*?)(?=(?:IP\s+)?Geo-Lookup\s*\(|Phone\s+Number\s+Geo-Lookup|Auto\s+Refer|External\s+Deconfliction|Deconfliction|This\s+concludes\s+Section\s+B|$)/gi;
      let geoMatch;
      while ((geoMatch = geoRegex.exec(secBText)) !== null) {
        const geoRole = geoMatch[1].trim();
        const geoRows = parseGeoLookupRows(geoMatch[2]);
        if (/^Suspect$/i.test(geoRole)) bObj.supheliIpler.push(...geoRows);
        else if (/^Child\s+Victim$/i.test(geoRole)) bObj.magdurIpler.push(...geoRows);
        else if (/^Recipient$/i.test(geoRole)) bObj.aliciIpler.push(...geoRows);
        else if (/^Uploaded\s+Files$/i.test(geoRole)) bObj.yuklenenDosyaIpler.push(...geoRows);
      }

      // Phone Number Geo-Lookup (Child Victim)
      const phoneM = secBText.match(/Phone\s+Number\s+Geo-Lookup\s*\(Child\s+Victim\)([\s\S]*?)(?=External\s+Deconfliction|Deconfliction)/i);
      if (phoneM) {
        const flat = phoneM[1].replace(/\n+/g, " ").trim();
        const telM = flat.match(/\+\d{10,14}/);
        if (telM) {
          let op = "—";
          if (/AT&T\s*Mobility/i.test(flat)) op = "AT&T Mobility";
          else if (/Verizon/i.test(flat)) op = "Verizon Wireless";
          else if (/T-Mobile/i.test(flat)) op = "T-Mobile";
          else if (/Turkcell/i.test(flat)) op = "Turkcell";
          else if (/Vodafone/i.test(flat)) op = "Vodafone";
          else if (/Turk\s*Telekom/i.test(flat)) op = "Türk Telekom Mobil";

          let tur = "Kablosuz (Wireless / Mobil)";
          if (/Landline/i.test(flat)) tur = "Sabit Hat (Landline)";
          else if (/VOIP/i.test(flat)) tur = "İnternet Hattı (VOIP)";

          bObj.magdurTelefon = {
            telefon: telM[0],
            operator: op,
            tur
          };
        }
      }

      // Deconfliction: Açıklama metinlerinin (ör. 'phone number' vb.) karışmasını önlemek için sadece deconfliction başlığı sonrasını tara
      const deconfStartIdx = secBText.search(/(?:^|\n)\s*Deconfliction\b/i);
      const deconfSectionText = deconfStartIdx !== -1 ? secBText.slice(deconfStartIdx) : "";
      const deconfDateM = deconfSectionText.match(/Date:\s*([0-9]{2}-[0-9]{2}-[0-9]{4}\s+[0-9]{2}:[0-9]{2}:[0-9]{2}(?:\s+UTC)?)/i);
      if (deconfDateM) {
        bObj.deconflictionTarihTsi = utcToTsi(deconfDateM[1].trim());
      }
      bObj.deconflictionEslesmeVarMi = !/does\s+not\s+appear\s+to\s+match/i.test(deconfSectionText) && /appears\s+to\s+match/i.test(deconfSectionText);

      const deconfTableIdx = deconfSectionText.search(/This\s+Report|Additional\s+Report\s+ID/i);
      const deconfLinesText = deconfTableIdx !== -1 ? deconfSectionText.slice(deconfTableIdx) : deconfSectionText;
      const deconfLines = deconfLinesText.split("\n").map(l => l.trim()).filter(Boolean);

      let curTaraf = "Şüpheli";
      for (const dl of deconfLines) {
        if (/^(?:Suspect|Reported\s+Person|Person\s+of\s+Interest)$/i.test(dl)) { curTaraf = "Şüpheli"; continue; }
        if (/^Child\s+Victim$/i.test(dl)) { curTaraf = "Çocuk Mağdur"; continue; }
        if (/^Recipient$/i.test(dl)) { curTaraf = "Alıcı"; continue; }
        if (/^Reporter$/i.test(dl)) { curTaraf = "Bildiren Kişi"; continue; }
        const tanimM = dl.match(/^(ESP\s+User\s+ID|Phone|Mobile\s+Phone|Email|Screen\s*Name|Username)\s+([^\s]+)/i);
        if (tanimM) {
          let tipTr = tanimM[1];
          if (/ESP\s+User\s+ID/i.test(tipTr)) tipTr = "ESP Kullanıcı Kimliği";
          else if (/Phone/i.test(tipTr)) tipTr = "Telefon";
          else if (/Email/i.test(tipTr)) tipTr = "E-posta";
          else if (/Screen|Username/i.test(tipTr)) tipTr = "Kullanıcı Adı";

          let sonucTr = "Sistemden eşleşme sonucu dönmedi (No match results returned from system)";
          let sonucKisa = "Sistemden eşleşme sonucu dönmedi";
          if (/No\s+match\s+results/i.test(dl)) {
            sonucTr = "Sistemden eşleşme sonucu dönmedi (No match results returned from system)";
            sonucKisa = "Sistemden eşleşme sonucu dönmedi";
          } else {
            const matchIds = dl.slice(tanimM[0].length).match(/\b\d{7,10}\b/g);
            if (matchIds && matchIds.length > 0) {
              sonucTr = `Eşleşen Rapor ID: ${matchIds.join(", ")}`;
              sonucKisa = matchIds.join(", ");
            }
          }

          bObj.deconfliction.push({
            taraf: curTaraf,
            tanimlayici: `${tipTr}: ${tanimM[2]}`,
            tanimlayiciBitisik: `${tipTr} ${tanimM[2]}`,
            sonucTr,
            sonucKisa
          });
        } else if (/^[\d,\s]+$/.test(dl) && bObj.deconfliction.length > 0) {
          const extraIds = dl.match(/\b\d{7,10}\b/g);
          if (extraIds && extraIds.length > 0) {
            const prev = bObj.deconfliction[bObj.deconfliction.length - 1];
            const prevIds = prev.sonucKisa && /^\d/.test(prev.sonucKisa) ? prev.sonucKisa + ", " : "";
            prev.sonucKisa = prevIds + extraIds.join(", ");
            prev.sonucTr = `Eşleşen Rapor ID: ${prev.sonucKisa}`;
          }
        }
      }

      veri.sectionB = bObj;
    }
  }

  // ── Bölüm C: NCMEC Ek Bilgileri (Section C: NCMEC Note #1) ──
  {
    const matchesC = [...metin.matchAll(/Section\s+C:\s*Additional\s+Information/gi)];
    const realC = matchesC.length > 0 ? matchesC[matchesC.length - 1] : null;
    if (realC) {
      const secCText = metin.slice(realC.index);
      const prio = secCText.match(/NCMEC Priority Level:\s*([^\n]+)/i)?.[1]?.trim();
      const classifBlockM = secCText.match(/NCMEC\s+Classification\*?:\s*([\s\S]*?)(?=\n\s*(?:International\s+Country:|NCMEC\s+Date\s+Processed:|Made\s+Available\s+to\s+Law\s+Enforcement|Uploaded\s+File\s+Information|Files\s+(?:Not\s+)?Viewed|NCMEC\s+Note|This\s+concludes\s+Section\s+C))/i);
      const classifLines = classifBlockM
        ? classifBlockM[1].split("\n").map(s => s.trim()).filter(Boolean)
        : [];
      const siniflandirmaTr = classifLines.map(c => olayTuruTr(c)).join(" / ");
      const hasDipnot = /\*NCMEC\s+Classification/i.test(secCText);
      const country = secCText.match(/International Country:\s*([^\n]+)/i)?.[1]?.trim();
      const dateProc = secCText.match(/NCMEC Date Processed:\s*([^\n]+)/i)?.[1]?.trim();
      const madeAvail = secCText.match(/Made Available to Law Enforcement by NCMEC:\s*([^\n]+)/i)?.[1]?.trim();

      // PDF oluşturulma tarihi
      const pdfDateRaw = secCText.match(/Date\s+PDF\s+Generated:\s*([^\n]+)/i)?.[1]?.trim();

      // ECD zaman damgası (örn: ECD-SLR 04-16-2024 14:55:40 UTC)
      let ecdZamanTsi = "";
      const ecdM = secCText.match(/(ECD-[A-Z0-9_-]+)\s+([0-9]{2}-[0-9]{2}-[0-9]{4}\s+[0-9]{2}:[0-9]{2}:[0-9]{2}(?:\s+UTC)?)/i);
      if (ecdM) {
        ecdZamanTsi = `${ecdM[1]} ${utcToTsi(ecdM[2])}`;
      }

      const hasUploadedFileHeading = /Uploaded\s+File\s+Information/i.test(secCText);
      const fnvHasSectionBRef = /Please\s+see\s+Section\s+B\s+for\s+more\s+information/i.test(secCText);

      // NCMEC Tarafından Görüntülenen Dosyalar (Files Viewed by NCMEC)
      const fvMatches = [...secCText.matchAll(/Files\s+Viewed\s+by\s+NCMEC:\s*\n([\s\S]*?)(?=Files\s+(?:Not\s+)?Viewed|NCMEC\s+Note|This\s+concludes\s+Section\s+C|\n\s*If\s+you\s+need)/gi)];
      const filesViewed = [];
      for (const m of fvMatches) {
        const lines = m[1].split("\n").map(l => l.trim()).filter(Boolean);
        for (const l of lines) {
          if (/^Filename\s+MD5$/i.test(l)) continue;
          const md5M = l.match(/\b([a-f0-9]{32})\b/i);
          if (md5M) {
            const md5 = md5M[1];
            let dosya = l.replace(md5, "").replace(/^Filename\s+MD5\s*/i, "").trim();
            const matchedFile = (veri.dosyalar || []).find(d => d.md5 === md5);
            if (matchedFile && matchedFile.dosyaAdi) {
              dosya = matchedFile.dosyaAdi;
            }
            if (!filesViewed.some(x => x.md5 === md5)) {
              filesViewed.push({ dosyaAdi: dosya, md5 });
            }
          }
        }
      }

      // NCMEC Tarafından Görüntülenmeyen Dosyalar (Files Not Viewed by NCMEC)
      const fnvMatches = [...secCText.matchAll(/Files\s+Not\s+Viewed\s+by\s+NCMEC:\s*\n([\s\S]*?)(?=Files\s+(?:Not\s+)?Viewed|NCMEC\s+Note|This\s+concludes\s+Section\s+C|\n\s*If\s+you\s+need)/gi)];
      const filesNotViewed = [];
      for (const m of fnvMatches) {
        const lines = m[1].split("\n").map(l => l.trim()).filter(Boolean);
        for (const l of lines) {
          if (/^Filename\s+MD5$/i.test(l)) continue;
          const md5M = l.match(/\b([a-f0-9]{32})\b/i);
          if (md5M) {
            const md5 = md5M[1];
            let dosya = l.replace(md5, "").replace(/^Filename\s+MD5\s*/i, "").trim();
            const matchedFile = (veri.dosyalar || []).find(d => d.md5 === md5);
            if (matchedFile && matchedFile.dosyaAdi) {
              dosya = matchedFile.dosyaAdi;
            }
            if (!filesNotViewed.some(x => x.md5 === md5)) {
              filesNotViewed.push({ dosyaAdi: dosya, md5 });
            }
          }
        }
      }

      const ncmecNoteMetinCevir = (hamNot, mesajListesi) => {
        if (!hamNot) return "";
        let temiz = hamNot
          .replace(/CyberTipline\s+Report\s+\d+\s*\|\s*\d+/gi, "")
          .replace(/This\s+Report\s+is\s+provided\s+solely\s+for\s+informational\s+purposes\s+pursuant\s+to\s+NCMEC['’]?s\s+nonprofit\s+mission\./gi, "")
          .replace(/Please\s+treat\s+all\s+information\s+in\s+this\s+Report\s+as\s+confidential\./gi, "")
          .trim();

        // Eğer "Possible Google translation for the reported chat log:" varsa ve Bölüm A mesajları mevcutsa,
        // NCMEC'in İngilizceye çevirdiği sohbet bloğunu Bölüm A'daki Türkçe orijinal mesajlarla birebir eşleştir
        if (/Possible\s+Google\s+translation\s+for\s+the\s+reported\s+chat\s+log:/i.test(temiz) && Array.isArray(mesajListesi) && mesajListesi.length > 0) {
          const tekilMesajlar = [];
          const gorulen = new Set();
          for (const m of mesajListesi) {
            const anahtar = String(m.baslik || "").replace(/\s+/g, "");
            if (anahtar && !gorulen.has(anahtar)) {
              gorulen.add(anahtar);
              const safMetin = openCloseTr(String(m.icerik || "")).replace(/\{[^}]*\}/g, "").trim();
              const gonderen = String(m.baslik || "").split(/\s+-\s+\d{2}\/\d{2}\/\d{4}/)[0].trim();
              tekilMesajlar.push({ baslik: m.baslik, gonderen, safMetin });
            }
          }

          if (tekilMesajlar.length > 0) {
            const gruplar = [];
            let aktifGrup = null;
            for (const tm of tekilMesajlar) {
              if (aktifGrup && aktifGrup.gonderen === tm.gonderen) {
                if (tm.safMetin) aktifGrup.satirlar.push(tm.safMetin);
              } else {
                if (aktifGrup) gruplar.push(aktifGrup);
                aktifGrup = {
                  baslik: tm.baslik,
                  gonderen: tm.gonderen,
                  satirlar: tm.safMetin ? [tm.safMetin] : []
                };
              }
            }
            if (aktifGrup) gruplar.push(aktifGrup);

            const trSohbetMetni = gruplar
              .map(g => `[${g.baslik}]\n${g.satirlar.join("\n")}`)
              .join("\n");
            return `Bildirilen sohbet kaydı için olası Google çevirisi (Türkçe Karşılığı):\n${trSohbetMetni}`;
          }
        }

        // Diğer tüm notlar ve tarihler için kurumsal Türkçe çeviri
        temiz = temiz
          .replace(/([A-Za-z]+\s+\d+,\s+\d{4}\s+at\s+\d+:\d+:\d+\s+UTC|\d{2}-\d{2}-\d{4}\s+\d{2}:\d{2}:\d{2}\s*UTC)/gi, (m) => utcToTsi(m))
          .replace(/Possible\s+Google\s+translation\s+for\s+the\s+reported\s+chat\s+log:/gi, "Bildirilen sohbet kaydı için olası Google çevirisi:")
          .replace(/It\s+appears\s+that\s+both\s+the\s+reported\s+suspect\s+and\s+the\s+child\s+victim\s+are\s+in\s+Turkey\s+based\s+on\s+the\s+suspect['’]?s\s+reported\s+IP\s+address\s+and\s+the\s+child\s+victim['’]?s\s+reported\s+phone\s+number,\s*therefore\s+this\s+has\s+been\s+made\s+available\s+to\s+Turkey\.?/gi, "Şüphelinin bildirilen IP adresine ve çocuk mağdurun bildirilen telefon numarasına dayanarak hem bildirilen şüphelinin hem de çocuk mağdurun Türkiye'de olduğu anlaşılmaktadır; bu nedenle rapor Türkiye'nin kullanımına sunulmuştur.")
          .replace(/This\s+report\s+was\s+submitted\s+by\s+([^\s]+)\s+concerning\s+ONLINE\s+ENTICEMENT\./gi, "Bu rapor, ÇEVRİMİÇİ CEZBETME (ONLINE ENTICEMENT) konusuyla ilgili olarak $1 tarafından iletilmiştir.")
          .replace(/I\s+have\s+made\s+this\s+available\s+for\s+the\s+Philippines\s+based\s+on\s+the\s+child\s+victim\./gi, "Çocuk mağdura istinaden Filipinler'in kullanımına sunulmuştur.")
          .replace(/I\s+have\s+made\s+this\s+available\s+for\s+Turkey\s+based\s+on\s+the\s+suspect\./gi, "Şüpheliye istinaden Türkiye'nin kullanımına sunulmuştur.")
          .replace(/This\s+has\s+been\s+made\s+available\s+to\s+Turkey\s+concerning\s+both\s+users,\s*based\s+on\s+the\s+reported\s+IP\s+addresses\.?/gi, "Bildirilen IP adreslerine istinaden her iki kullanıcıyla ilgili olarak Türkiye'nin kullanımına sunulmuştur.")
          .replace(/This\s+report\s+has\s+been\s+made\s+available\s+to\s+Turkey\s+concerning\s+the\s+suspect\s+and\s+child\s+victim\.?/gi, "Bu rapor, şüpheli ve çocuk mağdurla ilgili olarak Türkiye'nin kullanımına sunulmuştur.")
          .replace(/This\s+has\s+been\s+made\s+available\s+to\s+Turkey\s+concerning\s+the\s+suspect\s+and\s+child\s+victim\s+based\s+on\s+reported\s+information\.?/gi, "Bildirilen bilgilere istinaden şüpheli ve çocuk mağdurla ilgili olarak Türkiye'nin kullanımına sunulmuştur.")
          .replace(/This report was made available to Turkey concerning the suspect based on the reported IP address\./gi, "Bu rapor, bildirilen IP adresine istinaden şüpheliye ilişkin olarak Türkiye'nin (kolluk birimlerinin) kullanımına sunulmuştur.")
          .replace(/I am unable to determine a location for the child victim at this time based on information provided by the reporting ESP\./gi, "Bildirim yapan ESP tarafından sağlanan bilgilere dayanarak şu anda çocuk mağdur için bir konum belirlenememektedir.")
          .trim();
        return temiz;
      };

      const notlar = [];
      const noteRe = /NCMEC\s+Note\s*#(\d+)\s*\n([\s\S]*?)(?=NCMEC\s+Note\s*#\d+|Uploaded\s+File\s+Information|Files\s+(?:Not\s+)?Viewed\s+by\s+NCMEC|This\s+concludes\s+Section\s+C|\n\s*If\s+you\s+need|$)/gi;
      let nm;
      while ((nm = noteRe.exec(secCText)) !== null) {
        const no = nm[1].trim();
        let body = nm[2];
        let noteEcdTsi = "";
        const nEcdM = body.match(/(ECD-[A-Z0-9_-]+)\s+([0-9]{2}-[0-9]{2}-[0-9]{4}\s+[0-9]{2}:[0-9]{2}:[0-9]{2}(?:\s+UTC)?)/i);
        if (nEcdM) {
          noteEcdTsi = `${nEcdM[1]} ${utcToTsi(nEcdM[2])}`;
          body = body.replace(nEcdM[0], "").trim();
        }
        const metinTr = ncmecNoteMetinCevir(body, veri.mesajlasmalar);
        if (metinTr || noteEcdTsi) {
          notlar.push({ no, ecdZamanTsi: noteEcdTsi, metinTr });
        }
      }

      const note = notlar.length > 0 ? notlar.map(n => n.metinTr).join("\n\n") : "";

      veri.sectionC = {
        pdfTarihTsi: pdfDateRaw ? utcToTsi(pdfDateRaw) : "",
        oncelik: prio ? prio.replace(/^([A-Z])\s*\((?:Report\s+submitted\s+by\s+a\s+registered\s+Electronic\s+Service\s+Provider)?\)/i, "$1 (Kayıtlı bir Elektronik Servis Sağlayıcı tarafından sunulan rapor)") : "",
        siniflandirmaTr,
        hasDipnot,
        ulkeTr: country ? country.replace(/Turkey/i, "Türkiye").replace(/Philippines/i, "Filipinler") : "Türkiye",
        islenmeTarihiTsi: dateProc ? utcToTsi(dateProc) : "",
        kollukSunulduMu: /Yes/i.test(madeAvail) ? "Evet" : "Belirtilmemiş",
        ecdZamanTsi: notlar[0]?.ecdZamanTsi || ecdZamanTsi || "",
        hasUploadedFileHeading,
        fnvHasSectionBRef,
        filesViewed,
        filesNotViewed,
        notlar,
        ncmecNotu: note
      };
    }
  }

  // ── Bölüm D: Kolluk Temas Bilgileri (Section D: Law Enforcement — Çoklu Kolluk Birimi Desteği) ──
  {
    const matchesD = [...metin.matchAll(/Section\s+D:\s*Law\s+Enforcement/gi)];
    const realD = matchesD.length > 0 ? matchesD[matchesD.length - 1] : null;
    if (realD) {
      const secDText = metin.slice(realD.index);
      const dLines = secDText.split("\n").map(l => l.trim()).filter(Boolean);
      const rawAgencies = [];
      let curAgency = null;
      let pendingName = "";

      for (const line of dLines) {
        if (/^This\s+concludes\s+(?:Section\s+D|CyberTipline\s+Report)/i.test(line)) break;
        if (
          /^Section\s+D:/i.test(line) ||
          /^The\s+report\s+was\s+made\s+available/i.test(line) ||
          /^CyberTipline\s+Report\s+\d+/i.test(line) ||
          /^Page\s+\d+\s+of\s+\d+/i.test(line) ||
          /^This\s+Report\s+is\s+provided/i.test(line) ||
          /^Please\s+treat\s+all\s+information/i.test(line) ||
          /^https?:\/\/www\.missingkids/i.test(line)
        ) {
          continue;
        }
        if (/^Investigator:?$/i.test(line)) {
          if (curAgency) rawAgencies.push(curAgency);
          curAgency = {
            rawName: pendingName || "Turkish National Police",
            officer: "",
            title: "",
            city: "",
            country: "",
            phone: "",
            emails: "",
            dateAvail: ""
          };
          pendingName = "";
          continue;
        }
        if (!curAgency) {
          pendingName = line;
          continue;
        }
        let m;
        if ((m = line.match(/^Assigned\s+Officer:\s*(.*)$/i))) curAgency.officer = m[1].trim();
        else if ((m = line.match(/^Title:\s*(.*)$/i))) curAgency.title = m[1].trim();
        else if ((m = line.match(/^City\/State:\s*(.*)$/i))) curAgency.city = m[1].trim();
        else if ((m = line.match(/^Country:\s*(.*)$/i))) curAgency.country = m[1].trim();
        else if ((m = line.match(/^Phone\s+Number:\s*(.*)$/i))) curAgency.phone = m[1].trim();
        else if ((m = line.match(/^Email\s+Address:\s*(.*)$/i))) curAgency.emails = m[1].trim();
        else if ((m = line.match(/^Time\/Date\s+was\s+made\s+available:\s*(.*)$/i))) {
          curAgency.dateAvail = m[1].trim();
          rawAgencies.push(curAgency);
          curAgency = null;
          pendingName = "";
        } else if (curAgency.emails && !curAgency.dateAvail && line.includes("@")) {
          curAgency.emails += line;
        } else {
          pendingName = line;
        }
      }
      if (curAgency) rawAgencies.push(curAgency);

      const kollukAdiCevir = (name) => {
        if (!name) return "Türk Polis Teşkilatı (Turkish National Police)";
        if (/^Turkish\s+National\s+Police$/i.test(name)) return "Türk Polis Teşkilatı (Turkish National Police)";
        if (/^Philippine\s+Dept\.\s+of\s+Justice\s*-\s*Office\s+of\s+Cybercrime$/i.test(name)) {
          return "Filipinler Adalet Bakanlığı - Siber Suçlar Ofisi (Philippine Dept. of Justice - Office of Cybercrime)";
        }
        if (/^Cyber\s+Police\s+Centre\s*-\s*Bangladesh$/i.test(name)) {
          return "Bangladeş Siber Polis Merkezi (Cyber Police Centre - Bangladesh)";
        }
        return name;
      };

      const ulkeAdiCevir = (c) => {
        if (!c) return "Türkiye";
        return c
          .replace(/^Turkey$/i, "Türkiye")
          .replace(/^Philippines$/i, "Filipinler")
          .replace(/^Bangladesh$/i, "Bangladeş")
          .replace(/^United\s+States$/i, "Amerika Birleşik Devletleri")
          .replace(/^Germany$/i, "Almanya")
          .replace(/^United\s+Kingdom$/i, "Birleşik Krallık");
      };

      const birimCevir = (t) => {
        if (!t) return "";
        if (/Siber\s+Su[cç]larla\s+M[uü]cadele\s+Daire\s+Bsk/i.test(t)) {
          return "Siber Suçlarla Mücadele Daire Başkanlığı";
        }
        if (/^Agent\s+(.+)$/i.test(t)) {
          return `Özel Ajan / Görevli ${t.replace(/^Agent\s+/i, "")} (${t})`;
        }
        return t;
      };

      const kolluklar = rawAgencies.map((a) => {
        const sehirTr = (a.city || "").replace(/Cankaya/i, "Çankaya");
        const ulkeTr = ulkeAdiCevir(a.country);
        const telefonTr = (a.phone || "").replace(/\bloc\.\s*(\d+)/i, "(Dahili: $1)");
        return {
          kollukAdiHam: a.rawName,
          kollukAdi: kollukAdiCevir(a.rawName),
          gorevli: a.officer || "ACCESS VPN",
          birimHam: a.title || "",
          birim: birimCevir(a.title),
          sehir: sehirTr,
          ulke: ulkeTr,
          sehirUlke: [sehirTr, ulkeTr].filter(Boolean).join(" / "),
          telefon: telefonTr,
          epostalar: a.emails || "",
          intikalTarihiTsi: a.dateAvail ? utcToTsi(a.dateAvail) : ""
        };
      });

      const trKolluk = kolluklar.find(k => /Turkish|Türk/i.test(k.kollukAdi)) || kolluklar[0] || {
        kollukAdi: "Türk Polis Teşkilatı (Turkish National Police)",
        gorevli: "ACCESS VPN",
        birim: "Siber Suçlarla Mücadele Daire Başkanlığı",
        sehir: "Çankaya - Ankara",
        ulke: "Türkiye",
        sehirUlke: "Çankaya - Ankara / Türkiye",
        telefon: "",
        epostalar: "cybercrime@egm.gov.tr, siber.sor.cocukistismari@egm.gov.tr",
        intikalTarihiTsi: ""
      };

      veri.sectionD = {
        ...trKolluk,
        cokluKolluk: kolluklar.length > 1,
        kolluklar: kolluklar.length > 0 ? kolluklar : [trKolluk]
      };
    }
  }

  return veri;
}

// ─── Yardımcı bileşenler ─────────────────────────────────────────────────────

// Open/close, süslü parantez {...} içerik açıklamaları ve diğer İngilizce ifadeler Türkçe çevirisi
function openCloseTr(str) {
  if (!str) return "";
  let s = str;
  // Olası Bölüm A kapanış metni artıklarını temizle
  const stopIdx = s.search(/This\s+concludes\s+Section|All\s+of\s+the\s+information\s+in\s+this\s+section|the\s+Reporting\s+Person\s+or\s+Reporting\s+ESP/i);
  if (stopIdx >= 0) {
    s = s.slice(0, stopIdx).trim();
  }
  // Meta'nın Türkçe mesajların altına eklediği "Unofficial English translation: ..." satırlarını temizle / Türkçeleştir
  s = s.replace(/\s*Unofficial\s+English\s+translation:\s*["“”][^"“”]*["“”]/gi, "");

  return s
    .replace(/\{\s*We\s+are\s+unable\s+to\s+produce\s+this\s+image\s+or\s+text\.?\s*\}/gi, "{Görüntü veya metin temin edilememiştir / üretilememiştir.}")
    .replace(/\{\s*Uploaded\s+content\s+with\s+the\s+NCMEC\s+identifier\s+([^\s}]+?)\s+and\s+unique\s+ESP\s+identifier\s+([^\s}]+?)\.?\s+The\s+content\s+can\s+be\s+found\s+in\s+this\s+report\.?\s*\}/gi, "{NCMEC tanımlayıcısı $1 ve benzersiz ESP tanımlayıcısı $2 olan yüklenen içerik. İçerik bu raporda bulunabilir.}")
    .replace(/\{\s*Uploaded\s+content\s+with\s+the\s+unique\s+ESP\s+identifier\s+([^\s}]+?)\.?\s+The\s+content\s+is\s+not\s+included\s+with\s+this\s+report\.?\s*\}/gi, "{Benzersiz ESP tanımlayıcısı $1 olan yüklenen içerik. İçerik bu rapora dahil edilmemiştir.}")
    .replace(/\{\s*Uploaded\s+content\s+with\s+the\s+unique\s+ESP\s+identifier\s+([^\s}]+?)\.?\s+The\s+content\s+can\s+be\s+found\s+in\s+this\s+report\.?\s*\}/gi, "{Benzersiz ESP tanımlayıcısı $1 olan yüklenen içerik. İçerik bu raporda bulunabilir.}")
    .replace(/Uploaded\s+content\s+with\s+the\s+NCMEC\s+identifier\s+([^\s}]+?)\s+and\s+unique\s+ESP\s+identifier\s+([^\s}]+?)(?:\.(?=\s|$)|\b)/gi, "NCMEC tanımlayıcısı $1 ve benzersiz ESP tanımlayıcısı $2 olan yüklenen içerik.")
    .replace(/Uploaded\s+content\s+with\s+the\s+unique\s+ESP\s+identifier\s+([^\s}]+?)(?:\.(?=\s|$)|\b)/gi, "Benzersiz ESP tanımlayıcısı $1 olan yüklenen içerik.")
    .replace(/The\s+content\s+is\s+not\s+included\s+with\s+this\s+report\.?/gi, "İçerik bu rapora dahil edilmemiştir.")
    .replace(/The\s+content\s+can\s+be\s+found\s+in\s+this\s+report\.?/gi, "İçerik bu raporda bulunabilir.")
    .replace(/Can\s+I\s+see\s+your\s+\w+,\s*can\s+you\s+send\s+me\s+your\s+picture\??/gi, "Bana fotoğrafını gönderebilir misin, görebilir miyim?")
    .replace(/For\s+your\s+in\s+for\s+mecion\s+hindi\s+kita\s+jowa\s+kaya\s+wag\s+mo\s+ako\s+tawagin\s+na\s+honey/gi, "Bilgin olsun ben senin sevgilin değilim, o yüzden bana tatlım deme")
    .replace(/\bHoney\s+ka\s+dyan\b/gi, "Ne tatlımı / Tatlım falan deme")
    .replace(/\bI['’]?m\s+waiting\s+honey\b/gi, "Bekliyorum tatlım")
    .replace(/\byou\s+wrote\s+first\b/gi, "Önce sen yazdın")
    .replace(/\bAre\s+you\s+scammers\??/gi, "Dolandırıcı mısınız?")
    .replace(/\bAre\s+you\s+drug['’]?s\??/gi, "Uyuşturucu mu kullanıyorsun?")
    .replace(/\blet['’]?s\s+have\s+a\s+\w+\s+chat\b/gi, "Müstehcen sohbet edelim")
    .replace(/\bSend\s+your\s+\w+\s+a\s+video,\s*let\s+him\s+\w+\b/gi, "Müstehcen bir video gönder")
    .replace(/\bThis\s+image\s+was\s+uploaded\b/gi, "Bu görüntü yüklendi")
    .replace(/\bCall mee open cemara\b/gi, "Beni ara kamerayı aç")
    .replace(/\bCall mee\b/gi, "Beni ara")
    .replace(/\bCall me\b/gi, "Beni ara")
    .replace(/\bcall me\b/gi, "beni ara")
    .replace(/\bOpen cemara\b/gi, "Kamerayı aç")
    .replace(/\bopen cemara\b/gi, "kamerayı aç")
    .replace(/\bOpen camera\b/gi, "Kamerayı aç")
    .replace(/\bopen camera\b/gi, "kamerayı aç")
    .replace(/\bPlease\b/gi, "Lütfen")
    .replace(/\bYack\b/gi, "İğrenç")
    .replace(/^No(?=\s+\{|$)/gi, "Hayır")
    .replace(/^Yes(?=\s+\{|$)/gi, "Evet")
    .replace(/^Ok(?=\s+[💋💕{]|$)/gi, "Tamam")
    .replace(/\bcemara\b/gi, "kamera")
    .replace(/\bCamera\b/gi, "Kamera")
    .replace(/\bcamera\b/gi, "kamera")
    .replace(/\bOpen\b/gi, "Açık")
    .replace(/\bopen\b/gi, "açık")
    .replace(/\bClose\b/gi, "Kapalı")
    .replace(/\bclose\b/gi, "kapalı")
    .replace(/\bSent\b/gi, "Gönderildi")
    .replace(/\bsent\b/gi, "gönderildi")
    .replace(/\bPhoto\b/gi, "Fotoğraf")
    .replace(/\bphoto\b/gi, "fotoğraf")
    .replace(/\bVideo\b/gi, "Video")
    .replace(/\bvideo\b/gi, "video")
    .replace(/\bimage\b/gi, "görüntü")
    .replace(/\bImage\b/gi, "Görüntü")
    .replace(/\btext\b/gi, "metin")
    .replace(/\bText\b/gi, "Metin");
}

// Ek Bilgiler (Additional Information) açıklama paragrafı kurumsal Türkçe çevirisi
function additionalAciklamaTr(str) {
  if (!str) return "";
  let s = str;
  // Başlıklar
  s = s.replace(/\bSpecial note:\s*/gi, "Özel Not:\n");
  s = s.replace(/\bAge context for reported user:\s*/gi, "Bildirilen Kullanıcı İçin Yaş Bağlamı:\n");
  s = s.replace(/\bAge context for victim user:\s*/gi, "Mağdur Kullanıcı İçin Yaş Bağlamı:\n");
  s = s.replace(/\bReporter Comments:\s*/gi, "Bildiren Kişi Açıklamaları / Yorumları (Reporter Comments):\n");
  s = s.replace(/\bCase\s+(\d+)\s*:?/gi, "Vaka $1:");

  // Cümleler ve Kalıplar
  s = s.replace(/A Snapchat agent has reviewed and submitted this report, including any applicable media and comments\.?/gi,
    "Bir Snapchat yetkilisi, geçerli tüm medya ve yorumlar da dahil olmak üzere bu raporu incelemiş ve göndermiştir.");
  s = s.replace(/If media is submitted, it was sent by or found in the reported account\.?/gi,
    "Medya sunulduysa, bu medya bildirilen hesap tarafından gönderilmiş veya bu hesapta bulunmuştur.");
  s = s.replace(/The account reported in this CyberTip appears to have engaged in the sextortion of a minor, based on chat content, presence of CSEAI, and\/or signals from the reported account indicative of sextortion\.?/gi,
    "Bu Siber İpucunda bildirilen hesabın; sohbet içeriği, ÇİSİ (Çocuk Cinsel İstismarı ve Sömürüsü) varlığı ve/veya bildirilen hesaptan gelen şantaj/istismar emarelerine dayanarak bir küçüğe yönelik cinsel şantaj (sextortion) eyleminde bulunduğu değerlendirilmektedir.");

  s = s.replace(/The date of birth provided by the user \((.+?)\) or contextual information in their username and\/or display name and\/or in the reported content indicates that they are an adult\.?/gi,
    "Bildirilen kullanıcı ($1) tarafından sağlanan doğum tarihi veya kullanıcı adı, ekran adı ve/veya bildirilen içerikteki bağlamsal bilgiler kişinin reşit (yetişkin) olduğunu göstermektedir.");
  s = s.replace(/The date of birth provided by the user or contextual information in their username and\/or display name and\/or in the reported content indicates that they are an adult\.?/gi,
    "Bildirilen kullanıcı tarafından sağlanan doğum tarihi veya kullanıcı adı, ekran adı ve/veya bildirilen içerikteki bağlamsal bilgiler kişinin reşit (yetişkin) olduğunu göstermektedir.");

  s = s.replace(/(?:This|The) date of birth provided by the user \((.+?)\) indicates that they are a minor\.?/gi,
    "Kullanıcı ($1) tarafından sağlanan doğum tarihi, bu kullanıcının küçük/çocuk (reşit olmayan) olduğunu göstermektedir.");
  s = s.replace(/(?:This|The) date of birth provided by the user indicates that they are a minor\.?/gi,
    "Kullanıcı tarafından sağlanan doğum tarihi, kişinin küçük/çocuk (reşit olmayan) olduğunu göstermektedir.");

  s = s.replace(/Snap Inc\.'s practice is to preserve available information for accounts reported to NCMEC and retain it for (\d+) days\.?/gi,
    "Snap Inc. uygulaması gereği, NCMEC'e bildirilen hesaplara ait mevcut bilgiler korunmakta ve $1 gün süreyle saklanmaktadır.");
  s = s.replace(/Snap Inc\.'s practice is to preserve available information for accounts reported to NCMEC and retain it\.?/gi,
    "Snap Inc. uygulaması gereği, NCMEC'e bildirilen hesaplara ait mevcut bilgiler korunmakta ve saklanmaktadır.");

  s = s.replace(/This Standard Manual Report details the apparent enticement of a minor to engage in sexual activity and\/or to produce and share apparent child sexual abuse material \(CSAM\)\.?/gi,
    "Bu Standart Manuel Rapor, bir küçüğün cinsel faaliyette bulunmaya ve/veya bariz çocuk cinsel istismarı materyali (CSAM) üretip paylaşmaya yönelik bariz olarak cezbedilmesini (ayartılmasını) detaylandırmaktadır.");
  s = s.replace(/These names are selected by the user\(s\) and do not necessarily reflect their true name\(s\)\.?/gi,
    "Bu isimler kullanıcı(lar) tarafından seçilmiş olup mutlaka gerçek isimlerini yansıtmayabilir.");
  s = s.replace(/All information provided should be independently investigated and verified\.?/gi,
    "Sağlanan tüm bilgiler bağımsız olarak araştırılmalı ve doğrulanmalıdır.");
  s = s.replace(/All content, including conversations and images, referenced in this report has been reviewed by a person at\s+([^.]+)\.\s+([^.]+)\s+may at any time, at its sole discretion in order to keep its platform safe and free of harmful content, conduct a further investigation and supplement this report\.?/gi,
    "Bu raporda atıfta bulunulan konuşmalar ve görüntüler de dahil olmak üzere tüm içerik $1 bünyesindeki bir kişi tarafından incelenmiştir. $2, platformunu güvenli ve zararlı içerikten uzak tutmak amacıyla dilediği zaman, tamamen kendi takdirine bağlı olarak daha ileri bir soruşturma yürütebilir ve bu raporu ek bilgilerle tamamlayabilir.");
  s = s.replace(/All content, including conversations and images, referenced in this report has been reviewed by a person at\s+([^.]+)\.?/gi,
    "Bu raporda atıfta bulunulan konuşmalar ve görüntüler de dahil olmak üzere tüm içerik $1 bünyesindeki bir kişi tarafından incelenmiştir.");
  s = s.replace(/([^.]+?)\s+may at any time, at its sole discretion in order to keep its platform safe and free of harmful content, conduct a further investigation and supplement this report\.?/gi,
    "$1, platformunu güvenli ve zararlı içerikten uzak tutmak amacıyla dilediği zaman, tamamen kendi takdirine bağlı olarak daha ileri bir soruşturma yürütebilir ve bu raporu ek bilgilerle tamamlayabilir.");
  s = s.replace(/This content is being reported because it is offering or seeking child exploitation imagery and was sent by\s+(.+?)\s*\(ESP Identifier\s*(\d+)\)\s+on\s+(.+?)\s+with content identifier\s+(\d+)\s+on\s+(.+?)\s+with content identifier\s+(\d+)\s+with caption:\s*([\s\S]*)/gi,
    "Bu içerik, çocuk istismarı görüntüleri sunduğu veya aradığı gerekçesiyle bildirilmekte olup, $1 (ESP Tanımlayıcısı $2) tarafından $6 içerik tanımlayıcılı $5 üzerindeki $4 içerik tanımlayıcılı $3 üzerinde şu açıklama/yorum ile gönderilmiştir: $7");
  s = s.replace(/Last\s+seen\s+IP\s+is\s+the\s+latest\s+IP\s+address\s+logged\s+when\s+the\s+user\s+was\s+connected\s+to\s+our\s+service\.?/gi,
    "Son görülen IP (Last seen IP), kullanıcı hizmetimize bağlıyken kaydedilen en son IP adresidir.");
  s = s.replace(/\{\s*"report_surface"\s*:\s*"Generated\s+from\s+reported\s+WhatsApp\s+messages\.?"\s*\}/gi,
    "Bildirim Kaynağı: Bildirilen WhatsApp mesajlarından oluşturulmuştur. ({\"report_surface\":\"Generated from reported WhatsApp messages.\"})");

  // Google & Meta Ek Bilgiler
  s = s.replace(/Meta\s+uses\s+an\s+AI\s+["“”'’]?adult\s+classifier["“”'’]?\s+model[\s\S]*?generates\s+a\s+report\s+to\s+NCMEC\.?/gi,
    "Meta, bir kullanıcının yetişkin (18 yaş ve üzeri) mi yoksa genç/ergen (13–17 yaş) mi olduğunu belirlemeye yardımcı olmak amacıyla bir \"yetişkin sınıflandırıcı\" modeli kullanmaktadır. Bu model; profil bilgileri, hesap oluşturulma tarihi ve bir profilin diğer profiller ve içeriklerle olan etkileşimleri gibi sinyalleri dikkate alır. Bu sayede Meta, bir kullanıcının gerçek yaşının hizmetlere kaydolurken beyan ettiği yaştan (CyberTip raporunun \"Yaklaşık Yaşı\" alanında gösterilen) farklı olabileceği durumları tespit edebilmektedir. Meta, ABD Kanunları Başlık 18 Bölüm 2258A'da (Title 18 Section 2258A) sayılan yasal düzenlemelerden birinin açık bir ihlali olup olmadığını değerlendirirken bu modelden gelen sinyalleri kullanır ve açık bir ihlal tespit edildiğinde NCMEC'e rapor oluşturur.");
  s = s.replace(/Google became aware of the reported content which was stored in Google YouTube infrastructure\.?/gi,
    "Google, bildirime konu içeriğin Google YouTube altyapısında depolandığını tespit etmiştir.");
  s = s.replace(/Google became aware of the reported content which was stored in Google ([A-Za-z0-9_ -]+) infrastructure\.?/gi,
    "Google, bildirime konu içeriğin Google $1 altyapısında depolandığını tespit etmiştir.");
  s = s.replace(/Google became aware of the reported content which was stored in ([A-Za-z0-9_ -]+)\.?/gi,
    "Google, bildirime konu içeriğin $1 bünyesinde depolandığını tespit etmiştir.");
  return s;
}

// Konuşma alıntıları giriş satırı Türkçe çevirisi
function excerptsGirisTr(str) {
  if (!str) return "";
  let m2 = str.match(/Below are excerpts of conversations between\s+(.+?)\s+and the account\(s\)\s+(.+)/i);
  if (m2) {
    let t1 = m2[1].replace(/ESP Identifier/gi, "ESP Tanımlayıcısı").trim();
    let t2 = m2[2].replace(/ESP Identifier/gi, "ESP Tanımlayıcısı").replace(/\band\b/gi, "ve").trim();
    return `Aşağıda ${t1} ile ${t2} hesap(lar)ı arasındaki konuşma alıntıları yer almaktadır:`;
  }
  return str
    .replace(/Below are excerpts of conversations between/gi, "Aşağıda belirtilen taraflar arasındaki konuşma alıntıları yer almaktadır:")
    .replace(/and the account\(s\)/gi, "ve hesap(lar)ı:")
    .replace(/ESP Identifier/gi, "ESP Tanımlayıcısı");
}



// Word raporuna aktarılacak bölümlerin seçimi (işaretsiz bölümler Word'e yazılmaz)
const BolumSecimContext = React.createContext(null);

// ─── Şahıs bölümlerinde satır grubu (IP / Cihaz-Ek Bilgi / Konum) gizleme yardımcıları ───
const SAHIS_GRUPLARI = [
  { id: "ip", etiket: "IP Adresleri" },
  { id: "ekbilgi", etiket: "Cihaz / Hesap Olayları / Ek Bilgiler" },
  { id: "konum", etiket: "Tahmini Konum" },
];

// Şahsın Türkçe verisinde hangi gruplar mevcut (yalnızca olanlar için onay kutusu gösterilir)
function sahisMevcutGruplar(k) {
  if (!k) return [];
  const var_ = {
    ip: !!(k.ipAdresi || (k.digerIpler && k.digerIpler.length > 0)),
    ekbilgi: !!((k.cihazlarDetay && k.cihazlarDetay.length > 0) || (k.cihazlar && k.cihazlar.length > 0) || k.ekBilgiler || k.sonKonumBilgisi || (k.hesapOlaylari && k.hesapOlaylari.length > 0)),
    konum: !!k.tahminiKonum,
  };
  return SAHIS_GRUPLARI.filter((g) => var_[g.id]);
}

// Bölüm B Geo-Lookup verisinden IP operatör/ülke rozet bilgisi üretir
function ipGeoBilgisiBul(ip, sectionB) {
  if (!ip || !sectionB) return null;
  const temizIp = String(ip).replace(/\s+/g, "").trim().toLowerCase();
  const tumGeo = [
    ...(sectionB.supheliIpler || []).map(r => ({ ...r, _geoKaynak: "Geo-Lookup (Şüpheli)" })),
    ...(sectionB.yuklenenDosyaIpler || []).map(r => ({ ...r, _geoKaynak: "Geo-Lookup (Yüklenen Dosyalar)" })),
    ...(sectionB.aliciIpler || []).map(r => ({ ...r, _geoKaynak: "Geo-Lookup (Alıcı)" })),
    ...(sectionB.magdurIpler || []).map(r => ({ ...r, _geoKaynak: "Geo-Lookup (Mağdur)" })),
  ];
  const kayit = tumGeo.find((r) => r && String(r.ip || "").replace(/\s+/g, "").trim().toLowerCase() === temizIp);
  if (!kayit) return null;

  const ulke = (kayit.ulke && kayit.ulke !== "—") ? String(kayit.ulke).trim() : "";
  const sehir = (kayit.sehir && kayit.sehir !== "—") ? String(kayit.sehir).trim() : "";
  const ispRaw = (kayit.isp && kayit.isp !== "—") ? String(kayit.isp).trim() : "";
  const tip = (kayit.tip && kayit.tip !== "—") ? String(kayit.tip).trim() : "";

  let ispKisa = ispRaw;
  if (/Türk\s*Telekom|TTNET|TT\s*Mobil/i.test(ispRaw)) ispKisa = "Türk Telekom";
  else if (/Turkcell\s*Superonline|Superonline/i.test(ispRaw)) ispKisa = "Superonline";
  else if (/Turkcell/i.test(ispRaw)) ispKisa = "Turkcell";
  else if (/Vodafone/i.test(ispRaw)) ispKisa = "Vodafone";
  else if (/Türksat|Turksat|Kablonet/i.test(ispRaw)) ispKisa = "Türksat";
  else if (/TurkNet|TürkNet/i.test(ispRaw)) ispKisa = "TurkNet";
  else if (/Millenicom/i.test(ispRaw)) ispKisa = "Millenicom";
  else if (ispRaw.length > 22) ispKisa = ispRaw.slice(0, 22) + "…";

  const yurtDisi = !!(ulke && ulke.toUpperCase() !== "TR" && !/Turkey|Türkiye/i.test(ulke));
  let rozetMetin = "";
  if (yurtDisi) {
    rozetMetin = `⚠️ Yurt Dışı (${ulke}${ispKisa ? " · " + ispKisa : ""})`;
  } else {
    const parcalar = [ispKisa, sehir, tip].filter(Boolean);
    rozetMetin = parcalar.join(" · ");
  }

  return { ulke, sehir, isp: ispRaw, ispKisa, tip, yurtDisi, rozetMetin, geoKaynak: kayit._geoKaynak || "Geo-Lookup" };
}

// Bir şahsın tüm IP adreslerini sıralı listeler (0: Ana IP, 1..N: Diğer IP'ler)
function sahisIpListesi(k, sectionB = null) {
  if (!k) return [];
  const list = [];
  if (k.ipAdresi) {
    const geo = ipGeoBilgisiBul(k.ipAdresi, sectionB);
    list.push({
      idx: 0,
      ip: k.ipAdresi,
      port: k.ipPort || "",
      turTr: loginTurTr(k.ipTurTr || "Oturum Açma"),
      tarihTsi: k.ipTarihTsi || "",
      isLogin: true,
      geo,
      yurtDisi: !!geo?.yurtDisi,
      rozetMetin: geo?.rozetMetin || ""
    });
  }
  if (k.digerIpler && k.digerIpler.length > 0) {
    const baseIdx = k.ipAdresi ? 1 : 0;
    k.digerIpler.forEach((d, i) => {
      const geo = ipGeoBilgisiBul(d.ip, sectionB);
      list.push({
        idx: baseIdx + i,
        ip: d.ip,
        port: d.port || "",
        turTr: loginTurTr(d.turTr || "Diğer"),
        tarihTsi: d.tarihTsi || "",
        isLogin: false,
        digerIdx: i,
        geo,
        yurtDisi: !!geo?.yurtDisi,
        rozetMetin: geo?.rozetMetin || ""
      });
    });
  }
  return list;
}

function sahisKapaliGrupIdleri(kapaliSet, bolumId, ipSayisi = 0) {
  if (!kapaliSet || !bolumId) return [];
  const list = [];
  if (kapaliSet.has(`${bolumId}:konum`)) list.push("konum");
  if (kapaliSet.has(`${bolumId}:ekbilgi`)) list.push("ekbilgi");
  if (kapaliSet.has(`${bolumId}:ip`)) {
    list.push("ip");
  } else {
    for (let i = 0; i < ipSayisi; i++) {
      if (kapaliSet.has(`${bolumId}:ip-${i}`)) {
        list.push(`ip-${i}`);
      }
    }
  }
  return list;
}

// Kapatılan grupların ve tekil IP'lerin Türkçe veri alanlarını filtreler
function sahisGrupFiltrele(k, kapaliSet, bolumId) {
  if (!k) return k;
  const c = { ...k };
  if (!kapaliSet || !bolumId) return c;

  const allIpOff = kapaliSet.has(`${bolumId}:ip`);
  if (allIpOff) {
    c.ipAdresi = ""; c.ipTurTr = ""; c.ipPort = ""; c.ipTarihTsi = ""; c.digerIpler = [];
  } else {
    if (k.ipAdresi && kapaliSet.has(`${bolumId}:ip-0`)) {
      c.ipAdresi = ""; c.ipTurTr = ""; c.ipPort = ""; c.ipTarihTsi = "";
    }
    if (c.digerIpler && c.digerIpler.length > 0) {
      const baseIdx = k.ipAdresi ? 1 : 0;
      c.digerIpler = c.digerIpler.filter((_, i) => !kapaliSet.has(`${bolumId}:ip-${baseIdx + i}`));
    }
  }

  if (kapaliSet.has(`${bolumId}:konum`)) {
    c.tahminiKonum = "";
  }
  if (kapaliSet.has(`${bolumId}:ekbilgi`)) {
    c.cihazlar = []; c.cihazlarDetay = []; c.ekBilgiler = ""; c.sonKonumBilgisi = ""; c.hesapOlaylari = [];
  }
  return c;
}

// PDF sayfasındaki sol sütun etiketlerini (IP Address / Estimated Location / Additional Information ...) bulur
function sahisEtiketleriCikar(items, ustY, altY, ipOffset = 0) {
  // 1. Önce bu aralıktaki tüm sol sütun etiket adaylarını topla ve canvasY'ye göre (yukarıdan aşağıya) sırala!
  const adaylar = (items || [])
    .filter((it) => it && it.pdfX <= 150 && it.canvasY >= ustY && it.canvasY < altY && it.text)
    .sort((a, b) => a.canvasY - b.canvasY);

  // 2. Aynı satırdaki (±5px) mükerrer metin parçalarını birleştir/ele
  const siraliAdaylar = [];
  for (const it of adaylar) {
    const son = siraliAdaylar[siraliAdaylar.length - 1];
    if (son && Math.abs(son.canvasY - it.canvasY) < 5) {
      son.text = (son.text + " " + it.text).trim();
      continue;
    }
    siraliAdaylar.push({ ...it });
  }

  // 3. Kesin olarak Y koordinatına göre yukarıdan aşağıya sıralı listede grup ve IP indekslerini belirle
  const sonuc = [];
  let ipC = 0;
  for (const it of siraliAdaylar) {
    let grup = null;
    let grupTuru = null;
    if (/^IP\s+Address\s*:?\s*$/i.test(it.text)) {
      grup = `ip-${ipOffset + ipC}`;
      grupTuru = "ip";
      ipC++;
    } else if (/^Estimated\s+Location\s*:?\s*$/i.test(it.text)) {
      grup = "konum";
      grupTuru = "konum";
    } else if (/^(?:Additional\s+Information|Last\s+Location)\s*:?\s*$/i.test(it.text)) {
      grup = "ekbilgi";
      grupTuru = "ekbilgi";
    } else if (!/^(Name|Phone|Mobile|Date\s+of\s+Birth|Approximate\s+Age|Email|Screen|ESP\s+User\s+ID|ESP\s+Group|Prior\s+CT|User\s+ID|Profile\s+Bio|Profile\s+URL)\b/i.test(it.text)) {
      continue;
    }
    sonuc.push({ grup, grupTuru, y: it.canvasY });
  }
  return sonuc;
}

// Etiket konumlarından, resim içindeki satır grubu bantlarını (y0..y1; y1=null → resim sonuna kadar) üretir
function sahisBantlariOlustur(etiketler, ustY, offsetY = 0) {
  const ROW_UP = 14; // etiket taban çizgisinin üstünden satır başlangıcına pay (px)
  const bantlar = [];
  etiketler.forEach((e, i) => {
    if (!e.grup) return;
    const y0 = offsetY + Math.max(0, e.y - ustY - ROW_UP);
    const nxt = etiketler[i + 1];
    const y1 = nxt ? offsetY + Math.max(0, nxt.y - ustY - ROW_UP) : null;
    bantlar.push({ grup: e.grup, grupTuru: e.grupTuru || (e.grup && e.grup.startsWith("ip") ? "ip" : e.grup), y0, y1 });
  });
  return bantlar;
}

// Bir sonraki sayfaya taşan şahıs alıntısı için bantları günceller
function sahisBantDevamiEkle(bantlar, etiketler, tCont, offset) {
  if (!bantlar || !etiketler || etiketler.length === 0) return;
  const ilkY = offset + Math.max(0, etiketler[0].y - tCont - 14);
  const son = bantlar[bantlar.length - 1];
  if (son && son.y1 === null) son.y1 = ilkY;
  sahisBantlariOlustur(etiketler, tCont, offset).forEach((b) => bantlar.push(b));
}

// getSahisCropImg ile aynı seçim mantığıyla ilgili resmin bant listesini döndürür
function getSahisBantlar(k, bolumler) {
  const b = bolumler?.sahisBantlari;
  if (!b || k?.cropImg) return null;
  const isSus = k?.tur === "suspect" || /Şüpheli|suspect/i.test(k?.rol || "") || /Şüpheli|suspect/i.test(k?.baslikTr || "");
  const isRec = k?.tur === "recipient" || /Alıcı|recipient/i.test(k?.rol || "") || /Alıcı|recipient/i.test(k?.baslikTr || "");
  const isRep = k?.tur === "reporter" || /Bildiren|reporter/i.test(k?.rol || "") || /Bildiren|reporter/i.test(k?.baslikTr || "");
  const rIdx = Number.isInteger(k?.idxInRole) ? k.idxInRole : 0;
  if (isSus) return b.suspects?.[bolumler?.suspects?.[rIdx] ? rIdx : 0] || null;
  if (isRec) {
    if (bolumler?.recipients?.[rIdx]) return b.recipients?.[rIdx] || null;
    return b.childVictims?.[bolumler?.childVictims?.[rIdx] ? rIdx : 0] || null;
  }
  if (isRep) return b.reporters?.[bolumler?.reporters?.[rIdx] ? rIdx : 0] || null;
  return b.childVictims?.[bolumler?.childVictims?.[rIdx] ? rIdx : 0] || null;
}

const _sahisKirpCache = new Map();

// Kapatılan grupların bantlarını resimden keser, kalan parçaları alt alta birleştirir
async function sahisResminiKirp(src, bantlar, kapaliGruplar) {
  if (!src || !bantlar || bantlar.length === 0 || !kapaliGruplar || kapaliGruplar.length === 0) return src;
  const cikar = bantlar.filter((b) => kapaliGruplar.includes(b.grup) || (b.grupTuru === "ip" && kapaliGruplar.includes("ip")));
  if (cikar.length === 0) return src;
  const anahtar = src.length + ":" + src.slice(-48) + "|" + JSON.stringify(cikar);
  if (_sahisKirpCache.has(anahtar)) return _sahisKirpCache.get(anahtar);
  try {
    const img = await new Promise((res, rej) => { const im = new Image(); im.onload = () => res(im); im.onerror = rej; im.src = src; });
    const H = img.naturalHeight, W = img.naturalWidth;
    const araliklar = cikar
      .map((b) => [Math.max(0, Math.round(b.y0)), Math.min(H, Math.round(b.y1 === null ? H : b.y1))])
      .filter((a) => a[1] > a[0])
      .sort((a, b) => a[0] - b[0]);
    const birlesik = [];
    for (const a of araliklar) {
      const s = birlesik[birlesik.length - 1];
      if (s && a[0] <= s[1]) s[1] = Math.max(s[1], a[1]); else birlesik.push([a[0], a[1]]);
    }
    const kalan = [];
    let imlec = 0;
    for (const a of birlesik) { if (a[0] > imlec) kalan.push([imlec, a[0]]); imlec = a[1]; }
    if (imlec < H) kalan.push([imlec, H]);
    const toplamH = kalan.reduce((s, a) => s + (a[1] - a[0]), 0);
    if (toplamH <= 0) return src;
    const c = document.createElement("canvas");
    c.width = W; c.height = toplamH;
    const ctx = c.getContext("2d");
    ctx.fillStyle = "#fff";
    ctx.fillRect(0, 0, W, toplamH);
    let y = 0;
    for (const [a, b] of kalan) { ctx.drawImage(img, 0, a, W, b - a, 0, y, W, b - a); y += b - a; }
    const trimmed = trimCanvasBottom(c, 8);
    const sonuc = trimmed.toDataURL("image/png");
    _sahisKirpCache.set(anahtar, sonuc);
    return sonuc;
  } catch (_) {
    return src;
  }
}

function useSahisResmi(src, bantlar, kapaliGruplar) {
  const anahtar = (kapaliGruplar || []).join(",");
  const [sonuc, setSonuc] = React.useState(src);
  React.useEffect(() => {
    let iptal = false;
    if (!anahtar || !bantlar) { setSonuc(src); return undefined; }
    sahisResminiKirp(src, bantlar, anahtar.split(",")).then((r) => { if (!iptal) setSonuc(r); }).catch(() => { if (!iptal) setSonuc(src); });
    return () => { iptal = true; };
  }, [src, bantlar, anahtar]);
  return (!anahtar || !bantlar) ? src : sonuc;
}

function BolumKapsayici({ bolumId, kirmiziBaslik, imgSrc, children, bantlar, grupSecenekleri, ipListesi }) {
  const bImg  = "1.5pt solid #000";  // PDF görüntü çerçevesi – tam görünür
  const bTr   = "1pt solid #000";    // Türkçe çeviri çerçevesi
  const secim = React.useContext(BolumSecimContext);
  const [ipPanelAcik, setIpPanelAcik] = useState(false);
  const [bolumMatbuAcik, setBolumMatbuAcik] = useState(false);
  const wordaDahil = !bolumId || !secim || !secim.kapali.has(bolumId);
  const ips = ipListesi || [];
  const kapaliGruplar = sahisKapaliGrupIdleri(secim?.kapali, bolumId, ips.length);
  const gosterilenImg = useSahisResmi(imgSrc, bantlar, kapaliGruplar);

  // IP durum hesapları
  const ipKapaliMi = (idx) => secim?.kapali?.has(`${bolumId}:ip`) || secim?.kapali?.has(`${bolumId}:ip-${idx}`);
  const seciliIpSayisi = ips.filter((x) => !ipKapaliMi(x.idx)).length;
  const tumIplerSecili = ips.length > 0 && seciliIpSayisi === ips.length;

  const toggleTumIpler = () => {
    if (!secim) return;
    if (seciliIpSayisi > 0) {
      // Hepsini kapat
      secim.toggle(`${bolumId}:ip`);
    } else {
      // Hepsini aç: hem toplu ip hem tekil ip-* temizlenir
      ips.forEach((x) => {
        if (secim.kapali.has(`${bolumId}:ip-${x.idx}`)) secim.toggle(`${bolumId}:ip-${x.idx}`);
      });
      if (secim.kapali.has(`${bolumId}:ip`)) secim.toggle(`${bolumId}:ip`);
    }
  };

  const toggleTekIp = (idx) => {
    if (!secim) return;
    const anaKapali = secim.kapali.has(`${bolumId}:ip`);
    if (anaKapali) {
      // Ana IP kapalıydı; ana anahtarı kaldırıp diğer tüm IP'leri tekil kapalı yap, tıklananı aç
      secim.toggle(`${bolumId}:ip`);
      ips.forEach((x) => {
        if (x.idx !== idx && !secim.kapali.has(`${bolumId}:ip-${x.idx}`)) {
          secim.toggle(`${bolumId}:ip-${x.idx}`);
        }
      });
    } else {
      secim.toggle(`${bolumId}:ip-${idx}`);
    }
  };

  const sadeceLoginIpSec = () => {
    if (!secim) return;
    if (secim.topluGuncelle) {
      const cikar = [`${bolumId}:ip`];
      const ekle = [];
      ips.forEach((x) => {
        const kKey = `${bolumId}:ip-${x.idx}`;
        if (x.isLogin) cikar.push(kKey);
        else ekle.push(kKey);
      });
      secim.topluGuncelle(ekle, cikar);
      return;
    }
    if (secim.kapali.has(`${bolumId}:ip`)) secim.toggle(`${bolumId}:ip`);
    ips.forEach((x) => {
      const kKey = `${bolumId}:ip-${x.idx}`;
      if (x.isLogin) {
        if (secim.kapali.has(kKey)) secim.toggle(kKey);
      } else {
        if (!secim.kapali.has(kKey)) secim.toggle(kKey);
      }
    });
  };

  const sadeceTrIpleriSec = () => {
    if (!secim) return;
    const cikar = [`${bolumId}:ip`];
    const ekle = [];
    ips.forEach((x) => {
      const kKey = `${bolumId}:ip-${x.idx}`;
      if (!x.yurtDisi) cikar.push(kKey);
      else ekle.push(kKey);
    });
    if (secim.topluGuncelle) {
      secim.topluGuncelle(ekle, cikar);
    }
  };

  const miniBtn = {
    fontSize: "11px", padding: "2px 8px", borderRadius: "4px", border: "1px solid #cbd5e1",
    background: "#fff", cursor: "pointer", fontWeight: 600
  };

  return (
    <div data-bolum-id={bolumId || undefined} style={{ marginBottom: "22px", opacity: wordaDahil ? 1 : 0.45 }}>
      {bolumId && secim && (
        <div style={{ display: "flex", justifyContent: "flex-end", alignItems: "center", gap: "6px", marginBottom: "3px" }}>
          {wordaDahil && !String(bolumId).startsWith("ufFile-") && secim.setRaporBolumEki && (
            <button
              type="button"
              onClick={() => setBolumMatbuAcik((v) => !v)}
              title="Bu bölümün altına matbu değerlendirme paragrafı ekle veya düzenle"
              style={{
                fontSize: "11px",
                fontFamily: "Segoe UI, Arial, sans-serif",
                padding: "1px 8px",
                borderRadius: "4px",
                border: "1px solid #bfdbfe",
                background: "#eff6ff",
                color: "#1d4ed8",
                fontWeight: 600,
                cursor: "pointer"
              }}
            >
              📝 Matbu Yazı Ekle
            </button>
          )}
          <label style={{
            display: "inline-flex", alignItems: "center", gap: "5px", cursor: "pointer", whiteSpace: "nowrap", width: "auto", flex: "none",
            fontSize: "11px", fontFamily: "Segoe UI, Arial, sans-serif", userSelect: "none",
            color: wordaDahil ? "#15803d" : "#6b7280", fontWeight: 600,
            background: wordaDahil ? "#f0fdf4" : "#f3f4f6", border: "1px solid " + (wordaDahil ? "#86efac" : "#d1d5db"),
            borderRadius: "4px", padding: "1px 8px"
          }}>
            <input type="checkbox" checked={wordaDahil} onChange={() => secim.toggle(bolumId)} style={{ cursor: "pointer", margin: 0 }} />
            Word raporuna ekle
          </label>
        </div>
      )}
      {bolumId && secim && wordaDahil && grupSecenekleri && grupSecenekleri.length > 0 && (
        <div style={{ display: "flex", flexWrap: "wrap", justifyContent: "flex-end", alignItems: "center", gap: "10px", marginBottom: "4px", fontFamily: "Segoe UI, Arial, sans-serif", fontSize: "11px", color: "#374151" }}>
          <span style={{ fontWeight: 600, whiteSpace: "nowrap" }}>Raporda göster:</span>
          {grupSecenekleri.map((g) => {
            if (g.id === "ip") {
              return (
                <span key="ip" style={{ display: "inline-flex", alignItems: "center", gap: "4px" }}>
                  <label style={{ display: "inline-flex", alignItems: "center", gap: "4px", cursor: "pointer", whiteSpace: "nowrap", width: "auto", flex: "none", userSelect: "none" }}>
                    <input type="checkbox" checked={seciliIpSayisi > 0} onChange={toggleTumIpler} style={{ cursor: "pointer", margin: 0 }} />
                    {ips.length > 1 ? `IP Adresleri (${seciliIpSayisi}/${ips.length})` : "IP Adresi"}
                  </label>
                  {ips.length === 1 && ips[0]?.rozetMetin && (
                    <span style={{
                      fontSize: "10px", padding: "1px 6px", borderRadius: "4px", fontWeight: 600,
                      background: ips[0].yurtDisi ? "#fef2f2" : "#eff6ff",
                      color: ips[0].yurtDisi ? "#dc2626" : "#1d4ed8",
                      border: "1px solid " + (ips[0].yurtDisi ? "#fecaca" : "#bfdbfe"),
                    }}>
                      {ips[0].rozetMetin}
                    </span>
                  )}
                  {ips.length > 1 && (
                    <button
                      type="button"
                      onClick={() => setIpPanelAcik(!ipPanelAcik)}
                      title="IP adreslerini tek tek seç"
                      style={{
                        fontSize: "10.5px", padding: "1px 6px", borderRadius: "4px",
                        border: "1px solid " + (ipPanelAcik ? "#2563eb" : "#93c5fd"),
                        background: ipPanelAcik ? "#dbeafe" : "#eff6ff",
                        color: "#1d4ed8", cursor: "pointer", fontWeight: 600
                      }}
                    >
                      ⚙️ Tek Tek Seç {ipPanelAcik ? "▲" : "▼"}
                    </button>
                  )}
                </span>
              );
            }
            return (
              <label key={g.id} style={{ display: "inline-flex", alignItems: "center", gap: "4px", cursor: "pointer", whiteSpace: "nowrap", width: "auto", flex: "none", userSelect: "none" }}>
                <input type="checkbox" checked={!secim.kapali.has(`${bolumId}:${g.id}`)} onChange={() => secim.toggle(`${bolumId}:${g.id}`)} style={{ cursor: "pointer", margin: 0 }} />
                {g.etiket}
              </label>
            );
          })}
        </div>
      )}
      {bolumId && secim && wordaDahil && ips.length > 1 && ipPanelAcik && (
        <div style={{
          background: "#f8fafc", border: "1px solid #cbd5e1", borderRadius: "6px",
          padding: "8px 12px", marginBottom: "8px", fontFamily: "Segoe UI, Arial, sans-serif"
        }}>
          <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: "6px", flexWrap: "wrap", gap: "6px" }}>
            <strong style={{ fontSize: "11.5px", color: "#1e293b" }}>
              🌐 IP Adreslerini Tek Tek Belirle ({seciliIpSayisi} / {ips.length} Seçili):
            </strong>
            <div style={{ display: "flex", gap: "5px", flexWrap: "wrap" }}>
              <button type="button" onClick={toggleTumIpler} style={miniBtn}>
                {tumIplerSecili ? "✖ Tümünü Kaldır" : "✔ Tümünü Seç"}
              </button>
              {ips.some((x) => x.isLogin) && (
                <button
                  type="button"
                  onClick={sadeceLoginIpSec}
                  title="Yalnızca Oturum Açma anındaki IP'yi raporda tutar, diğerlerini çıkarır"
                  style={{ ...miniBtn, background: "#ecfdf5", borderColor: "#6ee7b7", color: "#065f46" }}
                >
                  🎯 Sadece Oturum Açma IP'sini Bırak
                </button>
              )}
              {ips.some((x) => x.yurtDisi) && ips.some((x) => !x.yurtDisi) && (
                <button
                  type="button"
                  onClick={sadeceTrIpleriSec}
                  title="Yurt dışı / VPN IP'lerini gizler, yalnızca Türkiye (TR) IP adreslerini raporda bırakır"
                  style={{ ...miniBtn, background: "#eff6ff", borderColor: "#93c5fd", color: "#1d4ed8" }}
                >
                  🇹🇷 Sadece Türkiye (TR) IP'lerini Bırak
                </button>
              )}
              <button type="button" onClick={() => setIpPanelAcik(false)} style={{ ...miniBtn, color: "#64748b" }}>
                ✕ Kapat
              </button>
            </div>
          </div>
          <div style={{ maxHeight: "220px", overflowY: "auto", display: "grid", gridTemplateColumns: "repeat(auto-fill, minmax(320px, 1fr))", gap: "4px" }}>
            {ips.map((item) => {
              const kapali = ipKapaliMi(item.idx);
              return (
                <label key={item.idx} style={{
                  display: "flex", alignItems: "center", gap: "6px", flexWrap: "wrap",
                  padding: "4px 7px",
                  background: !kapali ? (item.yurtDisi ? "#fffafa" : "#ffffff") : "#f1f5f9",
                  border: "1px solid " + (!kapali ? (item.yurtDisi ? "#fca5a5" : "#86efac") : "#e2e8f0"),
                  borderRadius: "4px", fontSize: "11px", cursor: "pointer",
                  opacity: !kapali ? 1 : 0.6, userSelect: "none"
                }}>
                  <input
                    type="checkbox"
                    checked={!kapali}
                    onChange={() => toggleTekIp(item.idx)}
                    style={{ margin: 0, cursor: "pointer" }}
                  />
                  <strong style={{ minWidth: "85px", color: "#0f172a", fontFamily: "monospace" }}>{item.ip}</strong>
                  <span style={{ fontSize: "10.5px", color: item.isLogin ? "#15803d" : "#64748b", fontWeight: item.isLogin ? 700 : 400 }}>
                    {item.isLogin ? "🔑 " + item.turTr : item.turTr}
                  </span>
                  {item.rozetMetin && (
                    <span style={{
                      fontSize: "10px", padding: "1px 5px", borderRadius: "3px", fontWeight: 600,
                      background: item.yurtDisi ? "#fef2f2" : "#eff6ff",
                      color: item.yurtDisi ? "#dc2626" : "#1d4ed8",
                      border: "1px solid " + (item.yurtDisi ? "#fecaca" : "#bfdbfe"),
                    }}>
                      {item.rozetMetin}
                    </span>
                  )}
                  {item.tarihTsi && (
                    <span style={{ fontSize: "10px", color: "#6b7280", marginLeft: "auto" }}>
                      {item.tarihTsi}
                    </span>
                  )}
                </label>
              );
            })}
          </div>
        </div>
      )}
      {/* 1. Kırmızı Başlık (İlk sayfa hariç her bölümün başında belirgin kırmızı başlık) */}
      {kirmiziBaslik && (
        <div style={{
          color: "#CC0000",
          fontSize: "14px",
          fontWeight: "bold",
          borderBottom: "2px solid #CC0000",
          paddingBottom: "3px",
          marginBottom: "6px",
          letterSpacing: "0.3px",
          textTransform: "uppercase",
          textAlign: "center"
        }}>
          {kirmiziBaslik}
        </div>
      )}
      {/* 2. Ekran Alıntısı (İngilizce Orijinal Görüntü) */}
      {imgSrc && (
        <div style={{ border: bImg, display: "block", lineHeight: 0, marginBottom: "4px" }}>
          <img src={gosterilenImg} alt={kirmiziBaslik || "PDF bölümü"} style={{ width: "100%", display: "block" }} />
        </div>
      )}
      {/* 3. OCR Okunmuş Gibi Birebir Türkçe Karşılığı */}
      <div style={{
        border: bTr,
        padding: "8px 14px",
        fontSize: "12px",
        lineHeight: "1.4",
        fontFamily: "Times New Roman, serif",
        color: "#000",
        background: "#fff"
      }}>
        {children}
      </div>
      {bolumId && secim && !String(bolumId).startsWith("ufFile-") && (() => {
        const bolumParagraflari = bolumAltMatbuParagraflariGetir(
          bolumId,
          secim.aktifFormat,
          secim.veri,
          secim.kdmBilgi,
          secim.raporBolumEkleri
        );
        return (
          <>
            {bolumMatbuAcik && secim.setRaporBolumEki && (
              <div
                style={{
                  marginTop: 8,
                  padding: 10,
                  background: "#f8fafc",
                  border: "1px solid #93c5fd",
                  borderRadius: 6,
                  fontFamily: "Segoe UI, Arial, sans-serif"
                }}
              >
                <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 6 }}>
                  <strong style={{ fontSize: 11.5, color: "#1e3a8a" }}>
                    📝 Bu Bölümün Altına Eklenecek Matbu Değerlendirme Yazısı (Her satır ayrı paragraftır):
                  </strong>
                  <div style={{ display: "flex", gap: 6 }}>
                    {secim.raporBolumEkleri?.[bolumId] !== undefined && (
                      <button
                        type="button"
                        onClick={() => {
                          secim.setRaporBolumEki(bolumId, undefined);
                          setBolumMatbuAcik(false);
                        }}
                        style={{ fontSize: 11, padding: "2px 8px", borderRadius: 4, border: "1px solid #fca5a5", background: "#fef2f2", color: "#dc2626", cursor: "pointer" }}
                      >
                        Temizle / Şablona Dön
                      </button>
                    )}
                    <button
                      type="button"
                      onClick={() => setBolumMatbuAcik(false)}
                      style={{ fontSize: 11, padding: "2px 8px", borderRadius: 4, border: "1px solid #cbd5e1", background: "#fff", cursor: "pointer" }}
                    >
                      Tamam
                    </button>
                  </div>
                </div>
                <textarea
                  rows={6}
                  placeholder="Bu bölümün altına eklenecek değerlendirme metnini yazın..."
                  defaultValue={bolumParagraflari.join("\n")}
                  onBlur={(e) => {
                    const satirlar = e.target.value
                      .split("\n")
                      .map((x) => x.trim())
                      .filter(Boolean);
                    secim.setRaporBolumEki(bolumId, satirlar);
                  }}
                  style={{
                    width: "100%",
                    minHeight: 150,
                    boxSizing: "border-box",
                    padding: "10px 12px",
                    borderRadius: 6,
                    border: "1px solid #94a3b8",
                    fontFamily: "Times New Roman, serif",
                    fontSize: "12pt",
                    lineHeight: 1.55,
                    resize: "vertical"
                  }}
                />
              </div>
            )}
            {bolumParagraflari.length > 0 && (
              <div
                contentEditable={Boolean(secim.setRaporBolumEki)}
                suppressContentEditableWarning
                spellCheck={false}
                title="Düzenlemek için tıklayın"
                onBlur={(e) => {
                  if (!secim.setRaporBolumEki) return;
                  const yeni = e.currentTarget.innerText
                    .split("\n")
                    .map((x) => x.trim())
                    .filter(Boolean);
                  secim.setRaporBolumEki(bolumId, yeni);
                }}
                style={{
                  marginTop: "10px",
                  marginBottom: "6px",
                  fontFamily: "Times New Roman, serif",
                  fontSize: "12pt",
                  lineHeight: "1.4",
                  outline: "none",
                  cursor: secim.setRaporBolumEki ? "text" : "default"
                }}
              >
                {bolumParagraflari.map((bp, bpIdx) => (
                  <p
                    key={bpIdx}
                    style={{
                      margin: "0 0 4px 0",
                      textIndent: "1.25cm",
                      textAlign: "justify",
                      color: "#000"
                    }}
                  >
                    {metinBicimParcalari(bp).map((seg, sIdx) =>
                      seg.bold ? (
                        <strong key={sIdx}>{seg.text}</strong>
                      ) : seg.italic ? (
                        <em key={sIdx}>{seg.text}</em>
                      ) : (
                        <React.Fragment key={sIdx}>{seg.text}</React.Fragment>
                      )
                    )}
                  </p>
                ))}
              </div>
            )}
          </>
        );
      })()}
    </div>
  );
}

function getSahisCropImg(k, bolumler) {
  if (k?.cropImg) return k.cropImg;
  const isSus = k?.tur === "suspect" || /Şüpheli|suspect/i.test(k?.rol || "") || /Şüpheli|suspect/i.test(k?.baslikTr || "");
  const isRec = k?.tur === "recipient" || /Alıcı|recipient/i.test(k?.rol || "") || /Alıcı|recipient/i.test(k?.baslikTr || "");
  const isRep = k?.tur === "reporter" || /Bildiren|reporter/i.test(k?.rol || "") || /Bildiren|reporter/i.test(k?.baslikTr || "");
  const rIdx = Number.isInteger(k?.idxInRole) ? k.idxInRole : 0;

  if (isSus) {
    return bolumler?.suspects?.[rIdx] || bolumler?.suspects?.[0] || null;
  }
  if (isRec) {
    return bolumler?.recipients?.[rIdx] || bolumler?.childVictims?.[rIdx] || bolumler?.childVictims?.[0] || null;
  }
  if (isRep) {
    return bolumler?.reporters?.[rIdx] || bolumler?.reporters?.[0] || null;
  }
  return bolumler?.childVictims?.[rIdx] || bolumler?.childVictims?.[0] || null;
}

// Şahıs bölümleri kırmızı başlığı: Yalnızca Türkçe — İngilizce rol adı (kullanıcı/URL/isim eklenmez)
function getSahisKirmiziBaslik(k, fallbackRol = "Şahıs", fallbackIdx = 0) {
  if (!k) return "ŞAHIS — PERSON";
  if (k.baslikTr) {
    return k.baslikTr
      .replace(/\s*\(\s*recipient\s*\)\s*/i, " ")
      .replace(/\s*\(\s*reporter\s*\)\s*/i, " ")
      .replace(/\s*\(\s*person\s+of\s+interest\s*\)\s*/i, " ")
      .replace(/\s+—\s+/i, " — ")
      .trim()
      .toUpperCase();
  }
  const rol = (k.rol || k.tur || fallbackRol || "").toLowerCase();
  const noStr = Number.isInteger(fallbackIdx) && fallbackIdx > 0 ? ` (#${fallbackIdx + 1})` : "";
  if (rol.includes("victim") || rol.includes("mağdur") || rol.includes("magdur")) {
    return `ÇOCUK MAĞDUR${noStr} — CHILD VICTIM`;
  }
  if (rol.includes("recipient") || rol.includes("alıcı") || rol.includes("alici")) {
    return `ALICI${noStr} — RECIPIENT`;
  }
  if (rol.includes("reporter") || rol.includes("bildiren")) {
    return `BİLDİREN KİŞİ${noStr} — REPORTER`;
  }
  if (rol.includes("interest") || rol.includes("ilgili")) {
    return `İLGİLİ ŞAHIS${noStr} — PERSON OF INTEREST`;
  }
  return `ŞÜPHELİ${noStr} — SUSPECT`;
}

function hesapOlayiTr(olay) {
  if (!olay) return "Hesap Hareketi";
  return String(olay)
    .replace(/PhoneNumberChangeEvent/gi, "Telefon Numarası Değişikliği")
    .replace(/EmailAddEvent/gi, "E-posta Adresi Ekleme")
    .replace(/DeviceAddedEvent/gi, "Cihaz Ekleme")
    .replace(/PasswordChangeEvent/gi, "Şifre Değişikliği")
    .replace(/AccountCreationEvent/gi, "Hesap Oluşturma")
    .replace(/LoginEvent/gi, "Oturum Açma");
}

function googleDeviceInfoBloklariniCevir(metin) {
  if (!/Device\s+Information:/i.test(metin)) return metin;

  const parcalar = String(metin).split(/(?=Device\s+Information:\s*)/i);
  const cihazSayisi = parcalar.filter((p) => /^Device\s+Information:/i.test(p.trim())).length;
  let cihazSira = 0;

  return parcalar
    .map((parca) => {
      const ham = parca.trim();
      if (!/^Device\s+Information:/i.test(ham)) return ham;
      cihazSira++;
      const baslik = cihazSayisi > 1 ? `Cihaz Bilgisi #${cihazSira}:` : "Cihaz Bilgisi:";
      let govde = ham.replace(/^Device\s+Information:\s*/i, "").trim();

      // Google cihaz alt alan etiketlerini satır satır kurumsal Türkçeye çevir
      govde = govde
        .replace(/\s*(?=(?:Device\s+ID|Android\s+ID|Hardware\s+ID|IMEI|MEID|Serial\s+Number|Model|Manufacturer|Brand|Product|Device\s+Type|OS\s+Version|OS|Carrier|Previous\s+Check-?in\s+Time|First\s+Check-?in\s+Time|Last\s+Check-?in\s+Time|Check-?in\s+Time|Last\s+Check-?in\s+IP|Check-?in\s+IP|Registration\s+Time|Time\s*Zone|Locale|User\s+Agent)\s*:)/gi, "\n")
        .replace(/^Device\s+ID\s*:\s*/gim, "Cihaz Kimliği (Device ID): ")
        .replace(/^Android\s+ID\s*:\s*/gim, "Android Kimliği (Android ID): ")
        .replace(/^Hardware\s+ID\s*:\s*/gim, "Donanım Kimliği (Hardware ID): ")
        .replace(/^Serial\s+Number\s*:\s*/gim, "Seri Numarası: ")
        .replace(/^Model\s*:\s*/gim, "Model: ")
        .replace(/^Manufacturer\s*:\s*/gim, "Üretici: ")
        .replace(/^Brand\s*:\s*/gim, "Marka: ")
        .replace(/^Product\s*:\s*/gim, "Ürün: ")
        .replace(/^Device\s+Type\s*:\s*/gim, "Cihaz Türü: ")
        .replace(/^OS\s+Version\s*:\s*/gim, "İşletim Sistemi Sürümü: ")
        .replace(/^OS\s*:\s*/gim, "İşletim Sistemi: ")
        .replace(/^Carrier\s*:\s*/gim, "Operatör / Taşıyıcı: ")
        .replace(/^Last\s+Check-?in\s+IP\s*:\s*/gim, "Son Kontrol (Check-in) IP Adresi: ")
        .replace(/^Check-?in\s+IP\s*:\s*/gim, "Kontrol (Check-in) IP Adresi: ")
        .replace(/^Previous\s+Check-?in\s+Time\s*:\s*/gim, "Önceki Kontrol Zamanı: ")
        .replace(/^First\s+Check-?in\s+Time\s*:\s*/gim, "İlk Kontrol Zamanı: ")
        .replace(/^Last\s+Check-?in\s+Time\s*:\s*/gim, "Son Kontrol Zamanı: ")
        .replace(/^Check-?in\s+Time\s*:\s*/gim, "Kontrol Zamanı: ")
        .replace(/^Registration\s+Time\s*:\s*/gim, "Kayıt Zamanı: ")
        .replace(/^Time\s*Zone\s*:\s*/gim, "Zaman Dilimi: ")
        .replace(/^Locale\s*:\s*/gim, "Dil / Bölge: ")
        .replace(/^User\s+Agent\s*:\s*/gim, "Kullanıcı Aracısı (User Agent): ")
        .replace(/\n{2,}/g, "\n")
        .trim();

      return `${baslik}\n${govde}`;
    })
    .filter(Boolean)
    .join("\n\n");
}

function ekBilgilerTr(str) {
  if (!str) return "";
  let s = utcToTsi(String(str))
    .replace(/\bEmail:\s*/gi, "E-posta: ")
    .replace(/\(Not Verified\)/gi, "(Doğrulanmamış)")
    .replace(/\(Verified\)/gi, "(Doğrulanmış)")
    .replace(/IP\s+address\s+data\s+identified\s+as\s+["“”'’]?other["“”'’]?\s+may\s+be\s+associated\s+with\s+one\s+of\s+several\s+sources,\s*including\s+logout\s+or\s+app\s+authentication\s+events\.?\s*/gi,
      "\"Diğer\" (\"other\") olarak tanımlanan IP adresi verileri; oturum kapatma (çıkış yapma) veya uygulama kimlik doğrulama olayları da dahil olmak üzere çeşitli kaynaklardan biriyle ilişkili olabilir.\n")
    .replace(/IP\s+address\s+data\s+identified\s+as\s+["“”'’]?other["“”'’]?\s+specifies\s+the\s+IP\s+address\s+corresponding\s+to\s+the\s+user['’]?s\s+most\s+recent\s+activity\s+on\s+our\s+platform\.\s*In\s+most\s+cases,\s*our\s+platform\s+does\s+not\s+distinguish\s+the\s+type\s+of\s+a\s+given\s+activity\s*\(e\.g\.,\s*login,\s*upload,\s*etc\.\),\s*and\s+only\s+logs\s+the\s+IP\s+address\s+associated\s+with\s+the\s+user['’]?s\s+latest\s+activity\.?\s*/gi,
      "Platformumuzda \"diğer\" (\"other\") olarak tanımlanan IP adresi verileri, kullanıcının platformdaki en son etkinliğine karşılık gelen IP adresini ifade eder. Çoğu durumda platformumuz belirli bir etkinliğin türünü (örneğin giriş yapma, içerik yükleme vb.) ayırt etmemekte ve yalnızca kullanıcının son etkinliğiyle ilişkili IP adresini kaydetmektedir.\n")
    .replace(/The\s+account\s+identifier\s+provided\s+is\s+a\s+["“”'’]?username["“”'’]?\s*,?\s*which\s+should\s+be\s+provided\s+when\s+seeking\s+data\.?\s*/gi,
      "Sağlanan hesap tanımlayıcısı bir \"kullanıcı adı\"dır (\"username\") ve veri talep edilirken bu bilginin belirtilmesi gerekmektedir.\n")
    .replace(/The\s+account\s+identifier\s+provided\s+is\s+a\s+["“”'’]?username["“”'’]?\s*,?\s*which\s+is\s+self-selected\s+by\s+the\s+user\s+and\s+used\s+to\s+uniquely\s+identify\s+the\s+account\.\s*The\s+screen\s+name\s+is\s+the\s+name\s+that\s+appears\s+on\s+a\s+user['’]?s\s+profile,\s*which\s+does\s+not\s+need\s+to\s+be\s+unique\.?\s*/gi,
      "Sağlanan hesap tanımlayıcısı, kullanıcının kendi seçtiği ve hesabı benzersiz şekilde tanımlamak için kullanılan bir \"kullanıcı adı\"dır (\"username\"). Ekran adı, kullanıcının profilinde görünen addır ve benzersiz olması gerekmez.\n")
    .replace(/The\s+reported\s+account\s+has\s+no\s+email\s+address\s+available\.?/gi,
      "Bildirilen hesaba ait kayıtlı/mevcut bir e-posta adresi bulunmamaktadır.")
    .replace(/The\s+reported\s+account\s+has\s+no\s+(?:mobile\s+)?phone\s+number\s+available\.?/gi,
      "Bildirilen hesaba ait kayıtlı/mevcut bir telefon numarası bulunmamaktadır.")
    .replace(/The\s+reported\s+account\s+has\s+no\s+IP\s+address(?:es)?\s+available\.?/gi,
      "Bildirilen hesaba ait kayıtlı/mevcut bir IP adresi bulunmamaktadır.")
    .replace(/Activity\s+on\s+the\s+platform\s+indicates\s+that\s+the\s+user\s+is\s+a\s+minor,\s*despite\s+their\s+listed\s+age\s+being\s+an\s+adult\.?/gi,
      "Platformdaki etkinlikler, kayıtlı yaşı yetişkin olarak görünmesine rağmen kullanıcının reşit olmadığını (çocuk/küçük olduğunu) göstermektedir.")
    .replace(/Meta\s+uses\s+an\s+AI\s+["“”'’]?adult\s+classifier["“”'’]?\s+model[\s\S]*?generates\s+a\s+report\s+to\s+NCMEC\.?/gi,
      "Meta, bir kullanıcının yetişkin (18 yaş ve üzeri) mi yoksa genç/ergen (13–17 yaş) mi olduğunu belirlemeye yardımcı olmak amacıyla bir \"yetişkin sınıflandırıcı\" modeli kullanmaktadır. Bu model; profil bilgileri, hesap oluşturulma tarihi ve bir profilin diğer profiller ve içeriklerle olan etkileşimleri gibi sinyalleri dikkate alır. Bu sayede Meta, bir kullanıcının gerçek yaşının hizmetlere kaydolurken beyan ettiği yaştan (CyberTip raporunun \"Yaklaşık Yaşı\" alanında gösterilen) farklı olabileceği durumları tespit edebilmektedir. Meta, ABD Kanunları Başlık 18 Bölüm 2258A'da (Title 18 Section 2258A) sayılan yasal düzenlemelerden birinin açık bir ihlali olup olmadığını değerlendirirken bu modelden gelen sinyalleri kullanır ve açık bir ihlal tespit edildiğinde NCMEC'e rapor oluşturur.");

  s = googleDeviceInfoBloklariniCevir(s);
  return s.replace(/[ \t]*\n[ \t]*/g, "\n").replace(/\n{3,}/g, "\n\n").trim();
}

function KisiTr({ kisi, baslik }) {
  const et = {
    fontWeight: "bold",
    padding: "3px 8px 3px 0",
    background: "transparent",
    border: "none",
    verticalAlign: "top",
    width: "38%",
    color: "#000",
    fontFamily: "Times New Roman, serif",
    wordBreak: "break-word",
    overflowWrap: "break-word",
    boxSizing: "border-box"
  };
  const dg = {
    verticalAlign: "top",
    wordBreak: "break-word",
    overflowWrap: "break-word",
    padding: "3px 0 3px 8px",
    border: "none",
    color: "#000",
    fontFamily: "Times New Roman, serif",
    width: "62%",
    boxSizing: "border-box"
  };
  const hamBaslik = kisi.rol || (baslik || "Kişi").replace(/\s+Bilgileri$/i, "");
  const baslikMetin = hamBaslik
    .replace(/\s*\(\s*recipient\s*\)\s*/i, " ")
    .replace(/\s*\(\s*reporter\s*\)\s*/i, " ")
    .replace(/\s*\(\s*person\s+of\s+interest\s*\)\s*/i, " ")
    .replace(/\s+—\s+.*$/i, "")
    .trim();

  return (
    <div>
      <div style={{
        background: "#cccccc",
        color: "#cc0000",
        fontWeight: "bold",
        textAlign: "center",
        fontSize: "12px",
        padding: "4px 0",
        margin: "-8px -14px 8px -14px",
        fontFamily: "Times New Roman, serif",
      }}>
        {baslikMetin}
      </div>
      <table style={{ width: "100%", tableLayout: "fixed", borderCollapse: "collapse", fontSize: "11.5px", fontFamily: "Times New Roman, serif" }}>
        <colgroup>
          <col style={{ width: "38%" }} />
          <col style={{ width: "62%" }} />
        </colgroup>
        <tbody>
          {kisi.ad           && <tr><td style={et}>Adı:</td><td style={dg}>{kisi.ad}</td></tr>}
          {kisi.telefon      && <tr><td style={et}>Telefon:</td><td style={dg}>{kisi.telefon}</td></tr>}
          {kisi.dogumTarihiTr && <tr><td style={et}>Doğum Tarihi:</td><td style={dg}>{kisi.dogumTarihiTr}</td></tr>}
          {kisi.yaklasikYas  && <tr><td style={et}>Yaklaşık Yaşı:</td><td style={dg}>{kisi.yaklasikYas}</td></tr>}
          {kisi.eposta       && <tr><td style={et}>E-posta Adresi:</td><td style={dg}>{kisi.eposta}</td></tr>}
          {kisi.ekranAdi     && <tr><td style={et}>Ekran/Kullanıcı Adı:</td><td style={dg}>{kisi.ekranAdi}</td></tr>}
          {kisi.espId        && <tr><td style={et}>ESP Kullanıcı Kimliği:</td><td style={dg}>{kisi.espId}</td></tr>}
          {kisi.espGrupId    && (
            <tr>
              <td style={et}>
                <div>ESP Grup Tanımlayıcısı:</div>
                {kisi.espGrupAciklama && (
                  <div style={{ fontSize: "10.5px", fontWeight: "bold", color: "#000", marginTop: "1px", lineHeight: "1.25" }}>
                    ({kisi.espGrupAciklama})
                  </div>
                )}
              </td>
              <td style={dg}>{kisi.espGrupId}</td>
            </tr>
          )}
          {kisi.oncekiRaporlar && (
            <tr>
              <td style={et}>Önceki CyberTipline Raporları:</td>
              <td style={dg}>{kisi.oncekiRaporlar}</td>
            </tr>
          )}
          {kisi.profilBio    && <tr><td style={et}>Profil Biyografisi:</td><td style={dg}>{kisi.profilBio}</td></tr>}
          {kisi.profilUrl    && <tr><td style={et}>Profil URL:</td><td style={dg}>{kisi.profilUrl}</td></tr>}
          {kisi.ipAdresi     && (
            <tr>
              <td style={et}>IP Adresi:</td>
              <td style={dg}>
                <div>{kisi.ipAdresi}{kisi.ipTurTr ? ` (${loginTurTr(kisi.ipTurTr)})` : ""}</div>
                {kisi.ipPort && <div>Port: {kisi.ipPort}</div>}
                {kisi.ipTarihTsi && <div>{kisi.ipTarihTsi}</div>}
              </td>
            </tr>
          )}
          {kisi.digerIpler && kisi.digerIpler.length > 0 && kisi.digerIpler.map((ipObj, idx) => (
            <tr key={`dip_${idx}`}>
              <td style={et}>IP Adresi:</td>
              <td style={dg}>
                <div>{ipObj.ip}{ipObj.turTr ? ` (${loginTurTr(ipObj.turTr)})` : ""}</div>
                {ipObj.port && <div>Port: {ipObj.port}</div>}
                {ipObj.tarihTsi && <div>{ipObj.tarihTsi}</div>}
              </td>
            </tr>
          ))}
          {kisi.tahminiKonum && (
            <tr>
              <td style={et}>Tahmini Konum:</td>
              <td style={dg}>{tahminiKonumTr(kisi.tahminiKonum)}</td>
            </tr>
          )}
          {(kisi.ekBilgiler || kisi.sonKonumBilgisi || (kisi.hesapOlaylari && kisi.hesapOlaylari.length > 0) || (kisi.cihazlarDetay && kisi.cihazlarDetay.length > 0) || (kisi.cihazlar && kisi.cihazlar.length > 0)) && (
            <tr>
              <td style={et}>Ek Bilgiler:</td>
              <td style={dg}>
                {kisi.ekBilgiler && <div style={{ marginBottom: "4px", whiteSpace: "pre-line" }}>{ekBilgilerTr(kisi.ekBilgiler)}</div>}
                {kisi.sonKonumBilgisi && <div style={{ marginBottom: "6px", whiteSpace: "pre-line" }}>{kisi.sonKonumBilgisi}</div>}
                {kisi.hesapOlaylari && kisi.hesapOlaylari.length > 0 && (
                  <div style={{ marginBottom: "4px" }}>
                    {kisi.hesapOlaylari.map((ev, idx) => (
                      <div key={idx} style={{ marginBottom: "2px" }}>
                        {hesapOlayiTr(ev.olay)}{ev.zaman ? ` — ${utcToTsi(ev.zaman)}` : ""}
                      </div>
                    ))}
                  </div>
                )}
                {kisi.cihazlarDetay && kisi.cihazlarDetay.length > 0 ? (
                  <div>
                    {kisi.cihazlarDetay.map((c, idx) => (
                      <div key={idx} style={{ marginBottom: "6px" }}>
                        <div><strong>Cihaz #{idx + 1}:</strong> {c.manu ? c.manu.toUpperCase() + " " : ""}{c.type || "Cihaz"} {c.osVer ? `(${c.osType || "Android"} ${c.osVer})` : ""}</div>
                        {c.hardwareId && <div>Donanım Kimliği (Hardware ID): {c.hardwareId}</div>}
                        {c.androidId && <div>Android Kimliği (Android ID): {c.androidId}</div>}
                        {c.operator && <div>GSM Operatörü (FBCR): {c.operator}</div>}
                        {c.uygulama && <div>Kullanılan Uygulama: {c.uygulama}</div>}
                        {c.ilkGorulme && <div>İlk Görülme Zamanı: {c.ilkGorulme}</div>}
                        {c.sonGorulme && <div>Son Görülme Zamanı: {c.sonGorulme}</div>}
                        {c.active && (
                          <div>
                            Aktiflik / Cihaz Türü: {c.active === "true" ? "Aktif (Active)" : c.active}
                            {c.isTablet === "false" ? " • Akıllı Telefon (Tablet Değil)" : (c.isTablet === "true" ? " • Tablet" : "")}
                          </div>
                        )}
                        {c.userAgent && <div style={{ wordBreak: "break-all" }}>Kullanıcı Aracısı (User Agent): {c.userAgent}</div>}
                      </div>
                    ))}
                  </div>
                ) : kisi.cihazlar && kisi.cihazlar.length > 0 ? (
                  <div>
                    {kisi.cihazlar.map((d, idx) => (
                      <div key={idx} style={{ marginBottom: "2px" }}>{d}</div>
                    ))}
                  </div>
                ) : null}
              </td>
            </tr>
          )}
        </tbody>
      </table>
    </div>
  );
}

// ─── Mesajlaşma tarih aralığı ────────────────────────────────────────────────



function tarihTrYaz(d) {
  return `${d.getUTCDate()} ${AY_ADLARI_TR[d.getUTCMonth()]} ${d.getUTCFullYear()}`;
}

// Mesaj başlıklarındaki (TSİ'ye çevrilmiş) tarihlerden "31 Aralık 2023 - 14 Ocak 2024 ve 19 Mart 2024" özeti üretir.
// Birbirine 10 günden yakın tarihler tek aralıkta toplanır.
function mesajTarihAraligi(mesajlar) {
  const gunler = new Set();
  for (const m of mesajlar || []) {
    const t = (m.baslik || "").match(/(\d{2})\/(\d{2})\/(\d{4})/);
    if (t) gunler.add(Date.UTC(+t[3], +t[2] - 1, +t[1]));
  }
  const sirali = [...gunler].sort((a, b) => a - b);
  if (!sirali.length) return "";
  const GUN = 86400000;
  const kumeler = [];
  for (const g of sirali) {
    const son = kumeler[kumeler.length - 1];
    if (son && g - son[son.length - 1] <= 10 * GUN) son.push(g);
    else kumeler.push([g]);
  }
  const parcalar = kumeler.map(k =>
    k.length === 1 || k[0] === k[k.length - 1]
      ? tarihTrYaz(new Date(k[0]))
      : `${tarihTrYaz(new Date(k[0]))} - ${tarihTrYaz(new Date(k[k.length - 1]))}`
  );
  if (parcalar.length === 1) return parcalar[0];
  return parcalar.slice(0, -1).join(", ") + " ve " + parcalar[parcalar.length - 1];
}

// ─── Arşiv ve çapraz sorgu (S3 hafızası) ─────────────────────────────────────

const ARSIV_ANAHTARI = SYNC_ANAHTAR_NCMEC_ARSIV;

function arsivPayloadOku() {
  try {
    const p = JSON.parse(s3Storage.getItem(ARSIV_ANAHTARI) || "null");
    if (Array.isArray(p)) return { version: 0, records: p, silinenIdler: [] };
    if (p && Array.isArray(p.records)) {
      return { version: Number(p.version) || 0, records: p.records, silinenIdler: p.silinenIdler || [] };
    }
  } catch { /* bozuk içerik */ }
  return { version: 0, records: [], silinenIdler: [] };
}

function arsivPayloadYaz(payload) {
  s3Storage.setItem(ARSIV_ANAHTARI, JSON.stringify({ ...payload, version: (payload.version || 0) + 1 }));
}

const telNormalize = (t) => {
  const d = String(t || "").replace(/\(.*?\)/g, "").replace(/\D/g, "");
  return d.length >= 7 ? d.slice(-10) : "";
};

function kimlikleriCikar(veri) {
  const ip = new Set(), tel = new Set(), espId = new Set(), ekran = new Set();
  for (const k of [...(veri.supheliler || []), ...(veri.cocukMagdurlar || [])]) {
    if (k.ipAdresi) ip.add(k.ipAdresi.trim());
    const t = telNormalize(k.telefon);
    if (t) tel.add(t);
    if (k.espId) espId.add(k.espId.trim());
    if (k.ekranAdi) ekran.add(k.ekranAdi.trim().toLowerCase());
  }
  return { ip: [...ip], tel: [...tel], espId: [...espId], ekran: [...ekran] };
}

function kisiOzet(k) {
  return { ad: k.ad || "", ekranAdi: k.ekranAdi || "", espId: k.espId || "", telefon: k.telefon || "", ip: k.ipAdresi || "" };
}

function arsivKaydet(veri, dosyaAdi) {
  if (!veri?.raporNo) throw new Error("Rapor numarası tespit edilemedi.");
  const payload = arsivPayloadOku();
  const id = `ncmec_${veri.raporNo}`;
  const kayit = {
    id,
    raporNo: veri.raporNo,
    dosyaAdi: dosyaAdi || "",
    ncmecAlisTarihi: veri.ncmecAlisTarihi || "",
    olayTarihi: veri.olay?.tarihTsi || "",
    olayTuru: veri.olay?.turTr || "",
    esp: veri.esp?.gondenici || veri.esp?.gonderen || "",
    supheliler: (veri.supheliler || []).map(kisiOzet),
    magdurlar: (veri.cocukMagdurlar || []).map(kisiOzet),
    kimlikler: kimlikleriCikar(veri),
    kaydeden: s3Storage.getItem("tokat_sync_kullanici_adi") || "",
    kayitTarihi: payload.records.find(r => r.id === id)?.kayitTarihi || new Date().toISOString(),
    guncellemeTarihi: new Date().toISOString()
  };
  const records = [kayit, ...payload.records.filter(r => r.id !== id)];
  const silinenIdler = payload.silinenIdler.filter(x => x !== id);
  arsivPayloadYaz({ ...payload, records, silinenIdler });
  return kayit;
}

function arsivSil(id) {
  const payload = arsivPayloadOku();
  arsivPayloadYaz({
    ...payload,
    records: payload.records.filter(r => r.id !== id),
    silinenIdler: [...new Set([...payload.silinenIdler, id])]
  });
}

// Mevcut raporun kimlikleri (IP, GSM, ESP ID, kullanıcı adı) arşivdeki diğer raporlarla kesişiyor mu?
function caprazEslesmeleriBul(veri, kayitlar) {
  if (!veri) return [];
  const k = kimlikleriCikar(veri);
  const sonuc = [];
  for (const r of kayitlar) {
    if (r.raporNo === veri.raporNo) continue;
    const kk = r.kimlikler || {};
    const eslesen = [];
    for (const v of k.ip) if ((kk.ip || []).includes(v)) eslesen.push({ tur: "IP", deger: v });
    for (const v of k.tel) if ((kk.tel || []).includes(v)) eslesen.push({ tur: "GSM", deger: "+" + v });
    for (const v of k.espId) if ((kk.espId || []).includes(v)) eslesen.push({ tur: "ESP ID", deger: v });
    for (const v of k.ekran) if ((kk.ekran || []).includes(v)) eslesen.push({ tur: "Kullanıcı adı", deger: v });
    if (eslesen.length) sonuc.push({ kayit: r, eslesen });
  }
  return sonuc;
}

// ─── Analiz metni oluşturma ──────────────────────────────────────────────────

// Dosya analiz standart değerlendirme yorumu oluşturur
function dosyaAnalizYorumuOlustur(veri, d, kdm = {}) {
  const s = veri.supheliler?.[0] || veri.sahislar?.find(x => x.tur === "suspect") || veri.sahislar?.[0] || {};
  const kurumBilgi = espKurumBilgisiCoz(veri, d);
  const espAdi = kurumBilgi.espAdi;
  const urunAdi = kurumBilgi.urunAdi;

  const sEkranAdi = s.ekranAdi || s.ad || "_____";
  const sEspIdStr = s.espId ? ` (ID ${s.espId})` : "";
  const videoSuresi = (kdm?.videoSuresi || "").trim() || "00:00:__";

  // Yükleme zamanı ve IP adresi tespiti
  let yuklemeTarihSaat = "";
  let yuklemeTarih = "";
  let yuklemeSaat = "";
  let yuklemeIp = "";

  // 1. Önce Kaynak Bilgileri (Source Information) tablosunu kontrol et:
  if (d?.kaynakBilgileri && d.kaynakBilgileri.length > 0) {
    const upKb = d.kaynakBilgileri.find(kb => /yükleme|upload/i.test(kb.olayTr || "") || /yükleme|upload/i.test(kb.olay || ""));
    const targetKb = upKb || d.kaynakBilgileri.find(kb => kb.tarihTsi || kb.deger) || d.kaynakBilgileri[0];
    if (targetKb) {
      if (targetKb.deger) yuklemeIp = String(targetKb.deger).trim();
      if (targetKb.tarihTsi) yuklemeTarihSaat = String(targetKb.tarihTsi).trim();
    }
    if (!yuklemeIp) {
      const ipKb = d.kaynakBilgileri.find(kb => /ip/i.test(kb.turTr || "") || /ip/i.test(kb.tur || "") || /^\d{1,3}\.\d{1,3}\.\d{1,3}\.\d{1,3}$/.test(String(kb.deger || "").trim()));
      if (ipKb) yuklemeIp = String(ipKb.deger).trim();
    }
    if (!yuklemeTarihSaat) {
      const tKb = d.kaynakBilgileri.find(kb => kb.tarihTsi);
      if (tKb) yuklemeTarihSaat = String(tKb.tarihTsi).trim();
    }
  }

  // 2. Kaynak Bilgileri tablosunda tarih/saat olmayan dosyalarda: "TSİ tarihinde yüklendi." kısmından önceki tarih ve saati al:
  const combinedDosyaMetin = `${d?.ekBilgi || ""} ${d?.ekBilgiTr || ""} ${d?.additionalInfo || ""}`;
  if (!yuklemeTarihSaat && combinedDosyaMetin) {
    // Kalıp: "24/10/2024 17:14:51 TSİ tarihinde yüklendi"
    const mYuklendi = combinedDosyaMetin.match(/(?:(\d{1,2}[./-]\d{1,2}[./-]\d{4}|\d{1,2}\s+[A-Za-zÇŞĞÜÖİçşğüöı]+\s+\d{4})\s+(\d{1,2}:\d{2}(?::\d{2})?))\s*TSİ\s*(?:tarihinde\s*)?yüklendi/i);
    if (mYuklendi) {
      yuklemeTarih = mYuklendi[1].trim();
      yuklemeSaat = mYuklendi[2].trim();
      yuklemeTarihSaat = `${yuklemeTarih} ${yuklemeSaat} TSİ`;
    } else {
      const parca = combinedDosyaMetin.split(/TSİ\s*(?:tarihinde\s*)?yüklendi/i);
      if (parca.length > 1) {
        const solKisim = parca[0];
        const sonZamanM = solKisim.match(/(\d{1,2}[./-]\d{1,2}[./-]\d{4}|\d{1,2}\s+[A-Za-zÇŞĞÜÖİçşğüöı]+\s+\d{4})\s+(\d{1,2}:\d{2}(?::\d{2})?)\s*$/i) ||
                          solKisim.match(/(\d{1,2}[./-]\d{1,2}[./-]\d{4}|\d{1,2}\s+[A-Za-zÇŞĞÜÖİçşğüöı]+\s+\d{4})\s+(\d{1,2}:\d{2}(?::\d{2})?)[^\d]*$/i);
        if (sonZamanM) {
          yuklemeTarih = sonZamanM[1].trim();
          yuklemeSaat = sonZamanM[2].trim();
          yuklemeTarihSaat = `${yuklemeTarih} ${yuklemeSaat} TSİ`;
        }
      }
    }

    if (!yuklemeTarihSaat) {
      const tM = combinedDosyaMetin.match(/(\d{2}\/\d{2}\/\d{4})\s+(\d{2}:\d{2}:\d{2})\s+TSİ/i);
      if (tM) {
        yuklemeTarih = tM[1].trim();
        yuklemeSaat = tM[2].trim();
        yuklemeTarihSaat = `${tM[1]} ${tM[2]} TSİ`;
      }
    }
  }

  // Tarih ve saat parçalama
  if (yuklemeTarihSaat && !yuklemeTarih) {
    const parts = yuklemeTarihSaat.replace(/\s*TSİ/i, "").trim().split(/\s+/);
    yuklemeTarih = parts[0] || "_____";
    yuklemeSaat = parts[1] || "_____";
  }

  // Tarihi "24 Ekim 2024" formatına çevir
  if (yuklemeTarih && /^\d{1,2}[./-]\d{1,2}[./-]\d{4}$/.test(yuklemeTarih)) {
    const ayrac = yuklemeTarih.includes("/") ? "/" : (yuklemeTarih.includes(".") ? "." : "-");
    const [g, a, y] = yuklemeTarih.split(ayrac);
    const aylar = ["Ocak", "Şubat", "Mart", "Nisan", "Mayıs", "Haziran", "Temmuz", "Ağustos", "Eylül", "Ekim", "Kasım", "Aralık"];
    const ayIndex = parseInt(a, 10) - 1;
    if (aylar[ayIndex]) {
      yuklemeTarih = `${parseInt(g, 10)} ${aylar[ayIndex]} ${y}`;
    }
  }

  if (!yuklemeTarih) yuklemeTarih = "_____";
  if (!yuklemeSaat) yuklemeSaat = "_____";

  if (!yuklemeIp) {
    yuklemeIp = s.ipAdresi || "_____";
  }

  // Sınıflandırma
  let siniflandirmaKodu = d?.siniflandirma || "B1";
  let siniflandirmaAciklama = "Ergenlik dönemindeki çocuklar";
  if (/B1/i.test(siniflandirmaKodu)) {
    siniflandirmaAciklama = "Ergenlik dönemindeki çocuklar";
  } else if (/A1/i.test(siniflandirmaKodu)) {
    siniflandirmaAciklama = "Ergenlik öncesi çocuklar";
  } else if (/B2/i.test(siniflandirmaKodu)) {
    siniflandirmaAciklama = "Ergenlik dönemindeki çocuklar";
  } else if (/A2/i.test(siniflandirmaKodu)) {
    siniflandirmaAciklama = "Ergenlik öncesi çocuklar";
  }

  // Kamu açık bilgisi
  let kamuAcikMetin = "dosya içeriğinin herkese acık olup olmadığı ile ilgili olarak şirket tarafından bilgi verilmediği";
  if (d?.kamuAcik) {
    if (/hayır|no/i.test(d.kamuAcik)) {
      kamuAcikMetin = "dosya içeriğinin herkese açık olmadığı";
    } else if (/evet|yes/i.test(d.kamuAcik)) {
      kamuAcikMetin = "dosya içeriğinin herkese açık olduğu";
    }
  }

  // Eğer bu dosya profil resmi ise (".... numaralı hesabın profil resmi" / "profile picture for the account ...."):
  const dosyaMetin = `${d?.ekBilgi || ""} ${d?.ekBilgiTr || ""} ${d?.additionalInfo || ""} ${d?.ekBilgiOrijinal || ""} ${d?.orijinalDosyaAdi || ""} ${d?.dosyaAdi || ""}`;
  const isProfilResmi = /profil\s*resmi|profile\s*picture/i.test(dosyaMetin);
  if (isProfilResmi) {
    // Hesap ID yakalama ("59151851393 numaralı hesabın profil resmi" / "profile picture for the account 59151851393")
    let hesapId = "";
    const mTr = dosyaMetin.match(/(\d{4,})\s*(?:numaralı|nolu)?\s*(?:hesabın|kullanıcının|kullanıcı)?\s*profil\s*resmi/i) ||
                dosyaMetin.match(/profil\s*resmi[^\d]*(\d{4,})/i);
    const mEn = dosyaMetin.match(/profile\s*picture\s*for\s*(?:the\s*)?(?:account|user)?\s*(\d+)/i);

    if (mTr && mTr[1]) {
      hesapId = mTr[1].trim();
    } else if (mEn && mEn[1]) {
      hesapId = mEn[1].trim();
    } else {
      const mGenel = dosyaMetin.match(/(\d{5,})/);
      if (mGenel) hesapId = mGenel[1].trim();
    }

    // Rapordaki tüm şahıslar arasında hesap ID'si ile eşleşen kişiyi tespit et
    const tumKisiler = [
      ...(veri.supheliler || []),
      ...(veri.sahislar || []),
      ...(veri.alicilar || []),
      ...(veri.cocukMagdurlar || []),
      ...(veri.magdurlar || [])
    ];

    let hedefKisi = null;
    if (hesapId) {
      hedefKisi = tumKisiler.find(k => {
        const kId = String(k.espId || k.id || k.espKullaniciId || "").trim();
        return kId && kId === hesapId;
      });
    }

    // Hedef kişinin kullanıcı adı / ekran adı ve ID vurgusunu oluştur (Örn: barannss1n (ID 59151851393))
    let hedefVurgu = "";
    if (hedefKisi) {
      const kAdi = (hedefKisi.ekranAdi || hedefKisi.ad || hedefKisi.kullaniciAdi || "").trim();
      const kId = (hedefKisi.espId || hesapId || "").trim();
      if (kAdi && kId) {
        hedefVurgu = `${kAdi} (ID ${kId})`;
      } else if (kAdi) {
        hedefVurgu = kAdi;
      } else if (kId) {
        hedefVurgu = `(ID ${kId})`;
      }
    } else if (hesapId) {
      hedefVurgu = `(ID ${hesapId})`;
    } else {
      const sEkran = (s.ekranAdi || s.ad || "").trim();
      const sId = (s.espId || "").trim();
      if (sEkran && sId) hedefVurgu = `${sEkran} (ID ${sId})`;
      else if (sEkran) hedefVurgu = sEkran;
      else if (sId) hedefVurgu = `(ID ${sId})`;
      else hedefVurgu = "kullanıcı";
    }

    const kamuDurumuStr = (kamuAcikMetin === "dosya içeriğinin herkese açık olmadığı")
      ? "herkese açık olmadığı"
      : "herkese açık olduğu";

    const p1 = kurumBilgi.dosyaGirisCumlesi;
    const p2 = `Bildirime konu içeriğin, ${hedefVurgu} kullanıcı hesabına ait profil resmi olduğu bildirilmiş olup, söz konusu dosya içeriğinin ${kamuDurumuStr} bildirilmiştir.`;
    return [p1, p2];
  }

  const p1 = kurumBilgi.dosyaGirisCumlesi;
  const p2 = `Bildirime konu dosya içeriğinde, fiziki görünümünden, ergenlik dönemindeki kız ile erkek çocuklara ait olduğu değerlendirilen ${videoSuresi} süreli cinsel ilişki görüntüsü olduğu değerlendirilmiştir.`;
  const p3 = `Bildirime konu dosya içeriğinin, ${kurumBilgi.dosyaUygulamaIbaresi} ${yuklemeTarih} tarihinde saat ${yuklemeSaat} TSİ’ de ${sEkranAdi}${sEspIdStr} adlı ${espAdi} kullanıcısı tarafından ${yuklemeIp} IP adresi üzerinden yüklendiği, çocukların cinsel istismar görüntülerinin ${siniflandirmaKodu} kategorisinde (${siniflandirmaAciklama}) değerlendirildiği ${kamuAcikMetin} bildirilmiştir.`;

  return [p1, p2, p3];
}

// Alıcı (Recipient) şahsı için standart inceleme değerlendirme yorumu oluşturur
function aliciAnalizYorumuOlustur(veri, alici) {
  let zorlaEsp = "";
  if (alici?.profilUrl) {
    const pM = alici.profilUrl.match(/(instagram|facebook|tiktok|twitter|snapchat|discord|google|microsoft|yahoo|apple|dropbox|pinterest|x\.com)/i);
    if (pM) {
      const p = pM[1].toLowerCase();
      if (p === "instagram") zorlaEsp = "Instagram";
      else if (p === "facebook") zorlaEsp = "Facebook";
      else if (p === "tiktok") zorlaEsp = "TikTok";
      else if (p === "snapchat") zorlaEsp = "Snapchat";
      else if (p === "discord") zorlaEsp = "Discord";
      else if (p === "google") zorlaEsp = "Google";
      else if (p === "microsoft") zorlaEsp = "Microsoft";
      else if (p === "yahoo") zorlaEsp = "Yahoo";
      else if (p === "apple") zorlaEsp = "Apple";
      else if (p === "dropbox") zorlaEsp = "Dropbox";
      else if (p === "pinterest") zorlaEsp = "Pinterest";
      else if (p === "twitter" || p === "x.com") zorlaEsp = "X";
    }
  }
  const kurumBilgi = espKurumBilgisiCoz(veri, null, zorlaEsp);
  const espAdi = kurumBilgi.espAdi !== "_____" ? kurumBilgi.espAdi : "Instagram";
  const aliciKurumBilgi = espKurumBilgisiCoz(veri, null, espAdi);

  const aliciEkranAdi = alici?.ekranAdi || alici?.ad || "_____";
  const aliciEspIdStr = alici?.espId ? ` (ID ${alici.espId})` : "";

  let kamuAcikMetin = "herkese açık olduğu";
  const kamu = (veri?.dosyalar || []).map(d => d?.kamuAcik).find(Boolean) || veri?.kamuAcik;
  if (kamu) {
    if (/hayır|no/i.test(kamu)) {
      kamuAcikMetin = "herkese açık olmadığı";
    } else if (/evet|yes/i.test(kamu)) {
      kamuAcikMetin = "herkese açık olduğu";
    }
  }

  const p1 = aliciKurumBilgi.dosyaGirisCumlesi;
  const p2 = `Bildirime konu içeriğin, ${aliciEkranAdi}${aliciEspIdStr} kullanıcı hesabına ait profil resmi olduğu bildirilmiş olup, söz konusu dosya içeriğinin ${kamuAcikMetin} bildirilmiştir.`;

  return [p1, p2];
}

function sayfaSayisiMetniFormatla(deger) {
  const s = String(deger || "").trim();
  if (!s) return "6 (altı)";
  if (/\(.+\)/.test(s)) return s;
  const harita = {
    "1": "1 (bir)", "2": "2 (iki)", "3": "3 (üç)", "4": "4 (dört)", "5": "5 (beş)",
    "6": "6 (altı)", "7": "7 (yedi)", "8": "8 (sekiz)", "9": "9 (dokuz)", "10": "10 (on)",
    "11": "11 (on bir)", "12": "12 (on iki)", "13": "13 (on üç)", "14": "14 (on dört)", "15": "15 (on beş)"
  };
  return harita[s] || s;
}

// Analiz paragrafındaki kalın (bold) kısımları (TCKN, Soyadı, Mernis Adresi) parçalara ayırır
function analizParagrafParcalari(p) {
  const str = String(p || "").replace(/\s*\(KDM\)/gi, "");
  const m = str.match(/^(.*?\bfiili kullanıcısının\s+)(\S+)(\s+T\.C\.?\s*Kimlik Numaralı\s+)(.+?)(\s+adlı şahıs olabileceği değerlendirilmiş olup,\s+şahsın mernis adresinin\s+)(.+?)(\s+sayılı adres olduğu anlaşılmıştır\..*)$/i);
  if (!m) {
    return [{ text: str, bold: false }];
  }
  const [, pre, tckn, mid1, adSoyadTam, mid2, adres, post] = m;
  const parcalar = [
    { text: pre, bold: false },
    { text: tckn, bold: true },
    { text: mid1, bold: false },
  ];
  const kelimeler = adSoyadTam.trim().split(/\s+/);
  if (kelimeler.length > 1) {
    const soyad = kelimeler.pop();
    parcalar.push({ text: kelimeler.join(" ") + " ", bold: false });
    parcalar.push({ text: soyad, bold: true });
  } else {
    parcalar.push({ text: adSoyadTam, bold: true });
  }
  parcalar.push({ text: mid2, bold: false });
  parcalar.push({ text: adres, bold: true });
  parcalar.push({ text: post, bold: false });
  return parcalar;
}

function analizMetniOlustur(veri, kdm = {}) {
  const s = veri.supheliler?.[0] || veri.sahislar?.find(x => x.tur === "suspect") || veri.sahislar?.[0] || {};
  const cm = (veri.cocukMagdurlar && veri.cocukMagdurlar.length > 0) ? veri.cocukMagdurlar[0] : (veri.sahislar?.find(x => x !== s) || {});

  const kurumBilgi = espKurumBilgisiCoz(veri);
  const espAdi = kurumBilgi.espAdi;
  const kurumTuru = kurumBilgi.kurumTuru;

  const raporNo   = veri.raporNo || "_____";
  const olayTurTr = veri.olay?.turTr || "_____";
  const olayTarih = veri.olay?.tarihTsi || "_____";

  const sEkranAdi = s.ekranAdi || s.ad || "_____";
  const sEspIdStr = s.espId ? ` (ID ${s.espId})` : "";
  const sTelefonRaw = s.telefon || "_____";
  const sTelefonAna = sTelefonRaw !== "_____" ? sTelefonRaw.split(",")[0].trim() : "_____";
  const sTelefonAnaDogrulandi = sTelefonAna.replace(/\(Doğrulanmış\)/gi, "(Doğrulandı)");
  const telMatch = sTelefonRaw.match(/\+?\d{10,14}/);
  const sTelefonSade = telMatch ? telMatch[0] : (sTelefonRaw.replace(/\s*\([^)]*\)\s*/g, "").trim() || "_____");
  const sProfilUrl = s.profilUrl || "_____";

  // Şüpheli e-posta listesi
  const epRawList = (s.eposta || "")
    .split(",")
    .map(e => e.trim())
    .filter(Boolean);
  const epDogrulandiList = epRawList.map(e => e.replace(/\(Doğrulanmış\)/gi, "(Doğrulandı)"));
  const temizEpostalar = epRawList.map(e => e.replace(/\s*\([^)]*\)\s*/g, "").trim()).filter(Boolean);

  let epostaOlusturmaMetni = "";
  if (epDogrulandiList.length === 1) {
    epostaOlusturmaMetni = `${epDogrulandiList[0]} e posta hesabı`;
  } else if (epDogrulandiList.length > 1) {
    epostaOlusturmaMetni = `${epDogrulandiList.slice(0, -1).join(", ")} ve ${epDogrulandiList[epDogrulandiList.length - 1]} e posta hesapları`;
  }

  let kimlikOlusturmaMetni = "";
  if (sTelefonRaw !== "_____" && epostaOlusturmaMetni) {
    kimlikOlusturmaMetni = `${sTelefonAnaDogrulandi} GSM numarası, ${epostaOlusturmaMetni} kullanılarak oluşturulduğu`;
  } else if (sTelefonRaw !== "_____") {
    kimlikOlusturmaMetni = `${sTelefonAnaDogrulandi} GSM numarası kullanılarak oluşturulduğu`;
  } else if (epostaOlusturmaMetni) {
    kimlikOlusturmaMetni = `${epostaOlusturmaMetni} kullanılarak oluşturulduğu`;
  } else {
    kimlikOlusturmaMetni = `_____ GSM numarası kullanılarak oluşturulduğu`;
  }

  // Giriş (Login) IP ve İçerik Yükleme (Upload) IP tespiti
  let girisIp = (s.ipAdresi || "").trim();
  let girisPort = (s.ipPort || "").trim();
  if (girisIp && !girisPort && /^\d{1,3}\.\d{1,3}\.\d{1,3}\.\d{1,3}:\d+$/.test(girisIp)) {
    const [pIp, pPort] = girisIp.split(":");
    girisIp = pIp;
    girisPort = pPort;
  }
  if (!girisPort && s.digerIpler?.length > 0) {
    const loginMatch = s.digerIpler.find(x => x.ip === girisIp && x.port);
    if (loginMatch) girisPort = loginMatch.port;
  }
  if (!girisIp && s.digerIpler?.length > 0) {
    const loginObj = s.digerIpler.find(x => /login|giriş|oturum/i.test(x.turTr || "")) || s.digerIpler[0];
    girisIp = (loginObj.ip || "").trim();
    girisPort = (loginObj.port || "").trim();
  }

  let yuklemeIp = "";
  let yuklemePort = "";
  for (const d of (veri.dosyalar || [])) {
    for (const kb of (d.kaynakBilgileri || [])) {
      if (kb.deger && (/yükleme|upload/i.test(kb.olayTr || "") || !yuklemeIp)) {
        yuklemeIp = (kb.deger || "").trim();
        yuklemePort = (kb.port || "").trim();
        if (/yükleme|upload/i.test(kb.olayTr || "")) break;
      }
    }
    if (yuklemeIp) break;
  }
  if (!yuklemeIp && veri.sectionB?.yuklenenDosyaIpler?.[0]?.ip) {
    yuklemeIp = (veri.sectionB.yuklenenDosyaIpler[0].ip || "").trim();
    yuklemePort = (veri.sectionB.yuklenenDosyaIpler[0].port || "").trim();
  }
  if (!yuklemeIp && s.digerIpler?.length > 0) {
    const upObj = s.digerIpler.find(x => /yükleme|upload/i.test(x.turTr || ""));
    if (upObj?.ip) {
      yuklemeIp = (upObj.ip || "").trim();
      yuklemePort = (upObj.port || "").trim();
    }
  }
  if (yuklemeIp && !yuklemePort && /^\d{1,3}\.\d{1,3}\.\d{1,3}\.\d{1,3}:\d+$/.test(yuklemeIp)) {
    const [pIp, pPort] = yuklemeIp.split(":");
    yuklemeIp = pIp;
    yuklemePort = pPort;
  }

  const ipFormatla = (ip, port) => {
    if (!ip) return "_____ IP";
    return port ? `${ip}:${port} IP:PORT` : `${ip} IP`;
  };

  let ipBildirimMetni = "";
  if (girisIp && yuklemeIp) {
    ipBildirimMetni = `söz konusu hesaba ${ipFormatla(girisIp, girisPort)} adresi üzerinden erişim sağlandığı bildirime konu içeriğin ${ipFormatla(yuklemeIp, yuklemePort)} adresi üzerinden yüklendiği bildirilmiştir.`;
  } else if (girisIp) {
    ipBildirimMetni = `söz konusu hesaba ${ipFormatla(girisIp, girisPort)} adresi üzerinden erişim sağlandığı bildirilmiştir.`;
  } else if (yuklemeIp) {
    ipBildirimMetni = `bildirime konu içeriğin ${ipFormatla(yuklemeIp, yuklemePort)} adresi üzerinden yüklendiği bildirilmiştir.`;
  } else {
    ipBildirimMetni = `söz konusu hesaba _____ IP adresi üzerinden erişim sağlandığı bildirilmiştir.`;
  }

  const tekIp = girisIp || yuklemeIp || "_____";
  const tekPort = girisPort || yuklemePort || "";
  let ipNatMetni = "";
  if (girisIp && yuklemeIp && (girisIp !== yuklemeIp || (girisPort && yuklemePort && girisPort !== yuklemePort))) {
    ipNatMetni = `Hesaba girişin yapıldığı ${ipFormatla(girisIp, girisPort)} adresi ve bildirime konu içerik yüklemesinin yapıldığı ${ipFormatla(yuklemeIp, yuklemePort)} adresinin Emniyet Bilgi Sistemleri üzerinden sorgulanmasında; NAT IP adreslerinden olduğu tespit edilmiş, bildirilmiştir.`;
  } else {
    ipNatMetni = `Hesaba girişin yapıldığı ${ipFormatla(tekIp, tekPort)} adresinin Emniyet Bilgi Sistemleri üzerinden sorgulanmasında; NAT IP adreslerinden olduğu tespit edilmiş, bildirilmiştir.`;
  }

  // KDM / Şahıs alanları (Hat Sahibi)
  const adSoyad = (kdm?.adSoyad || s.ad || "").trim() || "__________";
  const tckn = (kdm?.tckn || "").trim() || "__________";
  const dogumYeriYili = (kdm?.dogumYeriYili || "").trim() || "__________";
  const mernisAdresi = (kdm?.mernisAdresi || "").trim() || "__________";
  const videoSuresi = (kdm?.videoSuresi || "").trim() || "00:01:00";
  const sayfaMetni = sayfaSayisiMetniFormatla(kdm?.sayfaSayisi || (veri?.raporNo === "214491468" ? "4 (dört)" : "6 (altı)"));
  const bugunTarih = (kdm?.raporTarihi || "").trim() || new Date().toLocaleDateString("tr-TR", { day: "2-digit", month: "2-digit", year: "numeric" });

  // Fiili Kullanıcı / Yakınlık alanları
  const fiiliKullaniciVar = Boolean(kdm?.fiiliAdSoyad && kdm.fiiliAdSoyad.trim());
  const fiiliAdSoyad = (kdm?.fiiliAdSoyad || "").trim();
  const fiiliYakinlik = (kdm?.fiiliYakinlik || "").trim();
  const fiiliDogum = (kdm?.fiiliDogum || "").trim();
  const fiiliTckn = (kdm?.fiiliTckn || "").trim();

  const hedefSahisAdi = fiiliKullaniciVar ? fiiliAdSoyad : adSoyad;
  const hedefTckn = fiiliKullaniciVar ? (fiiliTckn || tckn) : tckn;

  // E-posta harf grubu eşleştirmesi
  const norm = (str) => String(str || "")
    .toLowerCase()
    .replace(/ç/g, "c").replace(/ğ/g, "g").replace(/ı/g, "i").replace(/i̇/g, "i")
    .replace(/ö/g, "o").replace(/ş/g, "s").replace(/ü/g, "u")
    .replace(/[^a-z0-9]/g, "");

  let uyumluEpostaTam = "";
  if (temizEpostalar.length > 0) {
    const bazAd = hedefSahisAdi !== "__________" ? hedefSahisAdi : adSoyad;
    if (bazAd !== "__________") {
      const kelimeler = bazAd.split(/\s+/).map(norm).filter(w => w.length >= 3);
      uyumluEpostaTam = temizEpostalar.find(ep => {
        const localNorm = norm(ep.split("@")[0]);
        return kelimeler.some(k => localNorm.includes(k));
      }) || temizEpostalar[0];
    } else {
      uyumluEpostaTam = temizEpostalar[0];
    }
  }
  const uyumluEpostaPrefix = uyumluEpostaTam ? `${uyumluEpostaTam.split("@")[0]}@` : "";
  const kalanEpostalar = temizEpostalar.filter(ep => ep !== uyumluEpostaTam);

  const dosyaSayisi = veri.yuklenenDosyaSayisi || (veri.dosyalar?.length ? String(veri.dosyalar.length) : (veri.execSummaryOzet?.toplamDosya || "1"));
  const mesajVar = veri.mesajlasmalar && veri.mesajlasmalar.length > 0;
  const dosyaVar = (veri.dosyalar && veri.dosyalar.length > 0) || !!veri.yuklenenDosyaSayisi;

  let videoSuresiStr = "00:01:00 saniye";
  if (videoSuresi && videoSuresi !== "00:00:__") {
    videoSuresiStr = videoSuresi.includes("saniye") ? videoSuresi : `${videoSuresi} saniye`;
  }

  const p5Varsayilan = `1 numaralı ekran görüntüsün de, ${(kdm?.ekran1Aciklama || "").trim() || `fiziki görünümünden, ergenlik dönemindeki kız çocuğa ait olduğu değerlendirilen ${videoSuresiStr} süreli cinsel ilişki görüntüsü olduğu değerlendirilmiştir.`}`;
  const ekran1Paragraf = p5Varsayilan;

  const ekran2Paragraf = (kdm?.ekran2Aciklama || "").trim()
    ? `2 numaralı ekran görüntüsün de, ${(kdm.ekran2Aciklama).trim()}`
    : `2 numaralı ekran görüntüsün de, ${sEkranAdi}${sEspIdStr} adlı kullanıcı hesabına ait profil resmi olduğu bildirilmiştir.`;

  const incelemeParagraflari = (!dosyaVar && mesajVar)
    ? [
        `${espAdi} tarafından raporlanan ve NCMEC isimli STK' ya bildirilen 1 adet pdf dosya üzerinde yapılan incelemede; raporda belirtilen ${sEkranAdi} ve ${cm.ekranAdi || cm.ad || "_____"} adlı ${espAdi} hesap kullanıcıları arasındaki ${mesajTarihAraligi(veri.mesajlasmalar) || "__________ - __________"} tarihleri arasındaki mesajlaşmalar incelenmiştir.`
      ]
    : [
        `${espAdi} tarafından raporlanarak NCMEC isimli STK' ya bildirilen ${dosyaSayisi} adet dosya üzerinde yapılan incelemede;`,
        ekran1Paragraf,
        ...(Number(dosyaSayisi) >= 2 || (veri.dosyalar || []).some(d => /profil\s+resmi|profile\s+picture/i.test(d.ekBilgi || "")) ? [ekran2Paragraf] : []),
      ];

  const pIletisimKaydi = fiiliKullaniciVar
    ? `Söz konusu ${sTelefonSade} GSM numarasının ${adSoyad} adlı şahsın ${fiiliYakinlik ? `${fiiliYakinlik} ` : ""}${fiiliDogum ? `${fiiliDogum} doğumlu ` : ""}${fiiliTckn ? `${fiiliTckn} T.C Kimlik Numaralı ` : ""}${fiiliAdSoyad} tarafından Emniyet bilgi sistemlerine veri tabanına iletişim numarası olarak kaydettirildiği anlaşılmıştır.`
    : `Söz konusu ${sTelefonSade} GSM numarasının ${adSoyad} adlı şahıs tarafından Emniyet bilgi sistemlerine veri tabanına iletişim numarası olarak kaydettirildiği anlaşılmıştır.`;

  let pHarfGrubu = "";
  if (sEkranAdi && sEkranAdi !== "_____") {
    if (uyumluEpostaPrefix) {
      pHarfGrubu = `${hedefSahisAdi} ismi harf grubu ile İhbar raporuna konu ${sEkranAdi} kullanıcı adı ve ${uyumluEpostaPrefix} e posta ismi harf grubunun uyumlu olduğu görülmüştür.`;
    } else {
      pHarfGrubu = `${hedefSahisAdi} ismi harf grubu ile İhbar raporuna konu ${sEkranAdi} kullanıcı adı harf grubunun uyumlu olduğu görülmüştür.`;
    }
  } else if (uyumluEpostaPrefix) {
    pHarfGrubu = `${hedefSahisAdi} ismi harf grubu ile İhbar raporuna konu ${uyumluEpostaPrefix} e posta ismi harf grubunun uyumlu olduğu görülmüştür.`;
  }

  const karsilastirmaEkle = kdm?.karsilastirmaVar !== false && (
    veri?.raporNo === "214491468" ||
    Number(dosyaSayisi) >= 2 ||
    (veri.dosyalar || []).some(d => /profil\s+resmi|profile\s+picture/i.test(d.ekBilgi || "")) ||
    Boolean(kdm?.fiiliAdSoyad) ||
    Boolean(kdm?.ekran2Aciklama)
  );

  const karsilastirmaParagraflari = karsilastirmaEkle ? [
    `[KARSILASTIRMA_TABLOSU] Ekran resmi 1 | Ekran resmi 2 | Emniyet Bilgi sistemleri Resmi | ${sEkranAdi} adlı kullanıcı profil resmi`,
    `NCMEC ihbar raporunda bildirilen, yukarıda ekran görüntüleri sunulan, ${sEkranAdi} adlı hesap kullanıcısının profil resmi ile (Ekran resmi 2) Emniyet Bilgi sistemleri üzerinden ${hedefSahisAdi} adlı şahsın fotoğrafının (Ekran resmi 1) karşılaştırılmasında; şahısların benzerlik gösterdiği değerlendirilmiştir.`
  ] : [];

  const pFiiliTespit = `Yapılan inceleme ve araştırmalar neticesinde, ${sTelefonSade} GSM numarasının fiili kullanıcısının ${hedefTckn} T.C Kimlik Numaralı ${hedefSahisAdi} adlı şahıs olabileceği değerlendirilmiş olup, şahsın mernis adresinin ${mernisAdresi} sayılı adres olduğu anlaşılmıştır.`;

  const acikKaynakSonParagraf = kalanEpostalar.length > 0
    ? `${sEkranAdi} kullanıcısı adı ve ${kalanEpostalar.join(", ")} e posta hesabı hakkında internet üzerinde ve herkese açık olan kaynaklarda yapılan araştırmalarda ayrıca tespit yapılamamıştır.`
    : `${sEkranAdi} kullanıcısı adı hakkında internet üzerinde ve herkese açık olan kaynaklarda yapılan araştırmalarda ayrıca tespit yapılamamıştır.`;

  return [
    `${raporNo} numaralı NCMEC Raporunun ESP (Elektronik Servis Sağlayıcısı) konumunda bulunan ${espAdi} isimli ${kurumTuru} tarafından bildirildiği, rapora konu ${olayTurTr} olayının ${olayTarih}'de gerçekleştiği, ${sEkranAdi}${sEspIdStr} adlı ${espAdi} hesap kullanıcısına ait profilin, ${kimlikOlusturmaMetni}, ${ipBildirimMetni}`,
    `${sProfilUrl} URL uzantılı ${espAdi} hesabı ile ilgili olarak yapılan açık kaynak araştırmalarında ilgili hesaba ulaşılamamış, hesabın kapatılmış/silinmiş olabileceği değerlendirilmiştir.`,
    ipNatMetni,
    ...incelemeParagraflari,
    `${sEkranAdi} adlı hesap kullanıcısının profilini oluşturduğu ve kullandığı ${sTelefonAna} GSM numarasının Emniyet Bilgi Sistemleri üzerinden yapılan sorgulamasında; ${dogumYeriYili} doğumlu, ${tckn} T.C Kimlik Numaralı ${adSoyad} adına kayıtlı olduğu anlaşılmıştır.`,
    `Emniyet Bilgi sistemleri üzerinde yapılan araştırmada;`,
    pIletisimKaydi,
    ...(pHarfGrubu ? [pHarfGrubu] : []),
    ...karsilastirmaParagraflari,
    pFiiliTespit,
    acikKaynakSonParagraf,
    `İş bu NCMEC İnceleme ve analiz raporu ${sayfaMetni} sayfa olarak tanzim edilerek, altı imzalanmıştır. ${bugunTarih}`,
  ];
}

// ─── Rapor önizleme ───────────────────────────────────────────────────────────

// Önizleme üstündeki "Word'e aktarılacak bölümler" araç çubuğu
function BolumSecimCubugu({ disRef }) {
  const secim = React.useContext(BolumSecimContext);
  const [idler, setIdler] = useState([]);
  useEffect(() => {
    const kok = disRef.current;
    if (!kok) return;
    const liste = Array.from(kok.querySelectorAll("[data-bolum-id]")).map((n) => n.getAttribute("data-bolum-id"));
    if (liste.join("|") !== idler.join("|")) setIdler(liste);
  });
  if (!secim) return null;
  const secili = idler.filter((id) => !secim.kapali.has(id)).length;
  const btn = { fontSize: "12px", padding: "3px 10px", borderRadius: "4px", border: "1px solid #cbd5e1", background: "#fff", cursor: "pointer", fontWeight: 600 };
  return (
    <div style={{
      position: "sticky", top: 0, zIndex: 5, display: "flex", alignItems: "center", gap: "8px", flexWrap: "wrap",
      background: "#fff", border: "1px solid #cbd5e1", borderRadius: "6px", padding: "6px 10px",
      margin: "0 auto 10px", maxWidth: "794px", boxSizing: "border-box", fontFamily: "Segoe UI, Arial, sans-serif"
    }}>
      <strong style={{ fontSize: "12px", color: "#0f172a" }}>📄 Word'e aktarılacak bölümler:</strong>
      <span style={{ fontSize: "12px", color: "#15803d", fontWeight: 700 }}>{secili} / {idler.length} bölüm seçili</span>
      <span style={{ flex: 1 }} />
      <button type="button" style={btn} onClick={() => secim.hepsiniSec()}>✔ Tümünü Seç</button>
      <button type="button" style={btn} onClick={() => secim.hepsiniTemizle(idler)}>✖ Tümünü Temizle</button>
    </div>
  );
}

function RaporOnizleme({ veri, setVeri, imzaSicil, imzaUnvan, bolumler, analizParagraflari, analizDuzenleme, setAnalizDuzenleme, kdmBilgi, kdmGuncelle, eslMediaMap = {}, tekMedyaDosyasiIsle, cokluMedyaIsle, medyaKaldir, aktifFormat = null, girisDomRef = null }) {
  const disRef = useRef(null);
  const [zoom, setZoom] = useState(1);
  const [kdmPanelAcik, setKdmPanelAcik] = useState(true);
  const secimCtx = React.useContext(BolumSecimContext);

  useEffect(() => {
    const el = disRef.current;
    if (!el) return;
    const guncelle = () => setZoom(Math.min(1, (el.clientWidth - 32) / 794));
    guncelle();
    const ro = new ResizeObserver(guncelle);
    ro.observe(el);
    return () => ro.disconnect();
  }, []);

  if (!veri) return null;

  const tarihParcalar = veri.ncmecAlisTarihi
    ? veri.ncmecAlisTarihi.split(" ")
    : ["__/__/____", "__:__:__", "TSİ"];

  const analizParaGraflari = analizParagraflari;

  return (
    <div ref={disRef} style={{ background: "#e5e7eb", padding: "16px", boxSizing: "border-box" }}>
      <BolumSecimCubugu disRef={disRef} />
      <div className="ncmec-rapor-onizleme" style={{
        background: "#fff", width: "794px", minHeight: "1123px",
        boxShadow: "0 4px 24px rgba(0,0,0,0.18)",
        padding: "94px 57px 94px 94px",
        boxSizing: "border-box", margin: "0 auto", zoom,
      }}>
        {aktifFormat?.giris?.mod === "ozel" && (aktifFormat.giris.maddeler || []).some((m) => m && m.aktif !== false && String(m.metin || "").trim()) ? (
          <div>
            <h1 className="ncmec-baslik" style={{ color: "#cc0000", fontSize: "14pt" }}>
              {sablonMetniDoldur(aktifFormat.giris.baslik || "İNCELEME VE ANALİZ RAPORU", veri, kdmBilgi)}
            </h1>
            <div style={{ height: "1em" }} />
            {(aktifFormat.giris.maddeler || [])
              .filter((m) => m && m.aktif !== false && String(m.metin || "").trim())
              .map((md, gIdx) => {
                const doluMetin = sablonMetniDoldur(md.metin, veri, kdmBilgi);
                return (
                  <p
                    key={md.id || gIdx}
                    className="ncmec-giris-paragraf"
                    style={{
                      textIndent: "1.25cm",
                      textAlign: "justify",
                      color: md.kirmizi ? "#cc0000" : undefined
                    }}
                  >
                    {metinBicimParcalari(doluMetin).map((seg, sIdx) =>
                      seg.bold ? (
                        <strong key={sIdx}>{seg.text}</strong>
                      ) : seg.italic ? (
                        <em key={sIdx}>{seg.text}</em>
                      ) : (
                        <React.Fragment key={sIdx}>{seg.text}</React.Fragment>
                      )
                    )}
                  </p>
                );
              })}
            {aktifFormat.giris.altBaslik && (
              <div className="ncmec-bolum-baslik" style={{ marginTop: "18px", color: "#cc0000", borderColor: "#cc0000", textAlign: "center", fontSize: "14pt" }}>
                <strong>{sablonMetniDoldur(aktifFormat.giris.altBaslik, veri, kdmBilgi)}</strong>
              </div>
            )}
          </div>
        ) : (
        <div ref={girisDomRef}>
        <h1 className="ncmec-baslik" style={{ color: "#cc0000", fontSize: "14pt" }}>İNCELEME VE ANALİZ RAPORU</h1>
        <div style={{ height: "1em" }} />

        <p className="ncmec-giris-paragraf" style={{ textIndent: "1.25cm", textAlign: "justify" }}>
          Siber Suçlarla Mücadele Daire Başkanlığının ----/---/202- tarih ve E------------------- EBYS sayılı yazısı ile
          Kayıp Kaçırılan ve İstismara Uğrayan Çocuklar Ulusal Merkezi ABD –{" "}
          <em>National Center for Missing and Exploited Children (NCMEC)</em> üye servis sağlayıcılarının
          (Facebook, Facebook, TikTok, X v.s.) bildirdiği{" "}
          <em>Çocuk Pornografisi yüklemeleri, Çevrimiçi Cezbetme sohbetleri</em> ek zaman dilimleri belirtilmemiş ise{" "}
          <em>UTC (Eş Güdümlü Evrensel Zaman)</em> olan tarih dizilimi{" "}
          <strong>ay-gün-yıl</strong> şeklinde belirtilen, çocuğun cinsel istismarı Cyber Tipline{" "}
          <em>(Çocuk İstismarı Raporlama Sistemi)</em> raporu Tokat Siber Suçlarla Mücadele Şube Müdürlüğümüze
          Uluslararası ihbar niteliğinde gönderilmiş, konu ile alakalı{" "}
          <strong>Tokat Cumhuriyet Başsavcılığı'nın</strong> --/--/202- tarihli soruşturma talimatları doğrultusunda;
        </p>
        <p className="ncmec-giris-paragraf" style={{ textIndent: "1.25cm", textAlign: "justify" }}>
          Yapılan inceleme ve analizlerde; UTC olan zaman dilimleri +3 ile TSİ çevrilmiş, ay-gün-yıl olan zaman dilimi{" "}
          <strong>gün, ay, yıl</strong> şeklinde dönüştürülmüş, orijinal NCMEC raporu analiz edilirken İngilizce olan
          bölümün Ekran alıntısının altına Türkçe açıklaması (Yeminli Tercüman aracılığı ile değil Google Çeviri
          programı yardımı ile yapılarak) ile raporda geçen IP ve Telefon numarası gibi bilgilerin tespiti yapılarak
          analizine başlanmıştır.
        </p>

        {/* Kırmızı başlık */}
        <div className="ncmec-bolum-baslik" style={{ marginTop: "18px", color: "#cc0000", borderColor: "#cc0000", textAlign: "center", fontSize: "14pt" }}>
          <strong>{veri.raporNo || "--------"} Numaralı NCMEC Raporuna Konu Hesap, Dosya ve Diğer Bilgiler;</strong>
        </div>
        </div>
        )}

        {/* CyberTipline Header */}
        <BolumKapsayici bolumId="header" imgSrc={bolumler?.header}>
          <div style={{ textAlign: "center" }}>
            <div style={{ fontWeight: "bold", fontSize: "13px" }}>Siber İpucu Raporu {veri.raporNo || "--------"}</div>
            <div style={{ fontWeight: "bold" }}>Öncelik Seviyesi: {veri.oncelikSeviyesi || "-"}</div>
            <div style={{ fontWeight: "bold" }}>(Kayıtlı bir Elektronik Servis Sağlayıcı tarafından sunulan rapor)</div>
            <div>
              <span style={{ textDecoration: "underline" }}>{tarihParcalar[0]}</span>
              {" "}{tarihParcalar.slice(1).join(" ")} tarihinde NCMEC tarafından alınmıştır
            </div>
            <div>Tüm tarihler GG-AA-YYYY olarak gösterilir</div>
            <div>Ek Bilgi bölümlerinde belirtilen zamanlar dâhil, tüm zaman dilimleri TSİ&apos; de gösterilir.</div>
          </div>
        </BolumKapsayici>

        {/* Yönetici Özeti */}
        {bolumler?.execSummary && (
          <BolumKapsayici bolumId="execSummary" imgSrc={bolumler.execSummary}>
            <div style={{ textAlign: "center", fontSize: "14px", fontWeight: "bold" }}>{OZET_BASLIK_TR}</div>
            <div style={{ fontWeight: "bold", marginTop: "4px" }}>{OZET_GIRIS_TR}</div>

            {veri.execSummaryOzet?.varMi ? (
              <div style={{ marginTop: "6px" }}>
                {/* 1) Şüpheli ve Çocuk Mağdur Bilgileri Özet Tabloları (Yalnızca PDF'te mevcutsa gösterilir) */}
                {veri.execSummaryOzet.hasSuspectSummaryTable && (
                  <div style={{ marginBottom: "8px" }}>
                    <div style={{ display: "flex", gap: "12px", marginTop: "4px", flexWrap: "wrap", alignItems: "flex-start" }}>
                      {/* Sol Tablo: Summary of ESP Reported Suspect Information */}
                      <div style={{ flex: "1 1 360px" }}>
                        <table style={{ width: "100%", borderCollapse: "collapse", fontSize: "10.5px", border: "1px solid #999" }}>
                          <thead>
                            <tr style={{ background: "#777", color: "#fff", fontWeight: "bold" }}>
                              <th colSpan={4} style={{ padding: "4px 6px", textAlign: "left" }}>
                                ESP Tarafından Bildirilen Şüpheli Bilgilerinin Özeti (Summary of ESP Reported Suspect Information)
                              </th>
                            </tr>
                          </thead>
                          <tbody>
                            {(veri.execSummaryOzet.suspectSummaryRows || []).map((r, rIdx) => (
                              <tr key={rIdx}>
                                <td style={{ padding: "2.5px 6px", border: "1px solid #ccc", background: "#f9f9f9", paddingLeft: r.solIndent ? "16px" : "6px" }}>
                                  {r.solLabel}
                                </td>
                                <td style={{ padding: "2.5px 4px", border: "1px solid #ccc", textAlign: "center", fontWeight: "bold", width: "26px" }}>
                                  {r.solCheck ? "✓" : ""}
                                </td>
                                <td style={{ padding: "2.5px 6px", border: "1px solid #ccc", background: "#f9f9f9", paddingLeft: r.sagIndent ? "16px" : "6px" }}>
                                  {r.sagLabel}
                                </td>
                                <td style={{ padding: "2.5px 4px", border: "1px solid #ccc", textAlign: "center", fontWeight: "bold", width: "26px" }}>
                                  {r.sagCheck ? "✓" : ""}
                                </td>
                              </tr>
                            ))}
                          </tbody>
                        </table>
                      </div>

                      {/* Sağ Tablo: Summary of ESP Reported Child Victim Information */}
                      <div style={{ flex: "1 1 240px" }}>
                        <table style={{ width: "100%", borderCollapse: "collapse", fontSize: "10.5px", border: "1px solid #999" }}>
                          <thead>
                            <tr style={{ background: "#777", color: "#fff", fontWeight: "bold" }}>
                              <th colSpan={2} style={{ padding: "4px 6px", textAlign: "left" }}>
                                ESP Tarafından Bildirilen Çocuk Mağdur Bilgilerinin Özeti (Summary of ESP Reported Child Victim Information)
                              </th>
                            </tr>
                          </thead>
                          <tbody>
                            <tr>
                              <td style={{ padding: "3px 6px", border: "1px solid #ccc", background: "#f9f9f9" }}>
                                Çocuk Mağdur (Child Victim)
                              </td>
                              <td style={{ padding: "3px 6px", border: "1px solid #ccc", textAlign: "center", fontWeight: "bold", width: "36px" }}>
                                {veri.execSummaryOzet.childVictimChecked ? "✓" : ""}
                              </td>
                            </tr>
                          </tbody>
                        </table>
                      </div>
                    </div>
                    {veri.execSummaryOzet.ekBilgiNotuTr && (
                      <div style={{ fontSize: "10.5px", color: "#333", marginTop: "4px" }}>
                        {veri.execSummaryOzet.ekBilgiNotuTr}
                      </div>
                    )}
                  </div>
                )}

                {veri.execSummaryOzet.toplamDosya && (
                  <div style={{ fontWeight: "bold", marginBottom: "6px" }}>
                    Toplam Yüklenen Dosyalar: {veri.execSummaryOzet.toplamDosya}
                  </div>
                )}

                {/* 2) Yan Yana Dosya Özet Tabloları (Yalnızca PDF'te mevcut olan tablolar ve satırlar gösterilir) */}
                {(veri.execSummaryOzet.hasEspTable || veri.execSummaryOzet.hasNcmecTable) && (
                  <div style={{ display: "flex", gap: "12px", marginTop: "4px", flexWrap: "wrap", alignItems: "flex-start" }}>
                    {/* Sol Tablo: Summary of ESP Reported Files */}
                    {veri.execSummaryOzet.hasEspTable && (
                      <div style={{ flex: "1 1 300px", maxWidth: veri.execSummaryOzet.hasNcmecTable ? "100%" : "460px" }}>
                        <table style={{ width: "100%", borderCollapse: "collapse", fontSize: "11px", border: "1px solid #999" }}>
                          <thead>
                            <tr style={{ background: "#777", color: "#fff", fontWeight: "bold" }}>
                              <th colSpan={2} style={{ padding: "4px 6px", textAlign: "left" }}>
                                ESP Tarafından Bildirilen Dosyaların Özeti (Summary of ESP Reported Files)
                              </th>
                            </tr>
                          </thead>
                          <tbody>
                            <tr>
                              <td style={{ padding: "3px 6px", border: "1px solid #ccc", background: "#f9f9f9" }}>Toplam Yüklenen Dosyalar</td>
                              <td style={{ padding: "3px 6px", border: "1px solid #ccc", textAlign: "right", fontWeight: "bold", width: "50px" }}>
                                {veri.execSummaryOzet.espOzet?.toplamYuklenen ?? veri.execSummaryOzet.toplamDosya ?? "0"}
                              </td>
                            </tr>
                            <tr>
                              <td style={{ padding: "3px 6px", border: "1px solid #ccc", background: "#f9f9f9" }}>ESP Tarafından İncelenen</td>
                              <td style={{ padding: "3px 6px", border: "1px solid #ccc", textAlign: "right", fontWeight: "bold" }}>
                                {veri.execSummaryOzet.espOzet?.espIncelenen ?? "0"}
                              </td>
                            </tr>
                            <tr>
                              <td style={{ padding: "3px 6px", border: "1px solid #ccc", background: "#f9f9f9" }}>Kamuya / Herkese Açık</td>
                              <td style={{ padding: "3px 6px", border: "1px solid #ccc", textAlign: "right", fontWeight: "bold" }}>
                                {veri.execSummaryOzet.espOzet?.kamuyaAcik ?? "0"}
                              </td>
                            </tr>
                            {veri.execSummaryOzet.espOzet?.siniflandirma?.length > 0 && (
                              <>
                                <tr style={{ background: "#eaeaea", fontWeight: "bold" }}>
                                  <td colSpan={2} style={{ padding: "3px 6px", border: "1px solid #ccc" }}>
                                    ESP Bildirici Sektör Sınıflandırması
                                  </td>
                                </tr>
                                {veri.execSummaryOzet.espOzet.siniflandirma.map((s, sIdx) => (
                                  <tr key={sIdx}>
                                    <td style={{ padding: "3px 6px", border: "1px solid #ccc", paddingLeft: "14px" }}>
                                      {s.kodAciklama || s.kod}
                                    </td>
                                    <td style={{ padding: "3px 6px", border: "1px solid #ccc", textAlign: "right", fontWeight: "bold" }}>
                                      {s.adet}
                                    </td>
                                  </tr>
                                ))}
                              </>
                            )}
                          </tbody>
                        </table>
                      </div>
                    )}

                    {/* Sağ Tablo: Summary of NCMEC File Categorizations (Yalnızca PDF'te mevcutsa gösterilir) */}
                    {veri.execSummaryOzet.hasNcmecTable && (
                      <div style={{ flex: "1 1 300px" }}>
                        <table style={{ width: "100%", borderCollapse: "collapse", fontSize: "11px", border: "1px solid #999" }}>
                          <thead>
                            <tr style={{ background: "#777", color: "#fff", fontWeight: "bold" }}>
                              <th colSpan={2} style={{ padding: "4px 6px", textAlign: "left" }}>
                                NCMEC Dosya Sınıflandırmaları Özeti (Summary of NCMEC File Categorizations)
                              </th>
                            </tr>
                          </thead>
                          <tbody>
                            {veri.execSummaryOzet.ncmecOzet?.siniflandirma?.length > 0 && (
                              <>
                                <tr style={{ background: "#eaeaea", fontWeight: "bold" }}>
                                  <td colSpan={2} style={{ padding: "3px 6px", border: "1px solid #ccc" }}>
                                    İçerik Sınıflandırmaları (Content Categorizations)
                                  </td>
                                </tr>
                                {veri.execSummaryOzet.ncmecOzet.siniflandirma.map((n, nIdx) => (
                                  <tr key={nIdx}>
                                    <td style={{ padding: "3px 6px", border: "1px solid #ccc", paddingLeft: "14px" }}>
                                      {n.baslikTr || n.baslikEn}
                                    </td>
                                    <td style={{ padding: "3px 6px", border: "1px solid #ccc", textAlign: "right", fontWeight: "bold", width: "50px" }}>
                                      {n.adet}
                                    </td>
                                  </tr>
                                ))}
                              </>
                            )}
                            {veri.execSummaryOzet.ncmecOzet?.baglamSiniflandirma?.length > 0 && (
                              <>
                                <tr style={{ background: "#eaeaea", fontWeight: "bold" }}>
                                  <td colSpan={2} style={{ padding: "3px 6px", border: "1px solid #ccc" }}>
                                    Bağlam Sınıflandırmaları (Context Categorizations)
                                  </td>
                                </tr>
                                {veri.execSummaryOzet.ncmecOzet.baglamSiniflandirma.map((b, bIdx) => (
                                  <tr key={bIdx}>
                                    <td style={{ padding: "3px 6px", border: "1px solid #ccc", paddingLeft: "14px" }}>
                                      {b.baslikTr || b.baslikEn}
                                    </td>
                                    <td style={{ padding: "3px 6px", border: "1px solid #ccc", textAlign: "right", fontWeight: "bold", width: "50px" }}>
                                      {b.adet}
                                    </td>
                                  </tr>
                                ))}
                              </>
                            )}
                          </tbody>
                        </table>
                      </div>
                    )}
                  </div>
                )}

                {veri.execSummaryOzet.dipnotTr && (
                  <div style={{ fontSize: "10px", fontStyle: "italic", color: "#555", marginTop: "4px" }}>
                    * {veri.execSummaryOzet.dipnotTr}
                  </div>
                )}
              </div>
            ) : null}

            {veri.ozetOlayTuru && (
              <div style={{ marginTop: "6px" }}><strong>Olay Türü:</strong> {olayTuruTr(veri.ozetOlayTuru)}</div>
            )}
            <div style={{ fontSize: "10.5px", marginTop: "4px" }}>{OZET_NOT_TR}</div>
          </BolumKapsayici>
        )}

        {/* NCMEC tanıtım / bilgilendirme notu */}
        {bolumler?.disclaimer && (
          <BolumKapsayici bolumId="disclaimer" imgSrc={bolumler.disclaimer}>
            <div style={{ textAlign: "justify", fontSize: "10.5px", lineHeight: "1.4" }}>{NCMEC_TANITIM_TR}</div>
          </BolumKapsayici>
        )}

        {/* İçindekiler Tablosu (TOC - Section A-D) */}
        {(bolumler?.toc || (veri.tocMaddeleri && veri.tocMaddeleri.length > 0)) && (
          <BolumKapsayici bolumId="toc" kirmiziBaslik="İÇİNDEKİLER — TABLE OF CONTENTS" imgSrc={bolumler?.toc}>
            <div style={{ textAlign: "center", fontSize: "13px", fontWeight: "bold", marginBottom: "8px", textTransform: "uppercase", letterSpacing: "0.5px" }}>
              İçindekiler
            </div>
            {(veri.tocMaddeleri || []).map((item, idx) => (
              <div
                key={idx}
                style={{
                  display: "flex",
                  justifyContent: "space-between",
                  alignItems: "baseline",
                  marginTop: item.isSection ? (idx === 0 ? "2px" : "10px") : "0px",
                  paddingTop: "2px",
                  paddingBottom: "2px",
                  paddingLeft: item.isSection ? "0px" : "22px",
                  borderBottom: item.isSection ? "1px solid #cc0000" : "none",
                  color: item.isSection ? "#cc0000" : "#111",
                  fontWeight: item.isSection ? "bold" : "normal",
                  fontSize: item.isSection ? "12px" : "11.5px",
                }}
              >
                <span>{item.titleTr || item.titleEn}</span>
                <span style={{ fontWeight: item.isSection ? "bold" : "normal", marginLeft: "12px", whiteSpace: "nowrap" }}>
                  {item.sayfa}
                </span>
              </div>
            ))}
          </BolumKapsayici>
        )}

        {/* Bölüm A: Bildirilen Bilgiler (Section A: Reported Information) */}
        {(bolumler?.sectionAIntro || veri.hasSectionAIntro) && (
          <BolumKapsayici bolumId="sectionAIntro" kirmiziBaslik={BOLUM_A_BASLIK_TR} imgSrc={bolumler?.sectionAIntro}>
            <div style={{
              fontSize: "11.5px",
              fontFamily: "Times New Roman, serif",
              lineHeight: "1.45",
              textAlign: "justify",
              color: "#111"
            }}>
              {BOLUM_A_ACIKLAMA_TR}
            </div>
          </BolumKapsayici>
        )}

        {/* ESP Bilgileri – iki sütunlu yapı */}
        {(bolumler?.esp || veri.esp.gonderen) && (
          <BolumKapsayici bolumId="esp" kirmiziBaslik="ELEKTRONİK SERVİS SAĞLAYICI (ESP) BİLGİLERİ — REPORTING ELECTRONIC SERVICE PROVIDER" imgSrc={bolumler?.esp}>
            <div style={{
              background: "#d4d4d4",
              color: "#c04000",
              fontWeight: "bold",
              textAlign: "center",
              fontSize: "12px",
              padding: "4px 0",
              margin: "-8px -14px 8px -14px",
            }}>
              Elektronik Servis Sağlayıcı (ESP) Bilgileri
            </div>
            <table style={{ width:"100%", fontSize:"11.5px", fontFamily:"Times New Roman, serif", borderCollapse:"collapse" }}><tbody>
              <tr>
                <td style={{ width:"50%", verticalAlign:"top", paddingRight:"8px" }}>
                  <div style={{fontStyle:"italic",fontWeight:"bold",marginBottom:"2px"}}>Gönderici (Submitter):</div>
                  {veri.esp.gondenici && <div>{veri.esp.gondenici}</div>}
                  {veri.esp.adres    && <div style={{whiteSpace:"pre-line"}}>{veri.esp.adres}</div>}
                </td>
                <td style={{ width:"50%", verticalAlign:"top", paddingLeft:"8px", borderLeft:"1px solid #ddd" }}>
                  <div style={{fontStyle:"italic",fontWeight:"bold",marginBottom:"2px"}}>Kolluk Temas Noktası:</div>
                  {veri.esp.kolluktemas && <div style={{whiteSpace:"pre-line"}}>{veri.esp.kolluktemas}</div>}
                  {veri.esp.iletisim && !veri.esp.kolluktemas?.includes(veri.esp.iletisim) && <div style={{wordBreak:"break-all"}}>{veri.esp.iletisim}</div>}
                </td>
              </tr>
            </tbody></table>
          </BolumKapsayici>
        )}

        {/* İlgili Hizmet Şartları (Relevant Terms of Service) */}
        {(bolumler?.termsOfService || veri.esp.hizmetSartlari) && (
          <BolumKapsayici bolumId="termsOfService" kirmiziBaslik="İLGİLİ HİZMET ŞARTLARI — RELEVANT TERMS OF SERVICE" imgSrc={bolumler?.termsOfService}>
            <div style={{
              background: "#cccccc",
              color: "#cc0000",
              fontWeight: "bold",
              textAlign: "center",
              fontFamily: "Times New Roman, serif",
              fontSize: "12px",
              padding: "4px 0",
              margin: "-8px -14px 8px -14px",
            }}>
              İlgili Hizmet Şartları
            </div>
            {veri.esp.hizmetSartlari && (
              <div style={{ fontSize: "11.5px", fontFamily: "Times New Roman, serif", textAlign: "justify", lineHeight: "1.4", color: "#000" }}>
                {veri.esp.hizmetSartlari}
              </div>
            )}
          </BolumKapsayici>
        )}

        {/* Şirket Bilgileri (Company Information) */}
        {(bolumler?.companyInfo || veri.esp.companyInfoTr) && (
          <BolumKapsayici bolumId="companyInfo" kirmiziBaslik="ŞİRKET BİLGİLERİ — COMPANY INFORMATION" imgSrc={bolumler?.companyInfo}>
            <div style={{
              background: "#cccccc",
              color: "#cc0000",
              fontWeight: "bold",
              textAlign: "center",
              fontFamily: "Times New Roman, serif",
              fontSize: "12px",
              padding: "4px 0",
              margin: "-8px -14px 8px -14px",
            }}>
              Şirket Bilgileri (Company Information)
            </div>
            {veri.esp.companyInfoTr && (
              <div style={{ fontSize: "11.5px", fontFamily: "Times New Roman, serif", textAlign: "justify", lineHeight: "1.45", color: "#000" }}>
                {veri.esp.companyInfoTr.split("\n\n").map((p, idx) => (
                  <p key={idx} style={{ margin: idx === 0 ? "0 0 6px 0" : "6px 0" }}>
                    {p}
                  </p>
                ))}
              </div>
            )}
          </BolumKapsayici>
        )}

        {/* Olay Bilgileri */}
        {(bolumler?.incident || veri.olay.tur || veri.olay.tarihTsi) && (
          <BolumKapsayici bolumId="incident" kirmiziBaslik="OLAY BİLGİLERİ — INCIDENT INFORMATION" imgSrc={bolumler?.incident}>
            <div style={{
              background: "#cccccc",
              color: "#cc0000",
              fontWeight: "bold",
              textAlign: "center",
              fontFamily: "Times New Roman, serif",
              fontSize: "12px",
              padding: "4px 0",
              margin: "-8px -14px 8px -14px",
            }}>
              Olay Bilgileri
            </div>
            <table style={{ width:"100%", tableLayout: "fixed", borderCollapse: "collapse", fontSize:"11.5px", fontFamily:"Times New Roman, serif" }}>
              <colgroup>
                <col style={{ width: "38%" }} />
                <col style={{ width: "62%" }} />
              </colgroup>
              <tbody>
                {veri.olay.turTr && <tr>
                  <td style={{fontWeight:"bold", padding:"3px 8px 3px 0", verticalAlign:"top", color:"#000"}}>Olay Türü:</td>
                  <td style={{padding:"3px 0 3px 8px", verticalAlign:"top", color:"#000"}}>{olayTuruTr(veri.olay.turTr)}</td>
                </tr>}
                {veri.olay.tarihTsi && <tr>
                  <td style={{fontWeight:"bold", padding:"3px 8px 3px 0", verticalAlign:"top", color:"#000"}}>Olay Zamanı:</td>
                  <td style={{padding:"3px 0 3px 8px", verticalAlign:"top", color:"#000"}}>{veri.olay.tarihTsi}</td>
                </tr>}
                {(veri.olay.zamanAciklamasiTr || veri.olay.zamanAciklamasi) && <tr>
                  <td style={{fontWeight:"bold", padding:"3px 8px 3px 0", verticalAlign:"top", color:"#000"}}>Olay Zamanı Açıklaması:</td>
                  <td style={{padding:"3px 0 3px 8px", verticalAlign:"top", textAlign: "justify", color:"#000"}}>{veri.olay.zamanAciklamasiTr || veri.olay.zamanAciklamasi}</td>
                </tr>}
              </tbody>
            </table>
          </BolumKapsayici>
        )}

        {/* Web Sayfası / URL */}
        {(bolumler?.webpage || veri.olay.url) && (
          <BolumKapsayici bolumId="webpage" kirmiziBaslik="WEB SAYFASI / URL — WEBPAGE/URL" imgSrc={bolumler?.webpage}>
            <div style={{
              background: "#cccccc",
              color: "#cc0000",
              fontWeight: "bold",
              textAlign: "center",
              fontFamily: "Times New Roman, serif",
              fontSize: "12px",
              padding: "4px 0",
              margin: "-8px -14px 8px -14px",
            }}>
              Web Sayfası / URL
            </div>
            <table style={{ width:"100%", tableLayout: "fixed", borderCollapse: "collapse", fontSize:"11.5px", fontFamily:"Times New Roman, serif" }}>
              <colgroup>
                <col style={{ width: "38%" }} />
                <col style={{ width: "62%" }} />
              </colgroup>
              <tbody>
                {veri.olay.url && <tr>
                  <td style={{fontWeight:"bold", padding:"3px 8px 3px 0", verticalAlign:"top", color:"#000"}}>URL:</td>
                  <td style={{padding:"3px 0 3px 8px", verticalAlign:"top", wordBreak: "break-all"}}>
                    <a href={veri.olay.url} target="_blank" rel="noreferrer" style={{color: "#0066cc", textDecoration: "underline"}}>{veri.olay.url}</a>
                  </td>
                </tr>}
              </tbody>
            </table>
          </BolumKapsayici>
        )}

        {/* Sohbet / Anlık Mesajlaşma */}
        {(bolumler?.chat || veri.sohbet?.servis || veri.sohbet?.oda) && (
          <BolumKapsayici bolumId="chat" kirmiziBaslik="SOHBET / ANLIK MESAJLAŞMA — CHAT/INSTANT MESSAGING" imgSrc={bolumler?.chat}>
            {(veri.sohbet?.servis || veri.sohbet?.oda) ? (
              <>
                <div style={{
                  background: "#cccccc",
                  color: "#cc0000",
                  fontWeight: "bold",
                  textAlign: "center",
                  fontFamily: "Times New Roman, serif",
                  fontSize: "12px",
                  padding: "4px 0",
                  margin: "-8px -14px 8px -14px",
                }}>
                  Sohbet / Anlık Mesajlaşma
                </div>
                <table style={{ width:"100%", tableLayout: "fixed", borderCollapse: "collapse", fontSize:"11.5px", fontFamily:"Times New Roman, serif" }}>
                  <colgroup>
                    <col style={{ width: "38%" }} />
                    <col style={{ width: "62%" }} />
                  </colgroup>
                  <tbody>
                    {veri.sohbet?.servis && <tr>
                      <td style={{fontWeight:"bold", padding:"3px 8px 3px 0", verticalAlign:"top", color:"#000"}}>Sohbet Servisi / Anlık Mesajlaşma İstemcisi:</td>
                      <td style={{padding:"3px 0 3px 8px", verticalAlign:"top", color:"#000"}}>{veri.sohbet.servis}</td>
                    </tr>}
                    {veri.sohbet?.oda && <tr>
                      <td style={{fontWeight:"bold", padding:"3px 8px 3px 0", verticalAlign:"top", color:"#000"}}>Sohbet Odası Adı:</td>
                      <td style={{padding:"3px 0 3px 8px", verticalAlign:"top", color:"#000"}}>{veri.sohbet.oda}</td>
                    </tr>}
                  </tbody>
                </table>
              </>
            ) : null}
          </BolumKapsayici>
        )}

        {/* Şahıslar (Çocuk Mağdur, Alıcı, Şüpheli - Orijinal Rapor Sırasıyla) */}
        {veri.sahislar && veri.sahislar.length > 0 ? (
          veri.sahislar.map((k, idx) => {
            const baslikMetin = getSahisKirmiziBaslik(k, k.rol || "Şahıs", idx);
            const cropSrc = getSahisCropImg(k, bolumler);
            const sBid = `sahis-${idx}`;
            return (
              <BolumKapsayici
                key={idx}
                bolumId={sBid}
                kirmiziBaslik={baslikMetin}
                imgSrc={cropSrc}
                bantlar={getSahisBantlar(k, bolumler)}
                grupSecenekleri={sahisMevcutGruplar(k)}
                ipListesi={sahisIpListesi(k, veri.sectionB)}
              >
                <KisiTr kisi={sahisGrupFiltrele(k, secimCtx?.kapali, sBid)} baslik={k.baslikTr} />
              </BolumKapsayici>
            );
          })
        ) : (
          <>
            {veri.cocukMagdurlar.map((cm, idx) => (
              <BolumKapsayici
                bolumId={`cocukMagdur-${idx}`}
                key={idx}
                kirmiziBaslik={getSahisKirmiziBaslik(cm, "Çocuk Mağdur", idx)}
                imgSrc={bolumler?.childVictims?.[idx]}
                bantlar={bolumler?.sahisBantlari?.childVictims?.[idx]}
                grupSecenekleri={sahisMevcutGruplar(cm)}
                ipListesi={sahisIpListesi(cm, veri.sectionB)}
              >
                <KisiTr kisi={sahisGrupFiltrele(cm, secimCtx?.kapali, `cocukMagdur-${idx}`)} baslik={cm.rol || "Çocuk Mağdur"} />
              </BolumKapsayici>
            ))}
            {(veri.alicilar || []).map((al, idx) => {
              const aBaslik = getSahisKirmiziBaslik(al, "Alıcı", idx);
              const aBid = `alici-${idx}`;
              return (
                <BolumKapsayici
                  key={idx}
                  bolumId={aBid}
                  kirmiziBaslik={aBaslik}
                  imgSrc={bolumler?.recipients?.[idx]}
                  bantlar={bolumler?.sahisBantlari?.recipients?.[idx]}
                  grupSecenekleri={sahisMevcutGruplar(al)}
                  ipListesi={sahisIpListesi(al, veri.sectionB)}
                >
                  <KisiTr kisi={sahisGrupFiltrele(al, secimCtx?.kapali, aBid)} baslik="Alıcı" />
                </BolumKapsayici>
              );
            })}
            {veri.supheliler.map((s, idx) => (
              <BolumKapsayici
                bolumId={`supheli-${idx}`}
                key={idx}
                kirmiziBaslik={getSahisKirmiziBaslik(s, "Şüpheli", idx)}
                imgSrc={bolumler?.suspects?.[idx]}
                bantlar={bolumler?.sahisBantlari?.suspects?.[idx]}
                grupSecenekleri={sahisMevcutGruplar(s)}
                ipListesi={sahisIpListesi(s, veri.sectionB)}
              >
                <KisiTr kisi={sahisGrupFiltrele(s, secimCtx?.kapali, `supheli-${idx}`)} baslik="Şüpheli" />
              </BolumKapsayici>
            ))}
          </>
        )}

        {/* Ek Bilgiler (Additional Information) — Yalnızca raporda Additional Information bölümü varsa gösterilir */}
        {(bolumler?.additionalInfo || veri.mesajlasmalar.length > 0 || veri.urunAdi || veri.ekBilgiAciklamaTr || veri.ekBilgiGirisTr || veri.ekBilgiTeknikKisitNotuTr) && (
          <BolumKapsayici bolumId="additionalInfo" kirmiziBaslik="RAPORLAMA ESP TARAFINDAN GÖNDERİLEN EK BİLGİLER — ADDITIONAL INFORMATION" imgSrc={bolumler?.additionalInfo}>
            <div style={{
              background: "#d4d4d4",
              color: "#c04000",
              fontWeight: "bold",
              textAlign: "center",
              fontSize: "12px",
              padding: "4px 0",
              margin: "-8px -14px 8px -14px",
            }}>
              Raporlama ESP Tarafından Gönderilen Ek Bilgiler
            </div>
            {veri.ekBilgiTeknikKisitNotuTr && (
              <div style={{
                fontSize: "11px",
                fontFamily: "Times New Roman, serif",
                marginBottom: "6px",
                padding: "6px 8px",
                background: "#fff8f8",
                border: "1px solid #e0b4b4",
                color: "#900",
              }}>
                {veri.ekBilgiTeknikKisitNotuTr}
              </div>
            )}
            {veri.ekBilgiAciklamaTr && (
              <div
                contentEditable={!!setVeri}
                suppressContentEditableWarning
                spellCheck={false}
                title="Metni düzenlemek için tıklayın (Değişiklikler Word raporuna yansır)"
                onBlur={(e) => {
                  if (!setVeri) return;
                  const yeni = e.currentTarget.innerText.trim();
                  if (yeni && yeni !== veri.ekBilgiAciklamaTr) {
                    setVeri((prev) => ({ ...prev, ekBilgiAciklamaTr: yeni }));
                  }
                }}
                style={{
                  fontSize: "11.5px",
                  fontFamily: "Times New Roman, serif",
                  lineHeight: "1.45",
                  textAlign: "justify",
                  marginBottom: "8px",
                  color: "#000",
                  whiteSpace: "pre-line",
                  cursor: setVeri ? "text" : "default",
                  outline: "none",
                }}
              >
                {veri.ekBilgiAciklamaTr}
              </div>
            )}
            {veri.urunAdi && (
              <div style={{ fontSize: "11.5px", fontFamily: "Times New Roman, serif", marginBottom: "6px", color: "#000" }}>
                Üründe Gönderildi: {veri.urunAdi}
              </div>
            )}
            {veri.ekBilgiGirisTr && (
              <div style={{
                fontSize: "11.5px",
                fontFamily: "Times New Roman, serif",
                fontWeight: "bold",
                marginBottom: "6px",
                color: "#222",
              }}>
                {veri.ekBilgiGirisTr}
              </div>
            )}
            {/* Mesaj listesi – UTC→TSİ + Open-açık/close-kapalı + Satır Gizleme / Vurgulama / Canlı Düzenleme */}
            {veri.mesajlasmalar.length > 0 && (() => {
              const aktifSayi = veri.mesajlasmalar.filter((m) => !m.gizli).length;
              const vurguluVar = veri.mesajlasmalar.some((m) => m.vurgu);
              const gizliVar = veri.mesajlasmalar.some((m) => m.gizli);
              return (
                <div style={{ fontSize: "11px", fontFamily: "Times New Roman, serif", marginTop: "6px" }}>
                  {setVeri && veri.mesajlasmalar.length > 1 && (
                    <div style={{
                      display: "flex", alignItems: "center", justifyContent: "space-between", flexWrap: "wrap", gap: "6px",
                      background: "#f8fafc", border: "1px solid #cbd5e1", borderRadius: "4px", padding: "3px 8px", marginBottom: "6px",
                      fontFamily: "Segoe UI, Arial, sans-serif", fontSize: "10.5px", color: "#334155"
                    }}>
                      <span>
                        <strong>💬 Mesaj Yönetimi:</strong> {aktifSayi} / {veri.mesajlasmalar.length} satır raporda gösteriliyor
                        <span style={{ color: "#64748b", marginLeft: "6px" }}>(🖍️ Vurgula • ☑️ Gizle/Göster • ✏️ Metne tıkla düzenle)</span>
                      </span>
                      <div style={{ display: "flex", gap: "4px" }}>
                        {gizliVar && (
                          <button
                            type="button"
                            onClick={() => setVeri((prev) => ({
                              ...prev,
                              mesajlasmalar: prev.mesajlasmalar.map((x) => ({ ...x, gizli: false }))
                            }))}
                            style={{ fontSize: "10px", padding: "1px 6px", borderRadius: "3px", border: "1px solid #94a3b8", background: "#fff", cursor: "pointer", fontWeight: 600 }}
                          >
                            ✔ Tümünü Göster
                          </button>
                        )}
                        {vurguluVar && (
                          <button
                            type="button"
                            onClick={() => setVeri((prev) => ({
                              ...prev,
                              mesajlasmalar: prev.mesajlasmalar.map((x) => ({ ...x, gizli: !x.vurgu }))
                            }))}
                            title="Yalnızca sarı ile vurguladığınız kritik mesajları raporda bırakır, diğerlerini gizler"
                            style={{ fontSize: "10px", padding: "1px 6px", borderRadius: "3px", border: "1px solid #eab308", background: "#fef9c3", color: "#854d0e", cursor: "pointer", fontWeight: 600 }}
                          >
                            🎯 Sadece Vurgulananları Bırak
                          </button>
                        )}
                      </div>
                    </div>
                  )}
                  {veri.mesajlasmalar.map((m, i) => (
                    <div
                      key={i}
                      style={{
                        marginBottom: "3px",
                        display: "flex",
                        alignItems: "baseline",
                        gap: "4px",
                        opacity: m.gizli ? 0.38 : 1,
                        textDecoration: m.gizli ? "line-through" : "none",
                        background: m.vurgu && !m.gizli ? "#fef08a" : "transparent",
                        padding: m.vurgu && !m.gizli ? "1px 4px" : "0",
                        borderRadius: "3px",
                      }}
                    >
                      {setVeri && (
                        <span style={{ display: "inline-flex", alignItems: "center", gap: "2px", userSelect: "none", flexShrink: 0 }}>
                          <input
                            type="checkbox"
                            checked={!m.gizli}
                            title="Bu mesaj satırını Word raporuna dahil et / çıkar"
                            onChange={() => setVeri((prev) => {
                              const yeni = [...prev.mesajlasmalar];
                              yeni[i] = { ...yeni[i], gizli: !yeni[i].gizli };
                              return { ...prev, mesajlasmalar: yeni };
                            })}
                            style={{ margin: 0, cursor: "pointer", width: "11px", height: "11px" }}
                          />
                          <button
                            type="button"
                            title="Kritik suç unsuru olarak sarı vurgula (Word'de de vurgulu çıkar)"
                            onClick={() => setVeri((prev) => {
                              const yeni = [...prev.mesajlasmalar];
                              yeni[i] = { ...yeni[i], vurgu: !yeni[i].vurgu, gizli: false };
                              return { ...prev, mesajlasmalar: yeni };
                            })}
                            style={{
                              border: "none", background: m.vurgu ? "#facc15" : "transparent",
                              cursor: "pointer", padding: "0 2px", fontSize: "10px", borderRadius: "2px", lineHeight: 1
                            }}
                          >
                            🖍️
                          </button>
                        </span>
                      )}
                      <span style={{ textDecoration: "underline", flexShrink: 0 }}>[{m.baslik}]</span>
                      {m.icerik && (
                        <span
                          contentEditable={!!setVeri}
                          suppressContentEditableWarning
                          spellCheck={false}
                          title="Mesaj çevirisini düzenlemek için tıklayın"
                          onBlur={(e) => {
                            if (!setVeri) return;
                            const yeniMetin = e.currentTarget.innerText.trim();
                            if (yeniMetin !== openCloseTr(m.icerik)) {
                              setVeri((prev) => {
                                const yeni = [...prev.mesajlasmalar];
                                yeni[i] = { ...yeni[i], icerik: yeniMetin };
                                return { ...prev, mesajlasmalar: yeni };
                              });
                            }
                          }}
                          style={{
                            marginLeft: "2px",
                            fontWeight: m.vurgu ? "bold" : "normal",
                            cursor: setVeri ? "text" : "default",
                            outline: "none",
                            flex: 1,
                          }}
                        >
                          {openCloseTr(m.icerik)}
                        </span>
                      )}
                    </div>
                  ))}
                </div>
              );
            })()}
            {/* Mesajlaşma varsa ve tekil dosya notu basılmadıysa genel notları göster */}
            {(!veri.dosyalar || veri.dosyalar.length === 0) && veri.espDosyaIncelemeNotu && (
              <div style={{ marginTop: "8px", padding: "6px 10px", background: "#fcfcfc", border: "1px solid #e0e0e0", fontSize: "10.5px", lineHeight: "1.4", textAlign: "justify" }}>
                <strong>Dosya İnceleme Durumu: </strong>{veri.espDosyaIncelemeNotu}
              </div>
            )}
            {(!veri.dosyalar || veri.dosyalar.length === 0) && veri.espMedyaPaylasimNotu && (
              <div style={{ marginTop: "6px", padding: "6px 10px", background: "#fcfcfc", border: "1px solid #e0e0e0", fontSize: "10.5px", lineHeight: "1.4", textAlign: "justify" }}>
                <strong>Medya Kaynağı: </strong>{veri.espMedyaPaylasimNotu}
              </div>
            )}
          </BolumKapsayici>
        )}

        {/* Yüklenen Dosya Bilgileri (Uploaded File Information) — Kırmızı Başlık ve Orijinal Ekran Alıntısı Sistemi */}
        {((veri.dosyalar && veri.dosyalar.length > 0) || veri.yuklenenDosyaSayisi || (bolumler?.uploadedFileCrops && bolumler.uploadedFileCrops.length > 0)) && (() => {
          const ufCrops = bolumler?.uploadedFileCrops || [];
          const dosyaSayisi = veri.dosyalar ? veri.dosyalar.length : 0;
          const hasSummaryCrop = ufCrops.length > dosyaSayisi;
          const summaryCrop = hasSummaryCrop ? ufCrops[0] : null;
          const fileCrops = hasSummaryCrop ? ufCrops.slice(1) : ufCrops;

          const ufEt = {
            fontWeight: "bold",
            padding: "3px 8px 3px 0",
            verticalAlign: "top",
            wordBreak: "break-word",
            overflowWrap: "break-word",
            width: "43%",
            color: "#000",
            boxSizing: "border-box"
          };
          const ufDg = {
            verticalAlign: "top",
            wordBreak: "break-word",
            overflowWrap: "break-word",
            padding: "3px 0 3px 8px",
            width: "57%",
            color: "#000",
            boxSizing: "border-box"
          };

          return (
            <>
              {(summaryCrop || veri.yuklenenDosyaSayisi) && (
                <BolumKapsayici bolumId="ufSummary" kirmiziBaslik="YÜKLENEN DOSYA BİLGİLERİ — UPLOADED FILE INFORMATION" imgSrc={summaryCrop}>
                  <div style={{
                    background: "#cccccc",
                    color: "#cc0000",
                    fontWeight: "bold",
                    textAlign: "center",
                    fontSize: "12px",
                    padding: "4px 0",
                    margin: "-8px -14px 8px -14px",
                    fontFamily: "Times New Roman, serif"
                  }}>
                    Yüklenen Dosya Bilgileri
                  </div>
                  <table style={{ width: "100%", tableLayout: "fixed", borderCollapse: "collapse", fontSize: "11.5px", fontFamily: "Times New Roman, serif" }}>
                    <colgroup>
                      <col style={{ width: "43%" }} />
                      <col style={{ width: "57%" }} />
                    </colgroup>
                    <tbody>
                      <tr>
                        <td style={ufEt}>Yüklenen dosya sayısı:</td>
                        <td style={ufDg}>{veri.yuklenenDosyaSayisi || dosyaSayisi}</td>
                      </tr>
                    </tbody>
                  </table>
                </BolumKapsayici>
              )}

              {(veri.dosyalar || []).map((d, dIdx) => (
                <React.Fragment key={`uf_block_${dIdx}`}>
                  <BolumKapsayici
                    bolumId={`ufFile-${dIdx}`}
                    kirmiziBaslik={`YÜKLENEN DOSYA BİLGİLERİ (DOSYA #${dIdx + 1}${d.dosyaAdi ? ` — ${d.dosyaAdi.toUpperCase()}` : ""}) — UPLOADED FILE INFORMATION`}
                    imgSrc={fileCrops[dIdx]}
                  >
                  <div style={{
                    background: "#cccccc",
                    color: "#cc0000",
                    fontWeight: "bold",
                    textAlign: "center",
                    fontSize: "12px",
                    padding: "4px 0",
                    margin: "-8px -14px 8px -14px",
                    fontFamily: "Times New Roman, serif"
                  }}>
                    Yüklenen Dosya Bilgileri
                  </div>
                  <table style={{ width: "100%", tableLayout: "fixed", borderCollapse: "collapse", fontSize: "11.5px", fontFamily: "Times New Roman, serif" }}>
                    <colgroup>
                      <col style={{ width: "43%" }} />
                      <col style={{ width: "57%" }} />
                    </colgroup>
                    <tbody>
                      <tr>
                        <td style={ufEt}>Dosya Adı:</td>
                        <td style={{ ...ufDg, wordBreak: "break-all" }}>{d.dosyaAdi}</td>
                      </tr>
                      <tr>
                        <td style={ufEt}>MD5:</td>
                        <td style={{ ...ufDg, wordBreak: "break-all" }}>{d.md5}</td>
                      </tr>
                      {d.orijinalDosyaAdi && (
                        <tr>
                          <td style={ufEt}>Dosyayla İlişkili Orijinal Dosya Adı:</td>
                          <td style={{ ...ufDg, wordBreak: "break-all" }}>{d.orijinalDosyaAdi}</td>
                        </tr>
                      )}
                      {d.pdnaHash && (
                        <tr>
                          <td style={ufEt}>Dosyanın Orijinal İkili Özeti (pdna):</td>
                          <td style={{ ...ufDg, wordBreak: "break-all" }}>{d.pdnaHash}</td>
                        </tr>
                      )}
                      {d.espGoruntuleme && (
                        <tr>
                          <td style={ufEt}>Raporlama ESP'si yüklenen dosyanın tüm içeriğini görüntüledi mi?</td>
                          <td style={ufDg}>{d.espGoruntuleme}</td>
                        </tr>
                      )}
                      {d.exifGoruntuleme && (
                        <tr>
                          <td style={ufEt}>Raporlama ESP'si yüklenen dosyanın EXIF verilerini görüntüledi mi?</td>
                          <td style={ufDg}>{d.exifGoruntuleme}</td>
                        </tr>
                      )}
                      {d.kamuAcik && (
                        <tr>
                          <td style={ufEt}>Yüklenen dosyanın tüm içeriği herkese açık mıydı?</td>
                          <td style={ufDg}>{d.kamuAcik}</td>
                        </tr>
                      )}
                      {d.siniflandirma && (
                        <tr>
                          <td style={ufEt}>
                            <div>ESP Tarafından Görüntü Sınıflandırması:</div>
                            <div>(Daha fazla açıklama için Bölüm B'ye bakınız)</div>
                          </td>
                          <td style={ufDg}>{d.siniflandirma}</td>
                        </tr>
                      )}
                      {d.orijinalUrl && (
                        <tr>
                          <td style={ufEt}>Dosyanın Bulunduğu Orijinal URL:</td>
                          <td style={{ ...ufDg, wordBreak: "break-all" }}>{d.orijinalUrl}</td>
                        </tr>
                      )}
                      {d.ekBilgi && (
                        <tr>
                          <td style={ufEt}>Ek Bilgiler:</td>
                          <td style={ufDg}>
                            <div
                              contentEditable={!!setVeri}
                              suppressContentEditableWarning
                              spellCheck={false}
                              title="Metni düzenlemek için tıklayın"
                              onBlur={(e) => {
                                if (!setVeri) return;
                                const yeni = e.currentTarget.innerText.trim();
                                if (yeni && yeni !== d.ekBilgi) {
                                  setVeri((prev) => {
                                    const yeniDosyalar = [...(prev.dosyalar || [])];
                                    yeniDosyalar[dIdx] = { ...yeniDosyalar[dIdx], ekBilgi: yeni };
                                    return { ...prev, dosyalar: yeniDosyalar };
                                  });
                                }
                              }}
                              style={{
                                whiteSpace: "pre-line",
                                lineHeight: "1.35",
                                cursor: setVeri ? "text" : "default",
                                outline: "none"
                              }}
                            >
                              {d.ekBilgi}
                            </div>
                          </td>
                        </tr>
                      )}
                    </tbody>
                  </table>
                  {d.kaynakBilgileri && d.kaynakBilgileri.length > 0 && (
                    <div style={{ marginTop: "12px" }}>
                      <div style={{ fontWeight: "bold", fontSize: "11.5px", fontFamily: "Times New Roman, serif", marginBottom: "8px", color: "#000" }}>
                        Kaynak Bilgileri:
                      </div>
                      <table style={{ width: "100%", borderCollapse: "collapse", fontSize: "11.5px", fontFamily: "Times New Roman, serif" }}>
                        <thead>
                          <tr style={{ textAlign: "left" }}>
                            <th style={{ padding: "2px 6px 4px 0", fontWeight: "bold", width: "26%" }}>Tür</th>
                            <th style={{ padding: "2px 6px 4px 0", fontWeight: "bold", width: "32%" }}>Değer</th>
                            <th style={{ padding: "2px 6px 4px 0", fontWeight: "bold", width: "18%" }}>Olay</th>
                            <th style={{ padding: "2px 0 4px 0", fontWeight: "bold", width: "24%" }}>Tarih/Saat</th>
                          </tr>
                        </thead>
                        <tbody>
                          {d.kaynakBilgileri.map((kb, kIdx) => (
                            <tr key={kIdx}>
                              <td style={{ padding: "2px 6px 2px 0" }}>{kb.turTr}</td>
                              <td style={{ padding: "2px 6px 2px 0" }}>{kb.deger}</td>
                              <td style={{ padding: "2px 6px 2px 0" }}>{kb.olayTr}</td>
                              <td style={{ padding: "2px 0 2px 0" }}>{kb.tarihTsi}</td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                  )}
                </BolumKapsayici>

                {/* 🎬 / 🖼️ Eşleşen Medya (12 Kare Video Kesiti veya Resim) — (Yüklenen Dosya Bilgileri) Tablosunun Hemen Altında */}
                {(() => {
                  const dAnahtar = (d.dosyaAdi || "").toLowerCase().trim();
                  const dAnahtarOrij = (d.orijinalDosyaAdi || "").toLowerCase().trim();
                  const dMedya = eslMediaMap[dAnahtar]
                    || (dAnahtarOrij ? eslMediaMap[dAnahtarOrij] : null)
                    || Object.values(eslMediaMap).find(m => {
                         const mName = (m.fileName || "").toLowerCase().trim();
                         return mName === dAnahtar || (dAnahtar && (mName.includes(dAnahtar) || dAnahtar.includes(mName)));
                       })
                    || d.medya;

                  return (
                    <div style={{ marginTop: "6px", marginBottom: "14px" }}>
                      {dMedya?.durum === "isleniyor" && (
                        <div style={{
                          background: "#f0fdf4",
                          border: "1px dashed #22c55e",
                          borderRadius: "6px",
                          padding: "14px",
                          textAlign: "center",
                          color: "#15803d",
                          fontFamily: "Segoe UI, sans-serif",
                          fontSize: "12.5px",
                          fontWeight: 600
                        }}>
                          <div style={{ fontSize: "22px", marginBottom: "4px" }}>⏳</div>
                          <div>{dMedya.fileName || d.dosyaAdi} işleniyor...</div>
                          <div style={{ fontSize: "11px", color: "#166534", marginTop: "3px" }}>
                            {dMedya.progress ? `12 kare anlık video kesiti yakalanıyor (${dMedya.progress}/12)...` : "Media Player Classic tarzında 12 anlık kesit çıkarılıyor..."}
                          </div>
                        </div>
                      )}

                      {dMedya?.dataUrl && dMedya?.durum !== "isleniyor" && (
                        <div style={{
                          background: "#ffffff",
                          border: "1px solid #cbd5e1",
                          borderRadius: "4px",
                          padding: "8px 10px",
                          boxShadow: "0 1px 4px rgba(0,0,0,0.06)"
                        }}>
                          <div style={{
                            display: "flex",
                            justifyContent: "space-between",
                            alignItems: "center",
                            marginBottom: "6px",
                            paddingBottom: "4px",
                            borderBottom: "1px solid #e2e8f0",
                            fontSize: "11px",
                            fontFamily: "Segoe UI, sans-serif"
                          }}>
                            <div style={{ display: "flex", alignItems: "center", gap: "6px", flexWrap: "wrap" }}>
                              <span style={{ fontWeight: 700, color: dMedya.isVideo ? "#1d4ed8" : "#059669" }}>
                                {dMedya.isVideo ? "🎬 Video İnceleme Kesitleri (12 Kare — MPC-HC Standartı)" : "🖼️ Eşleşen Resim Dosyası"}
                              </span>
                              <span style={{ color: "#64748b" }}>
                                {dMedya.fileName || d.dosyaAdi} {dMedya.boyutMetin ? `• ${dMedya.boyutMetin}` : ""} {dMedya.resolution ? `• ${dMedya.resolution}` : ""} {dMedya.sureMetin ? `• ${dMedya.sureMetin}` : ""}
                              </span>
                            </div>
                            <div style={{ display: "flex", gap: "5px" }}>
                              <label style={{
                                fontSize: "10.5px", padding: "1px 6px", borderRadius: "3px",
                                background: "#eff6ff", border: "1px solid #bfdbfe", color: "#1d4ed8",
                                cursor: "pointer", fontWeight: 600
                              }}>
                                🔄 Değiştir
                                <input
                                  type="file"
                                  accept="video/*,image/*"
                                  onChange={(e) => {
                                    const file = e.target.files?.[0];
                                    if (file && tekMedyaDosyasiIsle) tekMedyaDosyasiIsle(file, d.dosyaAdi);
                                  }}
                                  style={{ display: "none" }}
                                />
                              </label>
                              <button
                                type="button"
                                onClick={() => medyaKaldir && medyaKaldir(dAnahtar)}
                                style={{
                                  fontSize: "10.5px", padding: "1px 6px", borderRadius: "3px",
                                  background: "#fef2f2", border: "1px solid #fecaca", color: "#dc2626",
                                  cursor: "pointer", fontWeight: 600
                                }}
                              >
                                ✕ Kaldır
                              </button>
                            </div>
                          </div>

                          <div style={{ textAlign: "center", overflowX: "auto" }}>
                            <img
                              src={dMedya.dataUrl}
                              alt={d.dosyaAdi || "Medya görseli"}
                              style={{
                                width: dMedya.isVideo || (dMedya.width > 615) ? "100%" : (dMedya.width ? `${dMedya.width}px` : "auto"),
                                maxWidth: "100%",
                                height: "auto",
                                display: "block",
                                margin: "0 auto",
                                border: "1.5pt solid #000",
                                borderRadius: "2px"
                              }}
                            />
                          </div>
                        </div>
                      )}

                      {!dMedya && (
                        <div style={{
                          border: "1px dashed #cbd5e1",
                          borderRadius: "4px",
                          padding: "6px 10px",
                          background: "#f8fafc",
                          display: "flex",
                          justifyContent: "space-between",
                          alignItems: "center",
                          flexWrap: "wrap",
                          gap: "6px",
                          fontFamily: "Segoe UI, sans-serif",
                          fontSize: "11px"
                        }}>
                          <div style={{ display: "flex", alignItems: "center", gap: "6px", color: "#64748b" }}>
                            <span>📁</span>
                            <span>
                              Bu dosya için henüz medya eklenmedi (<strong>{d.dosyaAdi}</strong>).
                            </span>
                          </div>
                          <div style={{ display: "flex", gap: "6px", flexWrap: "wrap" }}>
                            <label style={{
                              display: "inline-flex", alignItems: "center", gap: "4px",
                              fontSize: "10.5px", padding: "2px 8px", borderRadius: "4px",
                              background: "#0284c7", color: "#fff", cursor: "pointer", fontWeight: 600
                            }}>
                              🎬 Medya Seç (Video / Resim)
                              <input
                                type="file"
                                accept="video/*,image/*"
                                onChange={(e) => {
                                  const file = e.target.files?.[0];
                                  if (file && tekMedyaDosyasiIsle) tekMedyaDosyasiIsle(file, d.dosyaAdi);
                                }}
                                style={{ display: "none" }}
                              />
                            </label>
                            <label style={{
                              display: "inline-flex", alignItems: "center", gap: "4px",
                              fontSize: "10.5px", padding: "2px 8px", borderRadius: "4px",
                              background: "#334155", color: "#fff", cursor: "pointer", fontWeight: 600
                            }}>
                              📁 Reported ESP Files Klasörü
                              <input
                                type="file"
                                webkitdirectory=""
                                directory=""
                                multiple
                                onChange={(e) => {
                                  const files = Array.from(e.target.files || []);
                                  if (files.length > 0 && cokluMedyaIsle) cokluMedyaIsle(files);
                                }}
                                style={{ display: "none" }}
                              />
                            </label>
                          </div>
                        </div>
                      )}
                    </div>
                  );
                })()}

                {/* Dosya İnceleme ve Değerlendirme Standart Word Yazısı Formatı (Tablo Dışında) */}
                {(() => {
                  const yorumParagraflari =
                    d.dosyaYorumu ||
                    formatliDosyaYorumuOlustur(aktifFormat, dosyaAnalizYorumuOlustur, veri, d, kdmBilgi);
                  const ozelVaryantlar =
                    aktifFormat?.dosyaAlt?.mod === "ozel" && Array.isArray(aktifFormat.dosyaAlt?.sablonlar)
                      ? aktifFormat.dosyaAlt.sablonlar
                      : [];
                  if (!yorumParagraflari || yorumParagraflari.length === 0) return null;
                  return (
                    <>
                      {ozelVaryantlar.length > 1 && setVeri && (
                        <div style={{ display: "flex", justifyContent: "flex-end", alignItems: "center", gap: 6, marginTop: 6, fontFamily: "Segoe UI, Arial, sans-serif", fontSize: 11 }}>
                          <span style={{ color: "#475569", fontWeight: 600 }}>📋 Dosya Matbu Şablonu:</span>
                          <select
                            value={d.seciliSablonId || aktifFormat.dosyaAlt?.aktifSablonId || ozelVaryantlar[0]?.id}
                            onChange={(e) => {
                              const yeniId = e.target.value;
                              setVeri((prev) => {
                                const yeniDosyalar = [...(prev.dosyalar || [])];
                                if (yeniDosyalar[dIdx]) {
                                  const kopyaD = { ...yeniDosyalar[dIdx], seciliSablonId: yeniId };
                                  delete kopyaD.dosyaYorumu;
                                  yeniDosyalar[dIdx] = kopyaD;
                                }
                                return { ...prev, dosyalar: yeniDosyalar };
                              });
                            }}
                            style={{ padding: "2px 6px", borderRadius: 4, border: "1px solid #94a3b8", fontSize: 11 }}
                          >
                            {ozelVaryantlar.map((sv) => (
                              <option key={sv.id} value={sv.id}>
                                {sv.ad}
                              </option>
                            ))}
                          </select>
                        </div>
                      )}
                    <div
                      contentEditable={!!setVeri}
                      suppressContentEditableWarning
                      spellCheck={false}
                      title="Metni düzenlemek için tıklayın (Değişiklikler Word raporuna yansır)"
                      onBlur={(e) => {
                        if (!setVeri) return;
                        const yeni = e.currentTarget.innerText.trim().split("\n").map(s => s.trim()).filter(Boolean);
                        if (yeni.length > 0) {
                          setVeri((prev) => {
                            const yeniDosyalar = [...(prev.dosyalar || [])];
                            if (yeniDosyalar[dIdx]) {
                              yeniDosyalar[dIdx] = { ...yeniDosyalar[dIdx], dosyaYorumu: yeni };
                            }
                            return { ...prev, dosyalar: yeniDosyalar };
                          });
                        }
                      }}
                      style={{
                        marginTop: "10px",
                        marginBottom: "20px",
                        fontFamily: "Times New Roman, serif",
                        fontSize: "12pt",
                        lineHeight: "1.4",
                        outline: "none",
                        cursor: setVeri ? "text" : "default"
                      }}
                    >
                      {yorumParagraflari.map((yp, ypIdx) => (
                        <p key={ypIdx} style={{
                          margin: "0 0 4px 0",
                          textIndent: "1.25cm",
                          textAlign: "justify",
                          color: "#000"
                        }}>
                          {yp}
                        </p>
                      ))}
                    </div>
                    </>
                  );
                })()}
              </React.Fragment>
              ))}
            </>
          );
        })()}

        {/* Bölüm A Kapanış Notu (This concludes Section A - Resim 3) – Section B'den hemen önce */}
        {(bolumler?.sectionAConcludes || veri.hasSectionAConcludes) && (
          <BolumKapsayici bolumId="sectionAConcludes" kirmiziBaslik="BÖLÜM A KAPANIŞ NOTU — THIS CONCLUDES SECTION A" imgSrc={bolumler?.sectionAConcludes}>
            <div style={{
              border: "1px solid #333",
              padding: "8px 12px",
              fontSize: "11px",
              fontFamily: "Times New Roman, serif",
              lineHeight: "1.4",
              textAlign: "justify",
              color: "#222",
              background: "#fafafa",
            }}>
              {BOLUM_A_KAPANIS_TR}
            </div>
          </BolumKapsayici>
        )}

        {/* Bölüm B: NCMEC Sistemleri Tarafından Eklenen Otomatik Bilgiler */}
        {(bolumler?.secBIntro || bolumler?.sectionB?.length > 0 || veri.sectionB) && (
          <>
            {/* 1) Bölüm B Giriş (Section B Intro) */}
            <BolumKapsayici bolumId="secBIntro" kirmiziBaslik="BÖLÜM B: OTOMATİK BİLGİLER — SECTION B: AUTOMATED INFORMATION ADDED BY NCMEC SYSTEMS" imgSrc={bolumler?.secBIntro || (bolumler?.sectionB?.[0] && !bolumler?.secBSuspectIp ? bolumler?.sectionB?.[0] : null)}>
              <div style={{
                border: "1px solid #333",
                padding: "8px 12px",
                fontSize: "11px",
                lineHeight: "1.35",
                textAlign: "justify",
                marginBottom: "8px",
                background: "#fcfcfc",
              }}>
                {BOLUM_B_KUTU_TR}
              </div>
              <div style={{ fontSize: "11px", fontWeight: "bold", color: "#333" }}>
                PDF Oluşturulma Tarihi: {veri.sectionB?.pdfTarihTsi || veri.sectionC?.pdfTarihTsi || veri.ncmecAlisTarihi || "-"}
              </div>
            </BolumKapsayici>

            {/* 2) Otomatik Bilgilerin Açıklaması (Explanation of Automated Information) */}
            <BolumKapsayici bolumId="secBExplanation" kirmiziBaslik="OTOMATİK BİLGİLERİN AÇIKLAMASI — EXPLANATION OF AUTOMATED INFORMATION" imgSrc={bolumler?.secBExplanation}>
              <div style={{
                background: "#d4d4d4",
                color: "#c04000",
                fontWeight: "bold",
                textAlign: "center",
                fontSize: "12px",
                padding: "4px 0",
                margin: "-8px -14px 8px -14px",
                fontFamily: "Times New Roman, serif"
              }}>
                {BOLUM_B_ACIKLAMA_BASLIK_TR}
              </div>
              <div style={{ fontSize: "11px", lineHeight: "1.4", textAlign: "justify", marginBottom: "6px" }}>
                <strong>{BOLUM_B_GEO_LOOKUP_TR}</strong>
              </div>
              <div style={{ fontSize: "10.5px", fontStyle: "italic", lineHeight: "1.35", textAlign: "justify", color: "#333" }}>
                {BOLUM_B_GEO_NOT_TR}
              </div>
            </BolumKapsayici>

            {/* 2b) Yüklenen Dosyalar Hakkında Ek Bilgiler (Further Information on Uploaded Files) */}
            {(bolumler?.secBFurtherInfo || veri.sectionB?.furtherInfo) && (
              <BolumKapsayici bolumId="secBFurtherInfo" kirmiziBaslik="YÜKLENEN DOSYALAR HAKKINDA EK BİLGİLER — FURTHER INFORMATION ON UPLOADED FILES" imgSrc={bolumler?.secBFurtherInfo}>
                {/* 1. Gri Başlık Bandı */}
                <div style={{
                  background: "#d4d4d4",
                  color: "#c04000",
                  fontWeight: "bold",
                  textAlign: "center",
                  fontSize: "12px",
                  padding: "4px 0",
                  margin: "-8px -14px 8px -14px",
                  fontFamily: "Times New Roman, serif"
                }}>
                  Yüklenen Dosyalar Hakkında Ek Bilgiler (Further Information on Uploaded Files)
                </div>

                {/* Kategori Başına Yüklenen Dosya Sayısı */}
                <div style={{ fontSize: "11px", fontFamily: "Times New Roman, serif", margin: "6px 0 2px 0" }}>
                  <strong>Kategori başına yüklenen dosya sayısı:</strong>
                </div>
                <div style={{ fontSize: "11.5px", fontFamily: "Times New Roman, serif", fontWeight: "bold", marginLeft: "8px", marginBottom: "8px" }}>
                  {veri.sectionB?.furtherInfo?.kategoriDagilimi || "B1: 1"}
                </div>

                {/* Açıklama Metni */}
                <div style={{ fontSize: "11px", fontFamily: "Times New Roman, serif", marginBottom: "8px", color: "#222" }}>
                  Aşağıdaki sınıflandırma sistemi çeşitli ESP'ler tarafından Ocak 2014'te oluşturulmuş ve Haziran 2022'de güncellenmiştir:
                </div>

                {/* 1. TABLO: Matris Tablosu (Content Ranking) */}
                <table style={{ width: "100%", borderCollapse: "collapse", fontSize: "11px", fontFamily: "Times New Roman, serif", marginBottom: "10px", border: "1px solid #777" }}>
                  <thead>
                    <tr style={{ background: "#777", color: "#fff" }}>
                      <th style={{ width: "8%", padding: "5px 6px", border: "1px solid #555" }}></th>
                      <th style={{ width: "52%", padding: "5px 8px", border: "1px solid #555", textAlign: "left" }}>İçerik Derecelendirmesi (Content Ranking)</th>
                      <th style={{ width: "20%", padding: "5px 8px", border: "1px solid #555", textAlign: "center" }}>1</th>
                      <th style={{ width: "20%", padding: "5px 8px", border: "1px solid #555", textAlign: "center" }}>2</th>
                    </tr>
                  </thead>
                  <tbody>
                    <tr>
                      <td style={{ padding: "5px 6px", border: "1px solid #777", background: "#f2f2f2", textAlign: "center", fontWeight: "bold" }}>A</td>
                      <td style={{ padding: "5px 8px", border: "1px solid #777" }}>Ergenlik Öncesi Küçük (Prepubescent Minor)</td>
                      <td style={{ padding: "5px 8px", border: "1px solid #777", textAlign: "center", fontWeight: "bold" }}>A1</td>
                      <td style={{ padding: "5px 8px", border: "1px solid #777", textAlign: "center", fontWeight: "bold" }}>A2</td>
                    </tr>
                    <tr>
                      <td style={{ padding: "5px 6px", border: "1px solid #777", background: "#f2f2f2", textAlign: "center", fontWeight: "bold" }}>B</td>
                      <td style={{ padding: "5px 8px", border: "1px solid #777" }}>Ergenlik Dönemindeki Küçük (Pubescent Minor)</td>
                      <td style={{ padding: "5px 8px", border: "1px solid #777", textAlign: "center", fontWeight: "bold" }}>B1</td>
                      <td style={{ padding: "5px 8px", border: "1px solid #777", textAlign: "center", fontWeight: "bold" }}>B2</td>
                    </tr>
                  </tbody>
                </table>

                {/* 2. TABLO: Tanımlar Tablosu (Rank, Term, Definition) */}
                <table style={{ width: "100%", borderCollapse: "collapse", fontSize: "11px", fontFamily: "Times New Roman, serif", marginBottom: "12px", border: "1px solid #777" }}>
                  <thead>
                    <tr style={{ background: "#777", color: "#fff" }}>
                      <th style={{ width: "10%", padding: "5px 6px", border: "1px solid #555", textAlign: "center" }}>Derece (Rank)</th>
                      <th style={{ width: "24%", padding: "5px 8px", border: "1px solid #555", textAlign: "left" }}>Terim (Term)</th>
                      <th style={{ width: "66%", padding: "5px 8px", border: "1px solid #555", textAlign: "left" }}>Tanım (Definition)</th>
                    </tr>
                  </thead>
                  <tbody>
                    <tr>
                      <td style={{ padding: "6px", border: "1px solid #777", textAlign: "center", fontWeight: "bold", verticalAlign: "top" }}>1</td>
                      <td style={{ padding: "6px 8px", border: "1px solid #777", fontWeight: "bold", verticalAlign: "top" }}>Cinsel Eylem (Sex Act)</td>
                      <td style={{ padding: "6px 8px", border: "1px solid #777", textAlign: "justify", lineHeight: "1.35", verticalAlign: "top" }}>
                        Aynı veya karşı cinsten kişiler arasında olup olmadığına bakılmaksızın cinsel ilişki (genital-genital, oral-genital, anal-genital veya oral-anal dahil), hayvanlarla cinsel ilişki (bestialite), mastürbasyon, sadist veya mazoşist istismar, aşağılama veya yukarıdakilerin ciddi edebi, sanatsal, siyasi veya bilimsel değerden yoksun olan her türlü tasviri.
                      </td>
                    </tr>
                    <tr>
                      <td style={{ padding: "6px", border: "1px solid #777", textAlign: "center", fontWeight: "bold", verticalAlign: "top" }}>2</td>
                      <td style={{ padding: "6px 8px", border: "1px solid #777", fontWeight: "bold", verticalAlign: "top" }}>Müstehcen Teşhir (Lascivious Exhibition)</td>
                      <td style={{ padding: "6px 8px", border: "1px solid #777", textAlign: "justify", lineHeight: "1.35", verticalAlign: "top" }}>
                        Herhangi bir kişinin anüs, cinsel organ veya kasık bölgesinin müstehcen teşhirini tasvir eden, bir küçüğün müstehcen teşhirde bulunduğu veya cinsel açıdan bariz davranışlarla bağlantılı olarak kullanıldığı; odak noktasının çocuğun anüsü, cinsel organı veya kasık bölgesi üzerinde olduğu ve tasvirin izleyicide cinsel bir tepki uyandırmayı amaçladığı veya tasarladığı durumlar dahil ancak bunlarla sınırlı olmamak üzere her türlü tasvir.
                      </td>
                    </tr>
                  </tbody>
                </table>

                {/* 2. Gri Başlık Bandı: Uploaded File Information */}
                <div style={{
                  background: "#d4d4d4",
                  color: "#c04000",
                  fontWeight: "bold",
                  textAlign: "center",
                  fontSize: "12px",
                  padding: "4px 0",
                  margin: "0 -14px 8px -14px",
                  fontFamily: "Times New Roman, serif"
                }}>
                  Yüklenen Dosya Bilgileri (Uploaded File Information)
                </div>

                {/* File Tag(s) Açıklaması */}
                <div style={{ fontSize: "10.5px", fontFamily: "Times New Roman, serif", lineHeight: "1.4", textAlign: "justify", color: "#222" }}>
                  <strong>Dosya Etiketi / Etiketleri [File Tag(s)]:</strong> Otomatik dosya sınıflandırması, bu raporda yüklenen dosyaların NCMEC tarafından incelenmesine <strong>VEYA</strong> bir veya daha fazla yüklenen dosyanın, bu raporun PDF'inin oluşturulduğu tarihte NCMEC tarafından daha önce incelenmiş ve sınıflandırılmış görsel olarak benzer dosyalarla "Hash Eşleşmesi" (Hash Match) yapmasına dayanmaktadır.
                </div>
              </BolumKapsayici>
            )}

            {/* 2b-alt) Yüklenen Dosya Bilgileri (Bölüm B içinde Further Information olmadan doğrudan Uploaded File Information gelirse) */}
            {!bolumler?.secBFurtherInfo && !veri.sectionB?.furtherInfo && (bolumler?.secBUploadedFileInfo || veri.sectionB?.hasFileTagsNote) && (
              <BolumKapsayici bolumId="secBUploadedFileInfo" kirmiziBaslik="YÜKLENEN DOSYA BİLGİLERİ — UPLOADED FILE INFORMATION" imgSrc={bolumler?.secBUploadedFileInfo}>
                <div style={{
                  background: "#d4d4d4",
                  color: "#c04000",
                  fontWeight: "bold",
                  textAlign: "center",
                  fontSize: "12px",
                  padding: "4px 0",
                  margin: "-8px -14px 8px -14px",
                  fontFamily: "Times New Roman, serif"
                }}>
                  Yüklenen Dosya Bilgileri (Uploaded File Information)
                </div>
                <div style={{ fontSize: "10.5px", fontFamily: "Times New Roman, serif", lineHeight: "1.4", textAlign: "justify", color: "#222" }}>
                  <strong>Dosya Etiketi / Etiketleri [File Tag(s)]:</strong> Otomatik dosya sınıflandırması, bu raporda yüklenen dosyaların NCMEC tarafından incelenmesine <strong>VEYA</strong> bir veya daha fazla yüklenen dosyanın, bu raporun PDF'inin oluşturulduğu tarihte NCMEC tarafından daha önce incelenmiş ve sınıflandırılmış görsel olarak benzer dosyalarla "Hash Eşleşmesi" (Hash Match) yapmasına dayanmaktadır.
                </div>
              </BolumKapsayici>
            )}

            {/* 2c) Dosyalar ve Sınıflandırma (Files and Categorization) */}
            {(bolumler?.secBFilesCat || veri.sectionB?.dosyaSiniflandirma?.length > 0) && (
              <BolumKapsayici bolumId="secBFilesCat" kirmiziBaslik="DOSYALAR VE SINIFLANDIRMA — FILES AND CATEGORIZATION" imgSrc={bolumler?.secBFilesCat}>
                <div style={{
                  background: "#cccccc",
                  color: "#cc0000",
                  fontWeight: "bold",
                  textAlign: "center",
                  fontSize: "12px",
                  padding: "4px 0",
                  margin: "-8px -14px 8px -14px",
                  fontFamily: "Times New Roman, serif"
                }}>
                  Dosyalar ve Sınıflandırma — Files and Categorization
                </div>
                <table style={{ width: "100%", borderCollapse: "collapse", fontSize: "10.5px", border: "1px solid #ccc" }}>
                  <thead>
                    <tr style={{ background: "#f0f0f0", textAlign: "left" }}>
                      <th style={{ padding: "4px 6px", border: "1px solid #ccc" }}>Dosya Adı</th>
                      <th style={{ padding: "4px 6px", border: "1px solid #ccc" }}>MD5 Özeti</th>
                      <th style={{ padding: "4px 6px", border: "1px solid #ccc" }}>Sınıflandırma</th>
                    </tr>
                  </thead>
                  <tbody>
                    {(veri.sectionB?.dosyaSiniflandirma || []).map((f, fIdx) => (
                      <tr key={fIdx}>
                        <td style={{ padding: "3px 6px", border: "1px solid #ccc", wordBreak: "break-all", fontWeight: "bold" }}>{f.dosyaAdi}</td>
                        <td style={{ padding: "3px 6px", border: "1px solid #ccc", fontFamily: "Times New Roman, serif" }}>{f.md5}</td>
                        <td style={{ padding: "3px 6px", border: "1px solid #ccc" }}>{f.kategori}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </BolumKapsayici>
            )}

            {/* 3) IP Coğrafi Konum Tespiti Tabloları (Şüpheli, Çocuk Mağdur, Alıcı, Yüklenen Dosyalar) */}
            {[
              {
                key: "suspect",
                kirmiziBaslik: "IP COĞRAFİ KONUM TESPİTİ (ŞÜPHELİ) — GEO-LOOKUP (SUSPECT)",
                griBaslik: "Coğrafi Konum Tespiti (Şüpheli) — Geo-Lookup (Suspect)",
                imgSrc: bolumler?.secBSuspectIp,
                rows: veri.sectionB?.supheliIpler || [],
                bosMesaj: "Şüpheliye ait IP coğrafi konum sorgu sonucu bulunmamaktadır."
              },
              {
                key: "victim",
                kirmiziBaslik: "IP COĞRAFİ KONUM TESPİTİ (ÇOCUK MAĞDUR) — GEO-LOOKUP (CHILD VICTIM)",
                griBaslik: "Coğrafi Konum Tespiti (Çocuk Mağdur) — Geo-Lookup (Child Victim)",
                imgSrc: bolumler?.secBVictimIp,
                rows: veri.sectionB?.magdurIpler || [],
                bosMesaj: "Çocuk mağdura ait IP coğrafi konum sorgu sonucu bulunmamaktadır."
              },
              {
                key: "recipient",
                kirmiziBaslik: "IP COĞRAFİ KONUM TESPİTİ (ALICI) — IP GEO-LOOKUP (RECIPIENT)",
                griBaslik: "Coğrafi Konum Tespiti (Alıcı) — IP Geo-Lookup (Recipient)",
                imgSrc: bolumler?.secBRecipientIp,
                rows: veri.sectionB?.aliciIpler || [],
                bosMesaj: "Alıcıya ait IP coğrafi konum sorgu sonucu bulunmamaktadır."
              },
              {
                key: "uploadedFiles",
                kirmiziBaslik: "IP COĞRAFİ KONUM TESPİTİ (YÜKLENEN DOSYALAR) — IP GEO-LOOKUP (UPLOADED FILES)",
                griBaslik: "Coğrafi Konum Tespiti (Yüklenen Dosyalar) — IP Geo-Lookup (Uploaded Files)",
                imgSrc: bolumler?.secBUploadedFilesIp,
                rows: veri.sectionB?.yuklenenDosyaIpler || [],
                bosMesaj: "Yüklenen dosyalara ait IP coğrafi konum sorgu sonucu bulunmamaktadır."
              }
            ].map((geoSec) => {
              if (!geoSec.imgSrc && (!geoSec.rows || geoSec.rows.length === 0)) return null;
              const hasTypeCol = geoSec.rows.some(r => r.tip && r.tip !== "—");
              return (
                <BolumKapsayici bolumId={`geo-${geoSec.key}`} key={geoSec.key} kirmiziBaslik={geoSec.kirmiziBaslik} imgSrc={geoSec.imgSrc}>
                  <div style={{
                    background: "#d4d4d4",
                    color: "#c04000",
                    fontWeight: "bold",
                    textAlign: "center",
                    fontSize: "12px",
                    padding: "4px 0",
                    margin: "-8px -14px 8px -14px",
                    fontFamily: "Times New Roman, serif"
                  }}>
                    {geoSec.griBaslik}
                  </div>
                  {geoSec.rows.length > 0 ? (
                    <table style={{ width: "100%", borderCollapse: "collapse", fontSize: "10.5px", border: "1px solid #ccc" }}>
                      <thead>
                        <tr style={{ background: "#f0f0f0", textAlign: "left" }}>
                          <th style={{ padding: "4px 6px", border: "1px solid #ccc" }}>IP Adresi</th>
                          <th style={{ padding: "4px 6px", border: "1px solid #ccc" }}>Ülke</th>
                          <th style={{ padding: "4px 6px", border: "1px solid #ccc" }}>Bölge</th>
                          <th style={{ padding: "4px 6px", border: "1px solid #ccc" }}>İl / Şehir</th>
                          <th style={{ padding: "4px 6px", border: "1px solid #ccc" }}>Metropol Alanı</th>
                          <th style={{ padding: "4px 6px", border: "1px solid #ccc" }}>Posta Kodu</th>
                          <th style={{ padding: "4px 6px", border: "1px solid #ccc" }}>Alan Kodu</th>
                          <th style={{ padding: "4px 6px", border: "1px solid #ccc" }}>Enlem / Boylam</th>
                          <th style={{ padding: "4px 6px", border: "1px solid #ccc" }}>ISP / Kuruluş</th>
                          {hasTypeCol && <th style={{ padding: "4px 6px", border: "1px solid #ccc" }}>Bağlantı Türü</th>}
                        </tr>
                      </thead>
                      <tbody>
                        {geoSec.rows.map((ipRow, idx) => (
                          <tr key={idx}>
                            <td style={{ padding: "3px 6px", border: "1px solid #ccc", fontWeight: "bold", wordBreak: "break-all" }}>{ipRow.ip}</td>
                            <td style={{ padding: "3px 6px", border: "1px solid #ccc" }}>{ipRow.ulke === "TR" ? "TR (Türkiye)" : (ipRow.ulke || "—")}</td>
                            <td style={{ padding: "3px 6px", border: "1px solid #ccc" }}>{ipRow.bolge || "—"}</td>
                            <td style={{ padding: "3px 6px", border: "1px solid #ccc" }}>{ipRow.sehir || "—"}</td>
                            <td style={{ padding: "3px 6px", border: "1px solid #ccc", color: ipRow.metropol && ipRow.metropol !== "—" ? "#111" : "#888" }}>{ipRow.metropol || "—"}</td>
                            <td style={{ padding: "3px 6px", border: "1px solid #ccc" }}>{ipRow.postaKodu || "—"}</td>
                            <td style={{ padding: "3px 6px", border: "1px solid #ccc", color: "#888" }}>{ipRow.alanKodu || "—"}</td>
                            <td style={{ padding: "3px 6px", border: "1px solid #ccc" }}>{ipRow.enlemBoylam || "—"}</td>
                            <td style={{ padding: "3px 6px", border: "1px solid #ccc" }}>{ipRow.isp || "—"}</td>
                            {hasTypeCol && <td style={{ padding: "3px 6px", border: "1px solid #ccc" }}>{ipRow.tip || "—"}</td>}
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  ) : (
                    <div style={{ fontSize: "11px", color: "#666" }}>{geoSec.bosMesaj}</div>
                  )}
                </BolumKapsayici>
              );
            })}

            {/* 5) Telefon Numarası Coğrafi Konum Tespiti (Çocuk Mağdur) — Sadece raporda varsa göster */}
            {(bolumler?.secBVictimPhone || veri.sectionB?.magdurTelefon) && (
              <BolumKapsayici bolumId="secBVictimPhone" kirmiziBaslik="TELEFON NUMARASI COĞRAFİ KONUM TESPİTİ — PHONE NUMBER GEO-LOOKUP" imgSrc={bolumler?.secBVictimPhone}>
                <div style={{
                  background: "#d4d4d4",
                  color: "#c04000",
                  fontWeight: "bold",
                  textAlign: "center",
                  fontSize: "12px",
                  padding: "4px 0",
                  margin: "-8px -14px 8px -14px",
                }}>
                  Telefon Numarası Coğrafi Konum Tespiti (Çocuk Mağdur) — Phone Number Geo-Lookup (Child Victim)
                </div>
                {veri.sectionB?.magdurTelefon ? (
                  <table style={{ width: "100%", borderCollapse: "collapse", fontSize: "10.5px", border: "1px solid #ccc" }}>
                    <thead>
                      <tr style={{ background: "#f0f0f0", textAlign: "left" }}>
                        <th style={{ padding: "4px 6px", border: "1px solid #ccc" }}>Telefon Numarası</th>
                        <th style={{ padding: "4px 6px", border: "1px solid #ccc" }}>Sorgulanan Numara</th>
                        <th style={{ padding: "4px 6px", border: "1px solid #ccc" }}>Adı</th>
                        <th style={{ padding: "4px 6px", border: "1px solid #ccc" }}>Soyadı</th>
                        <th style={{ padding: "4px 6px", border: "1px solid #ccc" }}>Adres</th>
                        <th style={{ padding: "4px 6px", border: "1px solid #ccc" }}>Şehir</th>
                        <th style={{ padding: "4px 6px", border: "1px solid #ccc" }}>Eyalet</th>
                        <th style={{ padding: "4px 6px", border: "1px solid #ccc" }}>Posta Kodu</th>
                        <th style={{ padding: "4px 6px", border: "1px solid #ccc" }}>Operatör (Taşıyıcı)</th>
                        <th style={{ padding: "4px 6px", border: "1px solid #ccc" }}>Hat Türü</th>
                      </tr>
                    </thead>
                    <tbody>
                      <tr>
                        <td style={{ padding: "3px 6px", border: "1px solid #ccc", fontWeight: "bold" }}>{veri.sectionB.magdurTelefon.telefon}</td>
                        <td style={{ padding: "3px 6px", border: "1px solid #ccc" }}>{veri.sectionB.magdurTelefon.telefon}</td>
                        <td style={{ padding: "3px 6px", border: "1px solid #ccc", color: "#888" }}>—</td>
                        <td style={{ padding: "3px 6px", border: "1px solid #ccc", color: "#888" }}>—</td>
                        <td style={{ padding: "3px 6px", border: "1px solid #ccc", color: "#888" }}>—</td>
                        <td style={{ padding: "3px 6px", border: "1px solid #ccc", color: "#888" }}>—</td>
                        <td style={{ padding: "3px 6px", border: "1px solid #ccc", color: "#888" }}>—</td>
                        <td style={{ padding: "3px 6px", border: "1px solid #ccc", color: "#888" }}>—</td>
                        <td style={{ padding: "3px 6px", border: "1px solid #ccc" }}>{veri.sectionB.magdurTelefon.operator}</td>
                        <td style={{ padding: "3px 6px", border: "1px solid #ccc" }}>{veri.sectionB.magdurTelefon.tur}</td>
                      </tr>
                    </tbody>
                  </table>
                ) : (
                  <div style={{ fontSize: "11px", color: "#666" }}>Çocuk mağdura ait telefon coğrafi konum sorgu sonucu bulunmamaktadır.</div>
                )}
              </BolumKapsayici>
            )}

            {/* 5b) Otomatik Sevk (Auto Refer) */}
            {(bolumler?.secBAutoRefer || veri.sectionB?.autoRefer) && (
              <BolumKapsayici bolumId="secBAutoRefer" kirmiziBaslik="OTOMATİK SEVK VE İNTİKAL SORGULAMASI — AUTO REFER" imgSrc={bolumler?.secBAutoRefer}>
                <div style={{
                  background: "#cccccc",
                  color: "#cc0000",
                  fontWeight: "bold",
                  textAlign: "center",
                  fontSize: "12px",
                  padding: "4px 0",
                  margin: "-8px -14px 8px -14px",
                  fontFamily: "Times New Roman, serif"
                }}>
                  Otomatik Sevk — Auto Refer
                </div>
                <div style={{ fontSize: "11px", fontWeight: "bold", marginBottom: "4px", fontFamily: "'Courier New', Courier, monospace" }}>
                  Tarih: {veri.sectionB?.autoRefer?.tarihTsi || "—"}
                </div>
                <div style={{ fontSize: "11px", lineHeight: "1.4", textAlign: "justify" }}>
                  {veri.sectionB?.autoRefer?.metinTr || "Bildirilen bilgilerin, NCMEC'in CyberTipline sistemine güvenli bir bağlantı kurmuş yetkili bir kolluk kuvvetinin bulunduğu yabancı bir ülkeye ait olduğu anlaşılmaktadır. Yürürlükteki NCMEC politikası uyarınca bu rapor, olası değerlendirme, soruşturma ve/veya kovuşturma amacıyla ilgili uluslararası kolluk kuvvetine (Türk Polis Teşkilatı) otomatik olarak sevk edilecektir. Kolluk kuvvetleri, nasıl bir işlem yapılacağına karar vermeden önce bu raporla ilişkili tüm bilgileri ve yüklenen dosyaları incelemelidir."}
                </div>
              </BolumKapsayici>
            )}

            {/* 5c) Dış Kurum Eşleşme Sorgulaması (External Deconfliction) */}
            {(bolumler?.secBExternalDeconf || veri.sectionB?.externalDeconfliction) && (
              <BolumKapsayici bolumId="secBExternalDeconf" kirmiziBaslik="DIŞ KURUM ÇAKIŞMA / EŞLEŞME SORGULAMASI — EXTERNAL DECONFLICTION" imgSrc={bolumler?.secBExternalDeconf}>
                <div style={{
                  background: "#cccccc",
                  color: "#cc0000",
                  fontWeight: "bold",
                  textAlign: "center",
                  fontSize: "12px",
                  padding: "4px 0",
                  margin: "-8px -14px 8px -14px",
                  fontFamily: "Times New Roman, serif"
                }}>
                  Dış Kurum Çakışma / Eşleşme Sorgulaması — External Deconfliction
                </div>
                <div style={{ fontSize: "11px", lineHeight: "1.4", textAlign: "justify", marginBottom: "8px", fontFamily: "Times New Roman, serif" }}>
                  {veri.sectionB?.externalDeconfliction?.introTr || "Bu raporda yer alan aşağıdaki değer(ler) için harici bir sistemde eşleşme tespit edilmiştir. Ek bilgi için lütfen doğrudan ilgili eşleşme kaynağıyla iletişime geçiniz. Eşleşme kaynağının iletişim bilgilerine ihtiyacınız varsa 1-800-843-5678 numaralı telefondan NCMEC ile iletişime geçiniz."}
                </div>
                {veri.sectionB?.externalDeconfliction?.rows?.length > 0 && (
                  <table style={{ width: "100%", borderCollapse: "collapse", fontSize: "10.5px", border: "1px solid #ccc", fontFamily: "Times New Roman, serif" }}>
                    <thead>
                      <tr style={{ background: "#f0f0f0", textAlign: "left" }}>
                        <th style={{ padding: "4px 6px", border: "1px solid #ccc", width: "30%" }}>Tanımlayıcı (Identifier)</th>
                        <th style={{ padding: "4px 6px", border: "1px solid #ccc", width: "35%" }}>Değer (Value)</th>
                        <th style={{ padding: "4px 6px", border: "1px solid #ccc", width: "35%" }}>Eşleşme Kaynağı (Match Source)</th>
                      </tr>
                    </thead>
                    <tbody>
                      {veri.sectionB.externalDeconfliction.rows.map((exRow, idx) => (
                        <tr key={idx}>
                          <td style={{ padding: "3px 6px", border: "1px solid #ccc", fontWeight: "bold" }}>{exRow.tanimlayici}</td>
                          <td style={{ padding: "3px 6px", border: "1px solid #ccc" }}>{exRow.deger}</td>
                          <td style={{ padding: "3px 6px", border: "1px solid #ccc" }}>{/^Child\s+Rescue\s+Coalition$/i.test(exRow.kaynak || "") ? "Çocuk Kurtarma Koalisyonu (Child Rescue Coalition)" : exRow.kaynak}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                )}
              </BolumKapsayici>
            )}

            {/* 6) Sistem Eşleşme ve Çakışma Önleme Sorgulaması (Deconfliction) — Birebir İngilizce Görsel Formatında */}
            <BolumKapsayici bolumId="secBDeconfliction" kirmiziBaslik="SİSTEM EŞLEŞME VE ÇAKIŞMA ÖNLEME SORGULAMASI — DECONFLICTION" imgSrc={bolumler?.secBDeconfliction || (bolumler?.sectionB?.[1] && !bolumler?.secBSuspectIp ? bolumler?.sectionB?.[1] : null)} noPad={true}>
              <div style={{
                background: "#cccccc",
                borderBottom: "1px solid #000",
                padding: "4px 10px",
                textAlign: "center",
                fontWeight: "bold",
                fontSize: "12.5px",
                color: "#cc0000",
                fontFamily: "Arial, sans-serif"
              }}>
                Çakışma Önleme Sorgulaması (Deconfliction)
              </div>
              <div style={{ padding: "10px 14px", fontFamily: "Arial, sans-serif", color: "#000" }}>
                {(veri.sectionB?.deconflictionTarihTsi || veri.sectionB?.pdfTarihTsi) && (
                  <div style={{ fontFamily: "'Courier New', Courier, monospace", fontSize: "11px", marginBottom: "4px" }}>
                    Tarih: {veri.sectionB?.deconflictionTarihTsi || veri.sectionB?.pdfTarihTsi}
                  </div>
                )}
                <div style={{ fontSize: "11px", lineHeight: "1.4", textAlign: "left", marginBottom: "8px" }}>
                  {BOLUM_B_DECONF_NOT_TR}
                </div>
                <div style={{ fontSize: "11px", lineHeight: "1.4", textAlign: "left", marginBottom: "10px" }}>
                  {veri.sectionB?.deconflictionEslesmeVarMi ? (
                    <>Şu anda, aşağıda bildirilen bilgiler ek CyberTipline raporlarında görülen bilgilerle <strong>eşleşmektedir</strong>.</>
                  ) : (
                    <>Şu anda, aşağıda bildirilen bilgiler ek CyberTipline raporlarında görülen bilgilerle <strong>eşleşmemektedir</strong>.</>
                  )}
                </div>
                {veri.sectionB?.deconfliction?.length > 0 ? (() => {
                  const deconfGruplar = [];
                  for (const dcRow of veri.sectionB.deconfliction) {
                    const trf = dcRow.taraf || "Şüpheli";
                    let grp = deconfGruplar.find(g => g.taraf === trf);
                    if (!grp) {
                      grp = { taraf: trf, satirlar: [] };
                      deconfGruplar.push(grp);
                    }
                    grp.satirlar.push(dcRow);
                  }
                  return (
                    <table style={{ width: "100%", borderCollapse: "collapse", fontFamily: "'Courier New', Courier, monospace", fontSize: "11px", tableLayout: "fixed" }}>
                      <colgroup>
                        <col style={{ width: "37%" }} />
                        <col style={{ width: "63%" }} />
                      </colgroup>
                      <tbody>
                        <tr>
                          <td style={{ padding: "4px 8px 4px 4px", borderRight: "1px solid #000", color: "#000" }}>
                            Bu Rapor {veri.raporNo || ""}
                          </td>
                          <td style={{ padding: "4px 4px 4px 10px", color: "#000" }}>
                            Ek Rapor Kimliği / Kimlikleri
                          </td>
                        </tr>
                        {deconfGruplar.map((grp, gIdx) => {
                          const isLastGroup = gIdx === deconfGruplar.length - 1;
                          return (
                            <React.Fragment key={gIdx}>
                              <tr>
                                <td style={{
                                  background: "#bdbdbd",
                                  color: "#cc0000",
                                  padding: "4px 8px 4px 4px",
                                  borderRight: "1px solid #000",
                                  borderBottom: "1px solid #000"
                                }}>
                                  {grp.taraf}
                                </td>
                                <td style={{
                                  padding: "4px 4px 4px 10px",
                                  borderBottom: "1px solid #000"
                                }} />
                              </tr>
                              {grp.satirlar.map((dcRow, rIdx) => {
                                const isVeryLast = isLastGroup && rIdx === grp.satirlar.length - 1;
                                const solMetin = dcRow.tanimlayiciBitisik || String(dcRow.tanimlayici || "").replace(/:\s*/, " ");
                                const sagMetin = dcRow.sonucKisa || (dcRow.sonucTr && /No\s+match|dönmedi/i.test(dcRow.sonucTr) ? "Sistemden eşleşme sonucu dönmedi" : (dcRow.sonucTr || "Sistemden eşleşme sonucu dönmedi"));
                                return (
                                  <tr key={`${gIdx}-${rIdx}`}>
                                    <td style={{
                                      padding: "5px 8px 5px 4px",
                                      borderRight: "1px solid #000",
                                      borderBottom: isVeryLast ? "none" : "1px solid #666",
                                      wordBreak: "break-word",
                                      overflowWrap: "break-word"
                                    }}>
                                      {solMetin}
                                    </td>
                                    <td style={{
                                      padding: "5px 4px 5px 10px",
                                      borderBottom: isVeryLast ? "none" : "1px solid #666",
                                      wordBreak: "break-word",
                                      overflowWrap: "break-word"
                                    }}>
                                      {sagMetin}
                                    </td>
                                  </tr>
                                );
                              })}
                            </React.Fragment>
                          );
                        })}
                      </tbody>
                    </table>
                  );
                })() : (
                  <div style={{ fontSize: "11px", color: "#666" }}>Çakışma önleme sorgu sonucu bulunmamaktadır.</div>
                )}
              </div>
            </BolumKapsayici>

            {/* 7) Bölüm B Kapanış (This concludes Section B) */}
            <BolumKapsayici bolumId="secBConcludes" kirmiziBaslik="BÖLÜM B KAPANIŞ NOTU — THIS CONCLUDES SECTION B" imgSrc={bolumler?.secBConcludes}>
              <div style={{
                border: "1px solid #333",
                padding: "8px 12px",
                fontSize: "11px",
                lineHeight: "1.35",
                textAlign: "justify",
                background: "#fcfcfc",
              }}>
                <strong>Bölüm B burada sona ermektedir.</strong> {BOLUM_B_KAPANIS_TR.replace(/^Bölüm B burada sona ermektedir\.\s*/i, "")}
              </div>
            </BolumKapsayici>
          </>
        )}

        {/* Bölüm C: NCMEC Tarafından Sağlanan Ek Bilgiler */}
        {(bolumler?.sectionC || bolumler?.secCIntro || veri.sectionC) && (
          <>
            {/* 1) Bölüm C Giriş ve İşlem Detayları (Section C Intro) */}
            <BolumKapsayici bolumId="secCIntro" kirmiziBaslik="BÖLÜM C: NCMEC TARAFINDAN SAĞLANAN EK BİLGİLER — SECTION C: ADDITIONAL INFORMATION PROVIDED BY NCMEC" imgSrc={bolumler?.secCIntro || (!bolumler?.secCNote1 && !bolumler?.secCFilesNotViewed ? bolumler?.sectionC : null)}>
              <div style={{
                border: "1px solid #333",
                padding: "8px 12px",
                fontSize: "11px",
                lineHeight: "1.35",
                textAlign: "justify",
                background: "#fcfcfc",
                marginBottom: "6px",
              }}>
                {BOLUM_C_KUTU_TR}
              </div>
              <div style={{ textAlign: "right", fontStyle: "italic", fontSize: "11px", color: "#333", marginTop: "4px", marginBottom: "6px" }}>
                PDF Oluşturulma Tarihi: {veri.sectionC?.pdfTarihTsi || veri.sectionB?.pdfTarihTsi || veri.ncmecAlisTarihi || "-"}
              </div>
              <table style={{ width: "100%", borderCollapse: "collapse", fontSize: "11.5px", fontFamily: "Times New Roman, serif", marginTop: "4px" }}>
                <tbody>
                  {veri.sectionC?.oncelik && (
                    <tr>
                      <td style={{ fontStyle: "italic", width: "42%", padding: "2px 0" }}>NCMEC Öncelik Seviyesi:</td>
                      <td style={{ padding: "2px 0" }}>{veri.sectionC.oncelik}</td>
                    </tr>
                  )}
                  {veri.sectionC?.siniflandirmaTr && (
                    <tr>
                      <td style={{ fontStyle: "italic", padding: "2px 0" }}>NCMEC Sınıflandırması:</td>
                      <td style={{ padding: "2px 0" }}>{veri.sectionC.siniflandirmaTr}</td>
                    </tr>
                  )}
                  {veri.sectionC?.ulkeTr && (
                    <tr>
                      <td style={{ fontStyle: "italic", padding: "2px 0" }}>Uluslararası Hedef Ülke:</td>
                      <td style={{ padding: "2px 0" }}>{veri.sectionC.ulkeTr}</td>
                    </tr>
                  )}
                  {veri.sectionC?.islenmeTarihiTsi && (
                    <tr>
                      <td style={{ fontStyle: "italic", padding: "2px 0" }}>NCMEC İşlem Tarihi:</td>
                      <td style={{ padding: "2px 0" }}>{veri.sectionC.islenmeTarihiTsi}</td>
                    </tr>
                  )}
                  {veri.sectionC?.kollukSunulduMu && (
                    <tr>
                      <td style={{ fontStyle: "italic", padding: "2px 0" }}>Kolluk Kuvvetine Sunuldu:</td>
                      <td style={{ padding: "2px 0" }}>{veri.sectionC.kollukSunulduMu}</td>
                    </tr>
                  )}
                </tbody>
              </table>
              {veri.sectionC?.hasDipnot && (
                <div style={{ marginTop: "6px", fontSize: "10px", fontStyle: "italic", color: "#555" }}>
                  {BOLUM_C_DIPNOT_TR}
                </div>
              )}
            </BolumKapsayici>

            {/* 2) Bölüm C — Yüklenen Dosya Bilgileri (Files Viewed / Files Not Viewed by NCMEC) */}
            {(bolumler?.secCFilesNotViewed || veri.sectionC?.filesViewed?.length > 0 || veri.sectionC?.filesNotViewed?.length > 0) && (
              <BolumKapsayici
                bolumId="secCFilesNotViewed"
                kirmiziBaslik={
                  veri.sectionC?.filesViewed?.length > 0 && !(veri.sectionC?.filesNotViewed?.length > 0)
                    ? "YÜKLENEN DOSYA BİLGİLERİ (NCMEC TARAFINDAN GÖRÜNTÜLENEN DOSYALAR) — UPLOADED FILE INFORMATION"
                    : "YÜKLENEN DOSYA BİLGİLERİ (NCMEC TARAFINDAN GÖRÜNTÜLENMEYEN DOSYALAR) — UPLOADED FILE INFORMATION"
                }
                imgSrc={bolumler?.secCFilesNotViewed}
              >
                <div style={{
                  background: "#cccccc",
                  color: "#cc0000",
                  fontWeight: "bold",
                  textAlign: "center",
                  fontSize: "12px",
                  padding: "4px 0",
                  margin: "-8px -14px 8px -14px",
                  fontFamily: "Times New Roman, serif"
                }}>
                  Yüklenen Dosya Bilgileri
                </div>

                {veri.sectionC?.filesViewed?.length > 0 && (
                  <div style={{ marginBottom: veri.sectionC?.filesNotViewed?.length > 0 ? "12px" : "0", fontFamily: "Times New Roman, serif" }}>
                    <div style={{ fontWeight: "bold", fontSize: "11.5px", marginBottom: "4px" }}>
                      NCMEC Tarafından Görüntülenen Dosyalar:
                    </div>
                    <div style={{ fontSize: "11px", lineHeight: "1.4", textAlign: "justify", marginBottom: "6px" }}>
                      NCMEC personeli, bu raporun PDF'inin oluşturulduğu tarihte aşağıdaki yüklenen dosyaları görüntülemiştir.
                    </div>
                    <div style={{ textAlign: "center", fontWeight: "bold", fontSize: "11px", marginBottom: "4px" }}>
                      NCMEC Tarafından Görüntülenen Dosyalar:
                    </div>
                    <table style={{ width: "100%", borderCollapse: "collapse", fontSize: "10.5px", border: "1px solid #ccc" }}>
                      <thead>
                        <tr style={{ background: "#f0f0f0", textAlign: "left" }}>
                          <th style={{ padding: "4px 6px", border: "1px solid #ccc" }}>Dosya Adı (Filename)</th>
                          <th style={{ padding: "4px 6px", border: "1px solid #ccc" }}>MD5</th>
                        </tr>
                      </thead>
                      <tbody>
                        {veri.sectionC.filesViewed.map((f, fIdx) => (
                          <tr key={fIdx}>
                            <td style={{ padding: "3px 6px", border: "1px solid #ccc", wordBreak: "break-all" }}>{f.dosyaAdi}</td>
                            <td style={{ padding: "3px 6px", border: "1px solid #ccc", fontFamily: "Times New Roman, serif" }}>{f.md5}</td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                )}

                {veri.sectionC?.filesNotViewed?.length > 0 && (
                  <div style={{ fontFamily: "Times New Roman, serif" }}>
                    <div style={{ fontWeight: "bold", fontSize: "11.5px", marginBottom: "4px" }}>
                      NCMEC Tarafından Görüntülenmeyen Dosyalar:
                    </div>
                    <div style={{ fontSize: "11px", lineHeight: "1.4", textAlign: "justify", marginBottom: "6px" }}>
                      {veri.sectionC?.fnvHasSectionBRef
                        ? "NCMEC personeli aşağıdaki yüklenen dosyaları görüntülememiş olup, bildirimde bulunan ESP tarafından sağlanan veya Bölüm B'de belirtilen bilgiler dışında içerikleri hakkında bilgiye sahip değildir. Daha fazla bilgi için lütfen Bölüm B'ye bakınız."
                        : "NCMEC personeli aşağıdaki yüklenen dosyaları görüntülememiş olup, bildirimde bulunan ESP tarafından sağlanan bilgiler dışında içerikleri hakkında bilgiye sahip değildir."}
                    </div>
                    <div style={{ textAlign: "center", fontWeight: "bold", fontSize: "11px", marginBottom: "4px" }}>
                      NCMEC Tarafından Görüntülenmeyen Dosyalar:
                    </div>
                    <table style={{ width: "100%", borderCollapse: "collapse", fontSize: "10.5px", border: "1px solid #ccc" }}>
                      <thead>
                        <tr style={{ background: "#f0f0f0", textAlign: "left" }}>
                          <th style={{ padding: "4px 6px", border: "1px solid #ccc" }}>Dosya Adı (Filename)</th>
                          <th style={{ padding: "4px 6px", border: "1px solid #ccc" }}>MD5</th>
                        </tr>
                      </thead>
                      <tbody>
                        {veri.sectionC.filesNotViewed.map((f, fIdx) => (
                          <tr key={fIdx}>
                            <td style={{ padding: "3px 6px", border: "1px solid #ccc", wordBreak: "break-all" }}>{f.dosyaAdi}</td>
                            <td style={{ padding: "3px 6px", border: "1px solid #ccc", fontFamily: "Times New Roman, serif" }}>{f.md5}</td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                )}
              </BolumKapsayici>
            )}

            {/* 3) NCMEC Notları (NCMEC Note #1, NCMEC Note #2, vb.) — Sadece raporda varsa */}
            {(() => {
              const notListesi = (veri.sectionC?.notlar && veri.sectionC.notlar.length > 0)
                ? veri.sectionC.notlar
                : ((bolumler?.secCNote1 || veri.sectionC?.ncmecNotu)
                    ? [{ no: "1", ecdZamanTsi: veri.sectionC?.ecdZamanTsi || "", metinTr: veri.sectionC?.ncmecNotu || "" }]
                    : []);
              return notListesi.map((notItem, nIdx) => {
                const noStr = notItem.no || String(nIdx + 1);
                const imgCrop = bolumler?.secCNotes?.find(x => x.no === noStr)?.imgSrc || (nIdx === 0 ? bolumler?.secCNote1 : null);
                return (
                  <BolumKapsayici bolumId={`secCNote-${nIdx}`} key={`ncmec_note_${noStr}_${nIdx}`} kirmiziBaslik={`NCMEC NOTU #${noStr} — NCMEC NOTE #${noStr}`} imgSrc={imgCrop}>
                    <div style={{
                      background: "#d4d4d4",
                      color: "#c04000",
                      fontWeight: "bold",
                      textAlign: "center",
                      fontSize: "12px",
                      padding: "4px 0",
                      margin: "-8px -14px 8px -14px",
                      fontFamily: "Times New Roman, serif"
                    }}>
                      NCMEC Notu #{noStr} — NCMEC Note #{noStr}
                    </div>
                    {notItem.ecdZamanTsi && (
                      <div style={{ fontWeight: "bold", fontStyle: "italic", fontSize: "11px", marginTop: "4px", marginBottom: "6px" }}>
                        {notItem.ecdZamanTsi}
                      </div>
                    )}
                    <div
                      contentEditable={!!setVeri}
                      suppressContentEditableWarning
                      spellCheck={false}
                      title="NCMEC notu çevirisini düzenlemek için tıklayın (Değişiklikler Word raporuna yansır)"
                      onBlur={(e) => {
                        if (!setVeri) return;
                        const yeni = e.currentTarget.innerText.trim();
                        if (!yeni) return;
                        setVeri((prev) => {
                          const mevcutSecC = prev.sectionC || {};
                          const mevcutNotlar = (mevcutSecC.notlar && mevcutSecC.notlar.length > 0)
                            ? [...mevcutSecC.notlar]
                            : [{ no: noStr, ecdZamanTsi: notItem.ecdZamanTsi || "", metinTr: notItem.metinTr || "" }];
                          if (mevcutNotlar[nIdx]) {
                            mevcutNotlar[nIdx] = { ...mevcutNotlar[nIdx], metinTr: yeni };
                          }
                          return {
                            ...prev,
                            sectionC: {
                              ...mevcutSecC,
                              notlar: mevcutNotlar,
                              ncmecNotu: nIdx === 0 ? yeni : mevcutSecC.ncmecNotu,
                            }
                          };
                        });
                      }}
                      style={{
                        textAlign: "justify", fontStyle: "italic", fontSize: "11px", whiteSpace: "pre-line", lineHeight: "1.45",
                        cursor: setVeri ? "text" : "default", outline: "none", padding: "2px 4px", borderRadius: "3px"
                      }}
                    >
                      {notItem.metinTr || "Bu rapor, bildirilen IP adresine istinaden şüpheliye ilişkin olarak Türkiye'nin (kolluk birimlerinin) kullanımına sunulmuştur."}
                    </div>
                  </BolumKapsayici>
                );
              });
            })()}

            {/* 4) Bölüm C Kapanış ve İletişim Bilgileri (This concludes Section C & Contact Box) */}
            <BolumKapsayici bolumId="secCConcludes" kirmiziBaslik="BÖLÜM C KAPANIŞ VE İLETİŞİM BİLGİLERİ — THIS CONCLUDES SECTION C" imgSrc={bolumler?.secCConcludes}>
              <div style={{ fontWeight: "bold", fontSize: "11px", marginBottom: "6px" }}>
                Bölüm C burada sona ermektedir.
              </div>
              <div style={{
                border: "1px solid #333",
                padding: "8px 12px",
                fontSize: "11px",
                lineHeight: "1.35",
                textAlign: "justify",
                background: "#fcfcfc",
              }}>
                {BOLUM_C_ILETISIM_TR}
              </div>
            </BolumKapsayici>
          </>
        )}

        {/* Bölüm D: Kolluk Temas Bilgileri */}
        {(bolumler?.sectionD || veri.sectionD) && (() => {
          const kollukListesi = (veri.sectionD?.kolluklar && veri.sectionD.kolluklar.length > 0)
            ? veri.sectionD.kolluklar
            : [{
                kollukAdi: veri.sectionD?.kollukAdi || "Türk Polis Teşkilatı (Turkish National Police)",
                gorevli: veri.sectionD?.gorevli || "ACCESS VPN",
                birim: veri.sectionD?.birim || "Siber Suçlarla Mücadele Daire Başkanlığı",
                sehir: veri.sectionD?.sehir || "Çankaya - Ankara",
                ulke: veri.sectionD?.ulke || "Türkiye",
                telefon: veri.sectionD?.telefon || "",
                epostalar: veri.sectionD?.epostalar || "",
                intikalTarihiTsi: veri.sectionD?.intikalTarihiTsi || ""
              }];
          return (
            <BolumKapsayici bolumId="sectionD" kirmiziBaslik="BÖLÜM D: KOLLUK TEMAS BİLGİLERİ — SECTION D: LAW ENFORCEMENT CONTACT INFORMATION" imgSrc={bolumler?.sectionD}>
              <div style={{
                color: "#c00000",
                fontWeight: "bold",
                fontSize: "13px",
                marginBottom: "6px",
              }}>
                Bölüm D: Kolluk Temas Bilgileri
              </div>
              <div style={{
                border: "1px solid #333",
                padding: "4px 8px",
                fontSize: "11px",
                fontWeight: "bold",
                marginBottom: "10px",
                background: "#fcfcfc",
              }}>
                {kollukListesi.length > 1
                  ? "Rapor, aşağıda listelenen Kolluk Kuvvetleri Birimlerinin erişimine sunulmuştur."
                  : "Rapor, aşağıda belirtilen Kolluk Kuvvetleri Biriminin erişimine sunulmuştur."}
              </div>

              {kollukListesi.map((kolluk, idx) => (
                <div key={idx} style={{ marginBottom: "12px" }}>
                  <div style={{
                    background: "#d4d4d4",
                    color: "#c04000",
                    fontWeight: "bold",
                    textAlign: "center",
                    fontSize: "12px",
                    padding: "4px 6px",
                    marginBottom: "6px",
                  }}>
                    {kolluk.kollukAdi}
                  </div>
                  <div style={{ fontWeight: "bold", fontSize: "11px", marginBottom: "4px" }}>
                    Soruşturmacı / İrtibat Birimi (Investigator):
                  </div>
                  <table style={{ width: "100%", borderCollapse: "collapse", fontSize: "11.5px", fontFamily: "Times New Roman, serif", marginLeft: "18px" }}>
                    <tbody>
                      {kolluk.gorevli && (
                        <tr>
                          <td style={{ fontWeight: "bold", width: "36%", padding: "1.5px 0" }}>Atanan Görevli (Assigned Officer):</td>
                          <td style={{ padding: "1.5px 0" }}>{kolluk.gorevli}</td>
                        </tr>
                      )}
                      {kolluk.birim && (
                        <tr>
                          <td style={{ fontWeight: "bold", padding: "1.5px 0" }}>Ünvan / Birim (Title):</td>
                          <td style={{ padding: "1.5px 0" }}>{kolluk.birim}</td>
                        </tr>
                      )}
                      {kolluk.sehir && (
                        <tr>
                          <td style={{ fontWeight: "bold", padding: "1.5px 0" }}>Şehir / Eyalet (City/State):</td>
                          <td style={{ padding: "1.5px 0" }}>{kolluk.sehir}</td>
                        </tr>
                      )}
                      {kolluk.ulke && (
                        <tr>
                          <td style={{ fontWeight: "bold", padding: "1.5px 0" }}>Ülke (Country):</td>
                          <td style={{ padding: "1.5px 0" }}>{kolluk.ulke}</td>
                        </tr>
                      )}
                      {kolluk.telefon && (
                        <tr>
                          <td style={{ fontWeight: "bold", padding: "1.5px 0" }}>Telefon Numarası (Phone Number):</td>
                          <td style={{ padding: "1.5px 0" }}>{kolluk.telefon}</td>
                        </tr>
                      )}
                      {kolluk.epostalar && (
                        <tr>
                          <td style={{ fontWeight: "bold", padding: "1.5px 0" }}>E-posta Adresi (Email Address):</td>
                          <td style={{ padding: "1.5px 0", wordBreak: "break-all" }}>{kolluk.epostalar}</td>
                        </tr>
                      )}
                    </tbody>
                  </table>
                  {kolluk.intikalTarihiTsi && (
                    <div style={{ fontWeight: "bold", fontSize: "11px", marginTop: "5px" }}>
                      Erişime Sunulma Tarihi/Saati: {kolluk.intikalTarihiTsi}
                    </div>
                  )}
                </div>
              ))}

              <div style={{ textAlign: "center", fontWeight: "bold", fontSize: "11px", marginTop: "10px" }}>
                Bölüm D burada sona ermektedir.
              </div>
              {veri.raporNo && (
                <div style={{ textAlign: "center", fontWeight: "bold", fontSize: "11px", marginTop: "6px" }}>
                  CyberTipline Raporu {veri.raporNo} burada sona ermektedir.
                </div>
              )}
            </BolumKapsayici>
          );
        })()}

        {/* Sayfa 4 – Analiz KDM / Mernis & Dosya Hızlı Doldurma Paneli (Word'e basılmaz, metni otomatik doldurur) */}
        {kdmBilgi && kdmGuncelle && (
          <div style={{
            marginTop: "18px",
            marginBottom: "10px",
            border: "1px solid #cbd5e1",
            borderRadius: "6px",
            background: "#f8fafc",
            padding: "8px 12px",
            fontFamily: "Segoe UI, Arial, sans-serif",
            fontSize: "12px",
            color: "#0f172a"
          }}>
            <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: kdmPanelAcik ? "8px" : 0 }}>
              <strong style={{ color: "#1e3a8a", fontSize: "12.5px" }}>
                ⚡ Analiz Metni KDM / Mernis ve Dosya Bilgileri (Buraya girilen bilgiler aşağıdaki tüm paragraflara otomatik yerleşir)
              </strong>
              <button
                type="button"
                onClick={() => setKdmPanelAcik(v => !v)}
                style={{ fontSize: "11px", padding: "2px 8px", borderRadius: "4px", border: "1px solid #cbd5e1", background: "#fff", cursor: "pointer" }}
              >
                {kdmPanelAcik ? "Gizle ▲" : "Göster ▼"}
              </button>
            </div>
            {kdmPanelAcik && (
              <div style={{ display: "grid", gridTemplateColumns: "repeat(3, 1fr)", gap: "8px" }}>
                <div>
                  <label style={{ display: "block", fontSize: "11px", fontWeight: 600, color: "#475569", marginBottom: "2px" }}>Şahıs Adı Soyadı (Hat Sahibi):</label>
                  <input
                    type="text"
                    placeholder="Örn: Sinan AYÇA"
                    value={kdmBilgi.adSoyad || ""}
                    onChange={e => kdmGuncelle({ adSoyad: e.target.value })}
                    style={{ width: "100%", padding: "4px 6px", fontSize: "12px", border: "1px solid #cbd5e1", borderRadius: "4px", boxSizing: "border-box" }}
                  />
                </div>
                <div>
                  <label style={{ display: "block", fontSize: "11px", fontWeight: 600, color: "#475569", marginBottom: "2px" }}>T.C. Kimlik Numarası (Hat Sahibi):</label>
                  <input
                    type="text"
                    placeholder="Örn: 16520263566"
                    value={kdmBilgi.tckn || ""}
                    onChange={e => kdmGuncelle({ tckn: e.target.value })}
                    style={{ width: "100%", padding: "4px 6px", fontSize: "12px", border: "1px solid #cbd5e1", borderRadius: "4px", boxSizing: "border-box" }}
                  />
                </div>
                <div>
                  <label style={{ display: "block", fontSize: "11px", fontWeight: 600, color: "#475569", marginBottom: "2px" }}>Doğum Yeri ve Yılı (Hat Sahibi):</label>
                  <input
                    type="text"
                    placeholder="Örn: Tokat-1977"
                    value={kdmBilgi.dogumYeriYili || ""}
                    onChange={e => kdmGuncelle({ dogumYeriYili: e.target.value })}
                    style={{ width: "100%", padding: "4px 6px", fontSize: "12px", border: "1px solid #cbd5e1", borderRadius: "4px", boxSizing: "border-box" }}
                  />
                </div>

                <div>
                  <label style={{ display: "block", fontSize: "11px", fontWeight: 600, color: "#1e3a8a", marginBottom: "2px" }}>Fiili Kullanıcı Ad Soyad (Varsa):</label>
                  <input
                    type="text"
                    placeholder="Örn: Malik AYÇA"
                    value={kdmBilgi.fiiliAdSoyad || ""}
                    onChange={e => kdmGuncelle({ fiiliAdSoyad: e.target.value })}
                    style={{ width: "100%", padding: "4px 6px", fontSize: "12px", border: "1px solid #cbd5e1", borderRadius: "4px", boxSizing: "border-box" }}
                  />
                </div>
                <div>
                  <label style={{ display: "block", fontSize: "11px", fontWeight: 600, color: "#1e3a8a", marginBottom: "2px" }}>Hat Sahibine Yakınlığı:</label>
                  <input
                    type="text"
                    placeholder="Örn: oğlu / kızı"
                    value={kdmBilgi.fiiliYakinlik || ""}
                    onChange={e => kdmGuncelle({ fiiliYakinlik: e.target.value })}
                    style={{ width: "100%", padding: "4px 6px", fontSize: "12px", border: "1px solid #cbd5e1", borderRadius: "4px", boxSizing: "border-box" }}
                  />
                </div>
                <div>
                  <label style={{ display: "block", fontSize: "11px", fontWeight: 600, color: "#1e3a8a", marginBottom: "2px" }}>Fiili Kullanıcı T.C. Kimlik No:</label>
                  <input
                    type="text"
                    placeholder="Örn: 11135445284"
                    value={kdmBilgi.fiiliTckn || ""}
                    onChange={e => kdmGuncelle({ fiiliTckn: e.target.value })}
                    style={{ width: "100%", padding: "4px 6px", fontSize: "12px", border: "1px solid #cbd5e1", borderRadius: "4px", boxSizing: "border-box" }}
                  />
                </div>

                <div style={{ gridColumn: "span 3" }}>
                  <label style={{ display: "block", fontSize: "11px", fontWeight: 600, color: "#1e3a8a", marginBottom: "2px" }}>Fiili Kullanıcı Doğum Yeri/Tarihi:</label>
                  <input
                    type="text"
                    placeholder="Örn: Tokat-25/02/2008 (18 yıl 8 ay 16 gün)"
                    value={kdmBilgi.fiiliDogum || ""}
                    onChange={e => kdmGuncelle({ fiiliDogum: e.target.value })}
                    style={{ width: "100%", padding: "4px 6px", fontSize: "12px", border: "1px solid #cbd5e1", borderRadius: "4px", boxSizing: "border-box" }}
                  />
                </div>

                <div style={{ gridColumn: "span 2" }}>
                  <label style={{ display: "block", fontSize: "11px", fontWeight: 600, color: "#475569", marginBottom: "2px" }}>Mernis Adresi:</label>
                  <input
                    type="text"
                    placeholder="Örn: Kabalı Köyü Merkez Mevkii Merkez Küme Evleri No: 63 Reşadiye / Tokat"
                    value={kdmBilgi.mernisAdresi || ""}
                    onChange={e => kdmGuncelle({ mernisAdresi: e.target.value })}
                    style={{ width: "100%", padding: "4px 6px", fontSize: "12px", border: "1px solid #cbd5e1", borderRadius: "4px", boxSizing: "border-box" }}
                  />
                </div>
                <div style={{ display: "flex", gap: "6px" }}>
                  <div style={{ flex: 1 }}>
                    <label style={{ display: "block", fontSize: "11px", fontWeight: 600, color: "#475569", marginBottom: "2px" }}>Video Süresi:</label>
                    <input
                      type="text"
                      placeholder="00:01:00"
                      value={kdmBilgi.videoSuresi || ""}
                      onChange={e => kdmGuncelle({ videoSuresi: e.target.value })}
                      style={{ width: "100%", padding: "4px 6px", fontSize: "12px", border: "1px solid #cbd5e1", borderRadius: "4px", boxSizing: "border-box" }}
                    />
                  </div>
                  <div style={{ flex: 1 }}>
                    <label style={{ display: "block", fontSize: "11px", fontWeight: 600, color: "#475569", marginBottom: "2px" }}>Sayfa Sayısı:</label>
                    <input
                      type="text"
                      placeholder="4 (dört)"
                      value={kdmBilgi.sayfaSayisi || ""}
                      onChange={e => kdmGuncelle({ sayfaSayisi: e.target.value })}
                      style={{ width: "100%", padding: "4px 6px", fontSize: "12px", border: "1px solid #cbd5e1", borderRadius: "4px", boxSizing: "border-box" }}
                    />
                  </div>
                </div>
              </div>
            )}
          </div>
        )}

        {/* Sayfa 4 – Analiz (sabit kalıp / seçili şablon) */}
        <div className="ncmec-bolum-baslik" style={{ marginTop: "18px", color: "#cc0000", borderColor: "#cc0000", textAlign: "center", fontSize: "14pt" }}>
          <strong>
            {aktifFormat?.sonuc?.mod && aktifFormat.sonuc.mod !== "orijinal" && aktifFormat.sonuc.baslik
              ? sablonMetniDoldur(aktifFormat.sonuc.baslik, veri, kdmBilgi)
              : `${veri.raporNo || "--------"} Numaralı NCMEC Raporu Analizinde;`}
          </strong>
        </div>
        {analizParaGraflari.map((p, i) => {
          if (typeof p === "string" && p.startsWith("[KARSILASTIRMA_TABLOSU]")) {
            const raw = p.replace("[KARSILASTIRMA_TABLOSU]", "").trim();
            const rawParts = raw.split("|").map(s => s.trim());
            const c1Top = rawParts[0] || "Ekran resmi 1";
            const c2Top = rawParts[1] || "Ekran resmi 2";
            const c1Bot = rawParts[2] || "Emniyet Bilgi sistemleri Resmi";
            const c2Bot = rawParts[3] || `${veri.supheliler?.[0]?.ekranAdi || veri.supheliler?.[0]?.ad || "hesap"} adlı kullanıcı profil resmi`;
            return (
              <div
                key={`karsilastirma-${i}`}
                style={{
                  display: "grid",
                  gridTemplateColumns: "1fr 1fr",
                  textAlign: "center",
                  margin: "18px 0 14px",
                  padding: "4px 0",
                  fontFamily: "Times New Roman, serif",
                  fontSize: "12pt",
                  color: "#000"
                }}
              >
                <div>
                  <div style={{ fontWeight: "normal" }}>{c1Top}</div>
                  <div style={{ fontWeight: "normal", marginTop: "4px" }}>{c1Bot}</div>
                </div>
                <div>
                  <div style={{ fontWeight: "normal" }}>{c2Top}</div>
                  <div style={{ fontWeight: "normal", marginTop: "4px" }}>{c2Bot}</div>
                </div>
              </div>
            );
          }
          const kirmiziIsaretli = typeof p === "string" && /^\[KIRMIZI\]/i.test(p);
          const temizP = kirmiziIsaretli ? p.replace(/^\[KIRMIZI\]/i, "").trim() : p;
          const duzenlendi = analizDuzenleme[i] !== undefined;
          const parcalar = /\*[^*]+\*/.test(temizP) ? metinBicimParcalari(temizP) : analizParagrafParcalari(temizP);
          const isKirmizi = kirmiziIsaretli || /^Hesaba girişin yapıldığı/i.test(temizP) || (i === 2 && /IP|bilgi talebinde|NAT/i.test(temizP));
          return (
            <p
              key={`${i}-${temizP}`}
              className="ncmec-analiz-paragraf"
              contentEditable
              suppressContentEditableWarning
              spellCheck={false}
              title="Düzenlemek için tıklayın"
              onKeyDown={e => { if (e.key === "Enter") { e.preventDefault(); e.currentTarget.blur(); } }}
              onBlur={e => {
                const t = e.currentTarget.innerText.replace(/\s*\n+\s*/g, " ").trim();
                if (t && t !== temizP) {
                  setAnalizDuzenleme(prev => ({ ...prev, [i]: kirmiziIsaretli ? `[KIRMIZI]${t}` : t }));
                }
              }}
              style={{
                textIndent: "1.25cm", textAlign: "justify", marginBottom: "4px", outline: "none", cursor: "text",
                color: isKirmizi ? "#cc0000" : undefined,
                background: duzenlendi ? "#fffbe6" : undefined, borderRadius: 3,
              }}
            >
              {parcalar.map((seg, sIdx) =>
                seg.bold ? (
                  <strong key={sIdx}>{seg.text}</strong>
                ) : seg.italic ? (
                  <em key={sIdx}>{seg.text}</em>
                ) : (
                  <React.Fragment key={sIdx}>{seg.text}</React.Fragment>
                )
              )}
            </p>
          );
        })}

        {/* İmza */}
        <div className="ncmec-imza-bolum">
          <div className="ncmec-imza-satir">
            {imzaSicil && <div className="ncmec-sicil" style={{ fontWeight: "normal" }}>{imzaSicil}</div>}
            <div className="ncmec-unvan">{imzaUnvan || "Polis Memuru"}</div>
          </div>
        </div>
      </div>
    </div>
  );
}

// ─── Medya & MPC-HC Küçük Resim (Thumbnail Sheet) Motoru ──────────────────────────

function formatFileSize(bytes) {
  if (!bytes || isNaN(bytes)) return "";
  if (bytes < 1024) return bytes + " B";
  if (bytes < 1024 * 1024) return (bytes / 1024).toFixed(1) + " KB";
  if (bytes < 1024 * 1024 * 1024) return (bytes / (1024 * 1024)).toFixed(1) + " MB";
  return (bytes / (1024 * 1024 * 1024)).toFixed(2) + " GB";
}

function formatDuration(sec) {
  if (!sec || isNaN(sec)) return "00:00:00";
  const s = Math.floor(sec);
  const hrs = Math.floor(s / 3600);
  const mins = Math.floor((s % 3600) / 60);
  const secs = s % 60;
  const pad = (n) => String(n).padStart(2, "0");
  return `${pad(hrs)}:${pad(mins)}:${pad(secs)}`;
}

async function scanFilesFromEntry(entry, fileList) {
  if (!entry) return;
  if (entry.isFile) {
    try {
      const file = await new Promise((res, rej) => entry.file(res, rej));
      if (file) fileList.push(file);
    } catch {}
  } else if (entry.isDirectory) {
    try {
      const dirReader = entry.createReader();
      const readAllEntries = async () => {
        const batch = await new Promise((res, rej) => dirReader.readEntries(res, rej));
        if (batch && batch.length > 0) {
          for (const child of batch) {
            await scanFilesFromEntry(child, fileList);
          }
          await readAllEntries();
        }
      };
      await readAllEntries();
    } catch {}
  }
}

async function generateMpcThumbnailSheet(file, onProgress) {
  const url = URL.createObjectURL(file);
  const video = document.createElement("video");
  video.src = url;
  video.muted = true;
  video.playsInline = true;
  video.crossOrigin = "anonymous";
  video.preload = "auto";

  try {
    await new Promise((resolve, reject) => {
      const timeout = setTimeout(() => reject(new Error("Video bilgileri okunamadı (zaman aşımı)")), 15000);
      video.onloadedmetadata = () => {
        clearTimeout(timeout);
        resolve();
      };
      video.onerror = () => {
        clearTimeout(timeout);
        reject(new Error("Video dosyası açılamadı veya biçimi desteklenmiyor"));
      };
    });

    const duration = video.duration || 0;
    const vW = video.videoWidth || 1920;
    const vH = video.videoHeight || 1080;
    let aspect = vW > 0 && vH > 0 ? (vW / vH) : (16 / 9);
    if (!isFinite(aspect) || aspect <= 0.1 || aspect > 10) aspect = 16 / 9;

    // 12 kare: 4 sütun x 3 satır (MPC-HC standardı)
    const COLS = 4;
    const ROWS = 3;
    const TOTAL_FRAMES = 12;

    const GAP = 5;
    const PADDING = 6;
    const HEADER_HEIGHT = 68;
    const TOTAL_WIDTH = 1240;

    const netWidth = TOTAL_WIDTH - (PADDING * 2) - (GAP * (COLS - 1));
    const cellW = Math.floor(netWidth / COLS);
    // Dikey videolarda (9:16) hücrenin aşırı uzayıp sayfayı taşırmaması için taban sınır
    const fitAspect = Math.max(aspect, 0.75);
    const cellH = Math.max(70, Math.floor(cellW / fitAspect));

    const totalCanvasHeight = HEADER_HEIGHT + (PADDING * 2) + (ROWS * cellH) + (GAP * (ROWS - 1));

    const canvas = document.createElement("canvas");
    canvas.width = TOTAL_WIDTH;
    canvas.height = totalCanvasHeight;
    const ctx = canvas.getContext("2d");

    // Arka plan (MPC-HC tarzı koyu lacivert/siyah)
    ctx.fillStyle = "#12141a";
    ctx.fillRect(0, 0, TOTAL_WIDTH, totalCanvasHeight);

    // Üst Bilgi Başlığı (Header)
    ctx.fillStyle = "#1e222d";
    ctx.fillRect(PADDING, PADDING, TOTAL_WIDTH - (PADDING * 2), HEADER_HEIGHT - PADDING);
    ctx.strokeStyle = "#333a4d";
    ctx.lineWidth = 1;
    ctx.strokeRect(PADDING, PADDING, TOTAL_WIDTH - (PADDING * 2), HEADER_HEIGHT - PADDING);

    // Başlık Metinleri
    ctx.fillStyle = "#ffffff";
    ctx.font = "bold 14.5px 'Segoe UI', Arial, sans-serif";
    ctx.fillText(`Dosya: ${file.name}`, PADDING + 12, PADDING + 24);

    ctx.fillStyle = "#94a3b8";
    ctx.font = "12px 'Segoe UI', Arial, sans-serif";
    const boyutStr = formatFileSize(file.size);
    const cozunurlukStr = `${vW} x ${vH}`;
    const sureStr = formatDuration(duration);
    ctx.fillText(`Boyut: ${boyutStr}   |   Çözünürlük: ${cozunurlukStr}   |   Süre: ${sureStr}   |   Kare: 12 Anlık Kesit`, PADDING + 12, PADDING + 46);

    // 12 eşit aralıklı zaman dilimi hesapla
    const interval = duration > 0 ? duration / (TOTAL_FRAMES + 1) : 0;
    const timestamps = [];
    for (let i = 1; i <= TOTAL_FRAMES; i++) {
      timestamps.push(duration > 0 ? Math.min(duration - 0.1, interval * i) : 0);
    }

    // Kareleri sırayla yakala ve çiz
    for (let idx = 0; idx < TOTAL_FRAMES; idx++) {
      const t = timestamps[idx];
      const col = idx % COLS;
      const row = Math.floor(idx / COLS);
      const x = PADDING + col * (cellW + GAP);
      const y = HEADER_HEIGHT + PADDING + row * (cellH + GAP);

      if (duration > 0) {
        await new Promise((resolve) => {
          let resolved = false;
          const onSeek = () => {
            if (!resolved) {
              resolved = true;
              video.removeEventListener("seeked", onSeek);
              resolve();
            }
          };
          video.addEventListener("seeked", onSeek);
          video.currentTime = t;
          setTimeout(() => {
            if (!resolved) {
              resolved = true;
              video.removeEventListener("seeked", onSeek);
              resolve();
            }
          }, 1500);
        });
      }

      // Hücre arka planı
      ctx.fillStyle = "#000000";
      ctx.fillRect(x, y, cellW, cellH);

      // Orantılı çizim (fit)
      const frameRatio = vW / vH;
      let drawW = cellW;
      let drawH = Math.round(cellW / frameRatio);
      if (drawH > cellH) {
        drawH = cellH;
        drawW = Math.round(cellH * frameRatio);
      }
      const drawX = x + Math.round((cellW - drawW) / 2);
      const drawY = y + Math.round((cellH - drawH) / 2);

      ctx.drawImage(video, drawX, drawY, drawW, drawH);

      // Hücre Çerçevesi
      ctx.strokeStyle = "#2e3444";
      ctx.lineWidth = 1;
      ctx.strokeRect(x, y, cellW, cellH);

      // Zaman damgası etiketi (sağ alt köşe, yarı saydam siyah rozet)
      const zamanEtiket = formatDuration(t);
      ctx.font = "bold 11px monospace, 'Courier New', sans-serif";
      const textWidth = ctx.measureText(zamanEtiket).width;
      const badgeW = textWidth + 10;
      const badgeH = 18;
      const badgeX = x + cellW - badgeW - 5;
      const badgeY = y + cellH - badgeH - 5;

      ctx.fillStyle = "rgba(0, 0, 0, 0.78)";
      ctx.fillRect(badgeX, badgeY, badgeW, badgeH);
      ctx.strokeStyle = "rgba(255, 255, 255, 0.25)";
      ctx.strokeRect(badgeX, badgeY, badgeW, badgeH);

      ctx.fillStyle = "#ffffff";
      ctx.fillText(zamanEtiket, badgeX + 5, badgeY + 13);

      if (onProgress) onProgress(idx + 1, TOTAL_FRAMES);
    }

    const dataUrl = canvas.toDataURL("image/jpeg", 0.92);
    return {
      dataUrl,
      width: TOTAL_WIDTH,
      height: totalCanvasHeight,
      isVideo: true,
      fileName: file.name,
      fileSize: file.size,
      duration,
      resolution: `${vW}x${vH}`,
      sureMetin: sureStr,
      boyutMetin: boyutStr
    };
  } finally {
    URL.revokeObjectURL(url);
  }
}

async function processImageFile(file) {
  const url = URL.createObjectURL(file);
  try {
    const img = await new Promise((resolve, reject) => {
      const i = new Image();
      i.onload = () => resolve(i);
      i.onerror = () => reject(new Error("Resim yüklenemedi"));
      i.src = url;
    });

    const dataUrl = await new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => resolve(reader.result);
      reader.onerror = () => reject(new Error("Resim okunamadı"));
      reader.readAsDataURL(file);
    });

    return {
      dataUrl,
      width: img.naturalWidth || 800,
      height: img.naturalHeight || 600,
      isVideo: false,
      fileName: file.name,
      fileSize: file.size,
      resolution: `${img.naturalWidth} x ${img.naturalHeight}`,
      boyutMetin: formatFileSize(file.size)
    };
  } finally {
    URL.revokeObjectURL(url);
  }
}

// ─── Word oluşturma ───────────────────────────────────────────────────────────

const TOPLAM_DXA = 9615; // A4 (11906) - sol marjin (1440) - sağ marjin (851) = 9615 twip
// Türkçe çeviri kutusu (trKutu) iç kenar boşlukları ve kutu içine yerleştirilen iç tabloların genişliği.
// İç tablolar dış kutu ile aynı genişlikte verilirse Word'de kutunun dışına taşar ve kenarlıklar kayar.
const TR_KUTU_YATAY_BOSLUK = 200; // ~3.5 mm (önizlemedeki 14px iç boşluğa yakın)
const IC_DXA = TOPLAM_DXA - (TR_KUTU_YATAY_BOSLUK * 2) - 20; // 9195 twip

// dataUrl'in gerçek görsel türünü tespit et (JPEG ekran alıntılarının PNG olarak bildirilmesini önler)
function docxGorselTuru(dataUrl) {
  return /^data:image\/jpe?g/i.test(String(dataUrl || "")) ? "jpg" : "png";
}

async function imgDataUrlToDocxRun(dataUrl) {
  if (!dataUrl) return null;
  try {
    const ratio = await new Promise(res => {
      const img = new Image();
      img.onload = () => res(img.naturalHeight / img.naturalWidth);
      img.onerror = () => res(0.3);
      img.src = dataUrl;
    });
    const base64 = dataUrl.split(",")[1];
    const bstr = atob(base64);
    const arr = new Uint8Array(bstr.length);
    for (let i = 0; i < bstr.length; i++) arr[i] = bstr.charCodeAt(i);
    // 615 px: A4 marjinleri (sol 1 inç, sağ 0.59 inç) içinde 100% hücreye tam oturur
    return new ImageRun({ data: arr, transformation: { width: 615, height: Math.round(615 * ratio) }, type: docxGorselTuru(dataUrl) });
  } catch { return null; }
}

// Görsel kutusu (1.5pt siyah çerçeveli, 9615 twip tam genişlikte tek hücreli Word tablosu)
function imgKutu(imgRun) {
  if (!imgRun) return null;
  const bDis = { style: BorderStyle.SINGLE, size: 12, color: "000000" }; // 1.5pt
  const bYok = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
  return new Table({
    width: { size: TOPLAM_DXA, type: WidthType.DXA },
    columnWidths: [TOPLAM_DXA],
    borders: { top: bDis, bottom: bDis, left: bDis, right: bDis, insideH: bYok, insideV: bYok },
    rows: [
      new TableRow({
        children: [
          new TableCell({
            width: { size: TOPLAM_DXA, type: WidthType.DXA },
            borders: { top: bDis, bottom: bDis, left: bDis, right: bDis },
            margins: { top: 30, bottom: 30, left: 30, right: 30 },
            children: [
              new Paragraph({
                children: [imgRun],
                alignment: AlignmentType.CENTER,
                spacing: { before: 0, after: 0 }
              })
            ]
          })
        ]
      })
    ]
  });
}

// Medya görsel kutusu (Video veya Resim)
// Kural: Word genişliğinden (615px) büyükse tam sığdır, küçükse aynen kendi boyutunda ekle
async function medyaDataUrlToDocxRun(medya) {
  if (!medya || !medya.dataUrl) return null;
  try {
    const base64 = medya.dataUrl.split(",")[1];
    const bstr = atob(base64);
    const arr = new Uint8Array(bstr.length);
    for (let i = 0; i < bstr.length; i++) arr[i] = bstr.charCodeAt(i);

    const MAX_WORD_WIDTH = 615;
    let targetWidth = medya.width || 615;
    let targetHeight = medya.height || 400;

    if (medya.isVideo || targetWidth > MAX_WORD_WIDTH) {
      // Word genişliğinden büyükse (veya 12 kare video kompoziti ise):
      // Word genişliğine (615px) orantılı olarak tam sığdır
      const scale = MAX_WORD_WIDTH / targetWidth;
      targetWidth = MAX_WORD_WIDTH;
      targetHeight = Math.round(targetHeight * scale);
    } else {
      // Küçükse aynen kendi doğal boyutunda ekle (büyütme yapma)
      // targetWidth = targetWidth;
      // targetHeight = targetHeight;
    }

    return new ImageRun({
      data: arr,
      transformation: { width: targetWidth, height: targetHeight },
      type: docxGorselTuru(medya.dataUrl)
    });
  } catch (e) {
    console.warn("medyaDataUrlToDocxRun hatası:", e);
    return null;
  }
}

function medyaDocxKutusu(mRun, naturalWidth, isVideo) {
  if (!mRun) return null;
  const MAX_WORD_WIDTH = 615;
  const isFullWidth = isVideo || ((naturalWidth || 0) >= MAX_WORD_WIDTH);
  if (isFullWidth) {
    return imgKutu(mRun);
  }
  // Küçük resimler için: resmin kendi genişliğinde ortalanmış Word tablosu
  const dxaWidth = Math.min(TOPLAM_DXA, Math.round((naturalWidth || 400) * 15.63));
  const bDis = { style: BorderStyle.SINGLE, size: 8, color: "000000" };
  const bYok = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
  return new Table({
    alignment: AlignmentType.CENTER,
    borders: { top: bDis, bottom: bDis, left: bDis, right: bDis, insideH: bYok, insideV: bYok },
    rows: [
      new TableRow({
        children: [
          new TableCell({
            width: { size: dxaWidth, type: WidthType.DXA },
            borders: { top: bDis, bottom: bDis, left: bDis, right: bDis },
            margins: { top: 30, bottom: 30, left: 30, right: 30 },
            children: [
              new Paragraph({
                children: [mRun],
                alignment: AlignmentType.CENTER,
                spacing: { before: 0, after: 0 }
              })
            ]
          })
        ]
      })
    ]
  });
}

// Türkçe çeviri kutusu (1pt siyah çerçeveli, 9615 twip tam genişlikte tek hücreli Word tablosu)
function trKutu(children, opts = {}) {
  const bTr = { style: BorderStyle.SINGLE, size: 8, color: "000000" }; // 1pt
  const bYok = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
  const icerik = Array.isArray(children) ? children : [children];
  return new Table({
    width: { size: TOPLAM_DXA, type: WidthType.DXA },
    columnWidths: [TOPLAM_DXA],
    borders: { top: bTr, bottom: bTr, left: bTr, right: bTr, insideH: bYok, insideV: bYok },
    rows: [
      new TableRow({
        children: [
          new TableCell({
            width: { size: TOPLAM_DXA, type: WidthType.DXA },
            borders: { top: bTr, bottom: bTr, left: bTr, right: bTr },
            margins: { top: 100, bottom: 100, left: TR_KUTU_YATAY_BOSLUK, right: TR_KUTU_YATAY_BOSLUK },
            children: icerik,
            ...opts
          })
        ]
      })
    ]
  });
}

// Dış kutu (trKutu) içine yerleştirilen iç çerçeveli gri/beyaz bilgi kutusu (1px solid #333, #fcfcfc arka plan)
function icCerveliKutu(children, bgFill = "FCFCFC") {
  const bIc = { style: BorderStyle.SINGLE, size: 6, color: "333333" };
  const bYok = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
  const icerik = Array.isArray(children) ? children : [children];
  return new Table({
    width: { size: IC_DXA, type: WidthType.DXA },
    columnWidths: [IC_DXA],
    borders: { top: bIc, bottom: bIc, left: bIc, right: bIc, insideH: bYok, insideV: bYok },
    rows: [
      new TableRow({
        cantSplit: true,
        children: [
          new TableCell({
            width: { size: IC_DXA, type: WidthType.DXA },
            borders: { top: bIc, bottom: bIc, left: bIc, right: bIc },
            shading: bgFill ? { type: ShadingType.CLEAR, fill: bgFill, color: "auto" } : undefined,
            margins: { top: 80, bottom: 80, left: 140, right: 140 },
            children: icerik
          })
        ]
      })
    ]
  });
}

// Dış kutu (trKutu veya veriTablosuOlustur dış çerçevesi) içine sığan, sütun genişlikleri IC_DXA'ya (9195 twip) göre ölçeklenmiş iç veri tablosu
function icVeriTablosuOlustur(kolonBasliklari, satirlar, kolonGenislikleriDxa, opts = {}) {
  const borderColor = opts.borderColor || "CCCCCC";
  const bKenar = { style: BorderStyle.SINGLE, size: opts.borderSize || 4, color: borderColor };
  const headerFill = opts.headerFill || "F0F0F0";
  const headerTextColor = opts.headerTextColor || "000000";
  const fontSize = opts.fontSize || 16;
  const boldCols = opts.boldCols || [];
  const centerCols = opts.centerCols || [];
  const justifyCols = opts.justifyCols || [];
  const colShading = opts.colShading || {};
  const cellMarginV = opts.cellMarginV || 40;
  const cellMarginH = opts.cellMarginH || 50;

  const colCount = kolonBasliklari.length;
  const rawW = (kolonGenislikleriDxa && kolonGenislikleriDxa.length === colCount)
    ? kolonGenislikleriDxa
    : Array(colCount).fill(Math.floor(IC_DXA / colCount));
  const rawSum = rawW.reduce((a, b) => a + b, 0) || IC_DXA;
  const colW = rawW.map(w => Math.round((w / rawSum) * IC_DXA));
  const diff = IC_DXA - colW.reduce((a, b) => a + b, 0);
  if (colW.length > 0) colW[colW.length - 1] += diff;

  const headerRow = new TableRow({
    cantSplit: true,
    tableHeader: true,
    children: kolonBasliklari.map((baslik, i) => new TableCell({
      width: { size: colW[i], type: WidthType.DXA },
      borders: { top: bKenar, bottom: bKenar, left: bKenar, right: bKenar },
      shading: { type: ShadingType.CLEAR, fill: headerFill, color: "auto" },
      margins: { top: cellMarginV, bottom: cellMarginV, left: cellMarginH, right: cellMarginH },
      children: [new Paragraph({
        children: [new TextRun({ text: String(baslik ?? ""), bold: true, size: fontSize, font: "Times New Roman", color: headerTextColor })],
        alignment: centerCols.includes(i) ? AlignmentType.CENTER : AlignmentType.LEFT,
        spacing: { before: 0, after: 0 }
      })]
    }))
  });

  if (!satirlar || satirlar.length === 0) {
    const emptyRow = new TableRow({
      cantSplit: true,
      children: [
        new TableCell({
          columnSpan: colCount,
          width: { size: IC_DXA, type: WidthType.DXA },
          borders: { top: bKenar, bottom: bKenar, left: bKenar, right: bKenar },
          margins: { top: 80, bottom: 80, left: 100, right: 100 },
          children: [
            new Paragraph({
              children: [new TextRun({ text: opts.emptyText || "Sorgu sonucu bulunmamaktadır.", italic: true, size: fontSize, font: "Times New Roman", color: "666666" })],
              alignment: AlignmentType.CENTER,
              spacing: { before: 0, after: 0 }
            })
          ]
        })
      ]
    });
    return new Table({
      width: { size: IC_DXA, type: WidthType.DXA },
      columnWidths: colW,
      borders: { top: bKenar, bottom: bKenar, left: bKenar, right: bKenar, insideH: bKenar, insideV: bKenar },
      rows: [headerRow, emptyRow]
    });
  }

  const dataRows = satirlar.map((satir) => new TableRow({
    cantSplit: true,
    children: satir.map((hucreMetni, i) => {
      const shFill = colShading[i];
      const align = centerCols.includes(i)
        ? AlignmentType.CENTER
        : (justifyCols.includes(i) ? AlignmentType.JUSTIFIED : AlignmentType.LEFT);
      return new TableCell({
        width: { size: colW[i], type: WidthType.DXA },
        borders: { top: bKenar, bottom: bKenar, left: bKenar, right: bKenar },
        shading: shFill ? { type: ShadingType.CLEAR, fill: shFill, color: "auto" } : undefined,
        margins: { top: cellMarginV, bottom: cellMarginV, left: cellMarginH, right: cellMarginH },
        children: [new Paragraph({
          children: [new TextRun({
            text: String(hucreMetni !== undefined && hucreMetni !== null && hucreMetni !== "" ? hucreMetni : "—"),
            bold: boldCols.includes(i),
            size: fontSize,
            font: "Times New Roman"
          })],
          alignment: align,
          spacing: { before: 0, after: 0 }
        })]
      });
    })
  }));

  return new Table({
    width: { size: IC_DXA, type: WidthType.DXA },
    columnWidths: colW,
    borders: { top: bKenar, bottom: bKenar, left: bKenar, right: bKenar, insideH: bKenar, insideV: bKenar },
    rows: [headerRow, ...dataRows]
  });
}

// Önizlemedeki çok sütunlu HTML tablolarının (Bölüm B Dosyalar ve Sınıflandırma, IP ve Telefon tabloları vb.) Word karşılığı:
// Üstte tam genişlikte gri şerit başlık + altta iç boşluklu (padded) beyaz alan içinde kenarlıklı veri tablosu
function veriTablosuOlustur(anaBaslik, kolonBasliklari, satirlar, kolonGenislikleriDxa, opts = {}) {
  if (!anaBaslik) {
    return icVeriTablosuOlustur(kolonBasliklari, satirlar, kolonGenislikleriDxa, opts);
  }
  const bDis = { style: BorderStyle.SINGLE, size: 8, color: "000000" };
  const bGri = { style: BorderStyle.SINGLE, size: 4, color: "999999" };
  const bYok = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
  const titleFill = opts.titleFill || "CCCCCC";
  const titleColor = opts.titleColor || "CC0000";

  const titleRow = new TableRow({
    cantSplit: true,
    children: [
      new TableCell({
        width: { size: TOPLAM_DXA, type: WidthType.DXA },
        borders: { top: bDis, bottom: bGri, left: bDis, right: bDis },
        shading: { type: ShadingType.CLEAR, fill: titleFill, color: "auto" },
        margins: { top: 60, bottom: 60, left: 100, right: 100 },
        children: [
          new Paragraph({
            children: [new TextRun({ text: anaBaslik, bold: true, size: 21, font: "Times New Roman", color: titleColor })],
            alignment: AlignmentType.CENTER,
            spacing: { before: 0, after: 0 }
          })
        ]
      })
    ]
  });

  const bodyChildren = (!satirlar || satirlar.length === 0)
    ? [
        new Paragraph({
          children: [new TextRun({ text: opts.emptyText || "Sorgu sonucu bulunmamaktadır.", italic: true, size: 20, font: "Times New Roman", color: "555555" })],
          spacing: { before: 20, after: 20 }
        })
      ]
    : [icVeriTablosuOlustur(kolonBasliklari, satirlar, kolonGenislikleriDxa, opts)];

  const bodyRow = new TableRow({
    children: [
      new TableCell({
        width: { size: TOPLAM_DXA, type: WidthType.DXA },
        borders: { top: bGri, bottom: bDis, left: bDis, right: bDis },
        margins: { top: 100, bottom: 100, left: TR_KUTU_YATAY_BOSLUK, right: TR_KUTU_YATAY_BOSLUK },
        children: bodyChildren
      })
    ]
  });

  return new Table({
    width: { size: TOPLAM_DXA, type: WidthType.DXA },
    columnWidths: [TOPLAM_DXA],
    borders: { top: bDis, bottom: bDis, left: bDis, right: bDis, insideH: bGri, insideV: bYok },
    rows: [titleRow, bodyRow]
  });
}

// Deconfliction tablosu (gri başlık şeridi + açıklama metni + 3 sütunlu net veri tablosu)
function deconflictionTablosuOlustur(anaBaslik, aciklamaMetni, kolonBasliklari, satirlar, kolonGenislikleriDxa) {
  const bDis = { style: BorderStyle.SINGLE, size: 8, color: "000000" };
  const bGri = { style: BorderStyle.SINGLE, size: 4, color: "CCCCCC" };
  const colCount = kolonBasliklari.length;
  const colW = kolonGenislikleriDxa;

  const rows = [];

  // 1) Başlık Satırı
  rows.push(new TableRow({
    children: [
      new TableCell({
        columnSpan: colCount,
        width: { size: TOPLAM_DXA, type: WidthType.DXA },
        borders: { top: bDis, bottom: bGri, left: bDis, right: bDis },
        shading: { type: ShadingType.CLEAR, fill: "D4D4D4", color: "auto" },
        margins: { top: 60, bottom: 60, left: 80, right: 80 },
        children: [
          new Paragraph({
            children: [new TextRun({ text: anaBaslik, bold: true, size: 21, font: "Times New Roman", color: "C04000" })],
            alignment: AlignmentType.CENTER,
            spacing: { before: 0, after: 0 }
          })
        ]
      })
    ]
  }));

  // 2) Açıklama Satırı
  if (aciklamaMetni) {
    rows.push(new TableRow({
      children: [
        new TableCell({
          columnSpan: colCount,
          width: { size: TOPLAM_DXA, type: WidthType.DXA },
          borders: { top: bGri, bottom: bGri, left: bDis, right: bDis },
          margins: { top: 60, bottom: 60, left: 100, right: 100 },
          children: [
            new Paragraph({
              children: [new TextRun({ text: aciklamaMetni, size: 20, font: "Times New Roman" })],
              alignment: AlignmentType.JUSTIFIED,
              spacing: { before: 0, after: 0 }
            })
          ]
        })
      ]
    }));
  }

  // 3) Kolon Başlıkları
  rows.push(new TableRow({
    children: kolonBasliklari.map((baslik, i) => new TableCell({
      width: { size: colW[i], type: WidthType.DXA },
      borders: {
        top: bGri,
        bottom: bGri,
        left: i === 0 ? bDis : bGri,
        right: i === colCount - 1 ? bDis : bGri
      },
      shading: { type: ShadingType.CLEAR, fill: "F0F0F0", color: "auto" },
      margins: { top: 40, bottom: 40, left: 60, right: 60 },
      children: [new Paragraph({
        children: [new TextRun({ text: baslik, bold: true, size: 18, font: "Times New Roman" })],
        alignment: AlignmentType.LEFT,
        spacing: { before: 0, after: 0 }
      })]
    }))
  }));

  // 4) Veri Satırları
  if (!satirlar || satirlar.length === 0) {
    rows.push(new TableRow({
      children: [
        new TableCell({
          columnSpan: colCount,
          width: { size: TOPLAM_DXA, type: WidthType.DXA },
          borders: { top: bGri, bottom: bDis, left: bDis, right: bDis },
          margins: { top: 60, bottom: 60, left: 80, right: 80 },
          children: [
            new Paragraph({
              children: [new TextRun({ text: "Çakışma önleme sorgu sonucu bulunmamaktadır.", italic: true, size: 19, font: "Times New Roman", color: "666666" })],
              alignment: AlignmentType.CENTER,
              spacing: { before: 0, after: 0 }
            })
          ]
        })
      ]
    }));
  } else {
    satirlar.forEach((satir, rIdx) => {
      const isLast = rIdx === satirlar.length - 1;
      rows.push(new TableRow({
        children: satir.map((hucre, i) => new TableCell({
          width: { size: colW[i], type: WidthType.DXA },
          borders: {
            top: bGri,
            bottom: isLast ? bDis : bGri,
            left: i === 0 ? bDis : bGri,
            right: i === colCount - 1 ? bDis : bGri
          },
          margins: { top: 40, bottom: 40, left: 60, right: 60 },
          children: [new Paragraph({
            children: [new TextRun({
              text: String(hucre || "—"),
              size: 18,
              font: "Times New Roman",
              bold: i === 0,
              italic: i === 2
            })],
            alignment: AlignmentType.LEFT,
            spacing: { before: 0, after: 0 }
          })]
        }))
      }));
    });
  }

  return new Table({
    width: { size: TOPLAM_DXA, type: WidthType.DXA },
    columnWidths: colW,
    borders: { top: bDis, bottom: bDis, left: bDis, right: bDis },
    rows
  });
}

// Önizlemedeki BolumKapsayici ile birebir aynı hiyerarşi:
// 1) Önce Kırmızı Başlık (ilk sayfa hariç)
// 2) Hemen altında İngilizce görsel alıntısı (1.5pt siyah çerçeveli)
// 3) Hemen altında 3pt boşlukla OCR okunmuş gibi Türkçe çeviri kutusu / tablosu (1pt siyah çerçeveli)
// 4) Bölümler arası 13pt boşluk
async function bolumEkle(elArr, bolumId, arg1, arg2, arg3) {
  // Kullanıcı bu bölümü Word raporuna eklememeyi seçtiyse (ekran alıntısı + Türkçesi) hiçbir şey yazılmaz.
  if (bolumId && elArr.kapaliBolumler && elArr.kapaliBolumler.has(bolumId)) return;
  let kirmiziBaslik = null;
  let imgSrc = null;
  let trTableOrChildren = null;

  if (typeof arg1 === "string" && (typeof arg2 === "string" || arg2 === null || arg2 === undefined) && arg3 !== undefined) {
    kirmiziBaslik = arg1;
    imgSrc = arg2;
    trTableOrChildren = arg3;
  } else {
    // Eski imza desteği: (elArr, imgSrc, trTableOrChildren)
    imgSrc = arg1;
    trTableOrChildren = arg2;
  }

  // 1. Kırmızı Başlık (ilk sayfa hariç)
  if (kirmiziBaslik) {
    elArr.push(new Paragraph({
      children: [new TextRun({ text: kirmiziBaslik, bold: true, size: 23, font: "Times New Roman", color: "CC0000" })],
      alignment: AlignmentType.CENTER,
      spacing: { before: 220, after: 80 },
      keepNext: true,
      keepLines: true
    }));
  }

  // 2. Ekran Alıntısı (1.5pt solid çerçeveli tam genişlikte tek hücreli Word tablosu)
  if (imgSrc) {
    const imgRun = await imgDataUrlToDocxRun(imgSrc);
    if (imgRun) {
      elArr.push(imgKutu(imgRun));
      elArr.push(new Paragraph({ spacing: { before: 0, after: 60 } })); // 3pt boşluk
    }
  }

  // 3. OCR Okunmuş Gibi Birebir Türkçe Karşılığı (1pt solid çerçeveli)
  if (trTableOrChildren) {
    if (trTableOrChildren instanceof Table) {
      elArr.push(trTableOrChildren);
    } else {
      elArr.push(trKutu(trTableOrChildren));
    }
  }

  // 4. Seçili bölüme bağlanmış ek matbu değerlendirme paragrafları varsa kutu dışına 1.25cm girintili ekle
  if (bolumId && !String(bolumId).startsWith("ufFile-") && elArr.aktifFormat) {
    const ekParagraflar = bolumAltMatbuParagraflariGetir(
      bolumId,
      elArr.aktifFormat,
      elArr.veri,
      elArr.kdmBilgi,
      elArr.raporBolumEkleri
    );
    for (let epIdx = 0; epIdx < ekParagraflar.length; epIdx++) {
      const parcalar = metinBicimParcalari(ekParagraflar[epIdx]);
      elArr.push(
        new Paragraph({
          children: parcalar.map(
            (seg) =>
              new TextRun({
                text: seg.text,
                bold: Boolean(seg.bold),
                italic: Boolean(seg.italic),
                size: 24,
                font: "Times New Roman"
              })
          ),
          alignment: AlignmentType.JUSTIFIED,
          indent: { firstLine: 709 },
          spacing: {
            before: epIdx === 0 ? 80 : 60,
            after: epIdx === ekParagraflar.length - 1 ? 160 : 60,
            line: 276
          }
        })
      );
    }
  }

  elArr.push(new Paragraph({ spacing: { before: 0, after: 260 } })); // 13pt boşluk
}

async function wordOlustur(veri, imzaSicil, imzaUnvan, bolumler, analizParagraflariOverride, kapaliBolumler = [], kdmBilgi = {}, eslMediaMap = {}, aktifFormat = null, raporBolumEkleri = {}) {
  const bYok = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
  const kYok = { top:bYok, bottom:bYok, left:bYok, right:bYok, insideH:bYok, insideV:bYok };

  const merkez = (m, bold=true, size=24, color="000000") => new Paragraph({
    children: [new TextRun({ text: m, bold, size, font: "Times New Roman", color })],
    alignment: AlignmentType.CENTER, spacing: { before: 0, after: 0 },
  });

  const grisAltBaslik = (m) => new Paragraph({
    children: [new TextRun({ text: m, bold: true, size: 22, font: "Times New Roman", color: "C04000" })],
    alignment: AlignmentType.CENTER,
    spacing: { before: 0, after: 0 },
    shading: { type: ShadingType.CLEAR, fill: "D4D4D4", color: "auto" },
  });

  const tr = (text, opts = {}) => new TextRun({ text, size: 20, font: "Times New Roman", ...opts });
  const kisaPara = (runs, hizala = AlignmentType.LEFT) => new Paragraph({ children: runs, alignment: hizala, spacing: { before: 0, after: 0 } });

  const kisiTabloOlustur = (k, baslik) => {
    const bDis   = { style: BorderStyle.SINGLE, size: 8, color: "000000" };
    const bYok   = { style: BorderStyle.NONE,   size: 0, color: "FFFFFF" };
    const colW   = [3500, 6115];
    const rows   = [];

    // ── Başlık satırı: gri zemin, kırmızı yazı, tam çerçeve ──
    const temizBaslik = String(baslik || "Kişi")
      .replace(/\s*\(\s*recipient\s*\)\s*/i, " ")
      .replace(/\s*\(\s*reporter\s*\)\s*/i, " ")
      .replace(/\s*\(\s*person\s+of\s+interest\s*\)\s*/i, " ")
      .replace(/\s+—\s+.*$/i, "")
      .replace(/\s+Bilgileri$/i, "")
      .trim();
    rows.push(new TableRow({ cantSplit: true, children: [
      new TableCell({
        columnSpan: 2,
        width: { size: TOPLAM_DXA, type: WidthType.DXA },
        borders: { top: bDis, bottom: bDis, left: bDis, right: bDis, insideH: bYok, insideV: bYok },
        shading: { type: ShadingType.CLEAR, fill: "CCCCCC", color: "auto" },
        margins: { top: 60, bottom: 60, left: 100, right: 100 },
        children: [new Paragraph({
          children: [new TextRun({ text: temizBaslik, bold: true, size: 22, font: "Times New Roman", color: "CC0000" })],
          alignment: AlignmentType.CENTER, spacing: { before: 0, after: 0 }
        })]
      })
    ]}));

    // ── Veri alanları ──
    const metinPara = (txt) => [new Paragraph({ children: [new TextRun({ text: txt, size: 21, font: "Times New Roman" })], spacing: { before: 10, after: 10 } })];
    const satirListesi = [];
    if (k.ad)            satirListesi.push(["Adı:", metinPara(k.ad)]);
    if (k.telefon)       satirListesi.push(["Telefon:", metinPara(k.telefon)]);
    if (k.dogumTarihiTr) satirListesi.push(["Doğum Tarihi:", metinPara(k.dogumTarihiTr)]);
    if (k.yaklasikYas)   satirListesi.push(["Yaklaşık Yaşı:", metinPara(k.yaklasikYas)]);
    if (k.eposta)        satirListesi.push(["E-posta Adresi:", metinPara(k.eposta)]);
    if (k.ekranAdi)      satirListesi.push(["Ekran/Kullanıcı Adı:", metinPara(k.ekranAdi)]);
    if (k.espId)         satirListesi.push(["ESP Kullanıcı Kimliği:", metinPara(k.espId)]);
    if (k.espGrupId)     satirListesi.push([k.espGrupAciklama ? `ESP Grup Tanımlayıcısı (${k.espGrupAciklama}):` : "ESP Grup Tanımlayıcısı:", metinPara(k.espGrupId)]);
    if (k.oncekiRaporlar) satirListesi.push(["Önceki CyberTipline Raporları:", metinPara(k.oncekiRaporlar)]);
    if (k.profilBio)     satirListesi.push(["Profil Biyografisi:", metinPara(k.profilBio)]);
    if (k.profilUrl)     satirListesi.push(["Profil URL:", metinPara(k.profilUrl)]);
    if (k.ipAdresi) {
      const ipTurStr = k.ipTurTr ? ` (${loginTurTr(k.ipTurTr)})` : "";
      const ipParas = [new Paragraph({ children: [new TextRun({ text: `${k.ipAdresi}${ipTurStr}`, size: 21, font: "Times New Roman" })], spacing: { before: 6, after: 4 } })];
      if (k.ipPort) ipParas.push(new Paragraph({ children: [new TextRun({ text: `Port: ${k.ipPort}`, size: 21, font: "Times New Roman" })], spacing: { before: 0, after: 4 } }));
      if (k.ipTarihTsi) ipParas.push(new Paragraph({ children: [new TextRun({ text: k.ipTarihTsi, size: 21, font: "Times New Roman" })], spacing: { before: 0, after: 6 } }));
      satirListesi.push(["IP Adresi:", ipParas]);
    }
    if (k.digerIpler?.length > 0) {
      k.digerIpler.forEach((ip) => {
        const ipTurStr = ip.turTr ? ` (${loginTurTr(ip.turTr)})` : "";
        const ipParas = [new Paragraph({ children: [new TextRun({ text: `${ip.ip}${ipTurStr}`, size: 21, font: "Times New Roman" })], spacing: { before: 6, after: 4 } })];
        if (ip.port) ipParas.push(new Paragraph({ children: [new TextRun({ text: `Port: ${ip.port}`, size: 21, font: "Times New Roman" })], spacing: { before: 0, after: 4 } }));
        if (ip.tarihTsi) ipParas.push(new Paragraph({ children: [new TextRun({ text: ip.tarihTsi, size: 21, font: "Times New Roman" })], spacing: { before: 0, after: 6 } }));
        satirListesi.push(["IP Adresi:", ipParas]);
      });
    }
    if (k.tahminiKonum) satirListesi.push(["Tahmini Konum:", metinPara(tahminiKonumTr(k.tahminiKonum))]);

    const ekParas = [];
    if (k.ekBilgiler) {
      ekBilgilerTr(k.ekBilgiler).split("\n").filter(Boolean).forEach((ln) => {
        ekParas.push(new Paragraph({ children: [new TextRun({ text: ln, size: 21, font: "Times New Roman" })], spacing: { before: 8, after: 8 } }));
      });
    }
    if (k.sonKonumBilgisi) {
      String(k.sonKonumBilgisi).split("\n").filter(Boolean).forEach((ln) => {
        ekParas.push(new Paragraph({ children: [new TextRun({ text: ln, size: 21, font: "Times New Roman" })], spacing: { before: 6, after: 6 } }));
      });
    }
    if (k.hesapOlaylari?.length > 0) {
      k.hesapOlaylari.forEach((ev) => {
        ekParas.push(new Paragraph({ children: [new TextRun({ text: `${hesapOlayiTr(ev.olay)}${ev.zaman ? " — " + utcToTsi(ev.zaman) : ""}`, size: 21, font: "Times New Roman" })], spacing: { before: 6, after: 6 } }));
      });
    }
    if (k.cihazlarDetay?.length > 0) {
      k.cihazlarDetay.forEach((c, cIdx) => {
        const devTitle = `Cihaz #${cIdx + 1}: ${c.manu ? c.manu.toUpperCase() + " " : ""}${c.type || "Cihaz"}${c.osVer ? ` (${c.osType || "Android"} ${c.osVer})` : ""}`;
        ekParas.push(new Paragraph({
          children: [new TextRun({ text: devTitle, bold: true, size: 21, font: "Times New Roman" })],
          spacing: { before: cIdx > 0 ? 100 : 20, after: 20 }
        }));
        if (c.hardwareId) {
          ekParas.push(new Paragraph({
            children: [new TextRun({ text: `Donanım Kimliği (Hardware ID): ${c.hardwareId}`, size: 20, font: "Times New Roman" })],
            spacing: { before: 6, after: 6 }
          }));
        }
        if (c.androidId) {
          ekParas.push(new Paragraph({
            children: [new TextRun({ text: `Android Kimliği (Android ID): ${c.androidId}`, size: 20, font: "Times New Roman" })],
            spacing: { before: 6, after: 6 }
          }));
        }
        if (c.operator) {
          ekParas.push(new Paragraph({
            children: [new TextRun({ text: `GSM Operatörü (FBCR): ${c.operator}`, size: 20, font: "Times New Roman" })],
            spacing: { before: 6, after: 6 }
          }));
        }
        if (c.uygulama) {
          ekParas.push(new Paragraph({
            children: [new TextRun({ text: `Kullanılan Uygulama: ${c.uygulama}`, size: 20, font: "Times New Roman" })],
            spacing: { before: 6, after: 6 }
          }));
        }
        if (c.ilkGorulme) {
          ekParas.push(new Paragraph({
            children: [new TextRun({ text: `İlk Görülme Zamanı: ${c.ilkGorulme}`, size: 20, font: "Times New Roman" })],
            spacing: { before: 6, after: 6 }
          }));
        }
        if (c.sonGorulme) {
          ekParas.push(new Paragraph({
            children: [new TextRun({ text: `Son Görülme Zamanı: ${c.sonGorulme}`, size: 20, font: "Times New Roman" })],
            spacing: { before: 6, after: 6 }
          }));
        }
        if (c.active) {
          const aktMetin = (c.active === "true" ? "Aktif (Active)" : c.active) + (c.isTablet === "false" ? " • Akıllı Telefon (Tablet Değil)" : (c.isTablet === "true" ? " • Tablet" : ""));
          ekParas.push(new Paragraph({
            children: [new TextRun({ text: `Aktiflik / Cihaz Türü: ${aktMetin}`, size: 20, font: "Times New Roman" })],
            spacing: { before: 6, after: 6 }
          }));
        }
        if (c.userAgent) {
          ekParas.push(new Paragraph({
            children: [new TextRun({ text: `Kullanıcı Aracısı (User Agent): ${c.userAgent}`, size: 19, font: "Times New Roman" })],
            spacing: { before: 6, after: 14 }
          }));
        }
      });
    } else if (k.cihazlar?.length > 0) {
      k.cihazlar.forEach((c) => {
        ekParas.push(new Paragraph({ children: [new TextRun({ text: `${c.cihazAdi || c.cihaz || c}${c.tarihTsi ? " (" + c.tarihTsi + ")" : ""}`, size: 21, font: "Times New Roman" })], spacing: { before: 6, after: 6 } }));
      });
    }
    if (ekParas.length > 0) {
      satirListesi.push(["Ek Bilgiler:", ekParas]);
    }

    const totalDataRows = satirListesi.length;
    satirListesi.forEach(([etLabel, dgParagraflar], ri) => {
      const isLast = (ri === totalDataRows - 1);
      const bSol = { top: bYok, bottom: isLast ? bDis : bYok, left: bDis, right: bYok, insideH: bYok, insideV: bYok };
      const bSag = { top: bYok, bottom: isLast ? bDis : bYok, left: bYok, right: bDis, insideH: bYok, insideV: bYok };
      rows.push(new TableRow({
        cantSplit: dgParagraflar.length <= 10,
        children: [
          new TableCell({
            width: { size: 3500, type: WidthType.DXA },
            borders: bSol,
            margins: { left: 100, right: 60, top: 15, bottom: 15 },
            verticalAlign: VerticalAlign.TOP,
            children: [new Paragraph({ children: [new TextRun({ text: etLabel, bold: true, size: 21, font: "Times New Roman" })], spacing: { before: 10, after: 10 } })]
          }),
          new TableCell({
            width: { size: 6115, type: WidthType.DXA },
            borders: bSag,
            margins: { left: 60, right: 100, top: 15, bottom: 15 },
            verticalAlign: VerticalAlign.TOP,
            children: dgParagraflar
          }),
        ]
      }));
    });

    // Dış çerçeveyi tablo düzeyinde de tanımlıyoruz ki sayfa geçişlerinde alt/üst sınır açık kalmasın
    return new Table({
      width: { size: TOPLAM_DXA, type: WidthType.DXA },
      columnWidths: colW,
      borders: { top: bDis, bottom: bDis, left: bDis, right: bDis, insideH: bYok, insideV: bYok },
      rows,
    });
  };

  const el = [];
  el.kapaliBolumler = new Set(kapaliBolumler || []);
  el.aktifFormat = aktifFormat;
  el.veri = veri;
  el.kdmBilgi = kdmBilgi;
  el.raporBolumEkleri = raporBolumEkleri;

  // ── 1. Başlık ve Giriş Paragrafları ──
  const ozelGirisMaddeleri =
    aktifFormat?.giris?.mod === "ozel"
      ? (aktifFormat.giris.maddeler || []).filter((m) => m && m.aktif !== false && String(m.metin || "").trim())
      : [];
  if (ozelGirisMaddeleri.length > 0) {
    const girisAnaBaslik = sablonMetniDoldur(
      aktifFormat.giris.baslik || "İNCELEME VE ANALİZ RAPORU",
      veri,
      kdmBilgi
    );
    el.push(
      new Paragraph({
        children: [new TextRun({ text: girisAnaBaslik, bold: true, size: 28, font: "Times New Roman", color: "CC0000" })],
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: 0 }
      })
    );
    el.push(new Paragraph({ children: [new TextRun({ text: "", size: 24, font: "Times New Roman" })], spacing: { before: 0, after: 0 } }));
    for (const gMd of ozelGirisMaddeleri) {
      const doluGiris = sablonMetniDoldur(gMd.metin, veri, kdmBilgi);
      const parcalarG = metinBicimParcalari(doluGiris);
      el.push(
        new Paragraph({
          alignment: AlignmentType.JUSTIFIED,
          spacing: { before: 0, after: 40 },
          indent: { firstLine: 708 },
          children: parcalarG.map(
            (seg) =>
              new TextRun({
                text: seg.text,
                bold: Boolean(seg.bold),
                italic: Boolean(seg.italic),
                size: 24,
                font: "Times New Roman",
                color: gMd.kirmizi ? "CC0000" : undefined
              })
          )
        })
      );
    }
    if (aktifFormat.giris.altBaslik) {
      el.push(
        new Paragraph({
          spacing: { before: 180, after: 120 },
          alignment: AlignmentType.CENTER,
          children: [
            new TextRun({
              text: sablonMetniDoldur(aktifFormat.giris.altBaslik, veri, kdmBilgi),
              bold: true,
              size: 28,
              font: "Times New Roman",
              color: "CC0000"
            })
          ]
        })
      );
    }
  } else {
  el.push(new Paragraph({
    children: [new TextRun({ text: "İNCELEME VE ANALİZ RAPORU", bold: true, size: 28, font: "Times New Roman", color: "CC0000" })],
    alignment: AlignmentType.CENTER, spacing: { before: 0, after: 0 }
  }));
  el.push(new Paragraph({ children: [new TextRun({ text: "", size: 24, font: "Times New Roman" })], spacing: { before: 0, after: 0 } }));
  el.push(new Paragraph({
    alignment: AlignmentType.JUSTIFIED, spacing: { before: 0, after: 0 }, indent: { firstLine: 708 },
    children: [
      new TextRun({ text: "Siber Suçlarla Mücadele Daire Başkanlığının ----/---/202- tarih ve E------------------- EBYS sayılı yazısı ile Kayıp Kaçırılan ve İstismara Uğrayan Çocuklar Ulusal Merkezi ABD – ", size: 24, font: "Times New Roman" }),
      new TextRun({ text: "National Center for Missing and Exploited Children (NCMEC)", italic: true, size: 24, font: "Times New Roman" }),
      new TextRun({ text: " üye servis sağlayıcılarının (Facebook, Facebook, TikTok, X v.s.) bildirdiği ", size: 24, font: "Times New Roman" }),
      new TextRun({ text: "Çocuk Pornografisi yüklemeleri, Çevrimiçi Cezbetme sohbetleri", italic: true, size: 24, font: "Times New Roman" }),
      new TextRun({ text: " ek zaman dilimleri belirtilmemiş ise ", size: 24, font: "Times New Roman" }),
      new TextRun({ text: "UTC (Eş Güdümlü Evrensel Zaman)", italic: true, size: 24, font: "Times New Roman" }),
      new TextRun({ text: " olan tarih dizilimi ", size: 24, font: "Times New Roman" }),
      new TextRun({ text: "ay-gün-yıl", bold: true, size: 24, font: "Times New Roman" }),
      new TextRun({ text: " şeklinde belirtilen, çocuğun cinsel istismarı Cyber Tipline ", size: 24, font: "Times New Roman" }),
      new TextRun({ text: "(Çocuk İstismarı Raporlama Sistemi)", italic: true, size: 24, font: "Times New Roman" }),
      new TextRun({ text: " raporu Tokat Siber Suçlarla Mücadele Şube Müdürlüğümüze Uluslararası ihbar niteliğinde gönderilmiş, konu ile alakalı ", size: 24, font: "Times New Roman" }),
      new TextRun({ text: "Tokat Cumhuriyet Başsavcılığı'nın", bold: true, size: 24, font: "Times New Roman" }),
      new TextRun({ text: " --/--/202- tarihli soruşturma talimatları doğrultusunda;", size: 24, font: "Times New Roman" }),
    ]
  }));
  el.push(new Paragraph({
    alignment: AlignmentType.JUSTIFIED, spacing: { before: 0, after: 0 }, indent: { firstLine: 708 },
    children: [
      new TextRun({ text: "Yapılan inceleme ve analizlerde; UTC olan zaman dilimleri +3 ile TSİ çevrilmiş, ay-gün-yıl olan zaman dilimi ", size: 24, font: "Times New Roman" }),
      new TextRun({ text: "gün, ay, yıl", bold: true, size: 24, font: "Times New Roman" }),
      new TextRun({ text: " şeklinde dönüştürülmüş, orijinal NCMEC raporu analiz edilirken İngilizce olan bölümün Ekran alıntısının altına Türkçe açıklaması (Yeminli Tercüman aracılığı ile değil Google Çeviri programı yardımı ile yapılarak) ile raporda geçen IP ve Telefon numarası gibi bilgilerin tespiti yapılarak analizine başlanmıştır.", size: 24, font: "Times New Roman" }),
    ]
  }));

  // Kırmızı başlık
  el.push(new Paragraph({ spacing: { before: 180, after: 120 }, alignment: AlignmentType.CENTER, children: [
    new TextRun({ text: `${veri.raporNo || "--------"} Numaralı NCMEC Raporuna Konu Hesap, Dosya ve Diğer Bilgiler;`, bold: true, size: 28, font: "Times New Roman", color: "CC0000" })
  ]}));
  }

  // ── 2. CyberTipline Header (Önce İngilizce Görsel, Altında Türkçe Kutu) ──
  const parcalar = veri.ncmecAlisTarihi ? veri.ncmecAlisTarihi.split(" ") : ["__/__/____","__:__:__","TSİ"];
  await bolumEkle(el, "header", bolumler?.header, [
    kisaPara([tr(`Siber İpucu Raporu ${veri.raporNo || "--------"}`, { bold: true, size: 22 })], AlignmentType.CENTER),
    kisaPara([tr(`Öncelik Seviyesi: ${veri.oncelikSeviyesi || "-"}`, { bold: true, size: 20 })], AlignmentType.CENTER),
    kisaPara([tr("(Kayıtlı bir Elektronik Servis Sağlayıcı tarafından sunulan rapor)", { bold: true, size: 20 })], AlignmentType.CENTER),
    kisaPara([
      tr(parcalar[0], { size: 20, underline: {} }),
      tr(" " + parcalar.slice(1).join(" ") + " tarihinde NCMEC tarafından alınmıştır", { size: 20 })
    ], AlignmentType.CENTER),
    kisaPara([tr("Tüm tarihler GG-AA-YYYY olarak gösterilir", { size: 20 })], AlignmentType.CENTER),
    kisaPara([tr("Ek Bilgi bölümlerinde belirtilen zamanlar dâhil, tüm zaman dilimleri TSİ' de gösterilir.", { size: 20 })], AlignmentType.CENTER),
  ]);

  // ── 3. Yönetici Özeti (Executive Summary) ──
  if (bolumler?.execSummary) {
    if (veri.execSummaryOzet?.varMi) {
      const bTabloKenar = { style: BorderStyle.SINGLE, size: 6, color: "888888" };
      const bHucreGri = { style: BorderStyle.SINGLE, size: 4, color: "CCCCCC" };
      const bYok = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
      const hasNcmec = !!veri.execSummaryOzet.hasNcmecTable;

      const ozChildren = [
        new Paragraph({
          children: [new TextRun({ text: OZET_BASLIK_TR, bold: true, size: 22, font: "Times New Roman" })],
          alignment: AlignmentType.CENTER,
          spacing: { before: 0, after: 40 }
        }),
        new Paragraph({
          children: [new TextRun({ text: OZET_GIRIS_TR, bold: true, size: 19, font: "Times New Roman" })],
          alignment: AlignmentType.LEFT,
          spacing: { before: 0, after: 60 }
        })
      ];

      // 1) Şüpheli ve Çocuk Mağdur Bilgileri Özet Tabloları (Yan yana 2 bağımsız tablo — önizleme ile birebir aynı)
      if (veri.execSummaryOzet.hasSuspectSummaryTable) {
        const solTabloW = 5650;
        const araBoslukW = 145;
        const sagTabloW = IC_DXA - solTabloW - araBoslukW; // 3400 dxa
        const sColW = [2425, 400, 2425, 400]; // Toplam = 5650 dxa
        const mColW = [2950, 450]; // Toplam = 3400 dxa

        const sRows = veri.execSummaryOzet.suspectSummaryRows || [];
        const suspectTable = new Table({
          width: { size: solTabloW, type: WidthType.DXA },
          columnWidths: sColW,
          borders: { top: bTabloKenar, bottom: bTabloKenar, left: bTabloKenar, right: bTabloKenar, insideH: bHucreGri, insideV: bHucreGri },
          rows: [
            new TableRow({
              cantSplit: true,
              tableHeader: true,
              children: [
                new TableCell({
                  columnSpan: 4,
                  width: { size: solTabloW, type: WidthType.DXA },
                  borders: { top: bTabloKenar, bottom: bTabloKenar, left: bTabloKenar, right: bTabloKenar },
                  shading: { type: ShadingType.CLEAR, fill: "777777", color: "auto" },
                  margins: { top: 45, bottom: 45, left: 60, right: 60 },
                  children: [new Paragraph({
                    children: [new TextRun({ text: "ESP Tarafından Bildirilen Şüpheli Bilgilerinin Özeti (Summary of ESP Reported Suspect Information)", bold: true, size: 16, font: "Times New Roman", color: "FFFFFF" })],
                    spacing: { before: 0, after: 0 }
                  })]
                })
              ]
            }),
            ...sRows.map((r) => new TableRow({
              cantSplit: true,
              children: [
                new TableCell({
                  width: { size: sColW[0], type: WidthType.DXA },
                  borders: { top: bHucreGri, bottom: bHucreGri, left: bTabloKenar, right: bHucreGri },
                  shading: { type: ShadingType.CLEAR, fill: "F9F9F9", color: "auto" },
                  margins: { top: 28, bottom: 28, left: r.solIndent ? 160 : 60, right: 40 },
                  children: [new Paragraph({
                    children: [new TextRun({ text: String(r.solLabel || ""), size: 16, font: "Times New Roman" })],
                    spacing: { before: 0, after: 0 }
                  })]
                }),
                new TableCell({
                  width: { size: sColW[1], type: WidthType.DXA },
                  borders: { top: bHucreGri, bottom: bHucreGri, left: bHucreGri, right: bHucreGri },
                  margins: { top: 28, bottom: 28, left: 20, right: 20 },
                  children: [new Paragraph({
                    children: [new TextRun({ text: r.solCheck ? "✓" : "", bold: true, size: 16, font: "Times New Roman" })],
                    alignment: AlignmentType.CENTER,
                    spacing: { before: 0, after: 0 }
                  })]
                }),
                new TableCell({
                  width: { size: sColW[2], type: WidthType.DXA },
                  borders: { top: bHucreGri, bottom: bHucreGri, left: bHucreGri, right: bHucreGri },
                  shading: { type: ShadingType.CLEAR, fill: "F9F9F9", color: "auto" },
                  margins: { top: 28, bottom: 28, left: r.sagIndent ? 160 : 60, right: 40 },
                  children: [new Paragraph({
                    children: [new TextRun({ text: String(r.sagLabel || ""), size: 16, font: "Times New Roman" })],
                    spacing: { before: 0, after: 0 }
                  })]
                }),
                new TableCell({
                  width: { size: sColW[3], type: WidthType.DXA },
                  borders: { top: bHucreGri, bottom: bHucreGri, left: bHucreGri, right: bTabloKenar },
                  margins: { top: 28, bottom: 28, left: 20, right: 20 },
                  children: [new Paragraph({
                    children: [new TextRun({ text: r.sagCheck ? "✓" : "", bold: true, size: 16, font: "Times New Roman" })],
                    alignment: AlignmentType.CENTER,
                    spacing: { before: 0, after: 0 }
                  })]
                })
              ]
            }))
          ]
        });

        const victimTable = new Table({
          width: { size: sagTabloW, type: WidthType.DXA },
          columnWidths: mColW,
          borders: { top: bTabloKenar, bottom: bTabloKenar, left: bTabloKenar, right: bTabloKenar, insideH: bHucreGri, insideV: bHucreGri },
          rows: [
            new TableRow({
              cantSplit: true,
              tableHeader: true,
              children: [
                new TableCell({
                  columnSpan: 2,
                  width: { size: sagTabloW, type: WidthType.DXA },
                  borders: { top: bTabloKenar, bottom: bTabloKenar, left: bTabloKenar, right: bTabloKenar },
                  shading: { type: ShadingType.CLEAR, fill: "777777", color: "auto" },
                  margins: { top: 45, bottom: 45, left: 60, right: 60 },
                  children: [new Paragraph({
                    children: [new TextRun({ text: "ESP Tarafından Bildirilen Çocuk Mağdur Bilgilerinin Özeti (Summary of ESP Reported Child Victim Information)", bold: true, size: 16, font: "Times New Roman", color: "FFFFFF" })],
                    spacing: { before: 0, after: 0 }
                  })]
                })
              ]
            }),
            new TableRow({
              cantSplit: true,
              children: [
                new TableCell({
                  width: { size: mColW[0], type: WidthType.DXA },
                  borders: { top: bHucreGri, bottom: bTabloKenar, left: bTabloKenar, right: bHucreGri },
                  shading: { type: ShadingType.CLEAR, fill: "F9F9F9", color: "auto" },
                  margins: { top: 32, bottom: 32, left: 60, right: 60 },
                  children: [new Paragraph({
                    children: [new TextRun({ text: "Çocuk Mağdur (Child Victim)", size: 16, font: "Times New Roman" })],
                    spacing: { before: 0, after: 0 }
                  })]
                }),
                new TableCell({
                  width: { size: mColW[1], type: WidthType.DXA },
                  borders: { top: bHucreGri, bottom: bTabloKenar, left: bHucreGri, right: bTabloKenar },
                  margins: { top: 32, bottom: 32, left: 20, right: 20 },
                  children: [new Paragraph({
                    children: [new TextRun({ text: veri.execSummaryOzet.childVictimChecked ? "✓" : "", bold: true, size: 16, font: "Times New Roman" })],
                    alignment: AlignmentType.CENTER,
                    spacing: { before: 0, after: 0 }
                  })]
                })
              ]
            })
          ]
        });

        ozChildren.push(new Table({
          width: { size: IC_DXA, type: WidthType.DXA },
          columnWidths: [solTabloW, araBoslukW, sagTabloW],
          borders: { top: bYok, bottom: bYok, left: bYok, right: bYok, insideH: bYok, insideV: bYok },
          rows: [
            new TableRow({
              cantSplit: true,
              children: [
                new TableCell({
                  width: { size: solTabloW, type: WidthType.DXA },
                  borders: { top: bYok, bottom: bYok, left: bYok, right: bYok },
                  margins: { top: 0, bottom: 0, left: 0, right: 0 },
                  children: [suspectTable]
                }),
                new TableCell({
                  width: { size: araBoslukW, type: WidthType.DXA },
                  borders: { top: bYok, bottom: bYok, left: bYok, right: bYok },
                  margins: { top: 0, bottom: 0, left: 0, right: 0 },
                  children: [new Paragraph({ spacing: { before: 0, after: 0 } })]
                }),
                new TableCell({
                  width: { size: sagTabloW, type: WidthType.DXA },
                  borders: { top: bYok, bottom: bYok, left: bYok, right: bYok },
                  margins: { top: 0, bottom: 0, left: 0, right: 0 },
                  children: [victimTable]
                })
              ]
            })
          ]
        }));

        if (veri.execSummaryOzet.ekBilgiNotuTr) {
          ozChildren.push(new Paragraph({
            children: [new TextRun({ text: veri.execSummaryOzet.ekBilgiNotuTr, size: 17, font: "Times New Roman", color: "333333" })],
            spacing: { before: 40, after: 40 }
          }));
        }
      }

      // 2) Toplam Yüklenen Dosyalar Satırı
      if (veri.execSummaryOzet.toplamDosya) {
        ozChildren.push(new Paragraph({
          children: [
            new TextRun({ text: "Toplam Yüklenen Dosyalar: ", bold: true, size: 19, font: "Times New Roman" }),
            new TextRun({ text: String(veri.execSummaryOzet.toplamDosya), bold: true, size: 19, font: "Times New Roman" })
          ],
          alignment: AlignmentType.LEFT,
          spacing: { before: 60, after: 60 }
        }));
      }

      // 3) Yan Yana Dosya Özet Tabloları (ESP Reported Files & NCMEC File Categorizations)
      if (veri.execSummaryOzet.hasEspTable || hasNcmec) {
        const yariW = 4525;
        const araW = IC_DXA - (yariW * 2); // 145 dxa
        const fColW = [3875, 650]; // Toplam = 4525 dxa

        const ozetKutuTabloOlustur = (baslikMetni, satirListesi) => new Table({
          width: { size: yariW, type: WidthType.DXA },
          columnWidths: fColW,
          borders: { top: bTabloKenar, bottom: bTabloKenar, left: bTabloKenar, right: bTabloKenar, insideH: bHucreGri, insideV: bHucreGri },
          rows: [
            new TableRow({
              cantSplit: true,
              tableHeader: true,
              children: [
                new TableCell({
                  columnSpan: 2,
                  width: { size: yariW, type: WidthType.DXA },
                  borders: { top: bTabloKenar, bottom: bTabloKenar, left: bTabloKenar, right: bTabloKenar },
                  shading: { type: ShadingType.CLEAR, fill: "777777", color: "auto" },
                  margins: { top: 45, bottom: 45, left: 60, right: 60 },
                  children: [new Paragraph({
                    children: [new TextRun({ text: baslikMetni, bold: true, size: 16, font: "Times New Roman", color: "FFFFFF" })],
                    spacing: { before: 0, after: 0 }
                  })]
                })
              ]
            }),
            ...satirListesi.map((item) => {
              if (item.type === "header") {
                return new TableRow({
                  cantSplit: true,
                  children: [
                    new TableCell({
                      columnSpan: 2,
                      width: { size: yariW, type: WidthType.DXA },
                      borders: { top: bHucreGri, bottom: bHucreGri, left: bTabloKenar, right: bTabloKenar },
                      shading: { type: ShadingType.CLEAR, fill: "EAEAEA", color: "auto" },
                      margins: { top: 30, bottom: 30, left: 60, right: 60 },
                      children: [new Paragraph({
                        children: [new TextRun({ text: item.label, bold: true, size: 16, font: "Times New Roman" })],
                        spacing: { before: 0, after: 0 }
                      })]
                    })
                  ]
                });
              }
              return new TableRow({
                cantSplit: true,
                children: [
                  new TableCell({
                    width: { size: fColW[0], type: WidthType.DXA },
                    borders: { top: bHucreGri, bottom: bHucreGri, left: bTabloKenar, right: bHucreGri },
                    shading: item.indent ? undefined : { type: ShadingType.CLEAR, fill: "F9F9F9", color: "auto" },
                    margins: { top: 30, bottom: 30, left: item.indent ? 160 : 60, right: 40 },
                    children: [new Paragraph({
                      children: [new TextRun({ text: String(item.label || ""), size: 16, font: "Times New Roman" })],
                      spacing: { before: 0, after: 0 }
                    })]
                  }),
                  new TableCell({
                    width: { size: fColW[1], type: WidthType.DXA },
                    borders: { top: bHucreGri, bottom: bHucreGri, left: bHucreGri, right: bTabloKenar },
                    margins: { top: 30, bottom: 30, left: 40, right: 60 },
                    children: [new Paragraph({
                      children: [new TextRun({ text: String(item.val ?? "0"), bold: true, size: 16, font: "Times New Roman" })],
                      alignment: AlignmentType.RIGHT,
                      spacing: { before: 0, after: 0 }
                    })]
                  })
                ]
              });
            })
          ]
        });

        const leftPairs = [
          { type: "pair", label: "Toplam Yüklenen Dosyalar", val: String(veri.execSummaryOzet.espOzet?.toplamYuklenen ?? veri.execSummaryOzet.toplamDosya ?? "0") },
          { type: "pair", label: "ESP Tarafından İncelenen", val: String(veri.execSummaryOzet.espOzet?.espIncelenen ?? "0") },
          { type: "pair", label: "Kamuya / Herkese Açık", val: String(veri.execSummaryOzet.espOzet?.kamuyaAcik ?? "0") },
        ];
        if (veri.execSummaryOzet.espOzet?.siniflandirma?.length > 0) {
          leftPairs.push({ type: "header", label: "ESP Bildirici Sektör Sınıflandırması" });
          for (const s of veri.execSummaryOzet.espOzet.siniflandirma) {
            leftPairs.push({ type: "pair", label: s.kodAciklama || s.kod, val: String(s.adet), indent: true });
          }
        }

        const rightPairs = [];
        if (hasNcmec) {
          if (veri.execSummaryOzet.ncmecOzet?.siniflandirma?.length > 0) {
            rightPairs.push({ type: "header", label: "İçerik Sınıflandırmaları (Content Categorizations)" });
            for (const n of veri.execSummaryOzet.ncmecOzet.siniflandirma) {
              rightPairs.push({ type: "pair", label: n.baslikTr || n.baslikEn, val: String(n.adet), indent: true });
            }
          }
          if (veri.execSummaryOzet.ncmecOzet?.baglamSiniflandirma?.length > 0) {
            rightPairs.push({ type: "header", label: "Bağlam Sınıflandırmaları (Context Categorizations)" });
            for (const b of veri.execSummaryOzet.ncmecOzet.baglamSiniflandirma) {
              rightPairs.push({ type: "pair", label: b.baslikTr || b.baslikEn, val: String(b.adet), indent: true });
            }
          }
        }

        const espSubTable = veri.execSummaryOzet.hasEspTable
          ? ozetKutuTabloOlustur("ESP Tarafından Bildirilen Dosyaların Özeti (Summary of ESP Reported Files)", leftPairs)
          : new Paragraph({ spacing: { before: 0, after: 0 } });

        const ncmecSubTable = (hasNcmec && rightPairs.length > 0)
          ? ozetKutuTabloOlustur("NCMEC Dosya Sınıflandırmaları Özeti (Summary of NCMEC File Categorizations)", rightPairs)
          : new Paragraph({ spacing: { before: 0, after: 0 } });

        ozChildren.push(new Table({
          width: { size: IC_DXA, type: WidthType.DXA },
          columnWidths: [yariW, araW, yariW],
          borders: { top: bYok, bottom: bYok, left: bYok, right: bYok, insideH: bYok, insideV: bYok },
          rows: [
            new TableRow({
              cantSplit: true,
              children: [
                new TableCell({
                  width: { size: yariW, type: WidthType.DXA },
                  borders: { top: bYok, bottom: bYok, left: bYok, right: bYok },
                  margins: { top: 0, bottom: 0, left: 0, right: 0 },
                  children: [espSubTable]
                }),
                new TableCell({
                  width: { size: araW, type: WidthType.DXA },
                  borders: { top: bYok, bottom: bYok, left: bYok, right: bYok },
                  margins: { top: 0, bottom: 0, left: 0, right: 0 },
                  children: [new Paragraph({ spacing: { before: 0, after: 0 } })]
                }),
                new TableCell({
                  width: { size: yariW, type: WidthType.DXA },
                  borders: { top: bYok, bottom: bYok, left: bYok, right: bYok },
                  margins: { top: 0, bottom: 0, left: 0, right: 0 },
                  children: [ncmecSubTable]
                })
              ]
            })
          ]
        }));
      }

      // 4) Alt Bilgilendirme (Dipnot, Olay Türü ve NCMEC Notu)
      if (veri.execSummaryOzet.dipnotTr) {
        ozChildren.push(new Paragraph({
          children: [new TextRun({ text: `* ${veri.execSummaryOzet.dipnotTr}`, italic: true, size: 17, font: "Times New Roman", color: "555555" })],
          alignment: AlignmentType.LEFT,
          spacing: { before: 50, after: 30 }
        }));
      }
      if (veri.ozetOlayTuru) {
        ozChildren.push(new Paragraph({
          children: [
            new TextRun({ text: "Olay Türü: ", bold: true, size: 19, font: "Times New Roman" }),
            new TextRun({ text: olayTuruTr(veri.ozetOlayTuru), size: 19, font: "Times New Roman" })
          ],
          alignment: AlignmentType.LEFT,
          spacing: { before: 40, after: 30 }
        }));
      }
      ozChildren.push(new Paragraph({
        children: [new TextRun({ text: OZET_NOT_TR, size: 18, font: "Times New Roman" })],
        alignment: AlignmentType.JUSTIFIED,
        spacing: { before: 20, after: 0 }
      }));

      await bolumEkle(el, "execSummary", bolumler.execSummary, trKutu(ozChildren));
    } else {
      const ozParas = [
        kisaPara([tr(OZET_BASLIK_TR, { size: 24, bold: true })], AlignmentType.CENTER),
        kisaPara([tr(OZET_GIRIS_TR, { bold: true })], AlignmentType.LEFT),
      ];
      if (veri.ozetOlayTuru) ozParas.push(kisaPara([tr("Olay Türü: ", { bold: true }), tr(olayTuruTr(veri.ozetOlayTuru))]));
      ozParas.push(kisaPara([tr(OZET_NOT_TR, { size: 18 })], AlignmentType.LEFT));
      await bolumEkle(el, "execSummary", bolumler.execSummary, ozParas);
    }
  }

  // ── 4. NCMEC Tanıtım / Bilgilendirme Notu (Disclaimer) ──
  if (bolumler?.disclaimer) {
    await bolumEkle(el, "disclaimer", bolumler.disclaimer, [
      kisaPara([tr(NCMEC_TANITIM_TR, { size: 18 })], AlignmentType.JUSTIFIED)
    ]);
  }

  // ── 5. İçindekiler Tablosu (TOC - Section A-D) ──
  if (bolumler?.toc || (veri.tocMaddeleri && veri.tocMaddeleri.length > 0)) {
    const tocList = veri.tocMaddeleri || [];
    const bRed = { style: BorderStyle.SINGLE, size: 4, color: "CC0000" };
    const bYokH = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
    const bDis = { style: BorderStyle.SINGLE, size: 8, color: "000000" };
    const tocRows = [];

    // Başlık
    tocRows.push(new TableRow({
      children: [
        new TableCell({
          columnSpan: 2,
          width: { size: TOPLAM_DXA, type: WidthType.DXA },
          borders: { top: bDis, bottom: bYokH, left: bDis, right: bDis },
          margins: { top: 80, bottom: 40, left: 120, right: 120 },
          children: [new Paragraph({
            children: [new TextRun({ text: "İÇİNDEKİLER", bold: true, size: 22, font: "Times New Roman" })],
            alignment: AlignmentType.CENTER,
            spacing: { before: 0, after: 40 }
          })],
        })
      ]
    }));

    tocList.forEach((item, idx) => {
      const isLast = idx === tocList.length - 1;
      if (item.isSection) {
        tocRows.push(new TableRow({
          children: [
            new TableCell({
              width: { size: 8400, type: WidthType.DXA },
              borders: { top: bYokH, bottom: bRed, left: bDis, right: bYokH },
              margins: { top: 50, bottom: 30, left: 120, right: 60 },
              children: [new Paragraph({
                children: [new TextRun({ text: item.titleTr || item.titleEn, bold: true, color: "CC0000", font: "Times New Roman", size: 21 })],
                spacing: { before: 40, after: 10 }
              })],
            }),
            new TableCell({
              width: { size: 1215, type: WidthType.DXA },
              borders: { top: bYokH, bottom: bRed, left: bYokH, right: bDis },
              margins: { top: 50, bottom: 30, left: 60, right: 120 },
              children: [new Paragraph({
                children: [new TextRun({ text: item.sayfa, bold: true, color: "CC0000", font: "Times New Roman", size: 21 })],
                alignment: AlignmentType.RIGHT,
                spacing: { before: 40, after: 10 }
              })],
            }),
          ]
        }));
      } else {
        tocRows.push(new TableRow({
          children: [
            new TableCell({
              width: { size: 8400, type: WidthType.DXA },
              borders: { top: bYokH, bottom: isLast ? bDis : bYokH, left: bDis, right: bYokH },
              margins: { top: 20, bottom: 20, left: 120, right: 60 },
              children: [new Paragraph({
                indent: { left: 280 },
                children: [new TextRun({ text: item.titleTr || item.titleEn, font: "Times New Roman", size: 20 })],
                spacing: { before: 10, after: 10 }
              })],
            }),
            new TableCell({
              width: { size: 1215, type: WidthType.DXA },
              borders: { top: bYokH, bottom: isLast ? bDis : bYokH, left: bYokH, right: bDis },
              margins: { top: 20, bottom: 20, left: 60, right: 120 },
              children: [new Paragraph({
                children: [new TextRun({ text: item.sayfa, font: "Times New Roman", size: 20 })],
                alignment: AlignmentType.RIGHT,
                spacing: { before: 10, after: 10 }
              })],
            }),
          ]
        }));
      }
    });

    const tocTable = new Table({
      width: { size: TOPLAM_DXA, type: WidthType.DXA },
      columnWidths: [8400, 1215],
      borders: { top: bDis, bottom: bDis, left: bDis, right: bDis, insideH: bYokH, insideV: bYokH },
      rows: tocRows
    });

    await bolumEkle(el, "toc", "İÇİNDEKİLER — TABLE OF CONTENTS", bolumler?.toc, tocTable);
  }

  // ── 6. Bölüm A: Bildirilen Bilgiler (Section A Intro) ──
  if (bolumler?.sectionAIntro || veri.hasSectionAIntro) {
    const bKutu = { style: BorderStyle.SINGLE, size: 8, color: "000000" };
    const bYokH = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
    const secATable = new Table({
      width: { size: TOPLAM_DXA, type: WidthType.DXA },
      columnWidths: [TOPLAM_DXA],
      borders: { top: bKutu, bottom: bKutu, left: bKutu, right: bKutu, insideH: bYokH, insideV: bYokH },
      rows: [
        new TableRow({
          children: [
            new TableCell({
              width: { size: TOPLAM_DXA, type: WidthType.DXA },
              borders: { top: bKutu, bottom: bYokH, left: bKutu, right: bKutu },
              margins: { top: 80, bottom: 20, left: 120, right: 120 },
              children: [new Paragraph({
                children: [new TextRun({ text: BOLUM_A_BASLIK_TR, bold: true, size: 22, color: "CC0000", font: "Times New Roman" })],
                alignment: AlignmentType.LEFT,
                spacing: { before: 0, after: 0 }
              })]
            })
          ]
        }),
        new TableRow({
          children: [
            new TableCell({
              width: { size: TOPLAM_DXA, type: WidthType.DXA },
              borders: { top: bYokH, bottom: bKutu, left: bKutu, right: bKutu },
              margins: { top: 20, bottom: 80, left: 120, right: 120 },
              children: [new Paragraph({
                children: [new TextRun({ text: BOLUM_A_ACIKLAMA_TR, size: 20, font: "Times New Roman" })],
                alignment: AlignmentType.JUSTIFIED,
                spacing: { before: 0, after: 0 }
              })]
            })
          ]
        })
      ]
    });
    await bolumEkle(el, "sectionAIntro", BOLUM_A_BASLIK_TR, bolumler?.sectionAIntro, secATable);
  }

  // ── 7. ESP Bilgileri (İki Sütunlu Yapı: Gönderici | Kolluk Temas Noktası) ──
  if (bolumler?.esp || veri.esp.gonderen) {
    const bDis  = { style: BorderStyle.SINGLE, size: 8, color: "000000" };
    const bYokH = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
    const bOrta = { style: BorderStyle.SINGLE, size: 4, color: "CCCCCC" };
    const solSatirlar = [];
    const sagSatirlar = [];
    if (veri.esp.gondenici) solSatirlar.push(veri.esp.gondenici);
    if (veri.esp.adres)     solSatirlar.push(...veri.esp.adres.split("\n").filter(Boolean));
    if (veri.esp.kolluktemas) sagSatirlar.push(...veri.esp.kolluktemas.split("\n").filter(Boolean));
    if (veri.esp.iletisim && !sagSatirlar.includes(veri.esp.iletisim) && !sagSatirlar.some(s => s.includes(veri.esp.iletisim))) sagSatirlar.push(veri.esp.iletisim);

    const espTable = new Table({
      width: { size: TOPLAM_DXA, type: WidthType.DXA },
      columnWidths: [4807, 4808],
      borders: { top: bDis, bottom: bDis, left: bDis, right: bDis, insideH: bYokH, insideV: bOrta },
      rows: [
        new TableRow({
          children: [
            new TableCell({
              columnSpan: 2,
              width: { size: TOPLAM_DXA, type: WidthType.DXA },
              borders: { top: bDis, bottom: bDis, left: bDis, right: bDis },
              shading: { type: ShadingType.CLEAR, fill: "D4D4D4", color: "auto" },
              margins: { top: 60, bottom: 60, left: 100, right: 100 },
              children: [new Paragraph({ children: [new TextRun({ text: "Elektronik Servis Sağlayıcı (ESP) Bilgileri", bold: true, size: 22, font: "Times New Roman", color: "C04000" })], alignment: AlignmentType.CENTER, spacing: { before: 0, after: 0 } })]
            })
          ]
        }),
        new TableRow({
          children: [
            new TableCell({
              width: { size: 4807, type: WidthType.DXA },
              borders: { top: bDis, bottom: bDis, left: bDis, right: bOrta },
              margins: { top: 80, bottom: 80, left: 120, right: 120 },
              children: [
                new Paragraph({ children: [new TextRun({ text: "Gönderici (Submitter):", bold: true, italic: true, size: 21, font: "Times New Roman" })], spacing: { before: 0, after: 20 } }),
                ...solSatirlar.map(t => new Paragraph({ children: [new TextRun({ text: t, size: 21, font: "Times New Roman" })], spacing: { before: 10, after: 10 } })),
              ]
            }),
            new TableCell({
              width: { size: 4808, type: WidthType.DXA },
              borders: { top: bDis, bottom: bDis, left: bOrta, right: bDis },
              margins: { top: 80, bottom: 80, left: 120, right: 120 },
              children: [
                new Paragraph({ children: [new TextRun({ text: "Kolluk Temas Noktası:", bold: true, italic: true, size: 21, font: "Times New Roman" })], spacing: { before: 0, after: 20 } }),
                ...sagSatirlar.map(t => new Paragraph({ children: [new TextRun({ text: t, size: 21, font: "Times New Roman" })], spacing: { before: 10, after: 10 } })),
              ]
            }),
          ]
        }),
        ...(veri.esp.hizmetSartlari && !bolumler?.termsOfService ? [
          new TableRow({
            children: [
              new TableCell({
                columnSpan: 2,
                width: { size: TOPLAM_DXA, type: WidthType.DXA },
                borders: { top: bOrta, bottom: bDis, left: bDis, right: bDis },
                margins: { top: 60, bottom: 60, left: 120, right: 120 },
                children: [
                  new Paragraph({ children: [new TextRun({ text: "İlgili Hizmet Şartları (Relevant Terms of Service):", bold: true, size: 20, font: "Times New Roman", color: "C04000" })], spacing: { before: 0, after: 20 } }),
                  new Paragraph({ children: [new TextRun({ text: veri.esp.hizmetSartlari, size: 20, font: "Times New Roman" })], alignment: AlignmentType.JUSTIFIED, spacing: { before: 0, after: 0 } })
                ]
              })
            ]
          })
        ] : [])
      ]
    });

    await bolumEkle(el, "esp", "ELEKTRONİK SERVİS SAĞLAYICI (ESP) BİLGİLERİ — REPORTING ELECTRONIC SERVICE PROVIDER", bolumler?.esp, espTable);
  }

  // ── 7b. İlgili Hizmet Şartları (Relevant Terms of Service) ──
  if (bolumler?.termsOfService) {
    const bDis = { style: BorderStyle.SINGLE, size: 8, color: "000000" };
    const bGri = { style: BorderStyle.SINGLE, size: 4, color: "CCCCCC" };
    const tosMetin = veri.esp.hizmetSartlari || "Reşit olmayanların istismarına ilişkin sıfır tolerans politikamız bulunmaktadır. Çocuğun cinsel istismarı görüntülerinin (CSAE) paylaşılması da dahil olmak üzere çocukları istismar eden veya tehlikeye atan içerikleri, hesapları veya etkileşimleri tespit ettiğimizde derhal Ulusal Kayıp ve İstismara Uğramış Çocuklar Merkezi'ne (NCMEC) bildiririz.";
    const tosTable = new Table({
      width: { size: TOPLAM_DXA, type: WidthType.DXA },
      columnWidths: [TOPLAM_DXA],
      borders: { top: bDis, bottom: bDis, left: bDis, right: bDis },
      rows: [
        new TableRow({
          children: [
            new TableCell({
              width: { size: TOPLAM_DXA, type: WidthType.DXA },
              borders: { top: bDis, bottom: bGri, left: bDis, right: bDis },
              shading: { type: ShadingType.CLEAR, fill: "CCCCCC", color: "auto" },
              margins: { top: 60, bottom: 60, left: 100, right: 100 },
              children: [new Paragraph({ children: [new TextRun({ text: "İlgili Hizmet Şartları", bold: true, size: 22, font: "Times New Roman", color: "CC0000" })], alignment: AlignmentType.CENTER, spacing: { before: 0, after: 0 } })]
            })
          ]
        }),
        new TableRow({
          children: [
            new TableCell({
              width: { size: TOPLAM_DXA, type: WidthType.DXA },
              borders: { top: bGri, bottom: bDis, left: bDis, right: bDis },
              margins: { top: 80, bottom: 80, left: 120, right: 120 },
              children: [new Paragraph({ children: [new TextRun({ text: tosMetin, size: 20, font: "Times New Roman" })], alignment: AlignmentType.JUSTIFIED, spacing: { before: 0, after: 0 } })]
            })
          ]
        })
      ]
    });
    await bolumEkle(el, "termsOfService", "İLGİLİ HİZMET ŞARTLARI — RELEVANT TERMS OF SERVICE", bolumler?.termsOfService, tosTable);
  }

  // ── 7c. Şirket Bilgileri (Company Information) ──
  if (bolumler?.companyInfo || veri.esp.companyInfoTr) {
    const bDis = { style: BorderStyle.SINGLE, size: 8, color: "000000" };
    const bGri = { style: BorderStyle.SINGLE, size: 4, color: "CCCCCC" };
    const compParagraflar = (veri.esp.companyInfoTr || "").split("\n\n").filter(Boolean);
    const compTable = new Table({
      width: { size: TOPLAM_DXA, type: WidthType.DXA },
      columnWidths: [TOPLAM_DXA],
      borders: { top: bDis, bottom: bDis, left: bDis, right: bDis },
      rows: [
        new TableRow({
          children: [
            new TableCell({
              width: { size: TOPLAM_DXA, type: WidthType.DXA },
              borders: { top: bDis, bottom: bGri, left: bDis, right: bDis },
              shading: { type: ShadingType.CLEAR, fill: "CCCCCC", color: "auto" },
              margins: { top: 60, bottom: 60, left: 100, right: 100 },
              children: [new Paragraph({ children: [new TextRun({ text: "Şirket Bilgileri (Company Information)", bold: true, size: 22, font: "Times New Roman", color: "CC0000" })], alignment: AlignmentType.CENTER, spacing: { before: 0, after: 0 } })]
            })
          ]
        }),
        new TableRow({
          children: [
            new TableCell({
              width: { size: TOPLAM_DXA, type: WidthType.DXA },
              borders: { top: bGri, bottom: bDis, left: bDis, right: bDis },
              margins: { top: 80, bottom: 80, left: 120, right: 120 },
              children: compParagraflar.map((parText, pIdx) => new Paragraph({
                children: [new TextRun({ text: parText, size: 20, font: "Times New Roman" })],
                alignment: AlignmentType.JUSTIFIED,
                spacing: { before: pIdx === 0 ? 0 : 80, after: 40 }
              }))
            })
          ]
        })
      ]
    });
    await bolumEkle(el, "companyInfo", "ŞİRKET BİLGİLERİ — COMPANY INFORMATION", bolumler?.companyInfo, compTable);
  }

  // ── 8. Olay Bilgileri ──
  if (bolumler?.incident || veri.olay.tur || veri.olay.tarihTsi) {
    const bD = { style: BorderStyle.SINGLE, size: 8, color: "000000" };
    const bY = { style: BorderStyle.NONE,   size: 0, color: "FFFFFF" };

    // Kaç veri satırı olduğunu hesapla
    const olayAciklama = veri.olay.zamanAciklamasiTr || veri.olay.zamanAciklamasi;
    const olayVeriSatirlari = (veri.olay.turTr ? 1 : 0) + 
      (veri.olay.tarihTsi ? 1 : 0) + 
      (olayAciklama ? 1 : 0);
    let olayRi = 0;

    const olayVeriSatiri = (etiket, deger) => {
      const isLast = (olayRi === olayVeriSatirlari - 1);
      olayRi++;
      return new TableRow({ cantSplit: true, children: [
        new TableCell({
          width: { size: 3650, type: WidthType.DXA },
          borders: { top: bY, bottom: isLast ? bD : bY, left: bD, right: bY, insideH: bY, insideV: bY },
          margins: { left: 100, right: 60, top: 10, bottom: 10 },
          children: [new Paragraph({ children: [new TextRun({ text: etiket, bold: true, size: 21, font: "Times New Roman" })], spacing: { before: 10, after: 10 } })]
        }),
        new TableCell({
          width: { size: 5965, type: WidthType.DXA },
          borders: { top: bY, bottom: isLast ? bD : bY, left: bY, right: bD, insideH: bY, insideV: bY },
          margins: { left: 60, right: 100, top: 10, bottom: 10 },
          children: [new Paragraph({ children: [new TextRun({ text: deger, size: 21, font: "Times New Roman" })], spacing: { before: 10, after: 10 } })]
        }),
      ]});
    };

    const olayRows = [];
    // Başlık satırı: tam çerçeve + gri zemin
    olayRows.push(new TableRow({ cantSplit: true, children: [
      new TableCell({
        columnSpan: 2,
        width: { size: TOPLAM_DXA, type: WidthType.DXA },
        borders: { top: bD, bottom: bD, left: bD, right: bD, insideH: bY, insideV: bY },
        shading: { type: ShadingType.CLEAR, fill: "CCCCCC", color: "auto" },
        margins: { top: 60, bottom: 60, left: 100, right: 100 },
        children: [new Paragraph({ children: [new TextRun({ text: "Olay Bilgileri", bold: true, size: 22, font: "Times New Roman", color: "CC0000" })], alignment: AlignmentType.CENTER, spacing: { before: 0, after: 0 } })]
      })
    ]}));
    if (veri.olay.turTr)     olayRows.push(olayVeriSatiri("Olay Türü:", veri.olay.turTr));
    if (veri.olay.tarihTsi)  olayRows.push(olayVeriSatiri("Olay Zamanı:", veri.olay.tarihTsi));
    if (olayAciklama)        olayRows.push(olayVeriSatiri("Olay Zamanı Açıklaması:", olayAciklama));

    const olayTable = new Table({
      width: { size: TOPLAM_DXA, type: WidthType.DXA },
      columnWidths: [3650, 5965],
      borders: { top: bD, bottom: bD, left: bD, right: bD, insideH: bY, insideV: bY },
      rows: olayRows,
    });

    await bolumEkle(el, "incident", "OLAY BİLGİLERİ — INCIDENT INFORMATION", bolumler?.incident, olayTable);
  }

  // ── 8b. Web Sayfası / URL (Webpage/URL) ──
  if (bolumler?.webpage || veri.olay.url) {
    const bD = { style: BorderStyle.SINGLE, size: 8, color: "000000" };
    const bY = { style: BorderStyle.NONE,   size: 0, color: "FFFFFF" };

    let urlTable = null;
    if (veri.olay.url) {
      const urlRows = [];
      urlRows.push(new TableRow({ cantSplit: true, children: [
        new TableCell({
          columnSpan: 2,
          width: { size: TOPLAM_DXA, type: WidthType.DXA },
          borders: { top: bD, bottom: bD, left: bD, right: bD, insideH: bY, insideV: bY },
          shading: { type: ShadingType.CLEAR, fill: "CCCCCC", color: "auto" },
          margins: { top: 60, bottom: 60, left: 100, right: 100 },
          children: [new Paragraph({ children: [new TextRun({ text: "Web Sayfası / URL", bold: true, size: 22, font: "Times New Roman", color: "CC0000" })], alignment: AlignmentType.CENTER, spacing: { before: 0, after: 0 } })]
        })
      ]}));
      urlRows.push(new TableRow({ cantSplit: true, children: [
        new TableCell({
          width: { size: 3650, type: WidthType.DXA },
          borders: { top: bY, bottom: bD, left: bD, right: bY, insideH: bY, insideV: bY },
          margins: { left: 100, right: 60, top: 10, bottom: 10 },
          children: [new Paragraph({ children: [new TextRun({ text: "URL:", bold: true, size: 21, font: "Times New Roman" })], spacing: { before: 10, after: 10 } })]
        }),
        new TableCell({
          width: { size: 5965, type: WidthType.DXA },
          borders: { top: bY, bottom: bD, left: bY, right: bD, insideH: bY, insideV: bY },
          margins: { left: 60, right: 100, top: 10, bottom: 10 },
          children: [new Paragraph({ children: [new TextRun({ text: veri.olay.url, size: 21, font: "Times New Roman", color: "0000FF" })], spacing: { before: 10, after: 10 } })]
        }),
      ]}));
      urlTable = new Table({
        width: { size: TOPLAM_DXA, type: WidthType.DXA },
        columnWidths: [3650, 5965],
        borders: { top: bD, bottom: bD, left: bD, right: bD, insideH: bY, insideV: bY },
        rows: urlRows,
      });
    }

    await bolumEkle(el, "webpage", "WEB SAYFASI / URL — WEBPAGE/URL", bolumler?.webpage, urlTable);
  }

  // ── 8c. Sohbet / Anlık Mesajlaşma (Chat/Instant Messaging) ──
  if (bolumler?.chat || veri.sohbet?.servis || veri.sohbet?.oda) {
    const bD = { style: BorderStyle.SINGLE, size: 8, color: "000000" };
    const bY = { style: BorderStyle.NONE,   size: 0, color: "FFFFFF" };

    let chatTable = null;
    if (veri.sohbet?.servis || veri.sohbet?.oda) {
      const chatSatirlari = (veri.sohbet?.servis ? 1 : 0) + (veri.sohbet?.oda ? 1 : 0);
      let cRi = 0;
      const chatVeriSatiri = (etiket, deger) => {
        const isLast = (cRi === chatSatirlari - 1);
        cRi++;
        return new TableRow({ cantSplit: true, children: [
          new TableCell({
            width: { size: 3650, type: WidthType.DXA },
            borders: { top: bY, bottom: isLast ? bD : bY, left: bD, right: bY, insideH: bY, insideV: bY },
            margins: { left: 100, right: 60, top: 10, bottom: 10 },
            children: [new Paragraph({ children: [new TextRun({ text: etiket, bold: true, size: 21, font: "Times New Roman" })], spacing: { before: 10, after: 10 } })]
          }),
          new TableCell({
            width: { size: 5965, type: WidthType.DXA },
            borders: { top: bY, bottom: isLast ? bD : bY, left: bY, right: bD, insideH: bY, insideV: bY },
            margins: { left: 60, right: 100, top: 10, bottom: 10 },
            children: [new Paragraph({ children: [new TextRun({ text: deger, size: 21, font: "Times New Roman" })], spacing: { before: 10, after: 10 } })]
          }),
        ]});
      };

      const chatRows = [];
      chatRows.push(new TableRow({ cantSplit: true, children: [
        new TableCell({
          columnSpan: 2,
          width: { size: TOPLAM_DXA, type: WidthType.DXA },
          borders: { top: bD, bottom: bD, left: bD, right: bD, insideH: bY, insideV: bY },
          shading: { type: ShadingType.CLEAR, fill: "CCCCCC", color: "auto" },
          margins: { top: 60, bottom: 60, left: 100, right: 100 },
          children: [new Paragraph({ children: [new TextRun({ text: "Sohbet / Anlık Mesajlaşma", bold: true, size: 22, font: "Times New Roman", color: "CC0000" })], alignment: AlignmentType.CENTER, spacing: { before: 0, after: 0 } })]
        })
      ]}));
      if (veri.sohbet?.servis) chatRows.push(chatVeriSatiri("Sohbet Servisi / Anlık Mesajlaşma İstemcisi:", veri.sohbet.servis));
      if (veri.sohbet?.oda)    chatRows.push(chatVeriSatiri("Sohbet Odası Adı:", veri.sohbet.oda));

      chatTable = new Table({
        width: { size: TOPLAM_DXA, type: WidthType.DXA },
        columnWidths: [3650, 5965],
        borders: { top: bD, bottom: bD, left: bD, right: bD, insideH: bY, insideV: bY },
        rows: chatRows,
      });
    }

    await bolumEkle(el, "chat", "SOHBET / ANLIK MESAJLAŞMA — CHAT/INSTANT MESSAGING", bolumler?.chat, chatTable);
  }

  // ── 9 & 10. Şahıslar (Rapor Orijinal Sırasına Göre: Şüpheli, Mağdur, Alıcı vb.) ──
  if (veri.sahislar && veri.sahislar.length > 0) {
    for (const [shIdx, sh] of veri.sahislar.entries()) {
      const baslik = sh.baslikTr
        ? sh.baslikTr.replace(/\s*\(\s*recipient\s*\)\s*/i, " ").replace(/\s+—\s+/i, " — ").trim()
        : (sh.rol === "victim" ? "Çocuk Mağdur" : (/recipient|alıcı|alici/i.test(sh.rol) ? "Alıcı" : "Şüpheli"));
      const kirmiziSahisBaslik = getSahisKirmiziBaslik(sh, baslik, shIdx);
      const sBid = `sahis-${shIdx}`;
      const cropImg = await sahisResminiKirp(getSahisCropImg(sh, bolumler), getSahisBantlar(sh, bolumler), sahisKapaliGrupIdleri(el.kapaliBolumler, sBid, sahisIpListesi(sh).length));
      await bolumEkle(el, sBid, kirmiziSahisBaslik, cropImg, kisiTabloOlustur(sahisGrupFiltrele(sh, el.kapaliBolumler, sBid), baslik));
    }
  } else {
    for (let idx = 0; idx < (veri.cocukMagdurlar || []).length; idx++) {
      const cm = veri.cocukMagdurlar[idx];
      const cmBaslik = getSahisKirmiziBaslik(cm, "Çocuk Mağdur", idx);
      const cmBid = `cocukMagdur-${idx}`;
      const cmImg = await sahisResminiKirp(bolumler?.childVictims?.[idx], bolumler?.sahisBantlari?.childVictims?.[idx], sahisKapaliGrupIdleri(el.kapaliBolumler, cmBid, sahisIpListesi(cm).length));
      await bolumEkle(el, cmBid, cmBaslik, cmImg, kisiTabloOlustur(sahisGrupFiltrele(cm, el.kapaliBolumler, cmBid), "Çocuk Mağdur"));
    }
    for (let idx = 0; idx < (veri.alicilar || []).length; idx++) {
      const al = veri.alicilar[idx];
      const aBaslik = getSahisKirmiziBaslik(al, "Alıcı", idx);
      const aBid = `alici-${idx}`;
      const aImg = await sahisResminiKirp(bolumler?.recipients?.[idx], bolumler?.sahisBantlari?.recipients?.[idx], sahisKapaliGrupIdleri(el.kapaliBolumler, aBid, sahisIpListesi(al).length));
      await bolumEkle(el, aBid, aBaslik, aImg, kisiTabloOlustur(sahisGrupFiltrele(al, el.kapaliBolumler, aBid), "Alıcı"));
    }
    for (let idx = 0; idx < (veri.supheliler || []).length; idx++) {
      const s = veri.supheliler[idx];
      const sBaslik = getSahisKirmiziBaslik(s, "Şüpheli", idx);
      const sBid2 = `supheli-${idx}`;
      const sImg = await sahisResminiKirp(bolumler?.suspects?.[idx], bolumler?.sahisBantlari?.suspects?.[idx], sahisKapaliGrupIdleri(el.kapaliBolumler, sBid2, sahisIpListesi(s).length));
      await bolumEkle(el, sBid2, sBaslik, sImg, kisiTabloOlustur(sahisGrupFiltrele(s, el.kapaliBolumler, sBid2), "Şüpheli"));
    }
  }

  // ── 11. Ek Bilgiler (Additional Information) + Mesaj Listesi ──
  if (bolumler?.additionalInfo || (veri.mesajlasmalar && veri.mesajlasmalar.length > 0) || veri.urunAdi || veri.ekBilgiAciklamaTr || veri.ekBilgiGirisTr || veri.ekBilgiTeknikKisitNotuTr) {
    const ekBilgiGovde = [];
    if (veri.ekBilgiTeknikKisitNotuTr) {
      ekBilgiGovde.push(new Paragraph({
        children: [new TextRun({ text: veri.ekBilgiTeknikKisitNotuTr, italic: true, size: 20, font: "Times New Roman", color: "990000" })],
        alignment: AlignmentType.LEFT,
        spacing: { before: 10, after: 20 }
      }));
    }
    if (veri.ekBilgiAciklamaTr) {
      const pListesi = veri.ekBilgiAciklamaTr.split("\n").map(p => p.trim()).filter(Boolean);
      for (const pMetin of pListesi) {
        const isBaslik = /^(Özel Not:|Bildirilen Kullanıcı İçin Yaş Bağlamı:|Mağdur Kullanıcı İçin Yaş Bağlamı:|Bildiren Kişi Açıklamaları|Vaka \d+:)/i.test(pMetin);
        ekBilgiGovde.push(new Paragraph({
          children: [new TextRun({ text: pMetin, bold: isBaslik, size: 20, font: "Times New Roman" })],
          alignment: isBaslik ? AlignmentType.LEFT : AlignmentType.JUSTIFIED,
          spacing: { before: isBaslik ? 18 : 8, after: isBaslik ? 8 : 14 }
        }));
      }
    }
    if (veri.urunAdi) {
      ekBilgiGovde.push(new Paragraph({
        children: [new TextRun({ text: `Üründe Gönderildi: ${veri.urunAdi}`, size: 20, font: "Times New Roman" })],
        alignment: AlignmentType.LEFT,
        spacing: { before: 14, after: 14 }
      }));
    }
    if (veri.ekBilgiGirisTr) {
      ekBilgiGovde.push(new Paragraph({
        children: [new TextRun({ text: veri.ekBilgiGirisTr, bold: true, size: 21, font: "Times New Roman" })],
        alignment: AlignmentType.LEFT,
        spacing: { before: 20, after: 20 }
      }));
    }

    for (const m of (veri.mesajlasmalar || [])) {
      if (m.gizli) continue;
      const icerikTr = m.icerik ? openCloseTr(m.icerik) : "";
      ekBilgiGovde.push(new Paragraph({
        children: [
          new TextRun({ text: `[${m.baslik}]`, size: 20, font: "Times New Roman", underline: {}, bold: !!m.vurgu, highlight: m.vurgu ? "yellow" : undefined }),
          ...(icerikTr ? [new TextRun({ text: " " + icerikTr, size: 20, font: "Times New Roman", bold: !!m.vurgu, highlight: m.vurgu ? "yellow" : undefined })] : []),
        ],
        alignment: AlignmentType.LEFT, spacing: { before: 10, after: 10 }
      }));
    }

    if ((!veri.dosyalar || veri.dosyalar.length === 0) && veri.espDosyaIncelemeNotu) {
      ekBilgiGovde.push(new Paragraph({
        children: [
          new TextRun({ text: "ESP Dosya İnceleme Notu: ", bold: true, size: 20, font: "Times New Roman" }),
          new TextRun({ text: veri.espDosyaIncelemeNotu, italic: true, size: 20, font: "Times New Roman" })
        ],
        spacing: { before: 16, after: 10 }
      }));
    }

    if ((!veri.dosyalar || veri.dosyalar.length === 0) && veri.espMedyaPaylasimNotu) {
      ekBilgiGovde.push(new Paragraph({
        children: [
          new TextRun({ text: "ESP Medya Paylaşım ve Saklama Notu: ", bold: true, size: 20, font: "Times New Roman" }),
          new TextRun({ text: veri.espMedyaPaylasimNotu, italic: true, size: 20, font: "Times New Roman" })
        ],
        alignment: AlignmentType.JUSTIFIED,
        spacing: { before: 10, after: 10 }
      }));
    }

    const bDis = { style: BorderStyle.SINGLE, size: 8, color: "000000" };
    const bGri = { style: BorderStyle.SINGLE, size: 4, color: "CCCCCC" };
    const ekBilgiTable = new Table({
      width: { size: TOPLAM_DXA, type: WidthType.DXA },
      columnWidths: [TOPLAM_DXA],
      borders: { top: bDis, bottom: bDis, left: bDis, right: bDis },
      rows: [
        new TableRow({
          children: [
            new TableCell({
              width: { size: TOPLAM_DXA, type: WidthType.DXA },
              borders: { top: bDis, bottom: bGri, left: bDis, right: bDis },
              shading: { type: ShadingType.CLEAR, fill: "D4D4D4", color: "auto" },
              margins: { top: 60, bottom: 60, left: 100, right: 100 },
              children: [
                new Paragraph({
                  children: [new TextRun({ text: "Raporlama ESP Tarafından Gönderilen Ek Bilgiler", bold: true, size: 21, font: "Times New Roman", color: "C04000" })],
                  alignment: AlignmentType.CENTER,
                  spacing: { before: 0, after: 0 }
                })
              ]
            })
          ]
        }),
        new TableRow({
          children: [
            new TableCell({
              width: { size: TOPLAM_DXA, type: WidthType.DXA },
              borders: { top: bGri, bottom: bDis, left: bDis, right: bDis },
              margins: { top: 80, bottom: 80, left: 120, right: 120 },
              children: ekBilgiGovde
            })
          ]
        })
      ]
    });

    await bolumEkle(el, "additionalInfo", "RAPORLAMA ESP TARAFINDAN GÖNDERİLEN EK BİLGİLER — ADDITIONAL INFORMATION", bolumler?.additionalInfo, ekBilgiTable);
  }

  // ── 11b. Yüklenen Dosya Bilgileri (Uploaded File Information) — Kırmızı Başlık ve Orijinal Ekran Alıntısı ──
  if ((veri.dosyalar && veri.dosyalar.length > 0) || veri.yuklenenDosyaSayisi || (bolumler?.uploadedFileCrops && bolumler.uploadedFileCrops.length > 0)) {
    const ufCrops = bolumler?.uploadedFileCrops || [];
    const dosyaSayisi = veri.dosyalar ? veri.dosyalar.length : 0;
    const hasSummaryCrop = ufCrops.length > dosyaSayisi;
    const summaryCrop = hasSummaryCrop ? ufCrops[0] : null;
    const fileCrops = hasSummaryCrop ? ufCrops.slice(1) : ufCrops;
    const bDis = { style: BorderStyle.SINGLE, size: 8, color: "000000" };
    const bYok = { style: BorderStyle.NONE,   size: 0, color: "FFFFFF" };

    if (summaryCrop || veri.yuklenenDosyaSayisi) {
      const ufSumTable = new Table({
        width: { size: TOPLAM_DXA, type: WidthType.DXA },
        columnWidths: [4135, 5480],
        borders: { top: bDis, bottom: bDis, left: bDis, right: bDis, insideH: bYok, insideV: bYok },
        rows: [
          new TableRow({
            cantSplit: true,
            children: [
              new TableCell({
                columnSpan: 2,
                width: { size: TOPLAM_DXA, type: WidthType.DXA },
                borders: { top: bDis, bottom: bDis, left: bDis, right: bDis, insideH: bYok, insideV: bYok },
                shading: { type: ShadingType.CLEAR, fill: "CCCCCC", color: "auto" },
                margins: { top: 60, bottom: 60, left: 100, right: 100 },
                children: [
                  new Paragraph({
                    children: [new TextRun({ text: "Yüklenen Dosya Bilgileri", bold: true, size: 22, font: "Times New Roman", color: "CC0000" })],
                    alignment: AlignmentType.CENTER,
                    spacing: { before: 0, after: 0 }
                  })
                ]
              })
            ]
          }),
          new TableRow({
            cantSplit: true,
            children: [
              new TableCell({
                width: { size: 4135, type: WidthType.DXA },
                borders: { top: bYok, bottom: bDis, left: bDis, right: bYok },
                margins: { top: 40, bottom: 40, left: 100, right: 60 },
                children: [
                  new Paragraph({
                    children: [new TextRun({ text: "Yüklenen dosya sayısı:", bold: true, size: 20, font: "Times New Roman" })],
                    spacing: { before: 0, after: 0 }
                  })
                ]
              }),
              new TableCell({
                width: { size: 5480, type: WidthType.DXA },
                borders: { top: bYok, bottom: bDis, left: bYok, right: bDis },
                margins: { top: 40, bottom: 40, left: 60, right: 100 },
                children: [
                  new Paragraph({
                    children: [new TextRun({ text: String(veri.yuklenenDosyaSayisi || dosyaSayisi), size: 20, font: "Times New Roman" })],
                    spacing: { before: 0, after: 0 }
                  })
                ]
              })
            ]
          })
        ]
      });
      await bolumEkle(el, "ufSummary", "YÜKLENEN DOSYA BİLGİLERİ — UPLOADED FILE INFORMATION", summaryCrop, ufSumTable);
    }

    for (let dIdx = 0; dIdx < (veri.dosyalar || []).length; dIdx++) {
      const d = veri.dosyalar[dIdx];
      const fPairs = [
        [[new Paragraph({ children: [new TextRun({ text: "Dosya Adı:", bold: true, size: 20, font: "Times New Roman" })], spacing: { before: 0, after: 0 } })], [new Paragraph({ children: [new TextRun({ text: d.dosyaAdi || "—", size: 20, font: "Times New Roman" })], spacing: { before: 0, after: 0 } })]],
        [[new Paragraph({ children: [new TextRun({ text: "MD5:", bold: true, size: 20, font: "Times New Roman" })], spacing: { before: 0, after: 0 } })], [new Paragraph({ children: [new TextRun({ text: d.md5 || "—", size: 20, font: "Times New Roman" })], spacing: { before: 0, after: 0 } })]],
      ];
      if (d.orijinalDosyaAdi) {
        fPairs.push([
          [new Paragraph({ children: [new TextRun({ text: "Dosyayla İlişkili Orijinal Dosya Adı:", bold: true, size: 20, font: "Times New Roman" })], spacing: { before: 0, after: 0 } })],
          [new Paragraph({ children: [new TextRun({ text: d.orijinalDosyaAdi, size: 20, font: "Times New Roman" })], spacing: { before: 0, after: 0 } })]
        ]);
      }
      if (d.pdnaHash) {
        fPairs.push([
          [new Paragraph({ children: [new TextRun({ text: "Dosyanın Orijinal İkili Özeti (pdna):", bold: true, size: 20, font: "Times New Roman" })], spacing: { before: 0, after: 0 } })],
          [new Paragraph({ children: [new TextRun({ text: d.pdnaHash, size: 20, font: "Times New Roman" })], spacing: { before: 0, after: 0 } })]
        ]);
      }
      if (d.espGoruntuleme) {
        fPairs.push([
          [new Paragraph({ children: [new TextRun({ text: "Raporlama ESP'si yüklenen dosyanın tüm içeriğini görüntüledi mi?", bold: true, size: 20, font: "Times New Roman" })], spacing: { before: 0, after: 0 } })],
          [new Paragraph({ children: [new TextRun({ text: d.espGoruntuleme, size: 20, font: "Times New Roman" })], spacing: { before: 0, after: 0 } })]
        ]);
      }
      if (d.exifGoruntuleme) {
        fPairs.push([
          [new Paragraph({ children: [new TextRun({ text: "Raporlama ESP'si yüklenen dosyanın EXIF verilerini görüntüledi mi?", bold: true, size: 20, font: "Times New Roman" })], spacing: { before: 0, after: 0 } })],
          [new Paragraph({ children: [new TextRun({ text: d.exifGoruntuleme, size: 20, font: "Times New Roman" })], spacing: { before: 0, after: 0 } })]
        ]);
      }
      if (d.kamuAcik) {
        fPairs.push([
          [new Paragraph({ children: [new TextRun({ text: "Yüklenen dosyanın tüm içeriği herkese açık mıydı?", bold: true, size: 20, font: "Times New Roman" })], spacing: { before: 0, after: 0 } })],
          [new Paragraph({ children: [new TextRun({ text: d.kamuAcik, size: 20, font: "Times New Roman" })], spacing: { before: 0, after: 0 } })]
        ]);
      }
      if (d.siniflandirma) {
        fPairs.push([
          [
            new Paragraph({ children: [new TextRun({ text: "ESP Tarafından Görüntü Sınıflandırması:", bold: true, size: 20, font: "Times New Roman" })], spacing: { before: 0, after: 0 } }),
            new Paragraph({ children: [new TextRun({ text: "(Daha fazla açıklama için Bölüm B'ye bakınız)", bold: true, size: 20, font: "Times New Roman" })], spacing: { before: 0, after: 0 } })
          ],
          [new Paragraph({ children: [new TextRun({ text: d.siniflandirma, size: 20, font: "Times New Roman" })], spacing: { before: 0, after: 0 } })]
        ]);
      }
      if (d.orijinalUrl) {
        fPairs.push([
          [new Paragraph({ children: [new TextRun({ text: "Dosyanın Bulunduğu Orijinal URL:", bold: true, size: 20, font: "Times New Roman" })], spacing: { before: 0, after: 0 } })],
          [new Paragraph({ children: [new TextRun({ text: d.orijinalUrl, size: 20, font: "Times New Roman" })], spacing: { before: 0, after: 0 } })]
        ]);
      }
      if (d.ekBilgi) {
        const ekSatirlar = String(d.ekBilgi).split("\n");
        const ekParagraflar = ekSatirlar.map((satir) => new Paragraph({
          children: [new TextRun({ text: satir, size: 20, font: "Times New Roman" })],
          spacing: { before: 0, after: satir.trim() === "" ? 80 : 15 }
        }));
        fPairs.push([
          [new Paragraph({ children: [new TextRun({ text: "Ek Bilgiler:", bold: true, size: 20, font: "Times New Roman" })], spacing: { before: 0, after: 0 } })],
          ekParagraflar
        ]);
      }

      const hasKaynak = !!(d.kaynakBilgileri && d.kaynakBilgileri.length > 0);
      const fRows = [
        new TableRow({
          cantSplit: true,
          children: [
            new TableCell({
              columnSpan: 2,
              width: { size: TOPLAM_DXA, type: WidthType.DXA },
              borders: { top: bDis, bottom: bDis, left: bDis, right: bDis, insideH: bYok, insideV: bYok },
              shading: { type: ShadingType.CLEAR, fill: "CCCCCC", color: "auto" },
              margins: { top: 60, bottom: 60, left: 100, right: 100 },
              children: [
                new Paragraph({
                  children: [new TextRun({ text: "Yüklenen Dosya Bilgileri", bold: true, size: 22, font: "Times New Roman", color: "CC0000" })],
                  alignment: AlignmentType.CENTER,
                  spacing: { before: 0, after: 0 }
                })
              ]
            })
          ]
        }),
        ...fPairs.map(([etParas, dgParas], pIdx) => {
          const isLast = !hasKaynak && pIdx === fPairs.length - 1;
          return new TableRow({
            cantSplit: dgParas.length <= 10,
            children: [
              new TableCell({
                width: { size: 4135, type: WidthType.DXA },
                borders: { top: bYok, bottom: isLast ? bDis : bYok, left: bDis, right: bYok },
                margins: { top: 25, bottom: 25, left: 100, right: 60 },
                verticalAlign: VerticalAlign.TOP,
                children: etParas
              }),
              new TableCell({
                width: { size: 5480, type: WidthType.DXA },
                borders: { top: bYok, bottom: isLast ? bDis : bYok, left: bYok, right: bDis },
                margins: { top: 25, bottom: 25, left: 60, right: 100 },
                verticalAlign: VerticalAlign.TOP,
                children: dgParas
              })
            ]
          });
        })
      ];

      if (hasKaynak) {
        const kbColW = [2350, 2945, 1650, 2250]; // Toplam = IC_DXA (9195)
        const kaynakInnerTable = new Table({
          width: { size: IC_DXA, type: WidthType.DXA },
          columnWidths: kbColW,
          borders: { top: bYok, bottom: bYok, left: bYok, right: bYok, insideH: bYok, insideV: bYok },
          rows: [
            new TableRow({
              cantSplit: true,
              children: ["Tür", "Değer", "Olay", "Tarih/Saat"].map((baslikMetin, cIdx) => new TableCell({
                width: { size: kbColW[cIdx], type: WidthType.DXA },
                borders: { top: bYok, bottom: bYok, left: bYok, right: bYok },
                margins: { top: 20, bottom: 20, left: 0, right: 40 },
                children: [new Paragraph({ children: [new TextRun({ text: baslikMetin, bold: true, size: 20, font: "Times New Roman" })], spacing: { before: 0, after: 0 } })]
              }))
            }),
            ...d.kaynakBilgileri.map((kb) => new TableRow({
              cantSplit: true,
              children: [kb.turTr, kb.deger, kb.olayTr, kb.tarihTsi].map((val, cIdx) => new TableCell({
                width: { size: kbColW[cIdx], type: WidthType.DXA },
                borders: { top: bYok, bottom: bYok, left: bYok, right: bYok },
                margins: { top: 15, bottom: 15, left: 0, right: 40 },
                children: [new Paragraph({ children: [new TextRun({ text: String(val || "—"), size: 20, font: "Times New Roman" })], spacing: { before: 0, after: 0 } })]
              }))
            }))
          ]
        });

        fRows.push(new TableRow({
          cantSplit: true,
          children: [
            new TableCell({
              columnSpan: 2,
              width: { size: TOPLAM_DXA, type: WidthType.DXA },
              borders: { top: bYok, bottom: bDis, left: bDis, right: bDis },
              margins: { top: 80, bottom: 60, left: TR_KUTU_YATAY_BOSLUK, right: TR_KUTU_YATAY_BOSLUK },
              children: [
                new Paragraph({
                  children: [new TextRun({ text: "Kaynak Bilgileri:", bold: true, size: 20, font: "Times New Roman" })],
                  spacing: { before: 0, after: 80 }
                }),
                kaynakInnerTable
              ]
            })
          ]
        }));
      }

      const fTable = new Table({
        width: { size: TOPLAM_DXA, type: WidthType.DXA },
        columnWidths: [4135, 5480],
        borders: { top: bDis, bottom: bDis, left: bDis, right: bDis, insideH: bYok, insideV: bYok },
        rows: fRows
      });

      const ufBid = `ufFile-${dIdx}`;
      await bolumEkle(
        el,
        ufBid,
        `YÜKLENEN DOSYA BİLGİLERİ (DOSYA #${dIdx + 1}${d.dosyaAdi ? ` — ${d.dosyaAdi.toUpperCase()}` : ""}) — UPLOADED FILE INFORMATION`,
        fileCrops[dIdx],
        fTable
      );

      if (!(el.kapaliBolumler && el.kapaliBolumler.has(ufBid))) {
        // 🎬 / 🖼️ Eşleşen Video Kesitleri (12 Kare MPC-HC) veya Resim Görseli
        // (Yüklenen Dosya Bilgileri tablosunun hemen altında, değerlendirmeden önce)
        const dAnahtar = (d.dosyaAdi || "").toLowerCase().trim();
        const dAnahtarOrij = (d.orijinalDosyaAdi || "").toLowerCase().trim();
        const dMedya = eslMediaMap[dAnahtar]
          || (dAnahtarOrij ? eslMediaMap[dAnahtarOrij] : null)
          || Object.values(eslMediaMap).find(m => {
               const mName = (m.fileName || "").toLowerCase().trim();
               return mName === dAnahtar || (dAnahtar && (mName.includes(dAnahtar) || dAnahtar.includes(mName)));
             })
          || d.medya;

        if (dMedya && dMedya.dataUrl) {
          const mRun = await medyaDataUrlToDocxRun(dMedya);
          if (mRun) {
            const mBox = medyaDocxKutusu(mRun, dMedya.width, dMedya.isVideo);
            if (mBox) {
              el.push(mBox);
              el.push(new Paragraph({ spacing: { before: 0, after: 120 } }));
            }
          }
        }

        const dosyaYorumlar =
          d.dosyaYorumu ||
          formatliDosyaYorumuOlustur(aktifFormat, dosyaAnalizYorumuOlustur, veri, d, kdmBilgi);
        if (dosyaYorumlar && dosyaYorumlar.length > 0) {
          for (let ypIdx = 0; ypIdx < dosyaYorumlar.length; ypIdx++) {
            el.push(new Paragraph({
              children: [new TextRun({ text: dosyaYorumlar[ypIdx], size: 24, font: "Times New Roman" })],
              alignment: AlignmentType.JUSTIFIED,
              indent: { firstLine: 709 }, // 1.25 cm
              spacing: { before: ypIdx === 0 ? 40 : 60, after: ypIdx === dosyaYorumlar.length - 1 ? 200 : 60, line: 276 }
            }));
          }
        }
      }
    }
  }

  // ── 12. Bölüm A Kapanış Notu (This concludes Section A) ──
  if (bolumler?.sectionAConcludes || veri.hasSectionAConcludes) {
    const secAConcTable = trKutu([
      icCerveliKutu([
        new Paragraph({
          children: [new TextRun({ text: BOLUM_A_KAPANIS_TR, size: 20, font: "Times New Roman" })],
          alignment: AlignmentType.JUSTIFIED,
          spacing: { before: 0, after: 0 }
        })
      ], "FAFAFA")
    ]);
    await bolumEkle(el, "sectionAConcludes", "BÖLÜM A KAPANIŞ NOTU — THIS CONCLUDES SECTION A", bolumler?.sectionAConcludes, secAConcTable);
  }

  // ── 13. Bölüm B: Otomatik Bilgiler (Section B) ──
  if (bolumler?.secBIntro || bolumler?.sectionB?.length > 0 || veri.sectionB) {
    // 1) Bölüm B Giriş (Section B Intro)
    const secBTable = trKutu([
      icCerveliKutu([
        new Paragraph({
          children: [new TextRun({ text: BOLUM_B_KUTU_TR, size: 20, font: "Times New Roman" })],
          alignment: AlignmentType.JUSTIFIED,
          spacing: { before: 0, after: 0 }
        })
      ], "FCFCFC"),
      new Paragraph({
        children: [new TextRun({ text: `PDF Oluşturulma Tarihi: ${veri.sectionB?.pdfTarihTsi || veri.sectionC?.pdfTarihTsi || veri.ncmecAlisTarihi || "—"}`, bold: true, size: 20, font: "Times New Roman" })],
        alignment: AlignmentType.LEFT,
        spacing: { before: 80, after: 0 }
      })
    ]);

    await bolumEkle(el, "secBIntro", "BÖLÜM B: OTOMATİK BİLGİLER — SECTION B: AUTOMATED INFORMATION ADDED BY NCMEC SYSTEMS", bolumler?.secBIntro || (bolumler?.sectionB?.[0] && !bolumler?.secBSuspectIp ? bolumler?.sectionB?.[0] : null), secBTable);

    // 2) Otomatik Bilgilerin Açıklaması (Explanation)
    const bDis = { style: BorderStyle.SINGLE, size: 8, color: "000000" };
    const bGri = { style: BorderStyle.SINGLE, size: 4, color: "CCCCCC" };
    const expTable = new Table({
      width: { size: TOPLAM_DXA, type: WidthType.DXA },
      columnWidths: [TOPLAM_DXA],
      borders: { top: bDis, bottom: bDis, left: bDis, right: bDis },
      rows: [
        new TableRow({
          cantSplit: true,
          children: [
            new TableCell({
              width: { size: TOPLAM_DXA, type: WidthType.DXA },
              borders: { top: bDis, bottom: bGri, left: bDis, right: bDis },
              shading: { type: ShadingType.CLEAR, fill: "D4D4D4", color: "auto" },
              margins: { top: 60, bottom: 60, left: 100, right: 100 },
              children: [
                new Paragraph({
                  children: [new TextRun({ text: BOLUM_B_ACIKLAMA_BASLIK_TR, bold: true, size: 21, font: "Times New Roman", color: "C04000" })],
                  alignment: AlignmentType.CENTER,
                  spacing: { before: 0, after: 0 }
                })
              ]
            })
          ]
        }),
        new TableRow({
          cantSplit: true,
          children: [
            new TableCell({
              width: { size: TOPLAM_DXA, type: WidthType.DXA },
              borders: { top: bGri, bottom: bDis, left: bDis, right: bDis },
              margins: { top: 80, bottom: 80, left: TR_KUTU_YATAY_BOSLUK, right: TR_KUTU_YATAY_BOSLUK },
              children: [
                new Paragraph({
                  children: [new TextRun({ text: BOLUM_B_GEO_LOOKUP_TR, bold: true, size: 20, font: "Times New Roman" })],
                  alignment: AlignmentType.JUSTIFIED,
                  spacing: { before: 10, after: 60 }
                }),
                new Paragraph({
                  children: [new TextRun({ text: BOLUM_B_GEO_NOT_TR, italic: true, size: 19, font: "Times New Roman" })],
                  alignment: AlignmentType.JUSTIFIED,
                  spacing: { before: 10, after: 10 }
                })
              ]
            })
          ]
        })
      ]
    });
    await bolumEkle(el, "secBExplanation", "OTOMATİK BİLGİLERİN AÇIKLAMASI — EXPLANATION OF AUTOMATED INFORMATION", bolumler?.secBExplanation, expTable);

    // 3) Yüklenen Dosyalar Hakkında Ek Bilgiler (Further Information on Uploaded Files)
    if (bolumler?.secBFurtherInfo || veri.sectionB?.furtherInfo) {
      // 1. Matris Tablosu (Önizleme ile birebir aynı koyu gri #777777 başlık satırı, turuncu üst başlık şeridi yok)
      const matCols = ["", "İçerik Derecelendirmesi (Content Ranking)", "1", "2"];
      const matWidths = [735, 4780, 1840, 1840];
      const matRows = [
        ["A", "Ergenlik Öncesi Küçük (Prepubescent Minor)", "A1", "A2"],
        ["B", "Ergenlik Dönemindeki Küçük (Pubescent Minor)", "B1", "B2"]
      ];
      const matTable = icVeriTablosuOlustur(matCols, matRows, matWidths, {
        headerFill: "777777",
        headerTextColor: "FFFFFF",
        borderColor: "777777",
        fontSize: 18,
        boldCols: [0, 2, 3],
        centerCols: [0, 2, 3],
        colShading: { 0: "F2F2F2" }
      });

      // 2. Tanımlar Tablosu (Önizleme ile birebir aynı koyu gri #777777 başlık satırı, turuncu üst başlık şeridi yok)
      const defCols = ["Derece (Rank)", "Terim (Term)", "Tanım (Definition)"];
      const defWidths = [1100, 2300, 5795];
      const defRows = [
        ["1", "Cinsel Eylem (Sex Act)", "Aynı veya karşı cinsten kişiler arasında olup olmadığına bakılmaksızın cinsel ilişki (genital-genital, oral-genital, anal-genital veya oral-anal dahil), hayvanlarla cinsel ilişki (bestialite), mastürbasyon, sadist veya mazoşist istismar, aşağılama veya yukarıdakilerin ciddi edebi, sanatsal, siyasi veya bilimsel değerden yoksun olan her türlü tasviri."],
        ["2", "Müstehcen Teşhir (Lascivious Exhibition)", "Herhangi bir kişinin anüs, cinsel organ veya kasık bölgesinin müstehcen teşhirini tasvir eden, bir küçüğün müstehcen teşhirde bulunduğu veya cinsel açıdan bariz davranışlarla bağlantılı olarak kullanıldığı; odak noktasının çocuğun anüsü, cinsel organı veya kasık bölgesi üzerinde olduğu ve tasvirin izleyicide cinsel bir tepki uyandırmayı amaçladığı veya tasarladığı durumlar dahil ancak bunlarla sınırlı olmamak üzere her türlü tasvir."]
      ];
      const defTable = icVeriTablosuOlustur(defCols, defRows, defWidths, {
        headerFill: "777777",
        headerTextColor: "FFFFFF",
        borderColor: "777777",
        fontSize: 18,
        boldCols: [0, 1],
        centerCols: [0],
        justifyCols: [2]
      });

      const fiOuterTable = new Table({
        width: { size: TOPLAM_DXA, type: WidthType.DXA },
        columnWidths: [TOPLAM_DXA],
        borders: { top: bDis, bottom: bDis, left: bDis, right: bDis },
        rows: [
          // 1. Üst Gri Başlık Şeridi
          new TableRow({
            cantSplit: true,
            children: [
              new TableCell({
                width: { size: TOPLAM_DXA, type: WidthType.DXA },
                borders: { top: bDis, bottom: bGri, left: bDis, right: bDis },
                shading: { type: ShadingType.CLEAR, fill: "D4D4D4", color: "auto" },
                margins: { top: 60, bottom: 60, left: 100, right: 100 },
                children: [
                  new Paragraph({
                    children: [new TextRun({ text: "Yüklenen Dosyalar Hakkında Ek Bilgiler (Further Information on Uploaded Files)", bold: true, size: 21, font: "Times New Roman", color: "C04000" })],
                    alignment: AlignmentType.CENTER,
                    spacing: { before: 0, after: 0 }
                  })
                ]
              })
            ]
          }),
          // 2. Gövde: Kategori Sayısı + Matris Tablosu + Tanımlar Tablosu
          new TableRow({
            children: [
              new TableCell({
                width: { size: TOPLAM_DXA, type: WidthType.DXA },
                borders: { top: bGri, bottom: bGri, left: bDis, right: bDis },
                margins: { top: 80, bottom: 100, left: TR_KUTU_YATAY_BOSLUK, right: TR_KUTU_YATAY_BOSLUK },
                children: [
                  new Paragraph({
                    children: [new TextRun({ text: "Kategori başına yüklenen dosya sayısı:", bold: true, size: 20, font: "Times New Roman" })],
                    spacing: { before: 0, after: 30 }
                  }),
                  new Paragraph({
                    indent: { left: 160 },
                    children: [new TextRun({ text: veri.sectionB?.furtherInfo?.kategoriDagilimi || "B1: 1", bold: true, size: 20, font: "Times New Roman" })],
                    spacing: { before: 0, after: 80 }
                  }),
                  new Paragraph({
                    children: [new TextRun({ text: "Aşağıdaki sınıflandırma sistemi çeşitli ESP'ler tarafından Ocak 2014'te oluşturulmuş ve Haziran 2022'de güncellenmiştir:", size: 19, font: "Times New Roman" })],
                    spacing: { before: 0, after: 80 }
                  }),
                  matTable,
                  new Paragraph({ spacing: { before: 60, after: 60 } }),
                  defTable
                ]
              })
            ]
          }),
          // 3. Ara Gri Başlık Şeridi: Yüklenen Dosya Bilgileri (Uploaded File Information)
          new TableRow({
            cantSplit: true,
            children: [
              new TableCell({
                width: { size: TOPLAM_DXA, type: WidthType.DXA },
                borders: { top: bGri, bottom: bGri, left: bDis, right: bDis },
                shading: { type: ShadingType.CLEAR, fill: "D4D4D4", color: "auto" },
                margins: { top: 60, bottom: 60, left: 100, right: 100 },
                children: [
                  new Paragraph({
                    children: [new TextRun({ text: "Yüklenen Dosya Bilgileri (Uploaded File Information)", bold: true, size: 21, font: "Times New Roman", color: "C04000" })],
                    alignment: AlignmentType.CENTER,
                    spacing: { before: 0, after: 0 }
                  })
                ]
              })
            ]
          }),
          // 4. Alt Gövde: File Tag(s) Açıklaması
          new TableRow({
            cantSplit: true,
            children: [
              new TableCell({
                width: { size: TOPLAM_DXA, type: WidthType.DXA },
                borders: { top: bGri, bottom: bDis, left: bDis, right: bDis },
                margins: { top: 80, bottom: 80, left: TR_KUTU_YATAY_BOSLUK, right: TR_KUTU_YATAY_BOSLUK },
                children: [
                  new Paragraph({
                    children: [
                      new TextRun({ text: "Dosya Etiketi / Etiketleri [File Tag(s)]: ", bold: true, size: 19, font: "Times New Roman" }),
                      new TextRun({ text: "Otomatik dosya sınıflandırması, bu raporda yüklenen dosyaların NCMEC tarafından incelenmesine ", size: 19, font: "Times New Roman" }),
                      new TextRun({ text: "VEYA", bold: true, size: 19, font: "Times New Roman" }),
                      new TextRun({ text: " bir veya daha fazla yüklenen dosyanın, bu raporun PDF'inin oluşturulduğu tarihte NCMEC tarafından daha önce incelenmiş ve sınıflandırılmış görsel olarak benzer dosyalarla \"Hash Eşleşmesi\" (Hash Match) yapmasına dayanmaktadır.", size: 19, font: "Times New Roman" })
                    ],
                    alignment: AlignmentType.JUSTIFIED,
                    spacing: { before: 0, after: 0 }
                  })
                ]
              })
            ]
          })
        ]
      });

      await bolumEkle(el, "secBFurtherInfo", "YÜKLENEN DOSYALAR HAKKINDA EK BİLGİLER — FURTHER INFORMATION ON UPLOADED FILES", bolumler?.secBFurtherInfo, fiOuterTable);
    }

    // 3b) Yüklenen Dosya Bilgileri (Section B — Uploaded File Information / File Tags Note)
    if (!bolumler?.secBFurtherInfo && !veri.sectionB?.furtherInfo && (bolumler?.secBUploadedFileInfo || veri.sectionB?.hasFileTagsNote)) {
      const secBUfiTable = new Table({
        width: { size: TOPLAM_DXA, type: WidthType.DXA },
        columnWidths: [TOPLAM_DXA],
        borders: { top: bDis, bottom: bDis, left: bDis, right: bDis },
        rows: [
          new TableRow({
            cantSplit: true,
            children: [
              new TableCell({
                width: { size: TOPLAM_DXA, type: WidthType.DXA },
                borders: { top: bDis, bottom: bGri, left: bDis, right: bDis },
                shading: { type: ShadingType.CLEAR, fill: "D4D4D4", color: "auto" },
                margins: { top: 60, bottom: 60, left: 100, right: 100 },
                children: [
                  new Paragraph({
                    children: [new TextRun({ text: "Yüklenen Dosya Bilgileri (Uploaded File Information)", bold: true, size: 21, font: "Times New Roman", color: "C04000" })],
                    alignment: AlignmentType.CENTER,
                    spacing: { before: 0, after: 0 }
                  })
                ]
              })
            ]
          }),
          new TableRow({
            cantSplit: true,
            children: [
              new TableCell({
                width: { size: TOPLAM_DXA, type: WidthType.DXA },
                borders: { top: bGri, bottom: bDis, left: bDis, right: bDis },
                margins: { top: 80, bottom: 80, left: TR_KUTU_YATAY_BOSLUK, right: TR_KUTU_YATAY_BOSLUK },
                children: [
                  new Paragraph({
                    children: [
                      new TextRun({ text: "Dosya Etiketi / Etiketleri [File Tag(s)]: ", bold: true, size: 19, font: "Times New Roman" }),
                      new TextRun({ text: "Otomatik dosya sınıflandırması, bu raporda yüklenen dosyaların NCMEC tarafından incelenmesine ", size: 19, font: "Times New Roman" }),
                      new TextRun({ text: "VEYA", bold: true, size: 19, font: "Times New Roman" }),
                      new TextRun({ text: " bir veya daha fazla yüklenen dosyanın, bu raporun PDF'inin oluşturulduğu tarihte NCMEC tarafından daha önce incelenmiş ve sınıflandırılmış görsel olarak benzer dosyalarla \"Hash Eşleşmesi\" (Hash Match) yapmasına dayanmaktadır.", size: 19, font: "Times New Roman" })
                    ],
                    alignment: AlignmentType.JUSTIFIED,
                    spacing: { before: 0, after: 0 }
                  })
                ]
              })
            ]
          })
        ]
      });
      await bolumEkle(el, "secBUploadedFileInfo", "YÜKLENEN DOSYA BİLGİLERİ — UPLOADED FILE INFORMATION", bolumler?.secBUploadedFileInfo, secBUfiTable);
    }

    // 4) Dosyalar ve Sınıflandırma (Files and Categorization)
    if (bolumler?.secBFilesCat || (veri.sectionB?.dosyaSiniflandirma && veri.sectionB.dosyaSiniflandirma.length > 0)) {
      const fcCols = ["Dosya Adı", "MD5 Özeti", "Sınıflandırma"];
      const fcWidths = [4600, 2900, 1695];
      const fcRows = (veri.sectionB?.dosyaSiniflandirma || []).map(f => [
        f.dosyaAdi || "—",
        f.md5 || f.hash || "—",
        f.kategori || f.siniflandirmaTr || f.siniflandirma || "—"
      ]);
      const fcTable = veriTablosuOlustur(
        "Dosyalar ve Sınıflandırma — Files and Categorization",
        fcCols,
        fcRows,
        fcWidths,
        { titleFill: "CCCCCC", titleColor: "CC0000", boldCols: [0], fontSize: 18 }
      );
      await bolumEkle(el, "secBFilesCat", "DOSYALAR VE SINIFLANDIRMA — FILES AND CATEGORIZATION", bolumler?.secBFilesCat, fcTable);
    }

    // 5) IP Coğrafi Konum Tespiti Tabloları (Şüpheli, Çocuk Mağdur, Alıcı, Yüklenen Dosyalar)
    const wordGeoSections = [
      {
        key: "suspect", kirmiziBaslik: "IP COĞRAFİ KONUM TESPİTİ (ŞÜPHELİ) — GEO-LOOKUP (SUSPECT)",
        griBaslik: "Coğrafi Konum Tespiti (Şüpheli) — Geo-Lookup (Suspect)",
        imgSrc: bolumler?.secBSuspectIp,
        rows: veri.sectionB?.supheliIpler || [],
        bosMesaj: "Şüpheliye ait IP coğrafi konum sorgu sonucu bulunmamaktadır."
      },
      {
        key: "victim", kirmiziBaslik: "IP COĞRAFİ KONUM TESPİTİ (ÇOCUK MAĞDUR) — GEO-LOOKUP (CHILD VICTIM)",
        griBaslik: "Coğrafi Konum Tespiti (Çocuk Mağdur) — Geo-Lookup (Child Victim)",
        imgSrc: bolumler?.secBVictimIp,
        rows: veri.sectionB?.magdurIpler || [],
        bosMesaj: "Çocuk mağdura ait IP coğrafi konum sorgu sonucu bulunmamaktadır."
      },
      {
        key: "recipient", kirmiziBaslik: "IP COĞRAFİ KONUM TESPİTİ (ALICI) — IP GEO-LOOKUP (RECIPIENT)",
        griBaslik: "Coğrafi Konum Tespiti (Alıcı) — IP Geo-Lookup (Recipient)",
        imgSrc: bolumler?.secBRecipientIp,
        rows: veri.sectionB?.aliciIpler || [],
        bosMesaj: "Alıcıya ait IP coğrafi konum sorgu sonucu bulunmamaktadır."
      },
      {
        key: "uploadedFiles", kirmiziBaslik: "IP COĞRAFİ KONUM TESPİTİ (YÜKLENEN DOSYALAR) — IP GEO-LOOKUP (UPLOADED FILES)",
        griBaslik: "Coğrafi Konum Tespiti (Yüklenen Dosyalar) — IP Geo-Lookup (Uploaded Files)",
        imgSrc: bolumler?.secBUploadedFilesIp,
        rows: veri.sectionB?.yuklenenDosyaIpler || [],
        bosMesaj: "Yüklenen dosyalara ait IP coğrafi konum sorgu sonucu bulunmamaktadır."
      }
    ];
    for (const gs of wordGeoSections) {
      if (gs.imgSrc || (gs.rows && gs.rows.length > 0)) {
        const hasTypeCol = (gs.rows || []).some(r => r.tip && r.tip !== "—");
        const b3Cols = hasTypeCol
          ? ["IP Adresi", "Ülke", "Bölge", "İl / Şehir", "Metropol Alanı", "Posta Kodu", "Alan Kodu", "Enlem / Boylam", "ISP / Kuruluş", "Bağlantı Türü"]
          : ["IP Adresi", "Ülke", "Bölge", "İl / Şehir", "Metropol Alanı", "Posta Kodu", "Alan Kodu", "Enlem / Boylam", "ISP / Kuruluş"];
        const b3WidthsDxa = hasTypeCol
          ? [1300, 850, 680, 1000, 820, 800, 680, 1150, 1150, 765]
          : [1450, 950, 750, 1150, 950, 950, 750, 1265, 1400];
        const b3Rows = (gs.rows || []).map(ip => {
          const baseRow = [
            ip.ip,
            ip.ulke === "TR" ? "TR (Türkiye)" : (ip.ulke || "—"),
            ip.bolge || "—",
            ip.sehir || "—",
            ip.metropol || "—",
            ip.postaKodu || "—",
            ip.alanKodu || "—",
            ip.enlemBoylam || "—",
            ip.isp || "—"
          ];
          if (hasTypeCol) baseRow.push(ip.tip || "—");
          return baseRow;
        });
        const b3Table = veriTablosuOlustur(gs.griBaslik, b3Cols, b3Rows, b3WidthsDxa, {
          titleFill: "D4D4D4",
          titleColor: "C04000",
          boldCols: [0],
          fontSize: 16,
          emptyText: gs.bosMesaj
        });
        await bolumEkle(el, `geo-${gs.key}`, gs.kirmiziBaslik, gs.imgSrc, b3Table);
      }
    }

    // 7) Telefon Numarası Coğrafi Konum Tespiti (Çocuk Mağdur) — Tam 10 Sütunlu Tablo
    if (bolumler?.secBVictimPhone || veri.sectionB?.magdurTelefon) {
      const b5Cols = ["Telefon Numarası", "Sorgulanan Numara", "Adı", "Soyadı", "Adres", "Şehir", "Eyalet", "Posta Kodu", "Operatör (Taşıyıcı)", "Hat Türü"];
      const b5WidthsDxa = [1150, 1150, 750, 750, 1150, 950, 750, 750, 1265, 950];
      const tel = veri.sectionB?.magdurTelefon;
      const b5Rows = tel ? [[
        tel.telefon,
        tel.telefon,
        tel.ad || "—",
        tel.soyad || "—",
        tel.adres || "—",
        tel.sehir || "—",
        tel.eyalet || "—",
        tel.postaKodu || "—",
        tel.operator || "—",
        tel.tur || "—"
      ]] : [];
      const b5Table = veriTablosuOlustur(
        "Telefon Numarası Coğrafi Konum Tespiti (Çocuk Mağdur) — Phone Number Geo-Lookup (Child Victim)",
        b5Cols,
        b5Rows,
        b5WidthsDxa,
        {
          titleFill: "D4D4D4",
          titleColor: "C04000",
          boldCols: [0],
          fontSize: 16,
          emptyText: "Çocuk mağdura ait telefon coğrafi konum sorgu sonucu bulunmamaktadır."
        }
      );
      await bolumEkle(el, "secBVictimPhone", "TELEFON NUMARASI COĞRAFİ KONUM TESPİTİ — PHONE NUMBER GEO-LOOKUP", bolumler?.secBVictimPhone, b5Table);
    }

    // 8) Otomatik Sevk ve İntikal Sorgulaması (Auto Refer)
    if (bolumler?.secBAutoRefer || veri.sectionB?.autoRefer) {
      const bDisAr = { style: BorderStyle.SINGLE, size: 8, color: "000000" };
      const bGriAr = { style: BorderStyle.SINGLE, size: 4, color: "CCCCCC" };
      const arTable = new Table({
        width: { size: TOPLAM_DXA, type: WidthType.DXA },
        columnWidths: [TOPLAM_DXA],
        borders: { top: bDisAr, bottom: bDisAr, left: bDisAr, right: bDisAr },
        rows: [
          new TableRow({
            cantSplit: true,
            children: [
              new TableCell({
                width: { size: TOPLAM_DXA, type: WidthType.DXA },
                borders: { top: bDisAr, bottom: bGriAr, left: bDisAr, right: bDisAr },
                shading: { type: ShadingType.CLEAR, fill: "CCCCCC", color: "auto" },
                margins: { top: 60, bottom: 60, left: 100, right: 100 },
                children: [new Paragraph({ children: [new TextRun({ text: "Otomatik Sevk — Auto Refer", bold: true, size: 21, font: "Times New Roman", color: "CC0000" })], alignment: AlignmentType.CENTER, spacing: { before: 0, after: 0 } })]
              })
            ]
          }),
          new TableRow({
            cantSplit: true,
            children: [
              new TableCell({
                width: { size: TOPLAM_DXA, type: WidthType.DXA },
                borders: { top: bGriAr, bottom: bDisAr, left: bDisAr, right: bDisAr },
                margins: { top: 80, bottom: 80, left: TR_KUTU_YATAY_BOSLUK, right: TR_KUTU_YATAY_BOSLUK },
                children: [
                  new Paragraph({
                    children: [
                      new TextRun({ text: "Tarih: ", bold: true, size: 20, font: "Courier New" }),
                      new TextRun({ text: veri.sectionB?.autoRefer?.tarihTsi || "—", bold: true, size: 20, font: "Courier New" })
                    ],
                    spacing: { before: 6, after: 40 }
                  }),
                  new Paragraph({
                    children: [
                      new TextRun({
                        text: veri.sectionB?.autoRefer?.metinTr || "Bildirilen bilgilerin, NCMEC'in CyberTipline sistemine güvenli bir bağlantı kurmuş yetkili bir kolluk kuvvetinin bulunduğu yabancı bir ülkeye ait olduğu anlaşılmaktadır. Yürürlükteki NCMEC politikası uyarınca bu rapor, olası değerlendirme, soruşturma ve/veya kovuşturma amacıyla ilgili uluslararası kolluk kuvvetine (Türk Polis Teşkilatı) otomatik olarak sevk edilecektir. Kolluk kuvvetleri, nasıl bir işlem yapılacağına karar vermeden önce bu raporla ilişkili tüm bilgileri ve yüklenen dosyaları incelemelidir.",
                        size: 20,
                        font: "Times New Roman"
                      })
                    ],
                    alignment: AlignmentType.JUSTIFIED,
                    spacing: { before: 6, after: 10 }
                  })
                ]
              })
            ]
          })
        ]
      });
      await bolumEkle(el, "secBAutoRefer", "OTOMATİK SEVK VE İNTİKAL SORGULAMASI — AUTO REFER", bolumler?.secBAutoRefer, arTable);
    }

    // 8b) Dış Kurum Çakışma / Eşleşme Sorgulaması (External Deconfliction)
    if (bolumler?.secBExternalDeconf || veri.sectionB?.externalDeconfliction) {
      const edObj = veri.sectionB?.externalDeconfliction;
      const bDisEd = { style: BorderStyle.SINGLE, size: 8, color: "000000" };
      const bGriEd = { style: BorderStyle.SINGLE, size: 4, color: "CCCCCC" };
      const edGovde = [
        new Paragraph({
          children: [new TextRun({ text: edObj?.introTr || "Bu raporda yer alan aşağıdaki değer(ler) için harici bir sistemde eşleşme tespit edilmiştir. Ek bilgi için lütfen doğrudan ilgili eşleşme kaynağıyla iletişime geçiniz. Eşleşme kaynağının iletişim bilgilerine ihtiyacınız varsa 1-800-843-5678 numaralı telefondan NCMEC ile iletişime geçiniz.", size: 20, font: "Times New Roman" })],
          alignment: AlignmentType.JUSTIFIED,
          spacing: { before: 8, after: 60 }
        })
      ];
      if (edObj?.rows && edObj.rows.length > 0) {
        const exCols = ["Tanımlayıcı (Identifier)", "Değer (Value)", "Eşleşme Kaynağı (Match Source)"];
        const exWidths = [2760, 3215, 3220];
        const exRows = edObj.rows.map(r => [
          r.tanimlayici || "—",
          r.deger || "—",
          /^Child\s+Rescue\s+Coalition$/i.test(r.kaynak || "")
            ? "Çocuk Kurtarma Koalisyonu (Child Rescue Coalition)"
            : (r.kaynak || "—")
        ]);
        edGovde.push(icVeriTablosuOlustur(exCols, exRows, exWidths, { boldCols: [0], fontSize: 18 }));
      }
      const edTable = new Table({
        width: { size: TOPLAM_DXA, type: WidthType.DXA },
        columnWidths: [TOPLAM_DXA],
        borders: { top: bDisEd, bottom: bDisEd, left: bDisEd, right: bDisEd },
        rows: [
          new TableRow({
            cantSplit: true,
            children: [
              new TableCell({
                width: { size: TOPLAM_DXA, type: WidthType.DXA },
                borders: { top: bDisEd, bottom: bGriEd, left: bDisEd, right: bDisEd },
                shading: { type: ShadingType.CLEAR, fill: "CCCCCC", color: "auto" },
                margins: { top: 60, bottom: 60, left: 100, right: 100 },
                children: [new Paragraph({ children: [new TextRun({ text: "Dış Kurum Çakışma / Eşleşme Sorgulaması — External Deconfliction", bold: true, size: 21, font: "Times New Roman", color: "CC0000" })], alignment: AlignmentType.CENTER, spacing: { before: 0, after: 0 } })]
              })
            ]
          }),
          new TableRow({
            children: [
              new TableCell({
                width: { size: TOPLAM_DXA, type: WidthType.DXA },
                borders: { top: bGriEd, bottom: bDisEd, left: bDisEd, right: bDisEd },
                margins: { top: 80, bottom: 80, left: TR_KUTU_YATAY_BOSLUK, right: TR_KUTU_YATAY_BOSLUK },
                children: edGovde
              })
            ]
          })
        ]
      });
      await bolumEkle(el, "secBExternalDeconf", "DIŞ KURUM ÇAKIŞMA / EŞLEŞME SORGULAMASI — EXTERNAL DECONFLICTION", bolumler?.secBExternalDeconf, edTable);
    }

    // 9) Deconfliction (Sistem Eşleşme ve Çakışma Önleme Sorgulaması) — Birebir İngilizce Görsel Formatında (2 Sütunlu)
    if (bolumler?.secBDeconfliction || (veri.sectionB?.deconfliction && veri.sectionB.deconfliction.length > 0)) {
      const bDisDc = { style: BorderStyle.SINGLE, size: 8, color: "000000" };
      const bGriDc = { style: BorderStyle.SINGLE, size: 6, color: "666666" };
      const bYokDc = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
      const colWLeft = 3550;
      const colWRight = 6065;

      const dcTarih = veri.sectionB?.deconflictionTarihTsi || veri.sectionB?.pdfTarihTsi;
      const dcIntroParas = [];
      if (dcTarih) {
        dcIntroParas.push(new Paragraph({
          children: [new TextRun({ text: `Tarih: ${dcTarih}`, size: 19, font: "Courier New" })],
          spacing: { before: 0, after: 80 }
        }));
      }
      dcIntroParas.push(new Paragraph({
        children: [new TextRun({ text: BOLUM_B_DECONF_NOT_TR, size: 20, font: "Times New Roman" })],
        alignment: AlignmentType.LEFT,
        spacing: { before: 0, after: 100 }
      }));
      dcIntroParas.push(new Paragraph({
        children: [
          new TextRun({ text: "Şu anda, aşağıda bildirilen bilgiler ek CyberTipline raporlarında görülen bilgilerle ", size: 20, font: "Times New Roman" }),
          new TextRun({ text: veri.sectionB?.deconflictionEslesmeVarMi ? "eşleşmektedir" : "eşleşmemektedir", bold: true, size: 20, font: "Times New Roman" }),
          new TextRun({ text: ".", size: 20, font: "Times New Roman" })
        ],
        alignment: AlignmentType.LEFT,
        spacing: { before: 0, after: 60 }
      }));

      const dcRows = [
        // 1) Üst Gri Başlık Barı
        new TableRow({
          cantSplit: true,
          children: [
            new TableCell({
              columnSpan: 2,
              width: { size: TOPLAM_DXA, type: WidthType.DXA },
              borders: { top: bDisDc, bottom: bDisDc, left: bDisDc, right: bDisDc },
              shading: { type: ShadingType.CLEAR, fill: "CCCCCC", color: "auto" },
              margins: { top: 60, bottom: 60, left: 100, right: 100 },
              children: [new Paragraph({
                children: [new TextRun({ text: "Çakışma Önleme Sorgulaması (Deconfliction)", bold: true, size: 22, font: "Times New Roman", color: "CC0000" })],
                alignment: AlignmentType.CENTER,
                spacing: { before: 0, after: 0 }
              })]
            })
          ]
        }),
        // 2) Tarih ve Açıklama Paragrafları
        new TableRow({
          cantSplit: true,
          children: [
            new TableCell({
              columnSpan: 2,
              width: { size: TOPLAM_DXA, type: WidthType.DXA },
              borders: { top: bDisDc, bottom: bYokDc, left: bDisDc, right: bDisDc },
              margins: { top: 80, bottom: 60, left: 120, right: 120 },
              children: dcIntroParas
            })
          ]
        }),
        // 3) Tablo Başlık Satırı (Bu Rapor ... | Ek Rapor Kimliği / Kimlikleri)
        new TableRow({
          cantSplit: true,
          children: [
            new TableCell({
              width: { size: colWLeft, type: WidthType.DXA },
              borders: { top: bYokDc, bottom: bYokDc, left: bDisDc, right: bDisDc },
              margins: { top: 40, bottom: 40, left: 120, right: 80 },
              children: [new Paragraph({
                children: [new TextRun({ text: `Bu Rapor ${veri.raporNo || ""}`, size: 19, font: "Courier New" })],
                spacing: { before: 0, after: 0 }
              })]
            }),
            new TableCell({
              width: { size: colWRight, type: WidthType.DXA },
              borders: { top: bYokDc, bottom: bYokDc, left: bDisDc, right: bDisDc },
              margins: { top: 40, bottom: 40, left: 100, right: 120 },
              children: [new Paragraph({
                children: [new TextRun({ text: "Ek Rapor Kimliği / Kimlikleri", size: 19, font: "Courier New" })],
                spacing: { before: 0, after: 0 }
              })]
            })
          ]
        })
      ];

      const deconfGruplar = [];
      for (const dcRow of (veri.sectionB?.deconfliction || [])) {
        const trf = dcRow.taraf || "Şüpheli";
        let grp = deconfGruplar.find(g => g.taraf === trf);
        if (!grp) {
          grp = { taraf: trf, satirlar: [] };
          deconfGruplar.push(grp);
        }
        grp.satirlar.push(dcRow);
      }

      deconfGruplar.forEach((grp, gIdx) => {
        const isLastGroup = gIdx === deconfGruplar.length - 1;
        // Taraf alt başlığı (Sol hücre gri zemin + kırmızı yazı, sağ hücre boş, alt kenarlık siyah)
        dcRows.push(new TableRow({
          cantSplit: true,
          children: [
            new TableCell({
              width: { size: colWLeft, type: WidthType.DXA },
              borders: { top: bYokDc, bottom: bDisDc, left: bDisDc, right: bDisDc },
              shading: { type: ShadingType.CLEAR, fill: "BDBDBD", color: "auto" },
              margins: { top: 40, bottom: 40, left: 120, right: 80 },
              children: [new Paragraph({
                children: [new TextRun({ text: grp.taraf, size: 19, font: "Courier New", color: "CC0000" })],
                spacing: { before: 0, after: 0 }
              })]
            }),
            new TableCell({
              width: { size: colWRight, type: WidthType.DXA },
              borders: { top: bYokDc, bottom: bDisDc, left: bDisDc, right: bDisDc },
              margins: { top: 40, bottom: 40, left: 100, right: 120 },
              children: [new Paragraph({ children: [], spacing: { before: 0, after: 0 } })]
            })
          ]
        }));

        grp.satirlar.forEach((dcRow, rIdx) => {
          const isVeryLast = isLastGroup && rIdx === grp.satirlar.length - 1;
          const solMetin = dcRow.tanimlayiciBitisik || String(dcRow.tanimlayici || "").replace(/:\s*/, " ");
          const sagMetin = dcRow.sonucKisa || (dcRow.sonucTr && /No\s+match|dönmedi/i.test(dcRow.sonucTr) ? "Sistemden eşleşme sonucu dönmedi" : (dcRow.sonucTr || "Sistemden eşleşme sonucu dönmedi"));
          dcRows.push(new TableRow({
            cantSplit: true,
            children: [
              new TableCell({
                width: { size: colWLeft, type: WidthType.DXA },
                borders: { top: bYokDc, bottom: isVeryLast ? bDisDc : bGriDc, left: bDisDc, right: bDisDc },
                margins: { top: 45, bottom: 45, left: 120, right: 80 },
                children: [new Paragraph({
                  children: [new TextRun({ text: solMetin, size: 19, font: "Courier New" })],
                  spacing: { before: 0, after: 0 }
                })]
              }),
              new TableCell({
                width: { size: colWRight, type: WidthType.DXA },
                borders: { top: bYokDc, bottom: isVeryLast ? bDisDc : bGriDc, left: bDisDc, right: bDisDc },
                margins: { top: 45, bottom: 45, left: 100, right: 120 },
                children: [new Paragraph({
                  children: [new TextRun({ text: sagMetin, size: 19, font: "Courier New" })],
                  spacing: { before: 0, after: 0 }
                })]
              })
            ]
          }));
        });
      });

      const deconfTable = new Table({
        width: { size: TOPLAM_DXA, type: WidthType.DXA },
        columnWidths: [colWLeft, colWRight],
        borders: { top: bDisDc, bottom: bDisDc, left: bDisDc, right: bDisDc, insideH: bYokDc, insideV: bYokDc },
        rows: dcRows
      });
      await bolumEkle(el, "secBDeconfliction", "SİSTEM EŞLEŞME VE ÇAKIŞMA ÖNLEME SORGULAMASI — DECONFLICTION", bolumler?.secBDeconfliction, deconfTable);
    }

    // 7) Bölüm B Kapanış Notu (Önizleme ile birebir aynı: dış kutu içinde iç çerçeveli #fcfcfc kutu, düz metin)
    const secBConclTable = trKutu([
      icCerveliKutu([
        new Paragraph({
          children: [
            new TextRun({ text: "Bölüm B burada sona ermektedir. ", bold: true, size: 20, font: "Times New Roman" }),
            new TextRun({ text: BOLUM_B_KAPANIS_TR.replace(/^Bölüm B burada sona ermektedir\.\s*/i, ""), size: 20, font: "Times New Roman" })
          ],
          alignment: AlignmentType.JUSTIFIED,
          spacing: { before: 0, after: 0 }
        })
      ], "FCFCFC")
    ]);
    await bolumEkle(el, "secBConcludes", "BÖLÜM B KAPANIŞ NOTU — THIS CONCLUDES SECTION B", bolumler?.secBConcludes, secBConclTable);
  }

  // ── 14. Bölüm C: NCMEC Ek Bilgileri ──
  // 1) Bölüm C Giriş ve İşlem Detayları
  if (bolumler?.secCIntro || bolumler?.sectionC || veri.sectionC) {
    const bYokC = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
    const cColW = [3800, IC_DXA - 3800]; // [3800, 5395] = 9195 (IC_DXA)

    const cIntroChildren = [
      icCerveliKutu([
        new Paragraph({
          children: [new TextRun({ text: BOLUM_C_KUTU_TR, size: 20, font: "Times New Roman" })],
          alignment: AlignmentType.JUSTIFIED,
          spacing: { before: 0, after: 0 }
        })
      ], "FCFCFC"),
      new Paragraph({
        children: [new TextRun({ text: `PDF Oluşturulma Tarihi: ${veri.sectionC?.pdfTarihTsi || veri.sectionB?.pdfTarihTsi || veri.ncmecAlisTarihi || "—"}`, italic: true, size: 20, font: "Times New Roman" })],
        alignment: AlignmentType.RIGHT,
        spacing: { before: 60, after: 60 }
      })
    ];

    const cAlanRows = [];
    const cAlan = (et, dg) => new TableRow({
      cantSplit: true,
      children: [
        new TableCell({
          width: { size: cColW[0], type: WidthType.DXA },
          borders: { top: bYokC, bottom: bYokC, left: bYokC, right: bYokC },
          margins: { left: 0, right: 60, top: 20, bottom: 20 },
          verticalAlign: VerticalAlign.TOP,
          children: [new Paragraph({ children: [new TextRun({ text: et, italic: true, size: 21, font: "Times New Roman" })], spacing: { before: 0, after: 0 } })]
        }),
        new TableCell({
          width: { size: cColW[1], type: WidthType.DXA },
          borders: { top: bYokC, bottom: bYokC, left: bYokC, right: bYokC },
          margins: { left: 60, right: 0, top: 20, bottom: 20 },
          verticalAlign: VerticalAlign.TOP,
          children: [new Paragraph({ children: [new TextRun({ text: dg, size: 21, font: "Times New Roman" })], spacing: { before: 0, after: 0 } })]
        })
      ]
    });

    if (veri.sectionC?.oncelik) cAlanRows.push(cAlan("NCMEC Öncelik Seviyesi:", veri.sectionC.oncelik));
    if (veri.sectionC?.siniflandirmaTr) cAlanRows.push(cAlan("NCMEC Sınıflandırması:", veri.sectionC.siniflandirmaTr));
    if (veri.sectionC?.ulkeTr) cAlanRows.push(cAlan("Uluslararası Hedef Ülke:", veri.sectionC.ulkeTr));
    if (veri.sectionC?.islenmeTarihiTsi) cAlanRows.push(cAlan("NCMEC İşlem Tarihi:", veri.sectionC.islenmeTarihiTsi));
    if (veri.sectionC?.kollukSunulduMu) cAlanRows.push(cAlan("Kolluk Kuvvetine Sunuldu:", veri.sectionC.kollukSunulduMu));

    if (cAlanRows.length > 0) {
      cIntroChildren.push(new Table({
        width: { size: IC_DXA, type: WidthType.DXA },
        columnWidths: cColW,
        borders: { top: bYokC, bottom: bYokC, left: bYokC, right: bYokC, insideH: bYokC, insideV: bYokC },
        rows: cAlanRows
      }));
    }

    if (veri.sectionC?.hasDipnot) {
      cIntroChildren.push(new Paragraph({
        children: [new TextRun({ text: BOLUM_C_DIPNOT_TR, italic: true, size: 18, font: "Times New Roman", color: "555555" })],
        alignment: AlignmentType.LEFT,
        spacing: { before: 60, after: 0 }
      }));
    }

    await bolumEkle(el, "secCIntro", "BÖLÜM C: NCMEC TARAFINDAN SAĞLANAN EK BİLGİLER — SECTION C: ADDITIONAL INFORMATION PROVIDED BY NCMEC", bolumler?.secCIntro || (!bolumler?.secCNote1 && !bolumler?.secCFilesNotViewed ? bolumler?.sectionC : null), trKutu(cIntroChildren));
  }

  // 2) Bölüm C — Yüklenen Dosya Bilgileri (Görüntülenen ve Görüntülenmeyen Dosyalar — Önizleme ile birebir aynı)
  if (bolumler?.secCFilesNotViewed || (veri.sectionC?.filesViewed && veri.sectionC.filesViewed.length > 0) || (veri.sectionC?.filesNotViewed && veri.sectionC.filesNotViewed.length > 0)) {
    const hasViewed = !!(veri.sectionC?.filesViewed && veri.sectionC.filesViewed.length > 0);
    const hasNotViewed = !!(veri.sectionC?.filesNotViewed && veri.sectionC.filesNotViewed.length > 0);
    const fnvCols = ["Dosya Adı (Filename)", "MD5"];
    const fnvWidths = [5695, 3500];
    const secCUfBlocks = [];

    if (hasViewed) {
      const fvRows = (veri.sectionC?.filesViewed || []).map(f => [
        f.dosyaAdi || "—",
        f.md5 || f.hash || "—"
      ]);
      secCUfBlocks.push(
        new Paragraph({
          children: [new TextRun({ text: "NCMEC Tarafından Görüntülenen Dosyalar:", bold: true, size: 20, font: "Times New Roman" })],
          spacing: { before: 10, after: 40 }
        }),
        new Paragraph({
          children: [new TextRun({ text: "NCMEC personeli, bu raporun PDF'inin oluşturulduğu tarihte aşağıdaki yüklenen dosyaları görüntülemiştir.", size: 19, font: "Times New Roman" })],
          alignment: AlignmentType.JUSTIFIED,
          spacing: { before: 0, after: 60 }
        }),
        new Paragraph({
          children: [new TextRun({ text: "NCMEC Tarafından Görüntülenen Dosyalar:", bold: true, size: 19, font: "Times New Roman" })],
          alignment: AlignmentType.CENTER,
          spacing: { before: 20, after: 40 }
        }),
        icVeriTablosuOlustur(fnvCols, fvRows, fnvWidths, { fontSize: 18 })
      );
    }

    if (hasNotViewed) {
      const fnvRows = (veri.sectionC?.filesNotViewed || []).map(f => [
        f.dosyaAdi || "—",
        f.md5 || f.hash || "—"
      ]);
      const fnvAciklama = veri.sectionC?.fnvHasSectionBRef
        ? "NCMEC personeli aşağıdaki yüklenen dosyaları görüntülememiş olup, bildirimde bulunan ESP tarafından sağlanan veya Bölüm B'de belirtilen bilgiler dışında içerikleri hakkında bilgiye sahip değildir. Daha fazla bilgi için lütfen Bölüm B'ye bakınız."
        : "NCMEC personeli aşağıdaki yüklenen dosyaları görüntülememiş olup, bildirimde bulunan ESP tarafından sağlanan bilgiler dışında içerikleri hakkında bilgiye sahip değildir.";
      if (hasViewed) {
        secCUfBlocks.push(new Paragraph({ spacing: { before: 80, after: 80 } }));
      }
      secCUfBlocks.push(
        new Paragraph({
          children: [new TextRun({ text: "NCMEC Tarafından Görüntülenmeyen Dosyalar:", bold: true, size: 20, font: "Times New Roman" })],
          spacing: { before: 10, after: 40 }
        }),
        new Paragraph({
          children: [new TextRun({ text: fnvAciklama, size: 19, font: "Times New Roman" })],
          alignment: AlignmentType.JUSTIFIED,
          spacing: { before: 0, after: 60 }
        }),
        new Paragraph({
          children: [new TextRun({ text: "NCMEC Tarafından Görüntülenmeyen Dosyalar:", bold: true, size: 19, font: "Times New Roman" })],
          alignment: AlignmentType.CENTER,
          spacing: { before: 20, after: 40 }
        }),
        icVeriTablosuOlustur(fnvCols, fnvRows, fnvWidths, { fontSize: 18 })
      );
    }

    const bDisFnv = { style: BorderStyle.SINGLE, size: 8, color: "000000" };
    const bGriFnv = { style: BorderStyle.SINGLE, size: 4, color: "999999" };
    const secCUfOuterTable = new Table({
      width: { size: TOPLAM_DXA, type: WidthType.DXA },
      columnWidths: [TOPLAM_DXA],
      borders: { top: bDisFnv, bottom: bDisFnv, left: bDisFnv, right: bDisFnv },
      rows: [
        new TableRow({
          cantSplit: true,
          children: [
            new TableCell({
              width: { size: TOPLAM_DXA, type: WidthType.DXA },
              borders: { top: bDisFnv, bottom: bGriFnv, left: bDisFnv, right: bDisFnv },
              shading: { type: ShadingType.CLEAR, fill: "CCCCCC", color: "auto" },
              margins: { top: 60, bottom: 60, left: 100, right: 100 },
              children: [
                new Paragraph({
                  children: [new TextRun({ text: "Yüklenen Dosya Bilgileri", bold: true, size: 21, font: "Times New Roman", color: "CC0000" })],
                  alignment: AlignmentType.CENTER,
                  spacing: { before: 0, after: 0 }
                })
              ]
            })
          ]
        }),
        new TableRow({
          children: [
            new TableCell({
              width: { size: TOPLAM_DXA, type: WidthType.DXA },
              borders: { top: bGriFnv, bottom: bDisFnv, left: bDisFnv, right: bDisFnv },
              margins: { top: 80, bottom: 100, left: TR_KUTU_YATAY_BOSLUK, right: TR_KUTU_YATAY_BOSLUK },
              children: secCUfBlocks
            })
          ]
        })
      ]
    });

    const secCUfBaslik = (hasViewed && !hasNotViewed)
      ? "YÜKLENEN DOSYA BİLGİLERİ (NCMEC TARAFINDAN GÖRÜNTÜLENEN DOSYALAR) — UPLOADED FILE INFORMATION"
      : "YÜKLENEN DOSYA BİLGİLERİ (NCMEC TARAFINDAN GÖRÜNTÜLENMEYEN DOSYALAR) — UPLOADED FILE INFORMATION";
    await bolumEkle(el, "secCFilesNotViewed", secCUfBaslik, bolumler?.secCFilesNotViewed, secCUfOuterTable);
  }

  // 3) NCMEC Notları (NCMEC Note #1, NCMEC Note #2, vb.)
  {
    const wordNotListesi = (veri.sectionC?.notlar && veri.sectionC.notlar.length > 0)
      ? veri.sectionC.notlar
      : ((bolumler?.secCNote1 || (veri.sectionC?.ncmecNotu && (!veri.sectionC?.filesNotViewed || veri.sectionC.filesNotViewed.length === 0)))
          ? [{ no: "1", ecdZamanTsi: veri.sectionC?.ecdZamanTsi || "", metinTr: veri.sectionC?.ncmecNotu || "" }]
          : []);
    for (let nIdx = 0; nIdx < wordNotListesi.length; nIdx++) {
      const notItem = wordNotListesi[nIdx];
      const noStr = notItem.no || String(nIdx + 1);
      const imgCrop = bolumler?.secCNotes?.find(x => x.no === noStr)?.imgSrc || (nIdx === 0 ? bolumler?.secCNote1 : null);
      const bDisC = { style: BorderStyle.SINGLE, size: 8, color: "000000" };
      const bYokC = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
      const cNoteRows = [];
      cNoteRows.push(new TableRow({ cantSplit: true, children: [new TableCell({
        width: { size: TOPLAM_DXA, type: WidthType.DXA },
        borders: { top: bDisC, bottom: bDisC, left: bDisC, right: bDisC },
        shading: { type: ShadingType.CLEAR, fill: "D4D4D4", color: "auto" },
        margins: { top: 60, bottom: 60, left: 100, right: 100 },
        children: [new Paragraph({ children: [new TextRun({ text: `NCMEC Notu #${noStr} — NCMEC Note #${noStr}`, bold: true, size: 21, font: "Times New Roman", color: "C04000" })], alignment: AlignmentType.CENTER, spacing: { before: 0, after: 0 } })]
      })]}));
      if (notItem.ecdZamanTsi) {
        cNoteRows.push(new TableRow({ cantSplit: true, children: [new TableCell({
          width: { size: TOPLAM_DXA, type: WidthType.DXA },
          borders: { top: bYokC, bottom: bYokC, left: bDisC, right: bDisC },
          margins: { top: 40, bottom: 20, left: TR_KUTU_YATAY_BOSLUK, right: TR_KUTU_YATAY_BOSLUK },
          children: [new Paragraph({ children: [new TextRun({ text: notItem.ecdZamanTsi, bold: true, italic: true, size: 20, font: "Times New Roman" })], spacing: { before: 10, after: 10 } })]
        })]}));
      }
      const noteMetin = notItem.metinTr || "Bu rapor, bildirilen IP adresine istinaden şüpheliye ilişkin olarak Türkiye'nin (kolluk birimlerinin) kullanımına sunulmuştur.";
      const noteParas = noteMetin.split(/\r?\n\r?\n|\\n\\n/).filter(Boolean);
      cNoteRows.push(new TableRow({ children: [new TableCell({
        width: { size: TOPLAM_DXA, type: WidthType.DXA },
        borders: { top: bYokC, bottom: bDisC, left: bDisC, right: bDisC },
        margins: { top: 20, bottom: 60, left: TR_KUTU_YATAY_BOSLUK, right: TR_KUTU_YATAY_BOSLUK },
        children: noteParas.map(p => new Paragraph({
          children: [new TextRun({ text: p, italic: true, size: 20, font: "Times New Roman" })],
          alignment: AlignmentType.JUSTIFIED,
          spacing: { before: 16, after: 16 }
        }))
      })]}));

      const noteTable = new Table({
        width: { size: TOPLAM_DXA, type: WidthType.DXA },
        columnWidths: [TOPLAM_DXA],
        borders: { top: bDisC, bottom: bDisC, left: bDisC, right: bDisC, insideH: bYokC, insideV: bYokC },
        rows: cNoteRows
      });

      await bolumEkle(el, `secCNote-${nIdx}`, `NCMEC NOTU #${noStr} — NCMEC NOTE #${noStr}`, imgCrop, noteTable);
    }
  }

  // 4) Bölüm C Kapanış ve İletişim Bilgileri (Önizleme ile birebir aynı: üstte kalın kapanış cümlesi + altta iç çerçeveli iletişim kutusu)
  if (bolumler?.secCConcludes || bolumler?.sectionC) {
    const secCConclTable = trKutu([
      new Paragraph({
        children: [new TextRun({ text: "Bölüm C burada sona ermektedir.", bold: true, size: 20, font: "Times New Roman" })],
        spacing: { before: 0, after: 80 }
      }),
      icCerveliKutu([
        new Paragraph({
          children: [new TextRun({ text: BOLUM_C_ILETISIM_TR, size: 20, font: "Times New Roman" })],
          alignment: AlignmentType.JUSTIFIED,
          spacing: { before: 0, after: 0 }
        })
      ], "FCFCFC")
    ]);

    await bolumEkle(el, "secCConcludes", "BÖLÜM C KAPANIŞ VE İLETİŞİM BİLGİLERİ — THIS CONCLUDES SECTION C", bolumler?.secCConcludes, secCConclTable);
  }

  // ── 15. Bölüm D: Kolluk Temas Bilgileri (Önizleme ile birebir aynı: dış kutu içinde iç çerçeveli bildirim kutusu + gri şerit + 2 sütunlu tablo) ──
  if (bolumler?.sectionD || veri.sectionD) {
    const bYokD = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
    const dColW = [3500, IC_DXA - 3500]; // [3500, 5695] = 9195 (IC_DXA)
    const kollukListesi = (veri.sectionD?.kolluklar && veri.sectionD.kolluklar.length > 0)
      ? veri.sectionD.kolluklar
      : [{
          kollukAdi: veri.sectionD?.kollukAdi || "Türk Polis Teşkilatı (Turkish National Police)",
          gorevli: veri.sectionD?.gorevli || "ACCESS VPN",
          birim: veri.sectionD?.birim || "Siber Suçlarla Mücadele Daire Başkanlığı",
          sehir: veri.sectionD?.sehir || "Çankaya - Ankara",
          ulke: veri.sectionD?.ulke || "Türkiye",
          telefon: veri.sectionD?.telefon || "",
          epostalar: veri.sectionD?.epostalar || "",
          intikalTarihiTsi: veri.sectionD?.intikalTarihiTsi || ""
        }];

    const dChildren = [
      new Paragraph({
        children: [new TextRun({ text: "Bölüm D: Kolluk Temas Bilgileri", bold: true, size: 23, font: "Times New Roman", color: "C00000" })],
        spacing: { before: 0, after: 80 }
      }),
      icCerveliKutu([
        new Paragraph({
          children: [new TextRun({
            text: kollukListesi.length > 1
              ? "Rapor, aşağıda listelenen Kolluk Kuvvetleri Birimlerinin erişimine sunulmuştur."
              : "Rapor, aşağıda belirtilen Kolluk Kuvvetleri Biriminin erişimine sunulmuştur.",
            bold: true, size: 20, font: "Times New Roman"
          })],
          spacing: { before: 0, after: 0 }
        })
      ], "FCFCFC"),
      new Paragraph({ spacing: { before: 40, after: 40 } })
    ];

    const dAlan = (et, dg) => new TableRow({
      cantSplit: true,
      children: [
        new TableCell({
          width: { size: dColW[0], type: WidthType.DXA },
          borders: { top: bYokD, bottom: bYokD, left: bYokD, right: bYokD },
          margins: { left: 220, right: 60, top: 18, bottom: 18 },
          verticalAlign: VerticalAlign.TOP,
          children: [new Paragraph({ children: [new TextRun({ text: et, bold: true, size: 20, font: "Times New Roman" })], spacing: { before: 0, after: 0 } })]
        }),
        new TableCell({
          width: { size: dColW[1], type: WidthType.DXA },
          borders: { top: bYokD, bottom: bYokD, left: bYokD, right: bYokD },
          margins: { left: 60, right: 0, top: 18, bottom: 18 },
          verticalAlign: VerticalAlign.TOP,
          children: [new Paragraph({ children: [new TextRun({ text: dg, size: 20, font: "Times New Roman" })], spacing: { before: 0, after: 0 } })]
        })
      ]
    });

    for (const kolluk of kollukListesi) {
      dChildren.push(new Table({
        width: { size: IC_DXA, type: WidthType.DXA },
        columnWidths: [IC_DXA],
        borders: { top: bYokD, bottom: bYokD, left: bYokD, right: bYokD, insideH: bYokD, insideV: bYokD },
        rows: [
          new TableRow({
            cantSplit: true,
            children: [
              new TableCell({
                width: { size: IC_DXA, type: WidthType.DXA },
                borders: { top: bYokD, bottom: bYokD, left: bYokD, right: bYokD },
                shading: { type: ShadingType.CLEAR, fill: "D4D4D4", color: "auto" },
                margins: { top: 50, bottom: 50, left: 100, right: 100 },
                children: [new Paragraph({ children: [new TextRun({ text: kolluk.kollukAdi, bold: true, size: 21, font: "Times New Roman", color: "C04000" })], alignment: AlignmentType.CENTER, spacing: { before: 0, after: 0 } })]
              })
            ]
          })
        ]
      }));

      dChildren.push(new Paragraph({
        children: [new TextRun({ text: "Soruşturmacı / İrtibat Birimi (Investigator):", bold: true, size: 20, font: "Times New Roman" })],
        spacing: { before: 60, after: 30 }
      }));

      const kAlanRows = [];
      if (kolluk.gorevli) kAlanRows.push(dAlan("Atanan Görevli (Assigned Officer):", kolluk.gorevli));
      if (kolluk.birim) kAlanRows.push(dAlan("Ünvan / Birim (Title):", kolluk.birim));
      if (kolluk.sehir) kAlanRows.push(dAlan("Şehir / Eyalet (City/State):", kolluk.sehir));
      if (kolluk.ulke) kAlanRows.push(dAlan("Ülke (Country):", kolluk.ulke));
      if (kolluk.telefon) kAlanRows.push(dAlan("Telefon Numarası (Phone Number):", kolluk.telefon));
      if (kolluk.epostalar) kAlanRows.push(dAlan("E-posta Adresi (Email Address):", kolluk.epostalar));

      if (kAlanRows.length > 0) {
        dChildren.push(new Table({
          width: { size: IC_DXA, type: WidthType.DXA },
          columnWidths: dColW,
          borders: { top: bYokD, bottom: bYokD, left: bYokD, right: bYokD, insideH: bYokD, insideV: bYokD },
          rows: kAlanRows
        }));
      }

      if (kolluk.intikalTarihiTsi) {
        dChildren.push(new Paragraph({
          children: [new TextRun({ text: `Erişime Sunulma Tarihi/Saati: ${kolluk.intikalTarihiTsi}`, bold: true, size: 20, font: "Times New Roman" })],
          spacing: { before: 40, after: 60 }
        }));
      }
    }

    dChildren.push(new Paragraph({
      children: [new TextRun({ text: "Bölüm D burada sona ermektedir.", bold: true, size: 20, font: "Times New Roman" })],
      alignment: AlignmentType.CENTER,
      spacing: { before: 80, after: 40 }
    }));
    if (veri.raporNo) {
      dChildren.push(new Paragraph({
        children: [new TextRun({ text: `CyberTipline Raporu ${veri.raporNo} burada sona ermektedir.`, bold: true, size: 20, font: "Times New Roman" })],
        alignment: AlignmentType.CENTER,
        spacing: { before: 20, after: 0 }
      }));
    }

    await bolumEkle(el, "sectionD", "BÖLÜM D: KOLLUK TEMAS BİLGİLERİ — SECTION D: LAW ENFORCEMENT CONTACT INFORMATION", bolumler?.sectionD, trKutu(dChildren));
  }

  // ── 16. Sayfa 4 – Analiz Metni ──
  const sonucBaslikMetin =
    aktifFormat?.sonuc?.mod && aktifFormat.sonuc.mod !== "orijinal" && aktifFormat.sonuc.baslik
      ? sablonMetniDoldur(aktifFormat.sonuc.baslik, veri, kdmBilgi)
      : `${veri.raporNo || "--------"} Numaralı NCMEC Raporu Analizinde;`;
  el.push(merkez(sonucBaslikMetin, true, 28, "CC0000"));
  el.push(new Paragraph({ spacing: { before: 0, after: 120 } }));
  const analizParaGraflari = analizParagraflariOverride || analizMetniOlustur(veri, kdmBilgi);
  for (let i = 0; i < analizParaGraflari.length; i++) {
    const p = analizParaGraflari[i];
    if (typeof p === "string" && p.startsWith("[KARSILASTIRMA_TABLOSU]")) {
      const raw = p.replace("[KARSILASTIRMA_TABLOSU]", "").trim();
      const rawParts = raw.split("|").map(s => s.trim());
      const c1Top = rawParts[0] || "Ekran resmi 1";
      const c2Top = rawParts[1] || "Ekran resmi 2";
      const c1Bot = rawParts[2] || "Emniyet Bilgi sistemleri Resmi";
      const c2Bot = rawParts[3] || "adlı kullanıcı profil resmi";

      const colW = Math.floor(TOPLAM_DXA / 2);
      const bYokD = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
      const tabloKarsilastirma = new Table({
        width: { size: TOPLAM_DXA, type: WidthType.DXA },
        columnWidths: [colW, colW],
        borders: { top: bYokD, bottom: bYokD, left: bYokD, right: bYokD, insideH: bYokD, insideV: bYokD },
        rows: [
          new TableRow({
            children: [
              new TableCell({
                width: { size: colW, type: WidthType.DXA },
                borders: { top: bYokD, bottom: bYokD, left: bYokD, right: bYokD },
                margins: { top: 120, bottom: 40, left: 80, right: 80 },
                children: [
                  new Paragraph({
                    alignment: AlignmentType.CENTER,
                    spacing: { before: 0, after: 40 },
                    children: [new TextRun({ text: c1Top, size: 24, font: "Times New Roman" })]
                  }),
                  new Paragraph({
                    alignment: AlignmentType.CENTER,
                    spacing: { before: 0, after: 60 },
                    children: [new TextRun({ text: c1Bot, size: 24, font: "Times New Roman" })]
                  })
                ]
              }),
              new TableCell({
                width: { size: colW, type: WidthType.DXA },
                borders: { top: bYokD, bottom: bYokD, left: bYokD, right: bYokD },
                margins: { top: 120, bottom: 40, left: 80, right: 80 },
                children: [
                  new Paragraph({
                    alignment: AlignmentType.CENTER,
                    spacing: { before: 0, after: 40 },
                    children: [new TextRun({ text: c2Top, size: 24, font: "Times New Roman" })]
                  }),
                  new Paragraph({
                    alignment: AlignmentType.CENTER,
                    spacing: { before: 0, after: 60 },
                    children: [new TextRun({ text: c2Bot, size: 24, font: "Times New Roman" })]
                  })
                ]
              })
            ]
          })
        ]
      });
      el.push(tabloKarsilastirma);
      el.push(new Paragraph({ spacing: { before: 0, after: 80 } }));
      continue;
    }
    const kirmiziIsaretli = typeof p === "string" && /^\[KIRMIZI\]/i.test(p);
    const temizP = kirmiziIsaretli ? p.replace(/^\[KIRMIZI\]/i, "").trim() : p;
    const parcalar = /\*[^*]+\*/.test(temizP) ? metinBicimParcalari(temizP) : analizParagrafParcalari(temizP);
    const isKirmizi = kirmiziIsaretli || /^Hesaba girişin yapıldığı/i.test(temizP) || (i === 2 && /IP|bilgi talebinde|NAT/i.test(temizP));
    el.push(new Paragraph({
      alignment: AlignmentType.JUSTIFIED,
      spacing: { before: 0, after: 40 },
      indent: { firstLine: 708 },
      children: parcalar.map(seg => new TextRun({
        text: seg.text,
        bold: !!seg.bold,
        italic: !!seg.italic,
        size: 24,
        font: "Times New Roman",
        color: isKirmizi ? "CC0000" : undefined,
      })),
    }));
  }

  // ── 17. İmza Bloğu ──
  el.push(new Paragraph({ spacing: { before: 0, after: 400 } }));
  if (imzaSicil) el.push(new Paragraph({ children: [new TextRun({ text: imzaSicil, size: 22, font: "Times New Roman" })], alignment: AlignmentType.RIGHT, spacing: { before: 0, after: 40 } }));
  el.push(new Paragraph({ children: [new TextRun({ text: imzaUnvan || "Polis Memuru", size: 22, font: "Times New Roman" })], alignment: AlignmentType.RIGHT }));

  const doc = new Document({
    styles: {
      default: {
        document: {
          run: {
            font: "Times New Roman",
            noProof: true
          }
        }
      }
    },
    sections: [{
      properties: {
        page: {
          margin: { top: 1440, bottom: 1440, left: 1440, right: 851 }
        }
      },
      footers: {
        default: new Footer({
          children: [
            new Paragraph({
              alignment: AlignmentType.CENTER,
              children: [
                new TextRun({
                  children: [PageNumber.CURRENT],
                  size: 20,
                  font: "Times New Roman"
                })
              ]
            })
          ]
        })
      },
      children: el
    }]
  });
  return Packer.toBase64String(doc);
}


// ─── PDF görüntüleyici ────────────────────────────────────────────────────────

function PdfGoruntuleyi({ dosya }) {
  const ref = useRef(null);
  const [yukleniyor, setYukleniyor] = useState(false);
  const [toplamSayfa, setToplamSayfa] = useState(0);

  useEffect(() => {
    if (!dosya || !ref.current) return;
    setYukleniyor(true);
    ref.current.innerHTML = "";
    (async () => {
      try {
        const ab = await dosya.arrayBuffer();
        const pdf = await pdfjsLib.getDocument({ data: new Uint8Array(ab), useWorkerFetch: false, isEvalSupported: false, useSystemFonts: true }).promise;
        setToplamSayfa(pdf.numPages);
        for (let i = 1; i <= pdf.numPages; i++) {
          const page = await pdf.getPage(i);
          const vp = page.getViewport({ scale: 1.5 });
          const canvas = document.createElement("canvas");
          canvas.width = vp.width; canvas.height = vp.height;
          canvas.style.width = "100%"; canvas.style.marginBottom = "12px";
          canvas.style.borderRadius = "4px"; canvas.style.boxShadow = "0 2px 8px rgba(0,0,0,0.15)";
          ref.current.appendChild(canvas);
          await page.render({ canvasContext: canvas.getContext("2d"), viewport: vp }).promise;
        }
      } catch (e) {
        if (ref.current) ref.current.innerHTML = `<p style="color:red;padding:16px">PDF okunamadı: ${e.message}</p>`;
      } finally { setYukleniyor(false); }
    })();
  }, [dosya]);

  return (
    <div className="ncmec-pdf-goruntuleyi">
      {yukleniyor && <div className="ncmec-yuklenme"><div className="ncmec-spinner" /><span>PDF yükleniyor...</span></div>}
      <div ref={ref} className="ncmec-pdf-sayfalar" />
      {toplamSayfa > 0 && !yukleniyor && <div className="ncmec-sayfa-bilgi">{toplamSayfa} sayfa</div>}
    </div>
  );
}

// ─── IP Talep Yardımcıları, Word Oluşturucu ve Modal Bileşeni ─────────────────

// Türkiye'deki BTK yetkilendirilmiş GSM, Sabit İnternet (İSS), Fiber, Uydu, STH,
// Veri Merkezi/Hosting ve Akademik ağ operatörlerinin tam lokal veritabanı
const IP_TALEP_OPERATOR_PRESETLER = [
  // ── GSM / Mobil Operatörler & MVNO ──
  { key: "tt_international", kisa: "Türk Telekom International", baslik: "TÜRK TELEKOM İNTERNATİONAL TELEKOMÜNİKASYON A.Ş.", kategori: "Kurumsal / STH / Akademik", eslesme: ["turk telekom international", "türk telekom international", "pantel"] },
  { key: "tt_mobil", kisa: "TT Mobil (Avea / Bimcell / Pttcell)", baslik: "TT MOBİL İLETİŞİM HİZMETLERİ A.Ş.", kategori: "GSM / Mobil", eslesme: ["tt mobil", "avea", "turk telekom mobil", "türk telekom mobil", "bimcell", "pttcell", "teknosacell", "vestelcell", "as15924"] },
  { key: "turk_telekom", kisa: "Türk Telekom (TTNET)", baslik: "TÜRK TELEKOMÜNİKASYON A.Ş.", kategori: "Sabit İnternet / İSS", eslesme: ["türk telekom", "turk telekom", "ttnet", "as9121"] },
  { key: "superonline", kisa: "Superonline (Turkcell Fiber)", baslik: "SUPERONLİNE İLETİŞİM HİZMETLERİ A.Ş.", kategori: "Sabit İnternet / İSS", eslesme: ["superonline", "tellcom", "as34984"] },
  { key: "kktcell", kisa: "KKTCELL (KKTC Turkcell)", baslik: "KUZEY KIBRIS TURKCELL İLETİŞİM LTD.", kategori: "GSM / Mobil", eslesme: ["kktcell", "kuzey kibris turkcell", "kuzey kıbrıs turkcell", "north cyprus turkcell"] },
  { key: "turkcell", kisa: "Turkcell", baslik: "TURKCELL İLETİŞİM HİZMETLERİ A.Ş.", kategori: "GSM / Mobil", eslesme: ["turkcell", "lifecell", "as16135"] },
  { key: "vodafone_net", kisa: "Vodafone Net", baslik: "VODAFONE NET İLETİŞİM HİZMETLERİ A.Ş.", kategori: "Sabit İnternet / İSS", eslesme: ["vodafone net", "vodafonenet", "borusan telekom", "koç.net", "koc.net", "biri", "as12978"] },
  { key: "kktc_telsim", kisa: "KKTC Telsim (Vodafone)", baslik: "VODAFONE MOBİL OPERASYONLARI LTD. (KKTC TELSİM)", kategori: "GSM / Mobil", eslesme: ["kktc telsim", "vodafone mobil operasyonlari"] },
  { key: "vodafone", kisa: "Vodafone", baslik: "VODAFONE TELEKOMÜNİKASYON A.Ş.", kategori: "GSM / Mobil", eslesme: ["vodafone", "telsim", "as15897"] },
  { key: "netgsm", kisa: "Netgsm", baslik: "NETGSM İLETİŞİM VE BİLGİ TEKNOLOJİLERİ A.Ş.", kategori: "GSM / Mobil", eslesme: ["netgsm"] },

  // ── Sabit İnternet / Fiber / Uydu / İSS ──
  { key: "turksat", kisa: "Türksat (Kablonet / UyduNET)", baslik: "TÜRKSAT UYDU HABERLEŞME KABLO TV VE İŞLETME A.Ş.", kategori: "Sabit İnternet / İSS", eslesme: ["türksat", "turksat", "kablonet", "uydunet", "as20978"] },
  { key: "turknet", kisa: "TurkNet", baslik: "TURKNET İLETİŞİM HİZMETLERİ A.Ş.", kategori: "Sabit İnternet / İSS", eslesme: ["turknet", "türknet", "as12735"] },
  { key: "millenicom", kisa: "Millenicom", baslik: "MİLLENİCOM TELEKOMÜNİKASYON HİZMETLERİ A.Ş.", kategori: "Sabit İnternet / İSS", eslesme: ["millenicom", "doping", "as42926"] },
  { key: "netspeed", kisa: "NetSpeed (Bıttcom)", baslik: "BITTCOM BİLİŞİM TEKNOLOJİLERİ LTD. ŞTİ. (NETSPEED)", kategori: "Sabit İnternet / İSS", eslesme: ["netspeed", "bittcom", "bıttcom"] },
  { key: "dsmart_net", kisa: "D-Smart Net (Krea)", baslik: "KREA İÇERİK HİZMETLERİ VE PRODÜKSİYON A.Ş. (D-SMART NET)", kategori: "Sabit İnternet / İSS", eslesme: ["d-smart", "dsmart", "krea icerik", "krea içerik", "dogan tv", "doğan tv"] },
  { key: "comnet", kisa: "Comnet", baslik: "COMNET BİLGİ İLETİŞİM TEKNOLOJİLERİ TİC. A.Ş.", kategori: "Sabit İnternet / İSS", eslesme: ["comnet"] },
  { key: "fixnet", kisa: "FixNet", baslik: "FİXNET TELEKOMÜNİKASYON LTD. ŞTİ.", kategori: "Sabit İnternet / İSS", eslesme: ["fixnet"] },
  { key: "gibirnet", kisa: "GIBIRNet", baslik: "GIBIRNET İLETİŞİM HİZMETLERİ SAN. VE TİC. A.Ş.", kategori: "Sabit İnternet / İSS", eslesme: ["gibirnet", "gıbırnet"] },
  { key: "goknet", kisa: "Göknet", baslik: "GÖKNET İLETİŞİM A.Ş.", kategori: "Sabit İnternet / İSS", eslesme: ["göknet", "goknet"] },
  { key: "soknet", kisa: "ŞokNet (Alfa İletişim)", baslik: "ALFA İLETİŞİM HİZMETLERİ TİC. A.Ş. (ŞOKNET)", kategori: "Sabit İnternet / İSS", eslesme: ["şoknet", "soknet", "alfa iletisim", "alfa iletişim"] },
  { key: "atlantisnet", kisa: "AtlantisNet", baslik: "ATLANTİS İLETİŞİM BİLİŞİM HİZMETLERİ LTD. ŞTİ.", kategori: "Sabit İnternet / İSS", eslesme: ["atlantisnet", "atlantis iletisim", "atlantis iletişim"] },
  { key: "netgalaksi", kisa: "NetGalaksi", baslik: "NETGALAKSİ İLETİŞİM VE BİLİŞİM TEKNOLOJİLERİ TİC. LTD. ŞTİ.", kategori: "Sabit İnternet / İSS", eslesme: ["netgalaksi", "net galaksi"] },
  { key: "oris_telekom", kisa: "Oris Telekom", baslik: "ORİS TELEKOMÜNİKASYON BİLİŞİM HİZMETLERİ LTD. ŞTİ.", kategori: "Sabit İnternet / İSS", eslesme: ["oris telekom", "oristelekom"] },
  { key: "sadenet", kisa: "Sadenet", baslik: "SADENET TELEKOMÜNİKASYON HİZMETLERİ A.Ş.", kategori: "Sabit İnternet / İSS", eslesme: ["sadenet"] },
  { key: "extranet", kisa: "Extranet", baslik: "EXTRANET İLETİŞİM HİZMETLERİ A.Ş.", kategori: "Sabit İnternet / İSS", eslesme: ["extranet"] },
  { key: "netbone", kisa: "Netbone", baslik: "NETBONE TELEKOMÜNİKASYON A.Ş.", kategori: "Sabit İnternet / İSS", eslesme: ["netbone"] },
  { key: "poyraznet", kisa: "PoyrazNet / Poyraz WiFi", baslik: "POYRAZNET İLETİŞİM HİZMETLERİ LTD. ŞTİ.", kategori: "Sabit İnternet / İSS", eslesme: ["poyraznet", "poyraz wifi"] },
  { key: "ruzgarnet", kisa: "RüzgarNet", baslik: "RÜZGARNET TELEKOMÜNİKASYON A.Ş.", kategori: "Sabit İnternet / İSS", eslesme: ["rüzgarnet", "ruzgarnet", "ruzgar net"] },
  { key: "uzaynet", kisa: "Uzaynet (Eser Telekom)", baslik: "ESER TELEKOMÜNİKASYON SANAYİ VE TİCARET A.Ş. (UZAYNET)", kategori: "Sabit İnternet / İSS", eslesme: ["uzaynet", "eser telekom"] },
  { key: "digiturk", kisa: "Digiturk / beIN", baslik: "DİGİTAL PLATFORM TEKNOLOJİ HİZMETLERİ A.Ş. (DİGİTURK)", kategori: "Sabit İnternet / İSS", eslesme: ["digiturk", "digital platform"] },
  { key: "metronet", kisa: "Metronet", baslik: "METRONET İLETİŞİM TEKNOLOJİ A.Ş.", kategori: "Sabit İnternet / İSS", eslesme: ["metronet"] },
  { key: "tbtnet", kisa: "TBTNet", baslik: "TBTNET TELEKOMÜNİKASYON HİZMETLERİ LTD. ŞTİ.", kategori: "Sabit İnternet / İSS", eslesme: ["tbtnet"] },
  { key: "pelicell", kisa: "Pelicell", baslik: "PELİCELL İLETİŞİM HİZMETLERİ A.Ş.", kategori: "Sabit İnternet / İSS", eslesme: ["pelicell"] },
  { key: "netman", kisa: "Netman", baslik: "NETMAN TELEKOMÜNİKASYON HİZMETLERİ LTD. ŞTİ.", kategori: "Sabit İnternet / İSS", eslesme: ["netman"] },
  { key: "hipernet", kisa: "Hipernet", baslik: "HİPERNET TELEKOMÜNİKASYON HİZMETLERİ LTD. ŞTİ.", kategori: "Sabit İnternet / İSS", eslesme: ["hipernet"] },
  { key: "megabit", kisa: "Megabit", baslik: "MEGABİT İLETİŞİM HİZMETLERİ LTD. ŞTİ.", kategori: "Sabit İnternet / İSS", eslesme: ["megabit"] },
  { key: "delta_telekom", kisa: "Delta Telekom", baslik: "DELTA TELEKOMÜNİKASYON HİZMETLERİ A.Ş.", kategori: "Sabit İnternet / İSS", eslesme: ["delta telekom"] },
  { key: "pluscom", kisa: "Pluscom", baslik: "PLUSCOM İLETİŞİM TEKNOLOJİLERİ A.Ş.", kategori: "Sabit İnternet / İSS", eslesme: ["pluscom"] },
  { key: "e_net", kisa: "E-Net Telekom", baslik: "E-NET TELEKOMÜNİKASYON LTD. ŞTİ.", kategori: "Sabit İnternet / İSS", eslesme: ["e-net", "enet telekom"] },
  { key: "kayserinet", kisa: "KayseriNet", baslik: "KAYSERİNET İLETİŞİM HİZMETLERİ LTD. ŞTİ.", kategori: "Sabit İnternet / İSS", eslesme: ["kayserinet"] },
  { key: "anadolunet", kisa: "AnadoluNet", baslik: "ANADOLUNET İLETİŞİM HİZMETLERİ LTD. ŞTİ.", kategori: "Sabit İnternet / İSS", eslesme: ["anadolunet"] },
  { key: "bursanet", kisa: "BursaNet", baslik: "BURSANET İLETİŞİM HİZMETLERİ LTD. ŞTİ.", kategori: "Sabit İnternet / İSS", eslesme: ["bursanet"] },
  { key: "karadeniznet", kisa: "KaradenizNet", baslik: "KARADENİZNET TELEKOMÜNİKASYON LTD. ŞTİ.", kategori: "Sabit İnternet / İSS", eslesme: ["karadeniznet"] },
  { key: "cukurovanet", kisa: "ÇukurovaNet", baslik: "ÇUKUROVANET TELEKOMÜNİKASYON LTD. ŞTİ.", kategori: "Sabit İnternet / İSS", eslesme: ["cukurovanet", "çukurovanet"] },
  { key: "airfiber", kisa: "Airfiber", baslik: "AİRFİBER TELEKOMÜNİKASYON HİZMETLERİ LTD. ŞTİ.", kategori: "Sabit İnternet / İSS", eslesme: ["airfiber"] },

  // ── Kurumsal / STH / VoIP / Akademik Ağ ──
  { key: "isnet", kisa: "İşNet", baslik: "İŞ NET ELEKTRONİK BİLGİ ÜRETİM DAĞITIM TİC. VE İLETİŞİM HİZMETLERİ A.Ş.", kategori: "Kurumsal / STH / Akademik", eslesme: ["isnet", "işnet", "is net", "iş net"] },
  { key: "grid_telekom", kisa: "Grid Telekom", baslik: "GRİD TELEKOMÜNİKASYON HİZMETLERİ A.Ş.", kategori: "Kurumsal / STH / Akademik", eslesme: ["grid telekom", "grid telecom"] },
  { key: "verimor", kisa: "Verimor", baslik: "VERİMOR TELEKOMÜNİKASYON A.Ş.", kategori: "Kurumsal / STH / Akademik", eslesme: ["verimor"] },
  { key: "bulutfon", kisa: "Bulutfon", baslik: "BULUTFON TELEKOMÜNİKASYON A.Ş.", kategori: "Kurumsal / STH / Akademik", eslesme: ["bulutfon"] },
  { key: "kobikom", kisa: "Kobikom", baslik: "KOBİKOM TELEKOMÜNİKASYON A.Ş.", kategori: "Kurumsal / STH / Akademik", eslesme: ["kobikom"] },
  { key: "mutlucell", kisa: "Mutlucell", baslik: "MUTLUCELL İLETİŞİM HİZMETLERİ A.Ş.", kategori: "Kurumsal / STH / Akademik", eslesme: ["mutlucell"] },
  { key: "foniva", kisa: "Foniva", baslik: "FONİVA TELEKOMÜNİKASYON HİZMETLERİ A.Ş.", kategori: "Kurumsal / STH / Akademik", eslesme: ["foniva"] },
  { key: "alotech", kisa: "AloTech", baslik: "ALOTECH İLETİŞİM TEKNOLOJİLERİ A.Ş.", kategori: "Kurumsal / STH / Akademik", eslesme: ["alotech"] },
  { key: "kocsistem", kisa: "KoçSistem", baslik: "KOÇSİSTEM BİLGİ VE İLETİŞİM HİZMETLERİ A.Ş.", kategori: "Kurumsal / STH / Akademik", eslesme: ["kocsistem", "koçsistem"] },
  { key: "sabancidx", kisa: "SabancıDx", baslik: "SABANCI DİJİTAL TEKNOLOJİ HİZMETLERİ A.Ş.", kategori: "Kurumsal / STH / Akademik", eslesme: ["sabancidx", "sabancıdx", "bimsa"] },
  { key: "dogus_telekom", kisa: "Doğuş Telekom", baslik: "DOĞUŞ TELEKOMÜNİKASYON HİZMETLERİ A.Ş.", kategori: "Kurumsal / STH / Akademik", eslesme: ["dogus telekom", "doğuş telekom"] },
  { key: "netas", kisa: "Netaş", baslik: "NETAŞ TELEKOMÜNİKASYON A.Ş.", kategori: "Kurumsal / STH / Akademik", eslesme: ["netas", "netaş"] },
  { key: "ulakbim", kisa: "TÜBİTAK ULAKBİM (ULAKNET)", baslik: "TÜBİTAK ULAKBİM (ULUSAL AKADEMİK AĞ VE BİLGİ MERKEZİ)", kategori: "Kurumsal / STH / Akademik", eslesme: ["ulakbim", "ulaknet", "tubitak", "tübitak"] },

  // ── Veri Merkezi / Hosting / Bulut (Türkiye) ──
  { key: "radore", kisa: "Radore", baslik: "RADORE VERİ MERKEZİ HİZMETLERİ A.Ş.", kategori: "Veri Merkezi / Hosting", eslesme: ["radore"] },
  { key: "dgn", kisa: "DGN Teknoloji", baslik: "DGN TEKNOLOJİ A.Ş.", kategori: "Veri Merkezi / Hosting", eslesme: ["dgn teknoloji", "d.g.n", "dgnteknoloji"] },
  { key: "teknotel", kisa: "Teknotel", baslik: "TEKNOTEL TELEKOMÜNİKASYON SAN. VE TİC. A.Ş.", kategori: "Veri Merkezi / Hosting", eslesme: ["teknotel", "telehouse"] },
  { key: "netinternet", kisa: "Netinternet", baslik: "NETİNTERNET VERİ MERKEZİ TEKNOLOJİLERİ A.Ş.", kategori: "Veri Merkezi / Hosting", eslesme: ["netinternet"] },
  { key: "premierdc", kisa: "PremierDC", baslik: "PREMİERDC VERİ MERKEZİ HİZMETLERİ A.Ş.", kategori: "Veri Merkezi / Hosting", eslesme: ["premierdc", "premier dc"] },
  { key: "pendc", kisa: "PenDC", baslik: "PENDC VERİ MERKEZİ HİZMETLERİ A.Ş.", kategori: "Veri Merkezi / Hosting", eslesme: ["pendc", "pen dc"] },
  { key: "datacasa", kisa: "Datacasa", baslik: "DATACASA VERİ MERKEZİ HİZMETLERİ A.Ş.", kategori: "Veri Merkezi / Hosting", eslesme: ["datacasa"] },
  { key: "equinix_tr", kisa: "Equinix Türkiye", baslik: "EQUİNİX TURKEY VERİ MERKEZİ HİZMETLERİ A.Ş.", kategori: "Veri Merkezi / Hosting", eslesme: ["equinix", "zenium"] },
  { key: "bulutistan", kisa: "Bulutistan", baslik: "BULUTİSTAN BİLİŞİM TEKNOLOJİLERİ A.Ş.", kategori: "Veri Merkezi / Hosting", eslesme: ["bulutistan"] },
  { key: "sadecehosting", kisa: "SadeceHosting / Telecity", baslik: "SADECEHOSTİNG / TELECİTY İNTERNET HİZMETLERİ A.Ş.", kategori: "Veri Merkezi / Hosting", eslesme: ["sadecehosting", "telecity"] },
  { key: "turhost", kisa: "Turhost (Vizyon İletişim)", baslik: "VİZYON İLETİŞİM BİLİŞİM TEKNOLOJİLERİ SAN. TİC. LTD. ŞTİ. (TURHOST)", kategori: "Veri Merkezi / Hosting", eslesme: ["turhost", "vizyon iletisim", "vizyon iletişim"] },
  { key: "natro", kisa: "Natro", baslik: "NATRO BİLİŞİM TİCARET A.Ş.", kategori: "Veri Merkezi / Hosting", eslesme: ["natro"] },
  { key: "veridyen", kisa: "Veridyen", baslik: "VERİDYEN BİLİŞİM TEKNOLOJİLERİ SAN. VE TİC. A.Ş.", kategori: "Veri Merkezi / Hosting", eslesme: ["veridyen"] },
  { key: "isimtescil", kisa: "İsimtescil (FBS)", baslik: "FBS BİLİŞİM ÇÖZÜMLERİ TİC. LTD. ŞTİ. (İSİMTESCİL)", kategori: "Veri Merkezi / Hosting", eslesme: ["isimtescil", "fbs bilisim"] },
  { key: "alastyr", kisa: "Alastyr", baslik: "ALASTYR TELEKOMÜNİKASYON A.Ş.", kategori: "Veri Merkezi / Hosting", eslesme: ["alastyr"] },
  { key: "odeaweb", kisa: "ODEAWEB", baslik: "ODEAWEB BİLİŞİM HİZMETLERİ A.Ş.", kategori: "Veri Merkezi / Hosting", eslesme: ["odeaweb"] },
  { key: "niobeweb", kisa: "Niobeweb", baslik: "NİOBE BİLİŞİM TEKNOLOJİLERİ LTD. ŞTİ.", kategori: "Veri Merkezi / Hosting", eslesme: ["niobeweb", "niobe"] },
  { key: "guzelnet", kisa: "Güzel Hosting", baslik: "GÜZEL HOSTİNG İNTERNET HİZMETLERİ LTD. ŞTİ.", kategori: "Veri Merkezi / Hosting", eslesme: ["guzel hosting", "güzel hosting", "guzel.net"] },
  { key: "ihs_telekom", kisa: "IHS Telekom", baslik: "IHS TELEKOMÜNİKASYON İNTERNET HİZMETLERİ A.Ş.", kategori: "Veri Merkezi / Hosting", eslesme: ["ihs telekom", "ihs.com"] },
  { key: "doruknet", kisa: "DorukNet", baslik: "DORUK İLETİŞİM VE OTOMASYON SAN. VE TİC. A.Ş.", kategori: "Veri Merkezi / Hosting", eslesme: ["doruknet", "doruk iletisim", "doruk iletişim"] },
];

const IP_TALEP_OPERATOR_KATEGORILER = [
  "GSM / Mobil",
  "Sabit İnternet / İSS",
  "Kurumsal / STH / Akademik",
  "Veri Merkezi / Hosting",
  "Özel Eklenenler"
];

function ipTalepOperatorVeritabaniOku() {
  try {
    const ham = s3Storage.getItem(SYNC_ANAHTAR_IP_TALEP_OPERATORLER);
    if (ham) {
      const parsed = JSON.parse(ham);
      if (Array.isArray(parsed) && parsed.length > 0) {
        const mevcutKeyler = new Set(parsed.map(o => o && o.key).filter(Boolean));
        const eksikler = IP_TALEP_OPERATOR_PRESETLER.filter(p => !mevcutKeyler.has(p.key));
        if (eksikler.length > 0) {
          const birlesik = [...parsed, ...eksikler];
          s3Storage.setItem(SYNC_ANAHTAR_IP_TALEP_OPERATORLER, JSON.stringify(birlesik));
          return birlesik;
        }
        return parsed;
      }
    }
  } catch { /* varsayılana düş */ }
  // İlk açılışta S3 SQLite veritabanına tüm Türkiye operatörlerini otomatik yaz
  const baslangic = IP_TALEP_OPERATOR_PRESETLER.map(o => ({ ...o }));
  try {
    s3Storage.setItem(SYNC_ANAHTAR_IP_TALEP_OPERATORLER, JSON.stringify(baslangic));
  } catch { /* yoksay */ }
  return baslangic;
}

function ipTalepOperatorVeritabaniKaydet(liste) {
  const temiz = (liste || []).filter(o => o && o.key && o.kisa && o.baslik);
  try {
    s3Storage.setItem(SYNC_ANAHTAR_IP_TALEP_OPERATORLER, JSON.stringify(temiz));
  } catch { /* yoksay */ }
  return temiz;
}

function ipTalepTrNorm(str) {
  return String(str || "")
    .toLocaleLowerCase("tr-TR")
    .replace(/ı/g, "i")
    .replace(/ğ/g, "g")
    .replace(/ü/g, "u")
    .replace(/ş/g, "s")
    .replace(/ö/g, "o")
    .replace(/ç/g, "c")
    .replace(/\s+/g, " ")
    .trim();
}

function ipTalepPortAyir(rawIp, explicitPort = "") {
  let ip = String(rawIp || "").trim();
  let port = String(explicitPort || "").trim();
  if (!ip) return { ip: "", port };

  // [IPv6]:port
  const v6m = ip.match(/^\[([0-9a-fA-F:]+)\]:(\d+)$/);
  if (v6m) {
    ip = v6m[1];
    if (!port) port = v6m[2];
    return { ip, port };
  }

  // IPv4:port
  const v4m = ip.match(/^(\d{1,3}(?:\.\d{1,3}){3}):(\d+)$/);
  if (v4m) {
    ip = v4m[1];
    if (!port) port = v4m[2];
    return { ip, port };
  }

  return { ip, port };
}

function ipTalepGecerliIpMi(str) {
  const s = String(str || "").trim();
  if (!s) return false;
  if (/^\d{1,3}(?:\.\d{1,3}){3}(?::\d+)?$/.test(s)) return true;
  if (/^\[?[0-9a-fA-F:]{2,}\]?(?::\d+)?$/.test(s) && s.includes(":")) return true;
  return false;
}

function ipTalepTarihSaatAyir(rawStr) {
  if (!rawStr) return { tarih: "", tarihIso: "", saat: "", sortKey: "" };
  let s = String(rawStr).trim();
  if (/\bUTC\b/i.test(s) || (/^\d{4}[-/.]\d{1,2}[-/.]\d{1,2}/.test(s) && !/\bTSİ\b/i.test(s))) {
    s = utcToTsi(s);
  }
  const p2 = (n) => String(n).padStart(2, "0");

  // DD/MM/YYYY HH:mm:ss
  const m1 = s.match(/(\d{1,2})[./-](\d{1,2})[./-](\d{4})(?:[T\s]+(\d{1,2}):(\d{2})(?::(\d{2}))?)?/);
  if (m1) {
    const gun = p2(m1[1]);
    const ay = p2(m1[2]);
    const yil = m1[3];
    const saat = m1[4] ? `${p2(m1[4])}:${m1[5]}${m1[6] ? `:${m1[6]}` : ""}` : "";
    const sortSaat = m1[4] ? `${p2(m1[4])}${m1[5]}${m1[6] || "00"}` : "000000";
    return { tarih: `${gun}/${ay}/${yil}`, tarihIso: `${yil}-${ay}-${gun}`, saat, sortKey: `${yil}${ay}${gun}${sortSaat}` };
  }

  // YYYY-MM-DD HH:mm:ss
  const m2 = s.match(/(\d{4})[./-](\d{1,2})[./-](\d{1,2})(?:[T\s]+(\d{1,2}):(\d{2})(?::(\d{2}))?)?/);
  if (m2) {
    const yil = m2[1];
    const ay = p2(m2[2]);
    const gun = p2(m2[3]);
    const saat = m2[4] ? `${p2(m2[4])}:${m2[5]}${m2[6] ? `:${m2[6]}` : ""}` : "";
    const sortSaat = m2[4] ? `${p2(m2[4])}${m2[5]}${m2[6] || "00"}` : "000000";
    return { tarih: `${gun}/${ay}/${yil}`, tarihIso: `${yil}-${ay}-${gun}`, saat, sortKey: `${yil}${ay}${gun}${sortSaat}` };
  }

  return { tarih: "", tarihIso: "", saat: "", sortKey: "" };
}

function ipTalepIsoGunEkle(isoStr, gunFark) {
  const m = String(isoStr || "").match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return isoStr || "";
  const d = new Date(Date.UTC(+m[1], +m[2] - 1, +m[3] + gunFark));
  const p2 = (n) => String(n).padStart(2, "0");
  return `${d.getUTCFullYear()}-${p2(d.getUTCMonth() + 1)}-${p2(d.getUTCDate())}`;
}

function ipTalepSatirAraliktaMi(r, basIso, bitIso, ayniIpDahil = true) {
  if (!r) return false;
  if (r.manuel) return true;
  if (r.kaynakTip === "dosya") return true;
  if (ayniIpDahil && r.ayniIp) return true;
  if (!basIso && !bitIso) return true;
  const iso = r.tarihIso || ipTalepTarihSaatAyir(r.tarih).tarihIso;
  if (!iso) return false;
  if (basIso && iso < basIso) return false;
  if (bitIso && iso > bitIso) return false;
  return true;
}

const IP_TALEP_ULKE_TR = {
  TR: "Türkiye", US: "ABD", USA: "ABD", GB: "Birleşik Krallık", UK: "Birleşik Krallık",
  FR: "Fransa", DE: "Almanya", NL: "Hollanda", IT: "İtalya", ES: "İspanya",
  SE: "İsveç", CH: "İsviçre", AT: "Avusturya", BE: "Belçika", PL: "Polonya",
  RO: "Romanya", BG: "Bulgaristan", GR: "Yunanistan", CZ: "Çekya", HU: "Macaristan",
  PT: "Portekiz", FI: "Finlandiya", NO: "Norveç", DK: "Danimarka", IE: "İrlanda",
  UA: "Ukrayna", RU: "Rusya", CA: "Kanada", AU: "Avustralya", JP: "Japonya",
  SG: "Singapur", KR: "Güney Kore", HK: "Hong Kong", CN: "Çin", IN: "Hindistan",
  BR: "Brezilya", MX: "Meksika", AE: "Birleşik Arap Emirlikleri", SA: "Suudi Arabistan",
  QA: "Katar", KW: "Kuveyt", IL: "İsrail", EG: "Mısır", AZ: "Azerbaycan",
  GE: "Gürcistan", CY: "Kıbrıs", AL: "Arnavutluk", RS: "Sırbistan", HR: "Hırvatistan",
  BA: "Bosna-Hersek", MK: "Kuzey Makedonya", ME: "Karadağ", XK: "Kosova",
  SK: "Slovakya", SI: "Slovenya", LT: "Litvanya", LV: "Letonya", EE: "Estonya",
  LU: "Lüksemburg", MT: "Malta", IS: "İzlanda", MD: "Moldova", BY: "Belarus",
  KZ: "Kazakistan", UZ: "Özbekistan", TM: "Türkmenistan", KG: "Kırgızistan",
  PK: "Pakistan", IR: "İran", IQ: "Irak", SY: "Suriye", LB: "Lübnan", JO: "Ürdün",
  PH: "Filipinler", BD: "Bangladeş", ID: "Endonezya", MY: "Malezya", TH: "Tayland",
  VN: "Vietnam", TW: "Tayvan", ZA: "Güney Afrika", NG: "Nijerya", MA: "Fas",
  TN: "Tunus", DZ: "Cezayir", LY: "Libya", AR: "Arjantin", CL: "Şili",
  CO: "Kolombiya", NZ: "Yeni Zelanda", SC: "Seyşeller", PA: "Panama",
  VG: "Britanya Virjin Adaları", BZ: "Belize", KY: "Cayman Adaları",
  FRANCE: "Fransa", GERMANY: "Almanya", NETHERLANDS: "Hollanda",
  "UNITED STATES": "ABD", "UNITED KINGDOM": "Birleşik Krallık",
  ITALY: "İtalya", SPAIN: "İspanya", SWEDEN: "İsveç", SWITZERLAND: "İsviçre",
  AUSTRIA: "Avusturya", BELGIUM: "Belçika", POLAND: "Polonya", ROMANIA: "Romanya",
  BULGARIA: "Bulgaristan", GREECE: "Yunanistan", RUSSIA: "Rusya", UKRAINE: "Ukrayna",
  CANADA: "Kanada", AUSTRALIA: "Avustralya", JAPAN: "Japonya", SINGAPORE: "Singapur",
  FINLAND: "Finlandiya", NORWAY: "Norveç", DENMARK: "Danimarka", IRELAND: "İrlanda",
  PORTUGAL: "Portekiz", HUNGARY: "Macaristan", CZECHIA: "Çekya", LUXEMBOURG: "Lüksemburg",
  MOLDOVA: "Moldova", LATVIA: "Letonya", LITHUANIA: "Litvanya", ESTONIA: "Estonya",
  PHILIPPINES: "Filipinler", IRAQ: "Irak", BANGLADESH: "Bangladeş", INDIA: "Hindistan",
  CHINA: "Çin", BRAZIL: "Brezilya", MEXICO: "Meksika", TURKEY: "Türkiye"
};

function ipTalepUlkeAdiTr(ulkeRaw) {
  const s = String(ulkeRaw || "").trim();
  if (!s || s === "—" || s === "-") return "";
  // Örn. "DE (Almanya)" veya "US (ABD)" ise parantez içini al
  const parM = s.match(/\(([^)]+)\)/);
  if (parM && parM[1].trim()) return parM[1].trim();
  const up = s.toUpperCase();
  if (IP_TALEP_ULKE_TR[up]) return IP_TALEP_ULKE_TR[up];
  // Tarayıcının tamamen lokal (çevrimdışı) Intl.DisplayNames desteği
  if (/^[A-Z]{2}$/.test(up) && typeof Intl !== "undefined" && Intl.DisplayNames) {
    try {
      const dn = new Intl.DisplayNames(["tr"], { type: "region" });
      const trAd = dn.of(up);
      if (trAd && trAd.toUpperCase() !== up) return trAd;
    } catch { /* yoksay */ }
  }
  return s;
}

function ipTalepIspTemizle(raw) {
  const s = String(raw || "").trim();
  if (!s || s === "—" || s === "-") return "";
  const parcalar = s.split(/\s*\/\s*/).map(p => p.trim()).filter(Boolean);
  if (parcalar.length === 0) return "";
  // "GTHost / GTHost" gibi tekrarlı ISP/Kuruluş değerlerini tekilleştir, ilk temiz ISP adını al
  const tekil = [];
  for (const p of parcalar) {
    if (!tekil.some(x => x.toLowerCase() === p.toLowerCase())) {
      tekil.push(p);
    }
  }
  return tekil[0] || s;
}

function ipTalepOperatorBul(geo, operatorListesi = null) {
  const raw = String(geo?.isp || geo?.ispKisa || "").trim();
  const ispTemiz = ipTalepIspTemizle(raw);

  // Yurt dışı IP ise lokal Bölüm B Geo-Lookup verisinden "ISP/Ülke" biçiminde oluştur (örn. GThost/Fransa)
  if (geo?.yurtDisi) {
    const ulkeTr = ipTalepUlkeAdiTr(geo.ulke);
    const etiket = [ispTemiz || "Yurt Dışı IP", ulkeTr].filter(Boolean).join("/");
    const slug = `${ispTemiz}_${ulkeTr}`.toLowerCase().replace(/[^a-z0-9çğıöşü]+/gi, "_").replace(/^_|_$/g, "").slice(0, 36) || "yurtdisi";
    return {
      key: `yd_${slug}`,
      kisa: etiket,
      baslik: etiket
    };
  }

  if (!ispTemiz) {
    return { key: "belirsiz", kisa: "Operatör Belirsiz", baslik: "TÜRK TELEKOMÜNİKASYON A.Ş." };
  }

  const dbList = Array.isArray(operatorListesi) && operatorListesi.length > 0
    ? operatorListesi
    : IP_TALEP_OPERATOR_PRESETLER;

  const normRaw = ipTalepTrNorm(raw);
  const normTemiz = ipTalepTrNorm(ispTemiz);
  const normTip = ipTalepTrNorm(geo?.tip || "");
  const isMobil = /hucresel|cellular|mobil|mobile/.test(normTip);
  const isSabit = /sabit|konut|residential|broadband|genisbant/.test(normTip);

  // Geo-Lookup (Şüpheli) Bağlantı Türü + ISP / Kuruluş ayrımı (Mobil vs Sabit İnternet):
  // Örn. "Türk Telekom / Türk Telekom" + "Hücresel / Mobil (Cellular)" -> TT MOBİL İLETİŞİM HİZMETLERİ A.Ş.
  // Örn. "Türk Telekom / Türk Telekom" + "Sabit / Konut İnterneti (Residential)" -> TÜRK TELEKOMÜNİKASYON A.Ş.
  if (isMobil && /turk telekom|ttnet/.test(normRaw) && !/international/.test(normRaw)) {
    const ttMobil = dbList.find(o => o.key === "tt_mobil");
    if (ttMobil) return ttMobil;
  }
  if (isSabit && /vodafone/.test(normRaw) && !/kktc|telsim/.test(normRaw)) {
    const vfNet = dbList.find(o => o.key === "vodafone_net");
    if (vfNet) return vfNet;
  }
  if (isSabit && /turkcell/.test(normRaw) && !/kktcell|kuzey kibris/.test(normRaw)) {
    const sol = dbList.find(o => o.key === "superonline");
    if (sol) return sol;
  }

  // Önce özel eklenen operatörleri, ardından yerleşik Türkiye operatörlerini eşleştir
  const siraliDb = [
    ...dbList.filter(o => o.ozel),
    ...dbList.filter(o => !o.ozel)
  ];

  for (const op of siraliDb) {
    const anahtarlar = Array.isArray(op.eslesme) && op.eslesme.length > 0
      ? op.eslesme
      : [op.kisa, op.baslik];
    for (const kw of anahtarlar) {
      const nkw = ipTalepTrNorm(kw);
      if (nkw && (normRaw.includes(nkw) || normTemiz.includes(nkw))) {
        return op;
      }
    }
  }

  const kisa = ispTemiz.length > 26 ? ispTemiz.slice(0, 26) + "…" : ispTemiz;
  const slug = normTemiz.replace(/[^a-z0-9]+/g, "_").replace(/^_|_$/g, "").slice(0, 28) || "diger";
  return {
    key: `op_${slug}`,
    kisa,
    baslik: ispTemiz.toLocaleUpperCase("tr-TR"),
    dbKayitliDegil: true,
    geoIspHam: ispTemiz
  };
}

// Yüklenen Dosya Bilgileri → Kaynak Bilgileri altında IP varsa onları ve
// Yüklenen Dosya Bilgileri → Kaynak Bilgileri altında IP varsa onları, aynı IP'li şüpheli kayıtlarını
// ve tarih aralığındaki diğer ŞÜPHELİ — SUSPECT IP'lerini toplar. Kaynak Bilgileri'nde IP yoksa boş döner.
function ipTalepKayitlariTopla(veri, operatorListesi = null) {
  const bosSonuc = {
    kayitlar: [],
    tumKayitlar: [],
    kaynakIpSayisi: 0,
    hedefGunler: [],
    minKaynakIso: "",
    maxKaynakIso: "",
    minTumIso: "",
    maxTumIso: "",
    varsayilanBasIso: "",
    varsayilanBitIso: ""
  };
  if (!veri) return bosSonuc;
  const aktifOpDb = Array.isArray(operatorListesi) && operatorListesi.length > 0
    ? operatorListesi
    : ipTalepOperatorVeritabaniOku();

  const satirlar = [];
  const hedefGunSet = new Set();
  const kaynakIpSet = new Set();
  const kaynakIsoSet = new Set();

  const ekleVeyaBirlestir = ({ ip, port, tarih, tarihIso, saat, sortKey, kaynak, kaynakTip, ayniIp, geo }) => {
    if (!ip) return;
    const normIp = ip.toLowerCase();
    const normPort = String(port || "").trim();

    // Aynı IP + Tarih + Saat varsa akıllı birleştirme (port biri boş biri doluysa portu doldur)
    const mevcut = satirlar.find(r =>
      r.ip.toLowerCase() === normIp &&
      r.tarih === tarih &&
      r.saat === saat &&
      (r.port === normPort || !r.port || !normPort)
    );
    if (mevcut) {
      if (!mevcut.port && normPort) mevcut.port = normPort;
      if (kaynak && !mevcut.kaynaklar.includes(kaynak)) mevcut.kaynaklar.push(kaynak);
      if (kaynakTip === "dosya") mevcut.kaynakTip = "dosya";
      if (ayniIp) mevcut.ayniIp = true;
      return;
    }

    const op = ipTalepOperatorBul(geo, aktifOpDb);
    satirlar.push({
      id: `ipt_${satirlar.length + 1}_${normIp}_${normPort}_${tarih}_${saat}`,
      secili: true,
      ip,
      port: normPort,
      tarih,
      tarihIso: tarihIso || "",
      saat,
      sortKey: sortKey || "99999999999999",
      kaynaklar: kaynak ? [kaynak] : [],
      kaynakTip: kaynakTip || "supheli",
      ayniIp: !!ayniIp,
      operatorKey: op.key,
      operatorKisa: op.kisa,
      operatorBaslik: op.baslik,
      yurtDisi: !!geo?.yurtDisi,
      rozetMetin: geo?.rozetMetin || "",
      geoIsp: geo?.isp || "",
      geoTip: geo?.tip || "",
      geoKaynak: geo?.geoKaynak || "",
      dbKayitliDegil: !!op.dbKayitliDegil,
      geoIspHam: op.geoIspHam || "",
    });
  };

  // 1) Yüklenen Dosya Bilgileri -> Kaynak Bilgileri
  let kaynakIpSayisi = 0;
  for (let i = 0; i < (veri.dosyalar || []).length; i++) {
    const d = veri.dosyalar[i];
    for (const kb of (d.kaynakBilgileri || [])) {
      const turIp = /ip/i.test(kb.turTr || kb.tur || "");
      const degerIp = ipTalepGecerliIpMi(kb.deger);
      if (!turIp && !degerIp) continue;
      const { ip, port } = ipTalepPortAyir(kb.deger, kb.port || "");
      if (!ip) continue;
      const { tarih, tarihIso, saat, sortKey } = ipTalepTarihSaatAyir(kb.tarihTsi || kb.tarih || "");
      const geo = ipGeoBilgisiBul(ip, veri.sectionB);
      kaynakIpSayisi += 1;
      kaynakIpSet.add(ip.toLowerCase());
      if (tarih) hedefGunSet.add(tarih);
      if (tarihIso) kaynakIsoSet.add(tarihIso);
      ekleVeyaBirlestir({
        ip,
        port,
        tarih,
        tarihIso,
        saat,
        sortKey,
        kaynak: `Dosya #${i + 1} (${kb.olayTr || "Kaynak Bilgisi"})`,
        kaynakTip: "dosya",
        ayniIp: true,
        geo
      });
    }
  }

  // Kaynak Bilgileri altında IP yoksa ekleme yapma
  if (kaynakIpSayisi === 0) {
    return bosSonuc;
  }

  // 2) ŞÜPHELİ — SUSPECT kısmındaki tüm IP'leri topla (dosya IP'siyle aynı olanlar + tarih aralığındakiler için)
  const supheliListesi = [
    ...(veri.supheliler || []),
    ...(veri.sahislar || []).filter(x => x && x.tur === "suspect" && !(veri.supheliler || []).includes(x))
  ];
  for (let sIdx = 0; sIdx < supheliListesi.length; sIdx++) {
    const sup = supheliListesi[sIdx];
    const ipList = sahisIpListesi(sup, veri.sectionB);
    for (const it of ipList) {
      const { ip, port } = ipTalepPortAyir(it.ip, it.port);
      if (!ip) continue;
      const { tarih, tarihIso, saat, sortKey } = ipTalepTarihSaatAyir(it.tarihTsi || it.zaman || "");
      const geo = it.geo || ipGeoBilgisiBul(ip, veri.sectionB);
      const ayniIp = kaynakIpSet.has(ip.toLowerCase());
      ekleVeyaBirlestir({
        ip,
        port,
        tarih,
        tarihIso,
        saat,
        sortKey,
        kaynak: `Şüpheli${supheliListesi.length > 1 ? ` #${sIdx + 1}` : ""} (${loginTurTr(it.turTr || "IP")})`,
        kaynakTip: "supheli",
        ayniIp,
        geo
      });
    }
  }

  satirlar.sort((a, b) => a.sortKey.localeCompare(b.sortKey));

  const kaynakIsoSirali = Array.from(kaynakIsoSet).sort();
  const minKaynakIso = kaynakIsoSirali[0] || "";
  const maxKaynakIso = kaynakIsoSirali[kaynakIsoSirali.length - 1] || "";

  const tumIsoSirali = Array.from(new Set(satirlar.map(r => r.tarihIso).filter(Boolean))).sort();
  const minTumIso = tumIsoSirali[0] || minKaynakIso;
  const maxTumIso = tumIsoSirali[tumIsoSirali.length - 1] || maxKaynakIso;

  // Varsayılan tarih aralığı:
  // Aynı gün / dosya aralığında başka IP varsa o aralık; yoksa ±7 gün; orada da yoksa tüm şüpheli aralığı
  let varsayilanBasIso = minKaynakIso;
  let varsayilanBitIso = maxKaynakIso;
  const digerIpVarMi = (bas, bit) => satirlar.some(r => !r.ayniIp && ipTalepSatirAraliktaMi(r, bas, bit, false));
  if (minKaynakIso && maxKaynakIso) {
    if (!digerIpVarMi(minKaynakIso, maxKaynakIso)) {
      const bas7 = ipTalepIsoGunEkle(minKaynakIso, -7);
      const bit7 = ipTalepIsoGunEkle(maxKaynakIso, 7);
      if (digerIpVarMi(bas7, bit7)) {
        varsayilanBasIso = bas7;
        varsayilanBitIso = bit7;
      } else if (digerIpVarMi(minTumIso, maxTumIso)) {
        varsayilanBasIso = minTumIso;
        varsayilanBitIso = maxTumIso;
      }
    }
  } else {
    varsayilanBasIso = minTumIso;
    varsayilanBitIso = maxTumIso;
  }

  const kayitlar = satirlar.filter(r => ipTalepSatirAraliktaMi(r, varsayilanBasIso, varsayilanBitIso, true));
  return {
    kayitlar,
    tumKayitlar: satirlar,
    kaynakIpSayisi,
    hedefGunler: Array.from(hedefGunSet),
    minKaynakIso,
    maxKaynakIso,
    minTumIso,
    maxTumIso,
    varsayilanBasIso,
    varsayilanBitIso
  };
}

function ipTalepDosyaAdiTemizle(str) {
  return String(str || "")
    .replace(/[\\/:*?"<>|]+/g, " ")
    .replace(/\s+/g, " ")
    .trim()
    .slice(0, 60);
}

async function ipTalepWordOlustur({ operatorBaslik, ilgiMetni, govdeMetni, satirlar }) {
  const bTek = { style: BorderStyle.SINGLE, size: 4, color: "000000" };
  const hucreBorders = { top: bTek, bottom: bTek, left: bTek, right: bTek };
  const hucreMargin = { top: 60, bottom: 60, left: 100, right: 100 };
  const colWidths = [2600, 2416, 2300, 2300]; // Toplam 9616 twip (~17 cm)

  const baslikSatiri = new TableRow({
    tableHeader: true,
    cantSplit: true,
    children: ["IP NUMARASI", "PORT NUMARASI", "TARİH (TSİ)", "SAAT (TSİ)"].map((txt, idx) =>
      new TableCell({
        width: { size: colWidths[idx], type: WidthType.DXA },
        borders: hucreBorders,
        margins: hucreMargin,
        verticalAlign: VerticalAlign.CENTER,
        children: [
          new Paragraph({
            spacing: { before: 0, after: 0 },
            children: [new TextRun({ text: txt, bold: true, size: 24, font: "Times New Roman", color: "000000" })]
          })
        ]
      })
    )
  });

  const veriSatirlari = (satirlar && satirlar.length > 0 ? satirlar : [{ ip: "", port: "", tarih: "", saat: "" }]).map((row) => {
    const degerler = [
      String(row.ip || "").trim(),
      String(row.port || "").trim(), // Port boşsa tamamen boş kalır
      String(row.tarih || "").trim(),
      String(row.saat || "").trim()
    ];
    return new TableRow({
      cantSplit: true,
      children: degerler.map((val, idx) =>
        new TableCell({
          width: { size: colWidths[idx], type: WidthType.DXA },
          borders: hucreBorders,
          margins: hucreMargin,
          verticalAlign: VerticalAlign.CENTER,
          children: [
            new Paragraph({
              spacing: { before: 0, after: 0 },
              children: [new TextRun({ text: val, size: 24, font: "Times New Roman", color: "000000" })]
            })
          ]
        })
      )
    });
  });

  const tablo = new Table({
    width: { size: 9616, type: WidthType.DXA },
    columnWidths: colWidths,
    layout: TableLayoutType.FIXED,
    borders: hucreBorders,
    rows: [baslikSatiri, ...veriSatirlari]
  });

  const doc = new Document({
    styles: {
      default: {
        document: {
          run: { font: "Times New Roman", size: 24, color: "000000", noProof: true },
          paragraph: { spacing: { line: 276 } }
        }
      }
    },
    sections: [{
      properties: {
        page: {
          margin: { top: 1417, right: 1134, bottom: 1417, left: 1134 }
        }
      },
      children: [
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { before: 0, after: 480 },
          children: [
            new TextRun({
              text: String(operatorBaslik || "TÜRK TELEKOMÜNİKASYON A.Ş.").trim(),
              bold: true,
              size: 24,
              font: "Times New Roman",
              color: "000000"
            })
          ]
        }),
        new Paragraph({
          alignment: AlignmentType.LEFT,
          spacing: { before: 0, after: 480 },
          children: [
            new TextRun({
              text: String(ilgiMetni || "").trim(),
              size: 24,
              font: "Times New Roman",
              color: "000000"
            })
          ]
        }),
        new Paragraph({
          alignment: AlignmentType.BOTH,
          indent: { firstLine: 709 },
          spacing: { before: 0, after: 280, line: 276 },
          children: [
            new TextRun({
              text: String(govdeMetni || "").trim(),
              size: 24,
              font: "Times New Roman",
              color: "000000"
            })
          ]
        }),
        tablo
      ]
    }]
  });

  return Packer.toBase64String(doc);
}

function ipTalepBase64Indir(base64, dosyaAdi) {
  const mime = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
  const a = document.createElement("a");
  a.href = `data:${mime};base64,${base64}`;
  a.download = dosyaAdi.endsWith(".docx") ? dosyaAdi : `${dosyaAdi}.docx`;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
}

function IpTalepModal({ veri, otomatikVeri, operatorDb, onOperatorDbGuncelle, onClose, onBilgi }) {
  const aktifYil = new Date().getFullYear();
  const aktifOpDb = Array.isArray(operatorDb) && operatorDb.length > 0 ? operatorDb : IP_TALEP_OPERATOR_PRESETLER;
  const [savcilikIl, setSavcilikIl] = useState(() => s3Storage.getItem("ncmec_ip_talep_il") || "Tokat");
  const [talimatTarihi, setTalimatTarihi] = useState(`.../..../ ${aktifYil}`);
  const [satirlar, setSatirlar] = useState(() => (otomatikVeri?.tumKayitlar || otomatikVeri?.kayitlar || []).map(r => ({ ...r })));
  const [basTarihIso, setBasTarihIso] = useState(() => otomatikVeri?.varsayilanBasIso || "");
  const [bitTarihIso, setBitTarihIso] = useState(() => otomatikVeri?.varsayilanBitIso || "");
  const [ayniIpHerZaman, setAyniIpHerZaman] = useState(true);
  const [aktifOpFiltre, setAktifOpFiltre] = useState("TUMU");
  const [operatorBaslik, setOperatorBaslik] = useState(() => {
    const ilk = otomatikVeri?.kayitlar?.[0] || otomatikVeri?.tumKayitlar?.[0];
    return ilk?.operatorBaslik || "TÜRK TELEKOMÜNİKASYON A.Ş.";
  });
  const [ozelIlgi, setOzelIlgi] = useState("");
  const [ozelGovde, setOzelGovde] = useState("");
  const [indiriyor, setIndiriyor] = useState(false);
  const [modalBilgi, setModalBilgi] = useState("");
  const [modalHata, setModalHata] = useState("");
  const [opDbPanelAcik, setOpDbPanelAcik] = useState(false);
  const [opDbArama, setOpDbArama] = useState("");
  const [yeniOpKisa, setYeniOpKisa] = useState("");
  const [yeniOpBaslik, setYeniOpBaslik] = useState("");
  const [yeniOpKategori, setYeniOpKategori] = useState("Sabit İnternet / İSS");
  const [yeniOpEslesme, setYeniOpEslesme] = useState("");

  const kategoriliOpDb = useMemo(() => {
    const gruplar = [];
    for (const kat of IP_TALEP_OPERATOR_KATEGORILER) {
      const items = aktifOpDb.filter(o => (o.kategori || "Özel Eklenenler") === kat);
      if (items.length > 0) gruplar.push({ kategori: kat, items });
    }
    const bilinen = new Set(IP_TALEP_OPERATOR_KATEGORILER);
    const diger = aktifOpDb.filter(o => !bilinen.has(o.kategori || "Özel Eklenenler"));
    if (diger.length > 0) gruplar.push({ kategori: "Diğer", items: diger });
    return gruplar;
  }, [aktifOpDb]);

  const filtrelenmisOpDb = useMemo(() => {
    const q = ipTalepTrNorm(opDbArama);
    if (!q) return aktifOpDb;
    return aktifOpDb.filter(o =>
      ipTalepTrNorm(o.kisa).includes(q) ||
      ipTalepTrNorm(o.baslik).includes(q) ||
      ipTalepTrNorm(o.kategori).includes(q) ||
      (o.eslesme || []).some(e => ipTalepTrNorm(e).includes(q))
    );
  }, [aktifOpDb, opDbArama]);

  const yeniOperatorVeritabaninaEkle = () => {
    const kisa = yeniOpKisa.trim();
    const baslik = yeniOpBaslik.trim();
    if (!kisa || !baslik) {
      setModalHata("Yeni operatör eklemek için Kısa Ad ve Resmi Kurum Başlığı zorunludur.");
      return;
    }
    const slug = ipTalepTrNorm(kisa).replace(/[^a-z0-9]+/g, "_").replace(/^_|_$/g, "").slice(0, 32) || `op_${Date.now()}`;
    const key = aktifOpDb.some(o => o.key === slug) ? `${slug}_${Date.now().toString(36).slice(-4)}` : slug;
    const eslesme = yeniOpEslesme
      .split(",")
      .map(x => x.trim())
      .filter(Boolean);
    if (eslesme.length === 0) eslesme.push(kisa);
    const yeniKayit = {
      key,
      kisa,
      baslik,
      kategori: yeniOpKategori || "Özel Eklenenler",
      eslesme,
      ozel: true
    };
    const guncel = [yeniKayit, ...aktifOpDb];
    ipTalepOperatorVeritabaniKaydet(guncel);
    if (onOperatorDbGuncelle) onOperatorDbGuncelle(guncel);
    setYeniOpKisa("");
    setYeniOpBaslik("");
    setYeniOpEslesme("");
    setModalHata("");
    setModalBilgi(`"${kisa}" S3 operatör veritabanına kaydedildi.`);
  };

  const operatorVeritabanindanSil = (key) => {
    const guncel = aktifOpDb.filter(o => o.key !== key);
    ipTalepOperatorVeritabaniKaydet(guncel);
    if (onOperatorDbGuncelle) onOperatorDbGuncelle(guncel);
    setModalBilgi("Operatör kaydı veritabanından silindi.");
  };

  const varsayilanOperatorleriYukle = () => {
    const ozeller = aktifOpDb.filter(o => o.ozel);
    const birlesik = [...ozeller, ...IP_TALEP_OPERATOR_PRESETLER.map(o => ({ ...o }))];
    ipTalepOperatorVeritabaniKaydet(birlesik);
    if (onOperatorDbGuncelle) onOperatorDbGuncelle(birlesik);
    setModalBilgi(`Türkiye'deki tüm yerleşik operatörler (${IP_TALEP_OPERATOR_PRESETLER.length} adet) veritabanına yüklendi.`);
  };

  useEffect(() => {
    const yeni = (otomatikVeri?.tumKayitlar || otomatikVeri?.kayitlar || []).map(r => ({ ...r }));
    setSatirlar(yeni);
    setBasTarihIso(otomatikVeri?.varsayilanBasIso || "");
    setBitTarihIso(otomatikVeri?.varsayilanBitIso || "");
    setAyniIpHerZaman(true);
    setAktifOpFiltre("TUMU");
    const ilkGorunen = otomatikVeri?.kayitlar?.[0] || yeni[0];
    setOperatorBaslik(ilkGorunen?.operatorBaslik || "TÜRK TELEKOMÜNİKASYON A.Ş.");
  }, [otomatikVeri]);

  const varsayilanIlgi = `İlgi    :${savcilikIl || "Tokat"} Cumhuriyet Başsavcılığının ${talimatTarihi || `.../..../ ${aktifYil}`} Tarihli Talimatı.`;
  const varsayilanGovde = `${savcilikIl || "Tokat"} Cumhuriyet Başsavcılığının ilgi sayılı talimatına istinaden aşağıda belirtilen IP/PORT adres/adreslerinin kullanıcısının abone, kimlik ve adres bilgilerinin tespit edilmesi, IP bilgilerinin NAT uygulamasında kullanılan IP adresi arasında bulunması durumunda NAT tablosundaki tüm kullanıcıların abone kimlik ve adres bilgilerinin tespit edilerek ivedilikle ${savcilikIl || "Tokat"} İl Emniyet Müdürlüğü Siber Suçlarla Mücadele Şube Müdürlüğüne bildirilmesini rica ederim`;

  const ilgiMetni = ozelIlgi.trim() ? ozelIlgi : varsayilanIlgi;
  const govdeMetni = ozelGovde.trim() ? ozelGovde : varsayilanGovde;

  // Tarih aralığı + Dosya IP eşleşmesi filtresinden geçen satırlar
  const tarihFiltreliSatirlar = useMemo(() => {
    return satirlar.filter(r => ipTalepSatirAraliktaMi(r, basTarihIso, bitTarihIso, ayniIpHerZaman));
  }, [satirlar, basTarihIso, bitTarihIso, ayniIpHerZaman]);

  const tarihPresetleri = useMemo(() => {
    const minK = otomatikVeri?.minKaynakIso || "";
    const maxK = otomatikVeri?.maxKaynakIso || "";
    const minT = otomatikVeri?.minTumIso || minK;
    const maxT = otomatikVeri?.maxTumIso || maxK;
    const liste = [];
    if (minK && maxK) {
      liste.push({ id: "ayni_gun", etiket: "Aynı Gün", bas: minK, bit: maxK });
      liste.push({ id: "gun_1", etiket: "±1 Gün", bas: ipTalepIsoGunEkle(minK, -1), bit: ipTalepIsoGunEkle(maxK, 1) });
      liste.push({ id: "gun_3", etiket: "±3 Gün", bas: ipTalepIsoGunEkle(minK, -3), bit: ipTalepIsoGunEkle(maxK, 3) });
      liste.push({ id: "gun_7", etiket: "±7 Gün", bas: ipTalepIsoGunEkle(minK, -7), bit: ipTalepIsoGunEkle(maxK, 7) });
      liste.push({ id: "gun_30", etiket: "±30 Gün", bas: ipTalepIsoGunEkle(minK, -30), bit: ipTalepIsoGunEkle(maxK, 30) });
    }
    liste.push({ id: "tumu", etiket: "Tüm Tarihler", bas: minT || "", bit: maxT || "" });
    return liste;
  }, [otomatikVeri]);

  // Satırlardaki benzersiz operatör grupları (aktif tarih aralığına göre)
  const operatorGruplari = useMemo(() => {
    const map = new Map();
    for (const r of tarihFiltreliSatirlar) {
      const k = r.operatorKey || "belirsiz";
      if (!map.has(k)) {
        map.set(k, {
          key: k,
          kisa: r.operatorKisa || "Operatör Belirsiz",
          baslik: r.operatorBaslik || "TÜRK TELEKOMÜNİKASYON A.Ş.",
          toplam: 0,
          secili: 0
        });
      }
      const g = map.get(k);
      g.toplam += 1;
      if (r.secili) g.secili += 1;
    }
    return Array.from(map.values());
  }, [tarihFiltreliSatirlar]);

  const gorunenSatirlar = useMemo(() => {
    if (aktifOpFiltre === "TUMU") return tarihFiltreliSatirlar;
    return tarihFiltreliSatirlar.filter(r => (r.operatorKey || "belirsiz") === aktifOpFiltre);
  }, [tarihFiltreliSatirlar, aktifOpFiltre]);

  const seciliGorunenSatirlar = useMemo(
    () => gorunenSatirlar.filter(r => r.secili && String(r.ip || "").trim()),
    [gorunenSatirlar]
  );

  const seciliOperatorGruplari = useMemo(
    () => operatorGruplari.filter(g => g.secili > 0),
    [operatorGruplari]
  );

  const opFiltreSec = (opKey) => {
    setAktifOpFiltre(opKey);
    if (opKey === "TUMU") {
      const ilkSecili = tarihFiltreliSatirlar.find(r => r.secili) || tarihFiltreliSatirlar[0];
      if (ilkSecili?.operatorBaslik) setOperatorBaslik(ilkSecili.operatorBaslik);
    } else {
      const grp = operatorGruplari.find(g => g.key === opKey);
      if (grp?.baslik) setOperatorBaslik(grp.baslik);
    }
  };

  const satirGuncelle = (id, yama) => {
    setSatirlar(prev => prev.map(r => (r.id === id ? { ...r, ...yama } : r)));
  };

  const satirOperatorDegistir = (id, opKey) => {
    const preset = aktifOpDb.find(o => o.key === opKey);
    if (preset) {
      satirGuncelle(id, { operatorKey: preset.key, operatorKisa: preset.kisa, operatorBaslik: preset.baslik });
    } else {
      satirGuncelle(id, { operatorKey: "belirsiz", operatorKisa: "Operatör Belirsiz", operatorBaslik: operatorBaslik || "TÜRK TELEKOMÜNİKASYON A.Ş." });
    }
  };

  const yeniSatirEkle = () => {
    const varsayilanOp = aktifOpFiltre !== "TUMU"
      ? operatorGruplari.find(g => g.key === aktifOpFiltre)
      : null;
    const yeniId = `ipt_manuel_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`;
    setSatirlar(prev => [
      ...prev,
      {
        id: yeniId,
        secili: true,
        manuel: true,
        ip: "",
        port: "",
        tarih: otomatikVeri?.hedefGunler?.[0] || "",
        tarihIso: otomatikVeri?.minKaynakIso || "",
        saat: "",
        sortKey: "99999999999999",
        kaynaklar: ["Manuel Eklendi"],
        kaynakTip: "manuel",
        ayniIp: false,
        operatorKey: varsayilanOp?.key || "turk_telekom",
        operatorKisa: varsayilanOp?.kisa || "Türk Telekom",
        operatorBaslik: varsayilanOp?.baslik || operatorBaslik || "TÜRK TELEKOMÜNİKASYON A.Ş.",
        yurtDisi: false,
        rozetMetin: ""
      }
    ]);
  };

  const satirSil = (id) => {
    setSatirlar(prev => prev.filter(r => r.id !== id));
  };

  const tumunuSecDegistir = (durum) => {
    const gorunenIds = new Set(gorunenSatirlar.map(r => r.id));
    setSatirlar(prev => prev.map(r => (gorunenIds.has(r.id) ? { ...r, secili: durum } : r)));
  };

  const pdfYenile = () => {
    const yeni = (otomatikVeri?.tumKayitlar || otomatikVeri?.kayitlar || []).map(r => ({ ...r }));
    setSatirlar(yeni);
    setBasTarihIso(otomatikVeri?.varsayilanBasIso || "");
    setBitTarihIso(otomatikVeri?.varsayilanBitIso || "");
    setAyniIpHerZaman(true);
    setAktifOpFiltre("TUMU");
    const ilkGorunen = otomatikVeri?.kayitlar?.[0] || yeni[0];
    setOperatorBaslik(ilkGorunen?.operatorBaslik || "TÜRK TELEKOMÜNİKASYON A.Ş.");
    setOzelIlgi("");
    setOzelGovde("");
    setModalBilgi("PDF'teki Dosya Kaynak Bilgileri, aynı IP eşleşmeleri ve tarih aralığındaki Şüpheli IP kayıtları yenilendi.");
  };

  const tekWordIndir = async (hedefSatirlar = seciliGorunenSatirlar, hedefBaslik = operatorBaslik, opEtiket = "") => {
    if (!hedefSatirlar || hedefSatirlar.length === 0) {
      setModalHata("Word oluşturmak için en az 1 işaretli ve IP adresi dolu satır bulunmalıdır.");
      return;
    }
    setModalHata("");
    setIndiriyor(true);
    try {
      const b64 = await ipTalepWordOlustur({
        operatorBaslik: hedefBaslik,
        ilgiMetni,
        govdeMetni,
        satirlar: hedefSatirlar
      });
      const opAd = ipTalepDosyaAdiTemizle(opEtiket || hedefBaslik);
      const dosyaAdi = `IP TALEP ${veri?.raporNo || ""}${opAd ? ` - ${opAd}` : ""}`.trim() + ".docx";
      ipTalepBase64Indir(b64, dosyaAdi);
      const msg = `"${dosyaAdi}" indirildi (${hedefSatirlar.length} IP).`;
      setModalBilgi(msg);
      if (onBilgi) onBilgi(msg);
    } catch (err) {
      setModalHata(`Word oluşturma hatası: ${err.message}`);
    } finally {
      setIndiriyor(false);
    }
  };

  const operatorlereGoreAyriIndir = async () => {
    if (seciliOperatorGruplari.length === 0) {
      setModalHata("İndirilecek işaretli IP kaydı bulunamadı.");
      return;
    }
    setModalHata("");
    setIndiriyor(true);
    try {
      let indirilen = 0;
      for (const grp of seciliOperatorGruplari) {
        const grpSatirlari = tarihFiltreliSatirlar.filter(r => r.secili && String(r.ip || "").trim() && (r.operatorKey || "belirsiz") === grp.key);
        if (grpSatirlari.length === 0) continue;
        const b64 = await ipTalepWordOlustur({
          operatorBaslik: grp.baslik,
          ilgiMetni,
          govdeMetni,
          satirlar: grpSatirlari
        });
        const opAd = ipTalepDosyaAdiTemizle(grp.kisa || grp.baslik);
        const dosyaAdi = `IP TALEP ${veri?.raporNo || ""} - ${opAd}`.trim() + ".docx";
        ipTalepBase64Indir(b64, dosyaAdi);
        indirilen += 1;
        await new Promise(res => setTimeout(res, 260));
      }
      const msg = `${indirilen} farklı operatör için ayrı ayrı IP Talep Word belgesi indirildi.`;
      setModalBilgi(msg);
      if (onBilgi) onBilgi(msg);
    } catch (err) {
      setModalHata(`Toplu Word indirme hatası: ${err.message}`);
    } finally {
      setIndiriyor(false);
    }
  };

  const panoyaKopyala = async () => {
    if (seciliGorunenSatirlar.length === 0) {
      setModalHata("Kopyalanacak işaretli IP kaydı bulunamadı.");
      return;
    }
    setModalHata("");
    const esc = (t) => String(t || "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
    const htmlRows = seciliGorunenSatirlar.map(r => `
      <tr>
        <td style="border:1px solid #000;padding:4px 8px;">${esc(r.ip)}</td>
        <td style="border:1px solid #000;padding:4px 8px;">${esc(r.port || "")}</td>
        <td style="border:1px solid #000;padding:4px 8px;">${esc(r.tarih)}</td>
        <td style="border:1px solid #000;padding:4px 8px;">${esc(r.saat)}</td>
      </tr>`).join("");
    const html = `
      <div style="font-family:'Times New Roman',serif;font-size:12pt;color:#000;">
        <p style="text-align:center;font-weight:bold;margin:0 0 18pt 0;">${esc(operatorBaslik)}</p>
        <p style="margin:0 0 18pt 0;">${esc(ilgiMetni)}</p>
        <p style="text-align:justify;text-indent:1.25cm;margin:0 0 12pt 0;">${esc(govdeMetni)}</p>
        <table style="width:100%;border-collapse:collapse;font-family:'Times New Roman',serif;font-size:12pt;">
          <thead>
            <tr>
              <th style="border:1px solid #000;padding:4px 8px;text-align:left;">IP NUMARASI</th>
              <th style="border:1px solid #000;padding:4px 8px;text-align:left;">PORT NUMARASI</th>
              <th style="border:1px solid #000;padding:4px 8px;text-align:left;">TARİH (TSİ)</th>
              <th style="border:1px solid #000;padding:4px 8px;text-align:left;">SAAT (TSİ)</th>
            </tr>
          </thead>
          <tbody>${htmlRows}</tbody>
        </table>
      </div>`;
    const plainLines = [
      operatorBaslik,
      "",
      ilgiMetni,
      "",
      `\t${govdeMetni}`,
      "",
      "IP NUMARASI\tPORT NUMARASI\tTARİH (TSİ)\tSAAT (TSİ)",
      ...seciliGorunenSatirlar.map(r => `${r.ip}\t${r.port || ""}\t${r.tarih}\t${r.saat}`)
    ].join("\n");

    try {
      if (navigator.clipboard && window.ClipboardItem) {
        await navigator.clipboard.write([
          new ClipboardItem({
            "text/html": new Blob([html], { type: "text/html" }),
            "text/plain": new Blob([plainLines], { type: "text/plain" })
          })
        ]);
      } else {
        await navigator.clipboard.writeText(plainLines);
      }
      setModalBilgi("IP Talep yazısı ve tablosu biçimi korunarak panoya kopyalandı (Word / UYAP'a doğrudan yapıştırabilirsiniz).");
    } catch {
      try {
        await navigator.clipboard.writeText(plainLines);
        setModalBilgi("IP Talep metni panoya kopyalandı.");
      } catch {
        setModalHata("Panoya kopyalama başarısız oldu.");
      }
    }
  };

  return (
    <div
      style={{
        position: "fixed",
        inset: 0,
        zIndex: 10050,
        background: "rgba(15, 23, 42, 0.72)",
        backdropFilter: "blur(2px)",
        display: "flex",
        alignItems: "center",
        justifyContent: "center",
        padding: 16
      }}
      onClick={(e) => { if (e.target === e.currentTarget) onClose(); }}
    >
      <div
        style={{
          background: "#fff",
          color: "#0f172a",
          borderRadius: 12,
          width: "min(1180px, 96vw)",
          maxHeight: "92vh",
          display: "flex",
          flexDirection: "column",
          boxShadow: "0 20px 50px rgba(0,0,0,0.35)",
          overflow: "hidden"
        }}
      >
        {/* Üst Başlık */}
        <div
          style={{
            display: "flex",
            alignItems: "center",
            justifyContent: "space-between",
            padding: "12px 18px",
            background: "#1e293b",
            color: "#fff",
            gap: 12
          }}
        >
          <div>
            <div style={{ fontSize: 16, fontWeight: 700 }}>
              📡 IP Talep Bölümü — NCMEC Rapor #{veri?.raporNo || "-"}
            </div>
            <div style={{ fontSize: 12, color: "#cbd5e1", marginTop: 2 }}>
              {otomatikVeri?.kaynakIpSayisi > 0
                ? `Yüklenen Dosya Kaynak Bilgileri (${otomatikVeri.kaynakIpSayisi} IP) + Aynı IP'li Şüpheli kayıtları ve seçili tarih aralığındaki diğer Şüpheli IP'leri listelendi (${tarihFiltreliSatirlar.length}/${satirlar.length}).`
                : "Yüklenen Dosya Bilgileri → Kaynak Bilgileri altında IP adresi bulunamadı (otomatik IP eklenmedi)."}
            </div>
          </div>
          <button
            onClick={onClose}
            style={{
              background: "#334155",
              color: "#fff",
              border: "none",
              borderRadius: 6,
              padding: "6px 12px",
              cursor: "pointer",
              fontWeight: 600
            }}
          >
            ✕ Kapat
          </button>
        </div>

        {/* Mesajlar */}
        {modalHata && (
          <div style={{ background: "#fee2e2", color: "#991b1b", padding: "8px 16px", fontSize: 13, borderBottom: "1px solid #fecaca" }}>
            ⚠️ {modalHata}
          </div>
        )}
        {modalBilgi && (
          <div style={{ background: "#dcfce7", color: "#166534", padding: "8px 16px", fontSize: 13, borderBottom: "1px solid #bbf7d0" }}>
            ✅ {modalBilgi}
          </div>
        )}

        {/* İçerik */}
        <div style={{ flex: 1, minHeight: 0, overflowY: "auto", padding: 16, display: "flex", flexDirection: "column", gap: 14 }}>
          {/* Yazı Ayarları */}
          <div style={{ flexShrink: 0, background: "#f8fafc", border: "1px solid #e2e8f0", borderRadius: 8, padding: 12, display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(220px, 1fr))", gap: 10 }}>
            <div style={{ gridColumn: "span 2" }}>
              <label style={{ display: "block", fontSize: 11, fontWeight: 700, color: "#475569", marginBottom: 4 }}>
                Operatör / Kurum Başlığı (Değiştirilebilir)
              </label>
              <div style={{ display: "flex", gap: 6, flexWrap: "wrap" }}>
                <input
                  type="text"
                  value={operatorBaslik}
                  onChange={e => setOperatorBaslik(e.target.value)}
                  style={{ flex: 1, minWidth: 220, padding: "6px 10px", border: "1px solid #cbd5e1", borderRadius: 6, fontSize: 13, fontWeight: 600 }}
                  placeholder="TÜRK TELEKOMÜNİKASYON A.Ş."
                />
                <select
                  value={aktifOpDb.find(o => o.baslik === operatorBaslik)?.key || ""}
                  onChange={e => {
                    const p = aktifOpDb.find(o => o.key === e.target.value);
                    if (p) setOperatorBaslik(p.baslik);
                  }}
                  style={{ padding: "6px 8px", border: "1px solid #cbd5e1", borderRadius: 6, fontSize: 12, background: "#fff", maxWidth: 230 }}
                  title="Veritabanındaki Türkiye operatörlerinden seç"
                >
                  <option value="">TR Operatör Seç ({aktifOpDb.length})...</option>
                  {kategoriliOpDb.map(grp => (
                    <optgroup key={grp.kategori} label={grp.kategori}>
                      {grp.items.map(op => (
                        <option key={op.key} value={op.key}>{op.kisa}</option>
                      ))}
                    </optgroup>
                  ))}
                </select>
                <button
                  type="button"
                  onClick={() => setOpDbPanelAcik(v => !v)}
                  style={{
                    padding: "6px 10px",
                    borderRadius: 6,
                    border: "1px solid #475569",
                    background: opDbPanelAcik ? "#1e293b" : "#fff",
                    color: opDbPanelAcik ? "#fff" : "#1e293b",
                    fontSize: 12,
                    fontWeight: 600,
                    cursor: "pointer"
                  }}
                  title="S3 Veritabanındaki Türkiye operatörlerini görüntüle, ara veya yeni operatör ekle"
                >
                  🗄️ Operatör DB ({aktifOpDb.length})
                </button>
              </div>
            </div>

            <div>
              <label style={{ display: "block", fontSize: 11, fontWeight: 700, color: "#475569", marginBottom: 4 }}>
                İl / Başsavcılık
              </label>
              <input
                type="text"
                value={savcilikIl}
                onChange={e => {
                  setSavcilikIl(e.target.value);
                  s3Storage.setItem("ncmec_ip_talep_il", e.target.value);
                }}
                style={{ width: "100%", padding: "6px 10px", border: "1px solid #cbd5e1", borderRadius: 6, fontSize: 13 }}
                placeholder="Tokat"
              />
            </div>

            <div>
              <label style={{ display: "block", fontSize: 11, fontWeight: 700, color: "#475569", marginBottom: 4 }}>
                Talimat Tarihi (İlgi)
              </label>
              <input
                type="text"
                value={talimatTarihi}
                onChange={e => setTalimatTarihi(e.target.value)}
                style={{ width: "100%", padding: "6px 10px", border: "1px solid #cbd5e1", borderRadius: 6, fontSize: 13 }}
                placeholder={`.../..../ ${aktifYil}`}
              />
            </div>
          </div>

          {/* S3 Türkiye Operatör Veritabanı Paneli */}
          {opDbPanelAcik && (
            <div style={{ flexShrink: 0, background: "#f8fafc", border: "1px solid #94a3b8", borderRadius: 8, padding: 12, display: "flex", flexDirection: "column", gap: 10 }}>
              <div style={{ display: "flex", flexWrap: "wrap", alignItems: "center", justifyContent: "space-between", gap: 8 }}>
                <div style={{ fontSize: 13, fontWeight: 700, color: "#0f172a" }}>
                  🗄️ Türkiye Operatör Veritabanı ({aktifOpDb.length} Operatör — S3 Veritabanında Kayıtlı)
                </div>
                <div style={{ display: "flex", gap: 6, alignItems: "center" }}>
                  <input
                    type="text"
                    value={opDbArama}
                    onChange={e => setOpDbArama(e.target.value)}
                    placeholder="Operatör veya unvan ara..."
                    style={{ padding: "4px 8px", border: "1px solid #cbd5e1", borderRadius: 6, fontSize: 12, width: 210 }}
                  />
                  <button
                    type="button"
                    onClick={varsayilanOperatorleriYukle}
                    style={{ padding: "4px 8px", fontSize: 11, borderRadius: 6, border: "1px solid #cbd5e1", background: "#fff", cursor: "pointer" }}
                    title="Yerleşik tüm Türkiye operatörlerini eksiksiz veritabanına yeniden yükle"
                  >
                    ↺ Varsayılanları Yenile
                  </button>
                </div>
              </div>

              {/* Yeni Operatör Ekleme Formu */}
              <div style={{ display: "grid", gridTemplateColumns: "150px 1fr 165px 175px auto", gap: 6, alignItems: "center", background: "#eff6ff", border: "1px solid #bfdbfe", borderRadius: 6, padding: 8 }}>
                <input
                  type="text"
                  value={yeniOpKisa}
                  onChange={e => setYeniOpKisa(e.target.value)}
                  placeholder="Kısa Ad (ör. XNet)"
                  style={{ padding: "5px 8px", border: "1px solid #cbd5e1", borderRadius: 4, fontSize: 12 }}
                />
                <input
                  type="text"
                  value={yeniOpBaslik}
                  onChange={e => setYeniOpBaslik(e.target.value)}
                  placeholder="Resmi Kurum Başlığı (ör. XNET TELEKOMÜNİKASYON A.Ş.)"
                  style={{ padding: "5px 8px", border: "1px solid #cbd5e1", borderRadius: 4, fontSize: 12 }}
                />
                <select
                  value={yeniOpKategori}
                  onChange={e => setYeniOpKategori(e.target.value)}
                  style={{ padding: "5px 6px", border: "1px solid #cbd5e1", borderRadius: 4, fontSize: 11, background: "#fff" }}
                >
                  {IP_TALEP_OPERATOR_KATEGORILER.map(k => (
                    <option key={k} value={k}>{k}</option>
                  ))}
                </select>
                <input
                  type="text"
                  value={yeniOpEslesme}
                  onChange={e => setYeniOpEslesme(e.target.value)}
                  placeholder="PDF eşleşme (virgülle)"
                  style={{ padding: "5px 8px", border: "1px solid #cbd5e1", borderRadius: 4, fontSize: 11 }}
                  title="PDF Bölüm B'deki ISP alanında geçecek anahtar kelimeler (virgülle ayırın)"
                />
                <button
                  type="button"
                  onClick={yeniOperatorVeritabaninaEkle}
                  style={{ padding: "5px 10px", borderRadius: 4, border: "none", background: "#2563eb", color: "#fff", fontSize: 12, fontWeight: 600, cursor: "pointer", whiteSpace: "nowrap" }}
                >
                  ➕ DB&apos;ye Ekle
                </button>
              </div>

              {/* Operatör Listesi */}
              <div style={{ maxHeight: 200, overflowY: "auto", border: "1px solid #e2e8f0", borderRadius: 6, background: "#fff" }}>
                <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 11 }}>
                  <thead>
                    <tr style={{ background: "#f1f5f9", textAlign: "left", position: "sticky", top: 0 }}>
                      <th style={{ padding: "5px 8px" }}>Kısa Ad</th>
                      <th style={{ padding: "5px 8px" }}>Resmi Başlık</th>
                      <th style={{ padding: "5px 8px" }}>Kategori</th>
                      <th style={{ padding: "5px 8px", width: 110 }}>İşlem</th>
                    </tr>
                  </thead>
                  <tbody>
                    {filtrelenmisOpDb.map(op => (
                      <tr key={op.key} style={{ borderBottom: "1px solid #f1f5f9" }}>
                        <td style={{ padding: "4px 8px", fontWeight: 600 }}>
                          {op.kisa} {op.ozel && <span style={{ color: "#2563eb", fontSize: 10 }}>(Özel)</span>}
                        </td>
                        <td style={{ padding: "4px 8px" }}>{op.baslik}</td>
                        <td style={{ padding: "4px 8px", color: "#64748b" }}>{op.kategori || "-"}</td>
                        <td style={{ padding: "4px 8px", display: "flex", gap: 4 }}>
                          <button
                            type="button"
                            onClick={() => setOperatorBaslik(op.baslik)}
                            style={{ padding: "2px 6px", fontSize: 10, borderRadius: 4, border: "1px solid #059669", background: "#ecfdf5", color: "#065f46", cursor: "pointer" }}
                          >
                            Başlığa Al
                          </button>
                          {op.ozel && (
                            <button
                              type="button"
                              onClick={() => operatorVeritabanindanSil(op.key)}
                              style={{ padding: "2px 5px", fontSize: 10, borderRadius: 4, border: "1px solid #ef4444", background: "#fef2f2", color: "#991b1b", cursor: "pointer" }}
                              title="Özel operatörü sil"
                            >
                              🗑️
                            </button>
                          )}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          )}

          {/* Tarih Aralığı ve Dosya IP Eşleşme Filtresi */}
          {satirlar.length > 0 && (
            <div style={{ flexShrink: 0, display: "flex", flexWrap: "wrap", alignItems: "center", justifyContent: "space-between", gap: 8, background: "#f0f9ff", border: "1px solid #bae6fd", borderRadius: 8, padding: "8px 12px" }}>
              <div style={{ display: "flex", flexWrap: "wrap", alignItems: "center", gap: 6 }}>
                <span style={{ fontSize: 12, fontWeight: 700, color: "#0369a1" }}>📅 Tarih Aralığı:</span>
                <input
                  type="date"
                  value={basTarihIso}
                  onChange={e => setBasTarihIso(e.target.value)}
                  style={{ padding: "3px 6px", border: "1px solid #93c5fd", borderRadius: 5, fontSize: 11, background: "#fff", color: "#0f172a" }}
                  title="Başlangıç tarihi"
                />
                <span style={{ fontSize: 11, color: "#64748b", fontWeight: 600 }}>–</span>
                <input
                  type="date"
                  value={bitTarihIso}
                  onChange={e => setBitTarihIso(e.target.value)}
                  style={{ padding: "3px 6px", border: "1px solid #93c5fd", borderRadius: 5, fontSize: 11, background: "#fff", color: "#0f172a" }}
                  title="Bitiş tarihi"
                />
                <div style={{ display: "inline-flex", flexWrap: "wrap", gap: 4, marginLeft: 4 }}>
                  {tarihPresetleri.map(p => {
                    const aktif = basTarihIso === p.bas && bitTarihIso === p.bit;
                    return (
                      <button
                        key={p.id}
                        type="button"
                        onClick={() => {
                          setBasTarihIso(p.bas);
                          setBitTarihIso(p.bit);
                        }}
                        style={{
                          padding: "3px 8px",
                          borderRadius: 999,
                          border: aktif ? "1.5px solid #0284c7" : "1px solid #cbd5e1",
                          background: aktif ? "#e0f2fe" : "#fff",
                          color: aktif ? "#0369a1" : "#334155",
                          fontSize: 11,
                          fontWeight: aktif ? 700 : 500,
                          cursor: "pointer"
                        }}
                      >
                        {p.etiket}
                      </button>
                    );
                  })}
                </div>
              </div>

              <div style={{ display: "flex", flexWrap: "wrap", alignItems: "center", gap: 10 }}>
                <label style={{ display: "inline-flex", alignItems: "center", gap: 5, fontSize: 11, color: "#0f172a", fontWeight: 600, cursor: "pointer", userSelect: "none" }}>
                  <input
                    type="checkbox"
                    checked={ayniIpHerZaman}
                    onChange={e => setAyniIpHerZaman(e.target.checked)}
                    style={{ cursor: "pointer" }}
                  />
                  🎯 Dosya IP&apos;siyle Aynı Olanları Her Zaman Dahil Et
                </label>
                <span style={{ fontSize: 11, color: "#0369a1", fontWeight: 700, background: "#e0f2fe", padding: "2px 8px", borderRadius: 999 }}>
                  {tarihFiltreliSatirlar.length} / {satirlar.length} IP
                </span>
              </div>
            </div>
          )}

          {/* Operatör Filtreleme ve Ayrı İndirme Çubuğu */}
          <div style={{ flexShrink: 0, display: "flex", flexWrap: "wrap", alignItems: "center", justifyContent: "space-between", gap: 8, background: "#fffbeb", border: "1px solid #fde68a", borderRadius: 8, padding: "8px 12px" }}>
            <div style={{ display: "flex", flexWrap: "wrap", alignItems: "center", gap: 6 }}>
              <span style={{ fontSize: 12, fontWeight: 700, color: "#92400e", marginRight: 4 }}>Operatör Filtresi:</span>
              <button
                onClick={() => opFiltreSec("TUMU")}
                style={{
                  padding: "4px 10px",
                  borderRadius: 999,
                  border: aktifOpFiltre === "TUMU" ? "2px solid #b45309" : "1px solid #cbd5e1",
                  background: aktifOpFiltre === "TUMU" ? "#fef3c7" : "#fff",
                  color: "#0f172a",
                  fontSize: 12,
                  fontWeight: aktifOpFiltre === "TUMU" ? 700 : 500,
                  cursor: "pointer"
                }}
              >
                Tümü ({tarihFiltreliSatirlar.filter(r => r.secili).length}/{tarihFiltreliSatirlar.length})
              </button>
              {operatorGruplari.map(grp => (
                <div key={grp.key} style={{ display: "inline-flex", alignItems: "center", gap: 2 }}>
                  <button
                    onClick={() => opFiltreSec(grp.key)}
                    style={{
                      padding: "4px 10px",
                      borderRadius: grp.secili > 0 ? "999px 0 0 999px" : 999,
                      border: aktifOpFiltre === grp.key ? "2px solid #b45309" : "1px solid #cbd5e1",
                      background: aktifOpFiltre === grp.key ? "#fef3c7" : "#fff",
                      color: "#0f172a",
                      fontSize: 12,
                      fontWeight: aktifOpFiltre === grp.key ? 700 : 500,
                      cursor: "pointer"
                    }}
                    title={`${grp.baslik} kayıtlarını filtrele`}
                  >
                    {grp.kisa} ({grp.secili}/{grp.toplam})
                  </button>
                  {grp.secili > 0 && (
                    <button
                      onClick={() => {
                        const grpRows = tarihFiltreliSatirlar.filter(r => r.secili && String(r.ip || "").trim() && (r.operatorKey || "belirsiz") === grp.key);
                        tekWordIndir(grpRows, grp.baslik, grp.kisa);
                      }}
                      disabled={indiriyor}
                      title={`Sadece ${grp.baslik} için Word indir`}
                      style={{
                        padding: "4px 7px",
                        borderRadius: "0 999px 999px 0",
                        border: "1px solid #059669",
                        background: "#059669",
                        color: "#fff",
                        fontSize: 11,
                        cursor: "pointer"
                      }}
                    >
                      ⬇️
                    </button>
                  )}
                </div>
              ))}
            </div>

            <div style={{ display: "flex", gap: 6, flexWrap: "wrap" }}>
              <button onClick={() => tumunuSecDegistir(true)} style={{ padding: "4px 8px", fontSize: 11, borderRadius: 6, border: "1px solid #cbd5e1", background: "#fff", cursor: "pointer" }}>
                ☑️ Tümünü Seç
              </button>
              <button onClick={() => tumunuSecDegistir(false)} style={{ padding: "4px 8px", fontSize: 11, borderRadius: 6, border: "1px solid #cbd5e1", background: "#fff", cursor: "pointer" }}>
                ⬜ Seçimi Kaldır
              </button>
              <button onClick={yeniSatirEkle} style={{ padding: "4px 8px", fontSize: 11, borderRadius: 6, border: "1px solid #2563eb", background: "#eff6ff", color: "#1d4ed8", fontWeight: 600, cursor: "pointer" }}>
                ➕ Satır Ekle
              </button>
              <button onClick={pdfYenile} style={{ padding: "4px 8px", fontSize: 11, borderRadius: 6, border: "1px solid #cbd5e1", background: "#fff", cursor: "pointer" }}>
                ↺ PDF&apos;ten Yenile
              </button>
            </div>
          </div>

          {/* IP Seçim ve Düzenleme Tablosu */}
          <div style={{ flexShrink: 0, border: "1px solid #cbd5e1", borderRadius: 8, overflowX: "auto" }}>
            {gorunenSatirlar.length === 0 ? (
              <div style={{ padding: 18, textAlign: "center", color: "#64748b", fontSize: 13 }}>
                {otomatikVeri?.kaynakIpSayisi === 0 && satirlar.length === 0
                  ? "Bu PDF raporunda Yüklenen Dosya Bilgileri → Kaynak Bilgileri altında IP adresi bulunmadığı için otomatik kayıt eklenmedi. İsterseniz yukarıdan '➕ Satır Ekle' ile manuel kayıt girebilirsiniz."
                  : "Seçili tarih aralığı veya operatör filtresinde kayıt bulunamadı."}
              </div>
            ) : (
              <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 12 }}>
                <thead>
                  <tr style={{ background: "#f1f5f9", textAlign: "left", borderBottom: "1px solid #cbd5e1" }}>
                    <th style={{ padding: "7px 8px", width: 34 }}>Seç</th>
                    <th style={{ padding: "7px 8px" }}>IP NUMARASI</th>
                    <th style={{ padding: "7px 8px", width: 115 }}>PORT NUMARASI</th>
                    <th style={{ padding: "7px 8px", width: 115 }}>TARİH (TSİ)</th>
                    <th style={{ padding: "7px 8px", width: 105 }}>SAAT (TSİ)</th>
                    <th style={{ padding: "7px 8px", width: 155 }}>Operatör</th>
                    <th style={{ padding: "7px 8px" }}>Kaynak / Bilgi</th>
                    <th style={{ padding: "7px 8px", width: 36 }}></th>
                  </tr>
                </thead>
                <tbody>
                  {gorunenSatirlar.map(r => (
                    <tr key={r.id} style={{ borderBottom: "1px solid #e2e8f0", background: r.secili ? "#fff" : "#f8fafc", opacity: r.secili ? 1 : 0.6 }}>
                      <td style={{ padding: "6px 8px", textAlign: "center" }}>
                        <input
                          type="checkbox"
                          checked={!!r.secili}
                          onChange={e => satirGuncelle(r.id, { secili: e.target.checked })}
                          style={{ cursor: "pointer" }}
                        />
                      </td>
                      <td style={{ padding: "5px 6px" }}>
                        <input
                          type="text"
                          value={r.ip}
                          onChange={e => {
                            const yeniIp = e.target.value;
                            const geo = ipGeoBilgisiBul(yeniIp, veri?.sectionB);
                            if (geo) {
                              const op = ipTalepOperatorBul(geo, aktifOpDb);
                              satirGuncelle(r.id, {
                                ip: yeniIp,
                                operatorKey: op.key,
                                operatorKisa: op.kisa,
                                operatorBaslik: op.baslik,
                                yurtDisi: !!geo.yurtDisi,
                                rozetMetin: geo.rozetMetin || "",
                                geoIsp: geo.isp || "",
                                geoTip: geo.tip || "",
                                geoKaynak: geo.geoKaynak || "",
                                dbKayitliDegil: !!op.dbKayitliDegil,
                                geoIspHam: op.geoIspHam || ""
                              });
                            } else {
                              satirGuncelle(r.id, { ip: yeniIp });
                            }
                          }}
                          style={{ width: "100%", padding: "4px 6px", border: "1px solid #cbd5e1", borderRadius: 4, fontSize: 12, fontFamily: "monospace" }}
                          placeholder="IP Adresi"
                        />
                      </td>
                      <td style={{ padding: "5px 6px" }}>
                        <input
                          type="text"
                          value={r.port}
                          onChange={e => satirGuncelle(r.id, { port: e.target.value })}
                          style={{ width: "100%", padding: "4px 6px", border: "1px solid #cbd5e1", borderRadius: 4, fontSize: 12, fontFamily: "monospace" }}
                          placeholder="(boş)"
                        />
                      </td>
                      <td style={{ padding: "5px 6px" }}>
                        <input
                          type="text"
                          value={r.tarih}
                          onChange={e => {
                            const yeniTarih = e.target.value;
                            const { tarihIso } = ipTalepTarihSaatAyir(yeniTarih);
                            satirGuncelle(r.id, { tarih: yeniTarih, tarihIso });
                          }}
                          style={{ width: "100%", padding: "4px 6px", border: "1px solid #cbd5e1", borderRadius: 4, fontSize: 12 }}
                          placeholder="GG/AA/YYYY"
                        />
                      </td>
                      <td style={{ padding: "5px 6px" }}>
                        <input
                          type="text"
                          value={r.saat}
                          onChange={e => satirGuncelle(r.id, { saat: e.target.value })}
                          style={{ width: "100%", padding: "4px 6px", border: "1px solid #cbd5e1", borderRadius: 4, fontSize: 12 }}
                          placeholder="SS:DD:SN"
                        />
                      </td>
                      <td style={{ padding: "5px 6px" }}>
                        <select
                          value={aktifOpDb.some(o => o.key === r.operatorKey) ? r.operatorKey : (r.operatorKey || "belirsiz")}
                          onChange={e => satirOperatorDegistir(r.id, e.target.value)}
                          style={{ width: "100%", padding: "4px 6px", border: "1px solid #cbd5e1", borderRadius: 4, fontSize: 11, background: "#fff" }}
                        >
                          {kategoriliOpDb.map(grp => (
                            <optgroup key={grp.kategori} label={grp.kategori}>
                              {grp.items.map(op => (
                                <option key={op.key} value={op.key}>{op.kisa}</option>
                              ))}
                            </optgroup>
                          ))}
                          {!aktifOpDb.some(o => o.key === r.operatorKey) && r.operatorKey !== "belirsiz" && (
                            <option value={r.operatorKey}>{r.operatorKisa}</option>
                          )}
                          <option value="belirsiz">Operatör Belirsiz</option>
                        </select>
                      </td>
                      <td style={{ padding: "5px 8px", fontSize: 11, color: "#475569" }}>
                        <div style={{ display: "flex", flexWrap: "wrap", alignItems: "center", gap: 4 }}>
                          {r.kaynakTip === "dosya" && (
                            <span style={{ display: "inline-block", padding: "1px 5px", borderRadius: 4, background: "#e0e7ff", color: "#3730a3", fontWeight: 700, fontSize: 10 }}>
                              📎 Dosya Kaynak IP
                            </span>
                          )}
                          {r.ayniIp && r.kaynakTip !== "dosya" && (
                            <span style={{ display: "inline-block", padding: "1px 5px", borderRadius: 4, background: "#d1fae5", color: "#065f46", fontWeight: 700, fontSize: 10 }}>
                              🎯 Dosya IP Eşleşmesi
                            </span>
                          )}
                          <span>{(r.kaynaklar || []).join(" + ")}</span>
                        </div>
                        {(r.geoIsp || r.rozetMetin) && (
                          <div style={{ marginTop: 2, color: r.yurtDisi ? "#b45309" : "#0369a1", fontWeight: r.yurtDisi ? 700 : 500 }}>
                            {r.geoKaynak ? `${r.geoKaynak}: ` : ""}{r.rozetMetin || r.geoIsp}
                          </div>
                        )}
                        {r.dbKayitliDegil && !r.yurtDisi && r.geoIspHam && (
                          <button
                            type="button"
                            onClick={() => {
                              const yeniKayit = {
                                key: r.operatorKey,
                                kisa: r.operatorKisa,
                                baslik: r.operatorBaslik,
                                kategori: "Özel Eklenenler",
                                eslesme: [r.geoIspHam],
                                ozel: true
                              };
                              const guncel = [yeniKayit, ...aktifOpDb.filter(o => o.key !== yeniKayit.key)];
                              ipTalepOperatorVeritabaniKaydet(guncel);
                              if (onOperatorDbGuncelle) onOperatorDbGuncelle(guncel);
                              satirGuncelle(r.id, { dbKayitliDegil: false });
                              setModalBilgi(`"${r.operatorKisa}" S3 operatör veritabanına kaydedildi.`);
                            }}
                            style={{ marginTop: 3, padding: "1px 6px", fontSize: 10, borderRadius: 4, border: "1px solid #2563eb", background: "#eff6ff", color: "#1d4ed8", cursor: "pointer" }}
                          >
                            ➕ Operatörü DB&apos;ye Kaydet
                          </button>
                        )}
                      </td>
                      <td style={{ padding: "5px 6px", textAlign: "center" }}>
                        <button
                          onClick={() => satirSil(r.id)}
                          title="Satırı sil"
                          style={{ background: "none", border: "none", cursor: "pointer", fontSize: 14 }}
                        >
                          🗑️
                        </button>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            )}
          </div>

          {/* Canlı Belge Önizlemesi (3. Görsel Formatı) */}
          <div style={{ flexShrink: 0 }}>
            <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 6 }}>
              <span style={{ fontSize: 12, fontWeight: 700, color: "#334155" }}>
                📄 Word Belgesi Canlı Önizleme ({seciliGorunenSatirlar.length} işaretli IP)
              </span>
              <span style={{ fontSize: 11, color: "#64748b" }}>
                İlgi ve gövde metnine tıklayıp doğrudan düzenleyebilirsiniz
              </span>
            </div>
            <div
              style={{
                background: "#fff",
                border: "1px solid #94a3b8",
                borderRadius: 6,
                padding: "28px 36px",
                fontFamily: "'Times New Roman', Times, serif",
                fontSize: "12pt",
                lineHeight: 1.35,
                color: "#000",
                boxShadow: "0 2px 10px rgba(0,0,0,0.06)"
              }}
            >
              <div style={{ textAlign: "center", fontWeight: "bold", marginBottom: 24 }}>
                {operatorBaslik || "TÜRK TELEKOMÜNİKASYON A.Ş."}
              </div>

              <div
                contentEditable
                suppressContentEditableWarning
                onBlur={e => setOzelIlgi(e.currentTarget.textContent || "")}
                style={{ marginBottom: 22, whiteSpace: "pre-wrap", outline: "none" }}
                title="Düzenlemek için tıklayın"
              >
                {ilgiMetni}
              </div>

              <div
                contentEditable
                suppressContentEditableWarning
                onBlur={e => setOzelGovde(e.currentTarget.textContent || "")}
                style={{ textAlign: "justify", textIndent: "1.25cm", marginBottom: 16, outline: "none" }}
                title="Düzenlemek için tıklayın"
              >
                {govdeMetni}
              </div>

              <table style={{ width: "100%", borderCollapse: "collapse", tableLayout: "fixed", fontFamily: "'Times New Roman', Times, serif", fontSize: "12pt" }}>
                <thead>
                  <tr>
                    <th style={{ border: "1px solid #000", padding: "5px 8px", textAlign: "left", width: "27%" }}>IP NUMARASI</th>
                    <th style={{ border: "1px solid #000", padding: "5px 8px", textAlign: "left", width: "25%" }}>PORT NUMARASI</th>
                    <th style={{ border: "1px solid #000", padding: "5px 8px", textAlign: "left", width: "24%" }}>TARİH (TSİ)</th>
                    <th style={{ border: "1px solid #000", padding: "5px 8px", textAlign: "left", width: "24%" }}>SAAT (TSİ)</th>
                  </tr>
                </thead>
                <tbody>
                  {seciliGorunenSatirlar.length === 0 ? (
                    <tr>
                      <td style={{ border: "1px solid #000", padding: "8px" }}>&nbsp;</td>
                      <td style={{ border: "1px solid #000", padding: "8px" }}>&nbsp;</td>
                      <td style={{ border: "1px solid #000", padding: "8px" }}>&nbsp;</td>
                      <td style={{ border: "1px solid #000", padding: "8px" }}>&nbsp;</td>
                    </tr>
                  ) : (
                    seciliGorunenSatirlar.map(r => (
                      <tr key={r.id}>
                        <td style={{ border: "1px solid #000", padding: "5px 8px", wordBreak: "break-all" }}>{r.ip}</td>
                        <td style={{ border: "1px solid #000", padding: "5px 8px" }}>{r.port || ""}</td>
                        <td style={{ border: "1px solid #000", padding: "5px 8px" }}>{r.tarih}</td>
                        <td style={{ border: "1px solid #000", padding: "5px 8px" }}>{r.saat}</td>
                      </tr>
                    ))
                  )}
                </tbody>
              </table>
            </div>
          </div>
        </div>

        {/* Alt İşlem Çubuğu */}
        <div
          style={{
            display: "flex",
            flexWrap: "wrap",
            alignItems: "center",
            justifyContent: "space-between",
            gap: 8,
            padding: "12px 18px",
            background: "#f1f5f9",
            borderTop: "1px solid #cbd5e1"
          }}
        >
          <div style={{ fontSize: 12, color: "#475569" }}>
            Gösterilen işaretli kayıt: <strong>{seciliGorunenSatirlar.length}</strong> | Toplam işaretli operatör grubu: <strong>{seciliOperatorGruplari.length}</strong>
          </div>
          <div style={{ display: "flex", flexWrap: "wrap", gap: 8 }}>
            <button
              onClick={panoyaKopyala}
              disabled={seciliGorunenSatirlar.length === 0}
              style={{
                padding: "8px 14px",
                borderRadius: 6,
                border: "none",
                background: "#0284c7",
                color: "#fff",
                fontWeight: 600,
                fontSize: 13,
                cursor: seciliGorunenSatirlar.length === 0 ? "not-allowed" : "pointer",
                opacity: seciliGorunenSatirlar.length === 0 ? 0.5 : 1
              }}
            >
              📋 Word / UYAP İçin Kopyala
            </button>

            {seciliOperatorGruplari.length > 1 && (
              <button
                onClick={operatorlereGoreAyriIndir}
                disabled={indiriyor}
                style={{
                  padding: "8px 14px",
                  borderRadius: 6,
                  border: "none",
                  background: "#7c3aed",
                  color: "#fff",
                  fontWeight: 600,
                  fontSize: 13,
                  cursor: indiriyor ? "wait" : "pointer"
                }}
                title="İşaretli IP'leri operatörlerine göre gruplayıp her operatör için ayrı Word dosyası indirir"
              >
                {indiriyor ? "⏳ İndiriliyor..." : `📦 Operatörlere Göre Ayrı Ayrı Word İndir (${seciliOperatorGruplari.length})`}
              </button>
            )}

            <button
              onClick={() => tekWordIndir()}
              disabled={indiriyor || seciliGorunenSatirlar.length === 0}
              style={{
                padding: "8px 16px",
                borderRadius: 6,
                border: "none",
                background: "#15803d",
                color: "#fff",
                fontWeight: 700,
                fontSize: 13,
                cursor: indiriyor || seciliGorunenSatirlar.length === 0 ? "not-allowed" : "pointer",
                opacity: seciliGorunenSatirlar.length === 0 ? 0.5 : 1
              }}
            >
              {indiriyor ? "⏳ Oluşturuluyor..." : "⬇️ Word İndir"}
            </button>
          </div>
        </div>
      </div>
    </div>
  );
}

// ─── Ana bileşen ──────────────────────────────────────────────────────────────

export default function NcmecRaporAnaliz({ aktarilanPdf = null, onAktarilanPdfIslendi = null } = {}) {
  const [dosya, setDosya] = useState(null);
  const [yukleniyor, setYukleniyor] = useState(false);
  const [hata, setHata] = useState("");
  const [veri, setVeri] = useState(null);
  const [bolumler, setBolumler] = useState(null);
  const [imzaSicil, setImzaSicil] = useState(() => s3Storage.getItem("ncmec_sicil") || "");
  const [imzaUnvan, setImzaUnvan] = useState(() => s3Storage.getItem("ncmec_unvan") || "Polis Memuru");
  const [wordYukleniyor, setWordYukleniyor] = useState(false);
  const [eslMediaMap, setEslMediaMap] = useState({});
  const [sablonDb, setSablonDb] = useState(() => matbuSablonVeritabaniOku());
  const [aktifFormatId, setAktifFormatId] = useState(
    () => s3Storage.getItem(AKTIF_FORMAT_YEREL_ANAHTAR) || matbuSablonVeritabaniOku().varsayilanFormatId || ORIJINAL_FORMAT_ID
  );
  const [sablonModalAcik, setSablonModalAcik] = useState(false);
  const [raporBolumEkleri, setRaporBolumEkleri] = useState({});
  const girisDomRef = useRef(null);
  const buroAmiriMi = useMemo(() => buroAmiriYetkiliMi(), []);

  const aktifFormat = useMemo(
    () => sablonDb.formatlar.find((f) => f.id === aktifFormatId) || sablonDb.formatlar[0],
    [sablonDb, aktifFormatId]
  );

  const aktifFormatDegistir = useCallback((yeniFormatId) => {
    setAktifFormatId(yeniFormatId);
    s3Storage.setItem(AKTIF_FORMAT_YEREL_ANAHTAR, yeniFormatId);
    setAnalizDuzenleme({});
  }, []);

  const bolumEkAnahtari = veri?.raporNo ? `ncmec_bolum_ek_${veri.raporNo}` : null;
  useEffect(() => {
    if (!bolumEkAnahtari) {
      setRaporBolumEkleri({});
      return;
    }
    try {
      const kayitli = JSON.parse(s3Storage.getItem(bolumEkAnahtari) || "{}");
      setRaporBolumEkleri(kayitli && typeof kayitli === "object" ? kayitli : {});
    } catch {
      setRaporBolumEkleri({});
    }
  }, [bolumEkAnahtari]);

  const setRaporBolumEki = useCallback(
    (bolumId, satirlar) => {
      setRaporBolumEkleri((prev) => {
        const yeni = { ...prev };
        if (satirlar === undefined) {
          delete yeni[bolumId];
        } else {
          yeni[bolumId] = satirlar;
        }
        if (bolumEkAnahtari) s3Storage.setItem(bolumEkAnahtari, JSON.stringify(yeni));
        return yeni;
      });
    },
    [bolumEkAnahtari]
  );
  const [kapaliBolumler, setKapaliBolumler] = useState([]);
  const secimAnahtari = veri?.raporNo ? `ncmec_bolum_secim_${veri.raporNo}` : null;
  useEffect(() => {
    if (!secimAnahtari) { setKapaliBolumler([]); return; }
    try {
      const kayitli = JSON.parse(s3Storage.getItem(secimAnahtari) || "[]");
      setKapaliBolumler(Array.isArray(kayitli) ? kayitli : []);
    } catch { setKapaliBolumler([]); }
  }, [secimAnahtari]);
  const kapaliKaydet = useCallback((liste) => {
    setKapaliBolumler(liste);
    if (secimAnahtari) s3Storage.setItem(secimAnahtari, JSON.stringify(liste));
  }, [secimAnahtari]);
  const [analizDuzenleme, setAnalizDuzenleme] = useState({});
  const [kdmBilgi, setKdmBilgi] = useState({
    adSoyad: "",
    tckn: "",
    dogumYeriYili: "",
    mernisAdresi: "",
    videoSuresi: "",
    sayfaSayisi: "6 (altı)",
    fiiliAdSoyad: "",
    fiiliYakinlik: "",
    fiiliDogum: "",
    fiiliTckn: "",
  });
  const kdmAnahtari = veri?.raporNo ? `ncmec_kdm_${veri.raporNo}` : null;
  useEffect(() => {
    const default214491468 = veri?.raporNo === "214491468" ? {
      adSoyad: "Sinan AYÇA",
      tckn: "16520263566",
      dogumYeriYili: "Tokat-1977",
      videoSuresi: "00:01:00",
      sayfaSayisi: "4 (dört)",
      fiiliAdSoyad: "Malik AYÇA",
      fiiliYakinlik: "oğlu",
      fiiliDogum: "Tokat-25/02/2008 (18 yıl 8 ay 16 gün)",
      fiiliTckn: "11135445284",
    } : {};

    const baslangic = {
      adSoyad: "",
      tckn: "",
      dogumYeriYili: "",
      mernisAdresi: "",
      videoSuresi: "",
      sayfaSayisi: veri?.raporNo === "214491468" ? "4 (dört)" : "6 (altı)",
      fiiliAdSoyad: "",
      fiiliYakinlik: "",
      fiiliDogum: "",
      fiiliTckn: "",
      ...default214491468
    };

    if (!kdmAnahtari) {
      setKdmBilgi(baslangic);
      return;
    }
    try {
      const kayitli = JSON.parse(s3Storage.getItem(kdmAnahtari) || "null");
      if (kayitli && typeof kayitli === "object") {
        setKdmBilgi({ ...baslangic, ...kayitli });
      } else {
        setKdmBilgi(baslangic);
      }
    } catch {
      setKdmBilgi(baslangic);
    }
  }, [kdmAnahtari, veri?.raporNo]);
  const kdmGuncelle = useCallback((yama) => {
    setKdmBilgi(prev => {
      const yeni = { ...prev, ...yama };
      if (kdmAnahtari) s3Storage.setItem(kdmAnahtari, JSON.stringify(yeni));
      return yeni;
    });
  }, [kdmAnahtari]);
  const bolumSecimDegeri = useMemo(() => ({
    kapali: new Set(kapaliBolumler),
    toggle: (id) => kapaliKaydet(kapaliBolumler.includes(id) ? kapaliBolumler.filter((x) => x !== id) : [...kapaliBolumler, id]),
    topluGuncelle: (ekle = [], cikar = []) => {
      const cikarSet = new Set(cikar);
      const yeni = Array.from(new Set([...kapaliBolumler.filter((x) => !cikarSet.has(x)), ...ekle]));
      kapaliKaydet(yeni);
    },
    hepsiniSec: () => kapaliKaydet(kapaliBolumler.filter((x) => x.includes(":"))),
    hepsiniTemizle: (idler) => kapaliKaydet(Array.from(new Set([...(idler || []), ...kapaliBolumler]))),
    aktifFormat,
    veri,
    kdmBilgi,
    raporBolumEkleri,
    setRaporBolumEki,
  }), [kapaliBolumler, kapaliKaydet, aktifFormat, veri, kdmBilgi, raporBolumEkleri, setRaporBolumEki]);
  const [arsivTick, setArsivTick] = useState(0);
  const [arsivPanelAcik, setArsivPanelAcik] = useState(false);
  const [ipTalepModalAcik, setIpTalepModalAcik] = useState(false);
  const [operatorDb, setOperatorDb] = useState(() => ipTalepOperatorVeritabaniOku());
  const [arsivArama, setArsivArama] = useState("");
  const [bilgiMesaj, setBilgiMesaj] = useState("");
  const [surukleniyor, setSurukleniyor] = useState(false);
  const [aiMevcut, setAiMevcut] = useState(false);
  const [aiModel, setAiModel] = useState("");
  const [aiCeviriyor, setAiCeviriyor] = useState(false);
  const [aiIlerleme, setAiIlerleme] = useState("");
  const [aiYukleniyor, setAiYukleniyor] = useState(false);
  const aiAktifIstekRef = useRef(0);

  // Yerel Ollama servisi kontrolü
  const aiDurumKontrolEt = useCallback(async (autostart = true) => {
    try {
      const res = await fetch(`/api/ai/status${autostart ? "?autostart=1" : ""}`);
      const data = await res.json();
      if (data.available) {
        setAiMevcut(true);
        setAiModel(data.preferred || data.models?.[0] || "qwen2.5:3b");
        return true;
      } else {
        setAiMevcut(false);
        return false;
      }
    } catch {
      setAiMevcut(false);
      return false;
    }
  }, []);

  useEffect(() => {
    aiDurumKontrolEt(true);
    const interval = setInterval(() => {
      aiDurumKontrolEt(false);
    }, 10000);
    const onFocus = () => aiDurumKontrolEt(false);
    window.addEventListener("focus", onFocus);
    return () => {
      clearInterval(interval);
      window.removeEventListener("focus", onFocus);
    };
  }, [aiDurumKontrolEt]);

  // Başka bir PC'den arşiv, operatör veya matbu şablon veritabanı güncellenince listeyi yenile
  useEffect(() => {
    const h = (e) => {
      if (e.key === ARSIV_ANAHTARI || e.key === null) setArsivTick(t => t + 1);
      if (e.key === SYNC_ANAHTAR_IP_TALEP_OPERATORLER || e.key === null) setOperatorDb(ipTalepOperatorVeritabaniOku());
      if (e.key === SYNC_ANAHTAR_NCMEC_MATBU_SABLONLAR || e.key === null) {
        const guncelDb = matbuSablonVeritabaniOku();
        setSablonDb(guncelDb);
      }
    };
    window.addEventListener("storage", h);
    return () => window.removeEventListener("storage", h);
  }, []);

  const arsiv = useMemo(() => arsivPayloadOku().records, [arsivTick]); // eslint-disable-line react-hooks/exhaustive-deps
  const eslesmeler = useMemo(() => caprazEslesmeleriBul(veri, arsiv), [veri, arsiv]);
  const ipTalepOtomatik = useMemo(() => ipTalepKayitlariTopla(veri, operatorDb), [veri, operatorDb]);
  const zatenKayitli = !!veri && arsiv.some(r => r.raporNo === veri.raporNo);

  const hamOtomatikParagraflar = useMemo(() => (veri ? analizMetniOlustur(veri, kdmBilgi) : []), [veri, kdmBilgi]);
  const otomatikParagraflar = useMemo(
    () => (veri ? formatliSonucMetniOlustur(aktifFormat, hamOtomatikParagraflar, veri, kdmBilgi) : []),
    [veri, hamOtomatikParagraflar, aktifFormat, kdmBilgi]
  );
  const sonParagraflar = useMemo(
    () => otomatikParagraflar.map((p, i) => analizDuzenleme[i] ?? p),
    [otomatikParagraflar, analizDuzenleme]
  );
  const duzenlemeSayisi = Object.keys(analizDuzenleme).length;

  const arsivdeKaydet = () => {
    if (!veri) return;
    try {
      arsivKaydet(veri, dosya?.name);
      setArsivTick(t => t + 1);
      setBilgiMesaj(`Rapor ${veri.raporNo} arşive kaydedildi.`);
    } catch (err) { setHata(err.message); }
  };

  const arsivdenSil = (id) => {
    if (!window.confirm("Bu arşiv kaydı silinsin mi?")) return;
    arsivSil(id);
    setArsivTick(t => t + 1);
  };

  const arsivSonuclari = useMemo(() => {
    const q = arsivArama.trim().toLowerCase();
    if (!q) return arsiv;
    return arsiv.filter(r => JSON.stringify([r.raporNo, r.supheliler, r.magdurlar, r.kimlikler, r.kaydeden]).toLowerCase().includes(q));
  }, [arsiv, arsivArama]);

  const pdfDosyasiIsle = useCallback(async (f) => {
    if (!f) return;
    if (!f.name.toLowerCase().endsWith(".pdf")) { setHata("Lütfen bir PDF dosyası seçin."); return; }
    aiAktifIstekRef.current += 1;
    setDosya(f); setHata(""); setBilgiMesaj(""); setVeri(null); setBolumler(null); setAnalizDuzenleme({}); setEslMediaMap({}); setYukleniyor(true);
    try {
      const [metinSonuc, blmler] = await Promise.all([
        pdfdenMetinCikar(f),
        pdfBolumlerYakala(f),
      ]);
      const metin = typeof metinSonuc === "string" ? metinSonuc : (metinSonuc?.tumMetin || "");
      const tumTablolar = metinSonuc?.tumTablolar || [];
      const parseEdilmis = ncmecPdfParse(metin, tumTablolar);
      if (blmler?.tocItems && blmler.tocItems.length > 0) {
        parseEdilmis.tocMaddeleri = blmler.tocItems;
      }
      setVeri(parseEdilmis);
      setBolumler(blmler);
      // 6. Otomatik Arşiv Eşleştirme ve Kayıt: Rapor açıldığında otomatik olarak arşive ekle/güncelle
      if (parseEdilmis?.raporNo) {
        try {
          arsivKaydet(parseEdilmis, f.name);
          setArsivTick(t => t + 1);
        } catch (arsivErr) {
          console.warn("Otomatik arşiv kaydı yapılamadı:", arsivErr);
        }
      }
      // Otomatik Yerel Sistem Çevirisi kontrolü (Kural bazlı çevrilemeyen standart dışı İngilizce cümleler varsa)
      setTimeout(() => {
        yerelAiIleCevir(null, parseEdilmis, true);
      }, 150);
    } catch (err) { setHata(`PDF işlenirken hata: ${err.message}`); }
    finally { setYukleniyor(false); }
  }, [aiMevcut, aiModel]);

  const dosyaSec = useCallback((e) => {
    const f = e.target.files?.[0];
    if (f) pdfDosyasiIsle(f);
  }, [pdfDosyasiIsle]);

  // NCMEC Toplu PDF Okuma ekranından "Analize Aktar" ile gönderilen raporu otomatik analiz et
  const sonIslenenAktarimTokenRef = useRef(null);
  useEffect(() => {
    const paket = aktarilanPdf || (typeof window !== "undefined" ? window.__ncmecAnalizAktarim : null);
    if (!paket?.file || !paket?.token) return;
    if (sonIslenenAktarimTokenRef.current === paket.token) return;
    sonIslenenAktarimTokenRef.current = paket.token;
    try {
      if (typeof window !== "undefined" && window.__ncmecAnalizAktarim?.token === paket.token) {
        delete window.__ncmecAnalizAktarim;
      }
    } catch {}
    pdfDosyasiIsle(paket.file);
    if (typeof onAktarilanPdfIslendi === "function") {
      onAktarilanPdfIslendi();
    }
  }, [aktarilanPdf, pdfDosyasiIsle, onAktarilanPdfIslendi]);

  const tekMedyaDosyasiIsle = useCallback(async (file, hedefDosyaAdi) => {
    if (!file) return;
    const matchKey = (hedefDosyaAdi || file.name).toLowerCase().trim();
    const isVideo = /\.(mp4|mov|avi|mkv|webm|3gp|m4v|wmv)$/i.test(file.name) || file.type.startsWith("video/");

    setEslMediaMap(prev => ({
      ...prev,
      [matchKey]: { durum: "isleniyor", fileName: file.name, progress: 0 }
    }));

    try {
      if (isVideo) {
        const sonuc = await generateMpcThumbnailSheet(file, (current, total) => {
          setEslMediaMap(prev => ({
            ...prev,
            [matchKey]: { ...(prev[matchKey] || {}), progress: current }
          }));
        });
        sonuc.durum = "hazir";
        setEslMediaMap(prev => ({ ...prev, [matchKey]: sonuc }));
      } else {
        const sonuc = await processImageFile(file);
        sonuc.durum = "hazir";
        setEslMediaMap(prev => ({ ...prev, [matchKey]: sonuc }));
      }
    } catch (err) {
      console.error("Tek medya işleme hatası:", file.name, err);
      setEslMediaMap(prev => ({
        ...prev,
        [matchKey]: { durum: "hata", hata: err.message, fileName: file.name }
      }));
    }
  }, []);

  const cokluMedyaIsle = useCallback(async (files) => {
    if (!files || files.length === 0) return;
    const isVideo = (f) => /\.(mp4|mov|avi|mkv|webm|3gp|m4v|wmv)$/i.test(f.name) || f.type.startsWith("video/");
    const isImage = (f) => /\.(jpg|jpeg|png|gif|webp|bmp|tiff)$/i.test(f.name) || f.type.startsWith("image/");
    const mediaFiles = files.filter(f => isVideo(f) || isImage(f));

    if (mediaFiles.length === 0) return;

    const dosyaListesi = veri?.dosyalar || [];

    for (const mf of mediaFiles) {
      const mfName = mf.name.toLowerCase().trim();
      const mfBase = mfName.replace(/\.[^/.]+$/, "");

      let eslesenDosya = null;
      for (const d of dosyaListesi) {
        const dName = (d.dosyaAdi || "").toLowerCase().trim();
        const dBase = dName.replace(/\.[^/.]+$/, "");
        const dOrij = (d.orijinalDosyaAdi || "").toLowerCase().trim();
        const dOrijBase = dOrij.replace(/\.[^/.]+$/, "");

        if (
          mfName === dName ||
          mfBase === dBase ||
          (dOrij && (mfName === dOrij || mfBase === dOrijBase)) ||
          (dName && (mfName.includes(dName) || dName.includes(mfName)))
        ) {
          eslesenDosya = d;
          break;
        }
      }

      const matchKey = eslesenDosya ? (eslesenDosya.dosyaAdi || "").toLowerCase().trim() : mfName;

      setEslMediaMap(prev => ({
        ...prev,
        [matchKey]: { durum: "isleniyor", fileName: mf.name, progress: 0 }
      }));

      try {
        if (isVideo(mf)) {
          const sonuc = await generateMpcThumbnailSheet(mf, (current, total) => {
            setEslMediaMap(prev => ({
              ...prev,
              [matchKey]: { ...(prev[matchKey] || {}), progress: current }
            }));
          });
          sonuc.durum = "hazir";
          setEslMediaMap(prev => ({ ...prev, [matchKey]: sonuc }));
        } else if (isImage(mf)) {
          const sonuc = await processImageFile(mf);
          sonuc.durum = "hazir";
          setEslMediaMap(prev => ({ ...prev, [matchKey]: sonuc }));
        }
      } catch (err) {
        console.error("Medya işleme hatası:", mf.name, err);
        setEslMediaMap(prev => ({
          ...prev,
          [matchKey]: { durum: "hata", hata: err.message, fileName: mf.name }
        }));
      }
    }
  }, [veri]);

  const medyaKaldir = useCallback((dosyaAnahtari) => {
    setEslMediaMap(prev => {
      const yeni = { ...prev };
      delete yeni[dosyaAnahtari];
      return yeni;
    });
  }, []);

  const klasordenSec = useCallback(async (e) => {
    const files = Array.from(e.target.files || []);
    if (!files || files.length === 0) return;
    const pdfDosya = files.find(f => f.name.toLowerCase().endsWith(".pdf"));
    if (pdfDosya) {
      await pdfDosyasiIsle(pdfDosya);
    }
    setTimeout(() => {
      cokluMedyaIsle(files);
    }, 350);
  }, [pdfDosyasiIsle, cokluMedyaIsle]);

  const medyaKlasorSec = useCallback(async (e) => {
    const files = Array.from(e.target.files || []);
    if (files.length > 0) {
      await cokluMedyaIsle(files);
    }
  }, [cokluMedyaIsle]);

  const muzekkereOzetiKopyala = useCallback(() => {
    if (!veri) return;
    const kapaliSet = new Set(kapaliBolumler || []);
    const satirlar = [];
    satirlar.push(`=== NCMEC CYBERTIPLINE MÜZEKKERE / TALEP ÖZETİ ===`);
    satirlar.push(`Rapor No          : ${veri.raporNo || "-"}`);
    satirlar.push(`Olay Türü         : ${veri.olayTuru || "-"}`);
    satirlar.push(`Raporlayan ESP    : ${veri.espAdi || "-"}${veri.urunAdi ? ` (${veri.urunAdi})` : ""}`);
    if (veri.olay?.tarihSaat) satirlar.push(`Olay Tarihi (TSİ) : ${utcMetniniTsiYap(veri.olay.tarihSaat)}`);
    if (veri.ncmecAlisTarihi) satirlar.push(`NCMEC Alış (TSİ)  : ${utcMetniniTsiYap(veri.ncmecAlisTarihi)}`);
    satirlar.push(``);

    const tumSahislar = [
      ...(veri.supheliler || []).map((k, i) => ({ k, secKey: `supheli_${i}`, etiket: `ŞÜPHELİ #${i + 1}` })),
      ...(veri.magdurlar || []).map((k, i) => ({ k, secKey: `magdur_${i}`, etiket: `MAĞDUR / ÇOCUK #${i + 1}` })),
      ...(veri.sahislar || []).map((k, i) => ({ k, secKey: `sahis_${i}`, etiket: `İLGİLİ ŞAHIS #${i + 1}` })),
    ];

    tumSahislar.forEach(({ k, secKey, etiket }) => {
      if (kapaliSet.has(secKey)) return;
      satirlar.push(`--- ${etiket} ---`);
      if (k.kisiTuru) satirlar.push(`Rol / Statü       : ${k.kisiTuru}`);
      if (k.ad || k.soyad) satirlar.push(`Ad Soyad          : ${[k.ad, k.soyad].filter(Boolean).join(" ")}`);
      if (k.ekranAdi) satirlar.push(`Kullanıcı Adı     : ${k.ekranAdi}`);
      if (k.espKullaniciId) satirlar.push(`ESP Kullanıcı ID  : ${k.espKullaniciId}`);
      if (k.telefon) satirlar.push(`Telefon (GSM)     : ${k.telefon}${k.telefonDogrulandi ? ` (${k.telefonDogrulandi})` : ""}`);
      if (k.eposta) satirlar.push(`E-Posta           : ${k.eposta}${k.epostaDogrulandi ? ` (${k.epostaDogrulandi})` : ""}`);
      if (k.profilUrl && k.profilUrl.length > 0) satirlar.push(`Profil URL        : ${k.profilUrl.join(" , ")}`);

      const ipler = sahisIpListesi(k, veri.sectionB).filter((it) => !kapaliSet.has(`${secKey}:${it.key}`));
      if (ipler.length > 0) {
        satirlar.push(`IP Kayıtları (${ipler.length} adet):`);
        ipler.forEach((it) => {
          const tsi = it.tarihTsi || (it.zaman ? utcMetniniTsiYap(it.zaman) : "Tarih Belirtilmemiş");
          const portStr = it.port ? `:${it.port}` : "";
          const geoStr = it.geo ? ` [${[it.geo.isp, it.geo.sehir, it.geo.ulke].filter(Boolean).join(" / ")}]` : "";
          satirlar.push(`  • ${it.ip}${portStr}  |  ${tsi}  |  ${loginTurTr(it.turTr || it.tur || "IP")}${geoStr}`);
        });
      }
      satirlar.push(``);
    });

    if (veri.dosyalar && veri.dosyalar.length > 0) {
      const aktifDosyalar = veri.dosyalar.filter((_, i) => !kapaliSet.has(`dosya_${i}`));
      if (aktifDosyalar.length > 0) {
        satirlar.push(`--- İNCELENEN MEDYA / DOSYA ÖZETİ (${aktifDosyalar.length} Adet) ---`);
        aktifDosyalar.forEach((d, idx) => {
          const tsi = d.yuklemeZamani ? utcMetniniTsiYap(d.yuklemeZamani) : "-";
          satirlar.push(`  ${idx + 1}. ${d.dosyaAdi || "-"} | MD5: ${d.md5 || "-"} | Yükleme: ${tsi}${d.yuklemeIp ? ` | Yükleme IP: ${d.yuklemeIp}` : ""}`);
        });
        satirlar.push(``);
      }
    }

    const metin = satirlar.join("\n");
    navigator.clipboard.writeText(metin).then(() => {
      setBilgiMesaj("📋 Savcılık / BTK / Operatör Müzekkere Özeti panoya kopyalandı!");
    }).catch(() => {
      setHata("Panoya kopyalama başarısız oldu.");
    });
  }, [veri, kapaliBolumler]);

  const yerelAiIleCevir = async (overrideModel, veriGirdi = null, otomatikMod = false) => {
    const aktifVeri = veriGirdi || veri;
    if (!aktifVeri || aiCeviriyor) return;
    const modelKullan = overrideModel || aiModel || "qwen2.5:3b";

    // Otomatik modda eğer yerel sistem aktif değilse sessizce geç
    if (otomatikMod && !aiMevcut) return;

    try {
      const textsToTranslate = [];
      const tasks = [];

      // Yardımcı: Parantez içi teknik referansları ve linkleri çıkardıktan sonra gerçekten çevrilmemiş İngilizce cümle var mı?
      const parantezVeLinkTemizle = (s) =>
        String(s || "")
          .replace(/https?:\/\/\S+/gi, " ")
          .replace(/www\.\S+/gi, " ")
          .replace(/\S+@\S+\.\S+/g, " ")
          .replace(/@[a-zA-Z0-9_.-]+/g, " ")
          .replace(/\([^)]{1,120}\)/g, " ")
          .replace(/\{[^}]{1,160}\}/g, " ");

      const ingilizceCumleKaldiMi = (s) => {
        const temiz = parantezVeLinkTemizle(s);
        const eslesmeler = temiz.match(
          /\b(the|and|with|this|that|was|were|has|have|been|from|into|based|reported|account|content|uploaded|suspect|victim|minor|person|company|reviewed|because|appears|available|concerning|located|details|apparent|enticement|submitted|sextortion|practice|preserve|whenever|subsequently|immediately|collaborative|servers|multiple|pieces|recent|when|while|means|entire|contents|viewed|employee|contractor|historically|determined|contained|matched|violating|portion|entirety|classifier|signals|statutes|enumerated|violation|generates|provides|shared|original|logged|service|platform|activity|disabled|suspended|banned|terminated)\b/gi
        );
        return Array.isArray(eslesmeler) && eslesmeler.length >= 2;
      };

      const asciiTrKelimeRe =
        /\b(ben|sen|bir|var|yok|ne|bu|da|de|ki|ama|gibi|daha|tamam|tmm|evet|hayir|hayır|lutfen|lütfen|bekle|atsana|yazma|git|gel|lan|amk|aq|bunu|izle|niye|neden|once|önce|selam|slm|merhaba|mrb|nasilsin|naber|nbr|nerdesin|neredesin|nerelisin|kac|yasindasin|foto|fotograf|resim|konusalim|tanisalim|kanka|knk|kardes|askim|canim|tatlim|olur|olmaz|peki|aynen|bence|simdi|sonra|yarin|bugun|guzel|cok|biraz|kimsin|benim|senin|bana|sana|hadi|tesekkur|sagol|valla|harbi|gonder)\b|\w+(?:misin|musun|miyiz|yorum|iyorsun|acak|ecek)\b/i;

      const ingilizceSohbetRe =
        /\b(the|and|with|this|that|what|where|when|why|who|how|you|your|are|was|were|for|from|not|have|has|will|would|can|could|please|send|waiting|honey|scammers|wrote|first|picture|photo|see|let|rip|follow|more|check|out|him|her|yack|yes|no|hello|hey|sorry|thanks|thank|girl|boy|alone|old|name|love|call|open|camera|show)\b/i;

      // 0. Arşivden açılmış eski raporlar dahil tüm çok satırlı alanlara önce 0 ms kurumsal kuralları uygula
      const onIslenmisEkAciklama = aktifVeri.ekBilgiAciklamaTr
        ? additionalAciklamaTr(aktifVeri.ekBilgiAciklamaTr)
        : "";
      const onIslenmisDosyalar = (aktifVeri.dosyalar || []).map((d) =>
        d && d.ekBilgi ? { ...d, ekBilgi: dosyaEkBilgiMetinCevir(d.ekBilgi) } : d
      );
      const onIslenmisNotlar = (aktifVeri.sectionC?.notlar || []).map((n) => ({ ...n }));

      const SAHIS_DIZI_ALANLARI = ["supheliler", "alicilar", "cocukMagdurlar", "bildirenler", "ilgiliSahislar", "sahislar"];
      const sahisAnahtari = (k) =>
        k
          ? `${k.tur || k.rol || ""}|${k.idxInRole ?? ""}|${k.espId || ""}|${k.ekranAdi || ""}|${k.ad || ""}|${k.ipAdresi || ""}|${k.orijinalBaslik || ""}`
          : "";

      const sahisOnIsle = (k) => {
        if (!k) return k;
        const yeniEk = k.ekBilgiler ? ekBilgilerTr(k.ekBilgiler) : k.ekBilgiler;
        return yeniEk !== k.ekBilgiler ? { ...k, ekBilgiler: yeniEk } : { ...k };
      };

      const onIslenmisSahisDizileri = {};
      const tekilSahisHaritasi = new Map();
      SAHIS_DIZI_ALANLARI.forEach((alan) => {
        if (Array.isArray(aktifVeri[alan])) {
          onIslenmisSahisDizileri[alan] = aktifVeri[alan].map((k) => {
            const islenmis = sahisOnIsle(k);
            const key = sahisAnahtari(islenmis);
            if (key && !tekilSahisHaritasi.has(key)) {
              tekilSahisHaritasi.set(key, islenmis);
            }
            return islenmis;
          });
        }
      });

      // Çok paragraflı metinlerde zaten Türkçe olan paragraflara dokunmadan yalnızca İngilizce kalan satırları kuyruğa ekler
      const cokSatirliGorevEkle = (tamMetin, taskMeta) => {
        if (!tamMetin) return;
        const baseLines = String(tamMetin).split("\n");
        const lineTasks = [];
        baseLines.forEach((ln, lineIdx) => {
          const trimmed = ln.trim();
          if (trimmed && ingilizceCumleKaldiMi(trimmed)) {
            lineTasks.push({ lineIdx, kaynak: trimmed });
            textsToTranslate.push(trimmed);
          }
        });
        if (lineTasks.length > 0) {
          tasks.push({ ...taskMeta, isMultiLine: true, baseLines, lineTasks });
        }
      };

      // 1. Mesajlaşmalar (Süslü parantez sistem notlarını deterministik çevir, serbest metni ayır)
      const OnIslenmisMesajlar = (aktifVeri.mesajlasmalar || []).map((m) => {
        const ham = openCloseTr(String(m.icerik || "").trim());
        const braces = (ham.match(/\{[^}]*\}/g) || []).map((b) => openCloseTr(b));
        const textOnly = ham.replace(/\{[^}]*\}/g, "").trim();
        return { ...m, icerik: [textOnly, ...braces].filter(Boolean).join(" "), _textOnly: textOnly, _braces: braces };
      });

      OnIslenmisMesajlar.forEach((m, idx) => {
        const txt = m._textOnly;
        if (!txt) return;
        const linkHaric = txt
          .replace(/https?:\/\/\S+/gi, "")
          .replace(/www\.\S+/gi, "")
          .replace(/\S+@\S+\.\S+/g, "")
          .replace(/@[a-zA-Z0-9_.-]+/g, "")
          .trim();
        if (!linkHaric || !/[a-zA-Z]{2,}/.test(linkHaric)) return;

        const msgHasTr = /[çğıöşüÇĞİÖŞÜ]/.test(linkHaric) || asciiTrKelimeRe.test(linkHaric);
        const msgHasEn = ingilizceSohbetRe.test(linkHaric);
        if (msgHasTr && !msgHasEn) {
          return;
        }
        tasks.push({ type: 'msg', index: idx, braces: m._braces, kaynak: txt });
        textsToTranslate.push(txt);
      });

      // 2. Ürün Adı (Marka/platform özel isimlerini modele gönderme; yalnızca uzun İngilizce açıklama varsa çevir)
      if (
        aktifVeri.urunAdi &&
        !/^(Instagram(?:\s+Direct)?|Facebook(?:\s+Messenger)?|Messenger|WhatsApp|Snapchat|YouTube|Google(?:\s+Photos|\s+Drive|\s+Chat)?|Gmail|Discord|TikTok|Telegram|Twitter|X|Threads|Pinterest|Reddit|Roblox|Twitch|Omegle|Kik|Viber|Skype|Bigo(?:\s+Live)?|Tango|Azar|Yubo)$/i.test(
          aktifVeri.urunAdi.trim()
        ) &&
        ingilizceCumleKaldiMi(aktifVeri.urunAdi)
      ) {
        tasks.push({ type: 'urun', kaynak: aktifVeri.urunAdi });
        textsToTranslate.push(aktifVeri.urunAdi);
      }

      // 2b. Olay Zamanı Açıklaması
      if (aktifVeri.olay?.zamanAciklamasiTr && ingilizceCumleKaldiMi(aktifVeri.olay.zamanAciklamasiTr)) {
        cokSatirliGorevEkle(aktifVeri.olay.zamanAciklamasiTr, { type: 'olayAciklama' });
      }

      // 3. Ek Bilgiler Açıklama Metni (Paragraf bazlı)
      if (onIslenmisEkAciklama && ingilizceCumleKaldiMi(onIslenmisEkAciklama)) {
        cokSatirliGorevEkle(onIslenmisEkAciklama, { type: 'ekAciklama' });
      }

      // 4. ESP / Meta Dosya İnceleme Notu
      if (aktifVeri.espDosyaIncelemeNotu && /reviewed\s+by|company\s+personnel/i.test(aktifVeri.espDosyaIncelemeNotu)) {
        cokSatirliGorevEkle(aktifVeri.espDosyaIncelemeNotu, { type: 'espInceleme' });
      }

      // 5. ESP / Meta Medya Paylaşım Notu
      if (aktifVeri.espMedyaPaylasimNotu && /shared\s+and|original\s+upload/i.test(aktifVeri.espMedyaPaylasimNotu)) {
        cokSatirliGorevEkle(aktifVeri.espMedyaPaylasimNotu, { type: 'espPaylasim' });
      }

      // 6. Section B External Deconfliction & Section C NCMEC Notları (Paragraf bazlı)
      if (
        aktifVeri.sectionB?.externalDeconfliction?.introTr &&
        ingilizceCumleKaldiMi(aktifVeri.sectionB.externalDeconfliction.introTr)
      ) {
        cokSatirliGorevEkle(aktifVeri.sectionB.externalDeconfliction.introTr, { type: 'extDeconfIntro' });
      }

      onIslenmisNotlar.forEach((notObj, idx) => {
        if (notObj.metinTr && ingilizceCumleKaldiMi(notObj.metinTr)) {
          cokSatirliGorevEkle(notObj.metinTr, { type: 'ncmecNotItem', index: idx });
        }
      });

      // 7. Dosya Ek Bilgileri (Paragraf bazlı — Türkçe paragraflar korunur, yalnızca kalan İngilizce satır çevrilir)
      onIslenmisDosyalar.forEach((d, idx) => {
        if (d?.ekBilgi && ingilizceCumleKaldiMi(d.ekBilgi)) {
          cokSatirliGorevEkle(d.ekBilgi, { type: 'dosyaEk', index: idx });
        }
      });

      // 8. Tüm Şahıs Dizileri (supheliler, alicilar, cocukMagdurlar, sahislar vb.) Ek Bilgiler & Profil Biyografisi
      tekilSahisHaritasi.forEach((kisiObj, personKey) => {
        if (kisiObj.ekBilgiler && ingilizceCumleKaldiMi(kisiObj.ekBilgiler)) {
          cokSatirliGorevEkle(kisiObj.ekBilgiler, { type: 'sahisEk', personKey });
        }
        if (kisiObj.profilBio) {
          const bioClean = parantezVeLinkTemizle(kisiObj.profilBio).trim();
          const bioHasTr = /[çğıöşüÇĞİÖŞÜ]/.test(bioClean) || asciiTrKelimeRe.test(bioClean);
          const bioHasEn = ingilizceSohbetRe.test(bioClean) || ingilizceCumleKaldiMi(bioClean);
          if (bioClean && !bioHasTr && bioHasEn) {
            const hamBio = kisiObj.profilBio.trim();
            tasks.push({ type: 'sahisBio', personKey, kaynak: hamBio });
            textsToTranslate.push(hamBio);
          }
        }
      });

      const tabanKuralVerisiOlustur = (kaynakVeri) => {
        const y = {
          ...kaynakVeri,
          ekBilgiAciklamaTr: onIslenmisEkAciklama || kaynakVeri.ekBilgiAciklamaTr,
          dosyalar: onIslenmisDosyalar.map((d) => ({ ...d })),
          mesajlasmalar: OnIslenmisMesajlar.map(({ _textOnly, _braces, ...rest }) => rest),
        };
        if (kaynakVeri.sectionC) {
          y.sectionC = {
            ...kaynakVeri.sectionC,
            notlar: onIslenmisNotlar.map((n) => ({ ...n })),
          };
        }
        SAHIS_DIZI_ALANLARI.forEach((alan) => {
          if (Array.isArray(onIslenmisSahisDizileri[alan])) {
            y[alan] = onIslenmisSahisDizileri[alan].map((k) => ({ ...k }));
          }
        });
        return y;
      };

      if (textsToTranslate.length === 0) {
        setVeri(tabanKuralVerisiOlustur(aktifVeri));
        if (!otomatikMod) {
          setBilgiMesaj("Tüm içerik, açıklamalar ve parantez içi sistem ibareleri anında Türkçeye çevrildi.");
        }
        return;
      }

      const istekNo = ++aiAktifIstekRef.current;
      setAiCeviriyor(true);
      const tekilMetinler = Array.from(new Set(textsToTranslate));
      setAiIlerleme(`0/${tekilMetinler.length}`);
      if (otomatikMod) {
        setBilgiMesaj("⚡ Standart dışı serbest metinler tespit edildi, Yerel Sistem ile otomatik Türkçeleştiriliyor...");
      } else {
        setHata("");
      }

      // Kısa metinleri en fazla 8'erli (~680 karakter sınırı) paketle; uzun paragrafları tekil gönder
      const ceviriSozlugu = new Map();
      const degistiSozlugu = new Map();
      let tamamlananTekil = 0;

      const paketler = [];
      let aktifPaket = [];
      let aktifKarakter = 0;
      for (const metin of tekilMetinler) {
        if (metin.length > 320) {
          if (aktifPaket.length > 0) {
            paketler.push(aktifPaket);
            aktifPaket = [];
            aktifKarakter = 0;
          }
          paketler.push([metin]);
        } else {
          if (aktifPaket.length >= 8 || (aktifPaket.length > 0 && aktifKarakter + metin.length > 680)) {
            paketler.push(aktifPaket);
            aktifPaket = [];
            aktifKarakter = 0;
          }
          aktifPaket.push(metin);
          aktifKarakter += metin.length;
        }
      }
      if (aktifPaket.length > 0) paketler.push(aktifPaket);

      const cozCokSatirli = (task) => {
        const outLines = [...task.baseLines];
        let changed = false;
        for (const lt of task.lineTasks) {
          const trLine = ceviriSozlugu.get(lt.kaynak);
          if (trLine && trLine !== lt.kaynak) {
            outLines[lt.lineIdx] = trLine;
            changed = true;
          }
        }
        return changed ? outLines.join("\n") : null;
      };

      const sonuclariUygula = (tabanVeri) => {
        const yeniVeri = tabanKuralVerisiOlustur(tabanVeri);
        const yeniMesajlar = [...yeniVeri.mesajlasmalar];
        const yeniDosyalar = [...yeniVeri.dosyalar];
        const sahisEkGuncellemeleri = new Map();
        const sahisBioGuncellemeleri = new Map();

        tasks.forEach((task) => {
          if (task.isMultiLine) {
            const birlesikMetin = cozCokSatirli(task);
            if (!birlesikMetin) return;
            if (task.type === 'olayAciklama') {
              yeniVeri.olay = { ...yeniVeri.olay, zamanAciklamasiTr: birlesikMetin };
            } else if (task.type === 'ekAciklama') {
              yeniVeri.ekBilgiAciklamaTr = birlesikMetin;
            } else if (task.type === 'espInceleme') {
              yeniVeri.espDosyaIncelemeNotu = birlesikMetin;
            } else if (task.type === 'espPaylasim') {
              yeniVeri.espMedyaPaylasimNotu = birlesikMetin;
            } else if (task.type === 'extDeconfIntro' && yeniVeri.sectionB?.externalDeconfliction) {
              yeniVeri.sectionB = {
                ...yeniVeri.sectionB,
                externalDeconfliction: {
                  ...yeniVeri.sectionB.externalDeconfliction,
                  introTr: birlesikMetin
                }
              };
            } else if (task.type === 'ncmecNotItem') {
              const yeniNotlar = [...(yeniVeri.sectionC?.notlar || [])];
              if (yeniNotlar[task.index]) {
                yeniNotlar[task.index] = { ...yeniNotlar[task.index], metinTr: birlesikMetin };
              }
              yeniVeri.sectionC = {
                ...yeniVeri.sectionC,
                notlar: yeniNotlar,
                ncmecNotu: yeniNotlar.map((n) => n.metinTr).join("\n\n") || yeniVeri.sectionC?.ncmecNotu || "",
              };
            } else if (task.type === 'dosyaEk') {
              if (yeniDosyalar[task.index]) {
                yeniDosyalar[task.index] = { ...yeniDosyalar[task.index], ekBilgi: birlesikMetin };
              }
            } else if (task.type === 'sahisEk') {
              sahisEkGuncellemeleri.set(task.personKey, birlesikMetin);
            }
            return;
          }

          const trText = ceviriSozlugu.get(task.kaynak);
          if (!trText) return;
          if (task.type === 'msg') {
            const temizTr = openCloseTr(trText.replace(/\{[^}]*\}/g, "").trim());
            const birlesik = [temizTr, ...(task.braces || [])].filter(Boolean).join(" ");
            yeniMesajlar[task.index] = { ...yeniMesajlar[task.index], icerik: birlesik };
          } else if (task.type === 'urun') {
            yeniVeri.urunAdi = trText;
          } else if (task.type === 'sahisBio') {
            sahisBioGuncellemeleri.set(task.personKey, trText);
          }
        });

        if (sahisEkGuncellemeleri.size > 0 || sahisBioGuncellemeleri.size > 0) {
          SAHIS_DIZI_ALANLARI.forEach((alan) => {
            if (Array.isArray(yeniVeri[alan])) {
              yeniVeri[alan] = yeniVeri[alan].map((k) => {
                const key = sahisAnahtari(k);
                const yEk = sahisEkGuncellemeleri.get(key);
                const yBio = sahisBioGuncellemeleri.get(key);
                if (!yEk && !yBio) return k;
                return {
                  ...k,
                  ...(yEk ? { ekBilgiler: yEk } : {}),
                  ...(yBio ? { profilBio: yBio } : {}),
                };
              });
            }
          });
        }

        yeniVeri.mesajlasmalar = yeniMesajlar;
        yeniVeri.dosyalar = yeniDosyalar;
        return yeniVeri;
      };

      for (const paket of paketler) {
        if (aiAktifIstekRef.current !== istekNo) return;

        const res = await fetch("/api/ai/translate", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ texts: paket, model: modelKullan })
        });
        const hamYanit = await res.text();
        let data = null;
        try {
          data = hamYanit ? JSON.parse(hamYanit) : null;
        } catch {
          throw new Error("Yerel Sistem sunucusundan geçersiz yanıt alındı. Lütfen tekrar deneyin.");
        }
        if (!res.ok || !data?.success || !Array.isArray(data.result)) {
          throw new Error(data?.error || "Yerel Sistem çeviri yanıtı alınamadı.");
        }
        if (data.model) {
          setAiModel(data.model);
        }

        paket.forEach((kaynak, idx) => {
          const cevrilen = String(data.result[idx] || "").trim();
          const degisti = Array.isArray(data.changedFlags)
            ? Boolean(data.changedFlags[idx])
            : Boolean(cevrilen && cevrilen.toLowerCase() !== kaynak.trim().toLowerCase());
          if (cevrilen && degisti) {
            ceviriSozlugu.set(kaynak, cevrilen);
            degistiSozlugu.set(kaynak, true);
          } else {
            degistiSozlugu.set(kaynak, false);
          }
        });

        tamamlananTekil += paket.length;
        if (aiAktifIstekRef.current === istekNo) {
          setAiIlerleme(`${Math.min(tamamlananTekil, tekilMetinler.length)}/${tekilMetinler.length}`);
          setVeri((prev) => sonuclariUygula(prev || aktifVeri));
        }
      }

      if (aiAktifIstekRef.current === istekNo) {
        const gercektenCevrilen = textsToTranslate.filter((t) => degistiSozlugu.get(t)).length;
        if (gercektenCevrilen > 0) {
          setBilgiMesaj(`Yerel Sistem ile ${gercektenCevrilen} serbest içerik ve mesaj başarıyla Türkçeye çevrildi!`);
        } else {
          setBilgiMesaj("Tüm standart açıklamalar Türkçeye çevrildi; özel isim ve ibareler orijinal haliyle korundu.");
        }
      }
    } catch (err) {
      if (!otomatikMod) {
        setHata(`Yerel Sistem Hatası: ${err.message}`);
      } else {
        setBilgiMesaj("");
        console.warn("Otomatik Yerel Sistem Çevirisi Atlandı:", err.message);
      }
    } finally {
      setAiCeviriyor(false);
      setAiIlerleme("");
    }
  };

  const onAiButtonClick = async () => {
    if (aiCeviriyor || aiYukleniyor) return;

    if (!veri) {
      setHata("Lütfen önce sol üstteki 'PDF Yükle' butonu ile bir NCMEC PDF raporu seçin.");
      return;
    }

    if (!aiMevcut) {
      setHata("");
      setAiYukleniyor(true);
      setBilgiMesaj("⏳ Yerel Sistem servisi başlatılıyor, lütfen bekleyin...");
      try {
        const res = await fetch("/api/ai/start", { method: "POST" });
        const data = await res.json().catch(() => ({}));
        if (data?.available) {
          const secilen = data.preferred || data.models?.[0] || "qwen2.5:3b";
          setAiMevcut(true);
          setAiModel(secilen);
          setAiYukleniyor(false);
          yerelAiIleCevir(secilen);
          return;
        }
        setBilgiMesaj("");
        setHata(data?.message || "Yerel Sistem servisi aktif değil. Lütfen yerel sistemi başlatın.");
      } catch {
        setBilgiMesaj("");
        setHata("Yerel Sistem servisine ulaşılamadı. Lütfen yerel sistemi başlatın.");
      } finally {
        setAiYukleniyor(false);
      }
      return;
    }

    yerelAiIleCevir();
  };

  const wordIndir = useCallback(async () => {
    if (!veri) return;
    setWordYukleniyor(true);
    try {
      const base64 = await wordOlustur(veri, imzaSicil, imzaUnvan, bolumler, sonParagraflar, kapaliBolumler, kdmBilgi, eslMediaMap, aktifFormat, raporBolumEkleri);
      const mime = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
      const a = document.createElement("a");
      a.href = `data:${mime};base64,${base64}`;
      a.download = `ANALİZ RAPORU ${veri.raporNo || ""}`.trim() + ".docx";
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
    } catch (err) { setHata(`Word hatası: ${err.message}`); }
    finally { setWordYukleniyor(false); }
  }, [veri, imzaSicil, imzaUnvan, bolumler, sonParagraflar, kapaliBolumler, kdmBilgi, eslMediaMap, aktifFormat, raporBolumEkleri]);

  const imzaKaydet = () => {
    s3Storage.setItem("ncmec_sicil", imzaSicil);
    s3Storage.setItem("ncmec_unvan", imzaUnvan);
  };

  return (
    <div
      className="ncmec-ana-kapsayici"
      style={{ position: "relative" }}
      onDragOver={(e) => {
        e.preventDefault();
        if (!surukleniyor) setSurukleniyor(true);
      }}
      onDragLeave={(e) => {
        if (!e.currentTarget.contains(e.relatedTarget)) {
          setSurukleniyor(false);
        }
      }}
      onDrop={async (e) => {
        e.preventDefault();
        setSurukleniyor(false);
        const items = e.dataTransfer?.items;
        const droppedFiles = [];
        if (items && items.length > 0) {
          for (let i = 0; i < items.length; i++) {
            const item = items[i];
            if (item.webkitGetAsEntry) {
              const entry = item.webkitGetAsEntry();
              if (entry) {
                await scanFilesFromEntry(entry, droppedFiles);
                continue;
              }
            }
            const f = item.getAsFile ? item.getAsFile() : null;
            if (f) droppedFiles.push(f);
          }
        } else if (e.dataTransfer?.files) {
          droppedFiles.push(...Array.from(e.dataTransfer.files));
        }

        if (droppedFiles.length > 0) {
          const pdf = droppedFiles.find(f => f.name.toLowerCase().endsWith(".pdf"));
          if (pdf) {
            await pdfDosyasiIsle(pdf);
            setTimeout(() => {
              cokluMedyaIsle(droppedFiles);
            }, 350);
          } else {
            await cokluMedyaIsle(droppedFiles);
          }
        }
      }}
    >
      {surukleniyor && (
        <div
          style={{
            position: "absolute",
            inset: 0,
            zIndex: 9999,
            background: "rgba(15, 23, 42, 0.75)",
            backdropFilter: "blur(3px)",
            border: "3px dashed #38bdf8",
            borderRadius: 12,
            display: "flex",
            flexDirection: "column",
            alignItems: "center",
            justifyContent: "center",
            color: "#fff",
            pointerEvents: "none",
          }}
        >
          <div style={{ fontSize: 56, marginBottom: 12 }}>📂</div>
          <div style={{ fontSize: 22, fontWeight: 700 }}>NCMEC PDF Raporunu veya Vaka / Medya Klasörünü Buraya Bırakın</div>
          <div style={{ fontSize: 14, color: "#bae6fd", marginTop: 6 }}>
            PDF analizi ve Reported ESP Files videoları/resimleri otomatik eşleştirilecektir
          </div>
        </div>
      )}
      <div className="ncmec-araclari">
        <div className="ncmec-araclari-sol">
          <h2 className="ncmec-modul-baslik">📄 NCMEC PDF → İnceleme ve Analiz Raporu</h2>
        </div>
        <div className="ncmec-araclari-sag">
          <input className="ncmec-input" placeholder="Sicil No" value={imzaSicil}
            onChange={e => setImzaSicil(e.target.value)} onBlur={imzaKaydet}
            style={{ width: 110 }} title="İmza sicil numarası" />
          <input className="ncmec-input" placeholder="Ünvan" value={imzaUnvan}
            onChange={e => setImzaUnvan(e.target.value)} onBlur={imzaKaydet}
            style={{ width: 160 }} title="İmza ünvanı" />
          <label className="ncmec-dosya-btn" htmlFor="ncmec-pdf-inp">
            📂 PDF Yükle
            <input id="ncmec-pdf-inp" type="file" accept=".pdf" onChange={dosyaSec} style={{ display: "none" }} />
          </label>
          <label className="ncmec-dosya-btn" htmlFor="ncmec-klasor-inp" style={{ background: "#0d9488" }} title="PDF raporu ve Reported ESP Files klasörünü içeren ana vaka klasörünü tek seferde seçin">
            📁 Rapor Klasörü Seç
            <input id="ncmec-klasor-inp" type="file" webkitdirectory="" directory="" multiple onChange={klasordenSec} style={{ display: "none" }} />
          </label>
          <label className="ncmec-dosya-btn" htmlFor="ncmec-medya-klasor-inp" style={{ background: "#475569" }} title="Reported ESP Files klasörünü veya medya dosyalarını seçin">
            🎬 Reported ESP Files Seç
            <input id="ncmec-medya-klasor-inp" type="file" webkitdirectory="" directory="" multiple onChange={medyaKlasorSec} style={{ display: "none" }} />
          </label>
          <select
            className="ncmec-input"
            value={aktifFormat?.id || ORIJINAL_FORMAT_ID}
            onChange={(e) => aktifFormatDegistir(e.target.value)}
            title="Rapor matbu formatını seçin (Standart Orijinal formata her an dönebilirsiniz)"
            style={{ width: 215, fontWeight: 600, cursor: "pointer" }}
          >
            {sablonDb.formatlar.map((fmt) => (
              <option key={fmt.id} value={fmt.id}>
                {fmt.ad}
              </option>
            ))}
          </select>
          {buroAmiriMi && (
            <button
              type="button"
              className="ncmec-word-btn"
              onClick={() => setSablonModalAcik(true)}
              title="Büro Amiri / Yönetici: Çoklu Rapor Formatlarını ve Matbu Şablonları Ekle / Düzenle"
              style={{ background: "#1e40af", color: "#fff", fontWeight: 600 }}
            >
              📝 Matbu Şablonlar
            </button>
          )}
          <button
            className="ncmec-word-btn"
            onClick={() => setIpTalepModalAcik(true)}
            disabled={!veri}
            title="Yüklenen Dosya Kaynak Bilgileri ve aynı gündeki Şüpheli IP'leri için operatör IP Talep yazısı oluştur"
            style={{ background: "#b45309", color: "#fff", fontWeight: 600 }}
          >
            📡 IP Talep{veri ? ` (${ipTalepOtomatik.kayitlar.length})` : ""}
          </button>
          <button
            className="ncmec-word-btn"
            onClick={onAiButtonClick}
            disabled={aiCeviriyor || aiYukleniyor}
            title={
              !aiMevcut
                ? "Yerel sistem pasif durumda — başlatıp çevirmek için tıklayın"
                : !veri
                ? "Lütfen önce bir PDF raporu yükleyin"
                : "Serbest Metinleri ve Mesajları Türkçeye Çevir"
            }
            style={{
              background: aiMevcut ? "#059669" : "#64748b",
              color: "#fff",
              fontWeight: 600,
              cursor: aiCeviriyor || aiYukleniyor ? "wait" : "pointer",
              opacity: aiMevcut ? 1 : 0.85,
              boxShadow: aiMevcut ? "0 2px 4px rgba(5,150,105,0.3)" : "none"
            }}
          >
            {aiCeviriyor
              ? `⏳ Çevriliyor${aiIlerleme ? ` (${aiIlerleme})` : ""}...`
              : aiYukleniyor
              ? "⏳ Bağlanıyor..."
              : "🤖 Manuel Türkçeye Çevir"}
          </button>
          <button className="ncmec-word-btn" onClick={wordIndir} disabled={!veri || wordYukleniyor}>
            {wordYukleniyor ? "⏳ Oluşturuluyor..." : "⬇️ Word İndir"}
          </button>
          <button
            className="ncmec-word-btn"
            onClick={muzekkereOzetiKopyala}
            disabled={!veri}
            title="Savcılık, BTK ve Operatör müzekkereleri için seçili IP (TSİ), GSM, E-posta, ESP ID ve MD5 özetini panoya kopyalar"
            style={{ background: "#0284c7" }}
          >
            📋 Müzekkere Özeti
          </button>
          <button className="ncmec-word-btn" onClick={arsivdeKaydet} disabled={!veri}
            title="IP, GSM ve hesap bilgilerini çapraz sorgu için arşive kaydeder (PDF yüklendiğinde otomatik kaydedilir)"
            style={{ background: "#7c3aed" }}>
            {zatenKayitli ? "💾 Arşivi Güncelle" : "💾 Arşive Kaydet"}
          </button>
          <button className="ncmec-word-btn" onClick={() => setArsivPanelAcik(v => !v)} style={{ background: "#475569" }}>
            🗂️ Arşiv ({arsiv.length})
          </button>
        </div>
      </div>

      {hata && <div className="ncmec-hata-mesaj">{hata}</div>}
      {bilgiMesaj && (
        <div style={{ background: "#dcfce7", color: "#166534", padding: "6px 12px", fontSize: 13 }}>✅ {bilgiMesaj}</div>
      )}

      {eslesmeler.length > 0 && (
        <div style={{ background: "#fef3c7", color: "#78350f", borderLeft: "4px solid #f59e0b", padding: "8px 12px", fontSize: 13, maxHeight: 130, overflowY: "auto" }}>
          <strong>⚠️ Çapraz Eşleşme: Bu rapordaki bilgiler arşivdeki {eslesmeler.length} raporla kesişiyor</strong>
          {eslesmeler.map(({ kayit, eslesen }) => (
            <div key={kayit.id} style={{ marginTop: 3 }}>
              • <strong>{kayit.raporNo}</strong> numaralı rapor ({kayit.olayTarihi || kayit.ncmecAlisTarihi || "-"}
              {kayit.kaydeden ? `, ${kayit.kaydeden}` : ""}) —{" "}
              {eslesen.map(e => `${e.tur}: ${e.deger}`).join(" | ")}
            </div>
          ))}
        </div>
      )}

      {arsivPanelAcik && (
        <div style={{ background: "#f8fafc", border: "1px solid #cbd5e1", padding: 10, maxHeight: 260, overflowY: "auto", fontSize: 12, color: "#0f172a" }}>
          <div style={{ display: "flex", gap: 8, marginBottom: 6, alignItems: "center" }}>
            <strong>🗂️ NCMEC Analiz Arşivi</strong>
            <input className="ncmec-input" placeholder="IP, GSM, ESP ID, kullanıcı adı, rapor no ara..."
              value={arsivArama} onChange={e => setArsivArama(e.target.value)} style={{ flex: 1, maxWidth: 380 }} />
          </div>
          {arsivSonuclari.length === 0 ? (
            <div style={{ color: "#64748b" }}>Kayıt bulunamadı.</div>
          ) : (
            <table style={{ width: "100%", borderCollapse: "collapse" }}>
              <thead>
                <tr style={{ textAlign: "left", borderBottom: "1px solid #cbd5e1" }}>
                  <th>Rapor No</th><th>Olay Tarihi</th><th>Şüpheli (ekran adı / GSM / IP)</th><th>Kaydeden</th><th></th>
                </tr>
              </thead>
              <tbody>
                {arsivSonuclari.map(r => (
                  <tr key={r.id} style={{ borderBottom: "1px solid #e2e8f0", verticalAlign: "top" }}>
                    <td><strong>{r.raporNo}</strong></td>
                    <td>{r.olayTarihi || "-"}</td>
                    <td>{(r.supheliler || []).map(s => [s.ekranAdi, s.telefon, s.ip].filter(Boolean).join(" / ")).join(" ; ") || "-"}</td>
                    <td>{r.kaydeden || "-"}</td>
                    <td><button onClick={() => arsivdenSil(r.id)} title="Sil" style={{ cursor: "pointer" }}>🗑️</button></td>
                  </tr>
                ))}
              </tbody>
            </table>
          )}
        </div>
      )}

      <div className="ncmec-iki-panel">
        <div className="ncmec-panel ncmec-panel-sol">
          <div className="ncmec-panel-baslik">
            <span>📄 Orijinal PDF</span>
            {dosya && <span className="ncmec-dosya-adi">{dosya.name}</span>}
          </div>
          <div className="ncmec-panel-icerik">
            {!dosya ? (
              <div className="ncmec-bos-alan">
                <div className="ncmec-bos-ikon">📑</div>
                <p>NCMEC raporu PDF dosyasını yükleyin veya buraya sürükleyip bırakın</p>
                <label className="ncmec-dosya-btn ncmec-dosya-btn-buyuk" htmlFor="ncmec-pdf-inp2">
                  PDF Seç
                  <input id="ncmec-pdf-inp2" type="file" accept=".pdf" onChange={dosyaSec} style={{ display: "none" }} />
                </label>
              </div>
            ) : (
              <PdfGoruntuleyi dosya={dosya} />
            )}
          </div>
        </div>

        <div className="ncmec-panel ncmec-panel-sag">
          <div className="ncmec-panel-baslik">
            <span>📝 İnceleme ve Analiz Raporu Önizlemesi <small style={{ opacity: 0.7 }}>(tüm Türkçe kutulara ve paragraflara tıklayıp düzenleyebilirsiniz)</small></span>
            {veri && duzenlemeSayisi > 0 && (
              <button className="ncmec-word-btn-kucuk" onClick={() => setAnalizDuzenleme({})} title="Elle yapılan düzenlemeleri geri al">
                ↺ Düzenlemeleri Sıfırla ({duzenlemeSayisi})
              </button>
            )}
            {veri && (
              <button className="ncmec-word-btn-kucuk" onClick={wordIndir} disabled={wordYukleniyor}>
                {wordYukleniyor ? "⏳" : "⬇️ Word"}
              </button>
            )}
            {veri && (
              <button
                className="ncmec-word-btn-kucuk"
                onClick={onAiButtonClick}
                disabled={aiCeviriyor || aiYukleniyor}
                title={
                  aiMevcut
                    ? "Serbest Metinleri ve Mesajları Türkçeye Çevir"
                    : "Yerel sistem pasif durumda — başlatıp çevirmek için tıklayın"
                }
                style={{
                  background: aiMevcut ? "#059669" : "#64748b",
                  color: "#fff",
                  cursor: aiCeviriyor || aiYukleniyor ? "wait" : "pointer",
                  opacity: aiMevcut ? 1 : 0.85,
                  marginLeft: 6
                }}
              >
                {aiCeviriyor
                  ? `⏳ Çevriliyor${aiIlerleme ? ` (${aiIlerleme})` : ""}...`
                  : aiYukleniyor
                  ? "⏳ Bağlanıyor..."
                  : "🤖 Manuel Türkçeye Çevir"}
              </button>
            )}
          </div>
          <div className="ncmec-panel-icerik ncmec-onizleme-icerik">
            {yukleniyor ? (
              <div className="ncmec-yuklenme"><div className="ncmec-spinner" /><span>PDF analiz ediliyor...</span></div>
            ) : !veri ? (
              <div className="ncmec-bos-alan">
                <div className="ncmec-bos-ikon">📋</div>
                <p>Rapor önizlemesi burada görünecek</p>
                <p className="ncmec-bos-aciklama">PDF yüklendiğinde analiz raporu otomatik oluşturulur</p>
              </div>
            ) : (
              <BolumSecimContext.Provider value={bolumSecimDegeri}>
                <RaporOnizleme
                  veri={veri}
                  setVeri={setVeri}
                  imzaSicil={imzaSicil}
                  imzaUnvan={imzaUnvan}
                  bolumler={bolumler}
                  analizParagraflari={sonParagraflar}
                  analizDuzenleme={analizDuzenleme}
                  setAnalizDuzenleme={setAnalizDuzenleme}
                  kdmBilgi={kdmBilgi}
                  kdmGuncelle={kdmGuncelle}
                  eslMediaMap={eslMediaMap}
                  tekMedyaDosyasiIsle={tekMedyaDosyasiIsle}
                  cokluMedyaIsle={cokluMedyaIsle}
                  medyaKaldir={medyaKaldir}
                  aktifFormat={aktifFormat}
                  girisDomRef={girisDomRef}
                />
              </BolumSecimContext.Provider>
            )}
          </div>
        </div>
      </div>

      {sablonModalAcik && buroAmiriMi && (
        <NcmecMatbuSablonModal
          sablonDb={sablonDb}
          aktifFormatId={aktifFormat?.id || ORIJINAL_FORMAT_ID}
          onKaydetDb={(yeniDb) => {
            const kaydedilen = matbuSablonVeritabaniKaydet(yeniDb);
            setSablonDb(kaydedilen);
            return kaydedilen;
          }}
          onAktifFormatSec={aktifFormatDegistir}
          onClose={() => setSablonModalAcik(false)}
          onBilgi={(msg) => setBilgiMesaj(msg)}
          veri={veri}
          kdmBilgi={kdmBilgi}
          orijinalGirisParagraflari={
            girisDomRef.current
              ? Array.from(girisDomRef.current.querySelectorAll(".ncmec-giris-paragraf"))
                  .map((el) => el.innerText.replace(/\s+/g, " ").trim())
                  .filter(Boolean)
              : []
          }
          orijinalDosyaParagraflari={
            veri && veri.dosyalar?.[0]
              ? dosyaAnalizYorumuOlustur(veri, veri.dosyalar[0], kdmBilgi)
              : []
          }
          orijinalSonucParagraflari={hamOtomatikParagraflar}
        />
      )}

      {ipTalepModalAcik && veri && (
        <IpTalepModal
          veri={veri}
          otomatikVeri={ipTalepOtomatik}
          operatorDb={operatorDb}
          onOperatorDbGuncelle={setOperatorDb}
          onClose={() => setIpTalepModalAcik(false)}
          onBilgi={(msg) => setBilgiMesaj(msg)}
        />
      )}
    </div>
  );
}
