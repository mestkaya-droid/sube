import React, { useState, useRef, useEffect } from "react";
import * as pdfjsLib from "pdfjs-dist/legacy/build/pdf.mjs";
import { Document, Packer, Paragraph, TextRun, ImageRun, Table, TableRow, TableCell, WidthType, BorderStyle, VerticalAlign, AlignmentType, ShadingType } from "docx";

if (!pdfjsLib.GlobalWorkerOptions.workerSrc) {
  pdfjsLib.GlobalWorkerOptions.workerSrc = new URL(
    "pdfjs-dist/legacy/build/pdf.worker.mjs",
    import.meta.url
  ).href;
}


// Türkçe uyumlu küçük harf
const trKucuk = (s) => s
  .replace(/İ/g, 'i').replace(/I/g, 'ı').replace(/Ğ/g, 'ğ')
  .replace(/Ş/g, 'ş').replace(/Ç/g, 'ç').replace(/Ö/g, 'ö').replace(/Ü/g, 'ü')
  .toLowerCase();

// Türkçe uyumlu büyük harf
const trBuyuk = (s) => s
  .replace(/i/g, 'İ').replace(/ı/g, 'I').replace(/ğ/g, 'Ğ')
  .replace(/ş/g, 'Ş').replace(/ç/g, 'Ç').replace(/ö/g, 'Ö').replace(/ü/g, 'Ü')
  .toUpperCase();


// Türkçe uyumlu ilk harf büyük (i→İ, ı→I)
const trIlkBuyuk = (c) => c === 'i' ? 'İ' : c === 'ı' ? 'I' : c.toUpperCase();

// Bir satırı title case'e çevirir: her kelimenin ilk harfi büyük (- öneki varsa korur)
const trSentenceCase = (line) => {
  if (!line) return line;
  const prefix = line.startsWith('- ') ? '- ' : '';
  const rest = trKucuk(prefix ? line.slice(2) : line);
  if (!rest) return prefix;
  const titled = rest.replace(/(^|\s|-)(\S)/g, (_, sep, ch) => sep + trIlkBuyuk(ch));
  return prefix + titled;
};

// Tüm değer hücresine uygula (çok satırlı destekli)
const turkishSentenceCase = (val) => {
  if (!val) return val;
  return val.split('\n').map(trSentenceCase).join('\n');
};

const PdfKisiKartiModal = () => {
  const [isParsing, setIsParsing] = useState(false);
  const [person, setPerson] = useState(null);
  const [error, setError] = useState("");
  const fileInputRef = useRef(null);
  const [showParentsJob, setShowParentsJob] = useState(false);
  const [downloadDirHandle, setDownloadDirHandle] = useState(null);
  const [downloadDirName, setDownloadDirName] = useState("");
  const [pdfObjectUrl, setPdfObjectUrl] = useState(null);
  const pdfObjectUrlRef = useRef(null);
  const [zoomLevel, setZoomLevel] = useState(1);

  // PDF object URL'ini temizle (bellek sızıntısını önle)
  useEffect(() => {
    return () => {
      if (pdfObjectUrlRef.current) {
        URL.revokeObjectURL(pdfObjectUrlRef.current);
      }
    };
  }, []);

  const handleFileUpload = async (e) => {
    const file = e.target.files[0];
    if (!file) return;

    // Önceki PDF URL'ini temizle
    if (pdfObjectUrlRef.current) {
      URL.revokeObjectURL(pdfObjectUrlRef.current);
    }
    const newUrl = URL.createObjectURL(file);
    pdfObjectUrlRef.current = newUrl;
    setPdfObjectUrl(newUrl);

    setIsParsing(true);
    setError("");
    setPerson(null);

    try {
      const arrayBuffer = await file.arrayBuffer();
      const pdf = await pdfjsLib.getDocument({ data: arrayBuffer, useWorkerFetch: false, isEvalSupported: false, useSystemFonts: true }).promise;
      
      let fullText = "";
      let pages = [];
      let extractedImageBase64 = null;
      
      // --- METİN + FOTOĞRAF ÇIKARIMI ---
      // Sayfa 1'i döngüde yakala, hem metin hem render için aynı referansı kullan.
      let page1Ref = null;
      for (let i = 1; i <= pdf.numPages; i++) {
        const page = await pdf.getPage(i);
        if (i === 1) page1Ref = page; // sayfa 1'i sakla
        const content = await page.getTextContent();
        const pageText = content.items.map(item => item.str.trim()).filter(str => str !== "" && str !== "-").join(" \n ");
        pages.push(pageText);
        fullText += pageText + " \n ";
      }
      
      // --- FOTOĞRAF ÇIKARIMI: Operatör listesiyle en büyük resmi bul ---
      if (page1Ref) {
        try {
          const scale = 1.5;
          const viewport = page1Ref.getViewport({ scale });

          // Sayfayı canvas'a çiz
          const fullCanvas = document.createElement("canvas");
          fullCanvas.width  = viewport.width;
          fullCanvas.height = viewport.height;
          const fullCtx = fullCanvas.getContext("2d");
          if (fullCtx) {
            const renderTask = page1Ref.render({ canvasContext: fullCtx, viewport });
            await (renderTask.promise !== undefined ? renderTask.promise : renderTask);

            // Operatör listesinden CTM takibi ile her resmin sayfa alanını hesapla
            const ops = await page1Ref.getOperatorList();
            let ctm = [1, 0, 0, 1, 0, 0];
            const stateStack = [];
            const foundImages = [];

            for (let i = 0; i < ops.fnArray.length; i++) {
              const fn  = ops.fnArray[i];
              const arg = ops.argsArray[i];
              // pdfjs OPS: save=10, restore=11, transform=12, paintImageXObject=85, paintImageMaskXObject=86
              if (fn === 10) {
                stateStack.push([...ctm]);
              } else if (fn === 11) {
                if (stateStack.length) ctm = stateStack.pop();
              } else if (fn === 12) {
                // CTM çarpımı: ctm * [a,b,c,d,e,f]
                const [a, b, c, d, e, f] = arg;
                ctm = [
                  ctm[0]*a + ctm[2]*b,
                  ctm[1]*a + ctm[3]*b,
                  ctm[0]*c + ctm[2]*d,
                  ctm[1]*c + ctm[3]*d,
                  ctm[0]*e + ctm[2]*f + ctm[4],
                  ctm[1]*e + ctm[3]*f + ctm[5]
                ];
              } else if (fn === 85 || fn === 86) {
                // PDF'te resim [0,0]→[1,1] birim karesinde çizilir, CTM ile ölçeklenir
                const area = Math.abs(ctm[0] * ctm[3] - ctm[1] * ctm[2]);
                foundImages.push({ ctm: [...ctm], area });
              }
            }

            if (foundImages.length > 0) {
              // En büyük alanı seç (kişi fotoğrafı)
              foundImages.sort((a, b) => b.area - a.area);
              const best = foundImages[0];
              const [ia, ib, ic, id, ie, iff] = best.ctm;

              // Birim karenin 4 köşesini PDF user space'te hesapla
              const corners = [
                [ie,           iff          ],
                [ie + ia,      iff + ib     ],
                [ie + ic,      iff + id     ],
                [ie + ia + ic, iff + ib + id]
              ];

              // viewport.transform ile PDF user space → canvas pixel koordinatlarına çevir
              const vt = viewport.transform; // [sx, 0, 0, sy, tx, ty]
              const canvasPts = corners.map(([x, y]) => [
                vt[0]*x + vt[2]*y + vt[4],
                vt[1]*x + vt[3]*y + vt[5]
              ]);

              const xs = canvasPts.map(p => p[0]);
              const ys = canvasPts.map(p => p[1]);

              let cx = Math.max(0, Math.floor(Math.min(...xs)));
              let cy = Math.max(0, Math.floor(Math.min(...ys)));
              let cw = Math.min(Math.floor(Math.max(...xs)) - cx, fullCanvas.width  - cx);
              let ch = Math.min(Math.floor(Math.max(...ys)) - cy, fullCanvas.height - cy);

              if (cw > 20 && ch > 20) {
                const cropCanvas = document.createElement("canvas");
                cropCanvas.width  = cw;
                cropCanvas.height = ch;
                cropCanvas.getContext("2d").drawImage(fullCanvas, cx, cy, cw, ch, 0, 0, cw, ch);
                extractedImageBase64 = cropCanvas.toDataURL("image/jpeg", 0.92);
              }
            }

            // Yedek: CTM bulamazsa koordinat kırpma
            if (!extractedImageBase64) {
              const px = Math.floor(viewport.width  * 0.68);
              const py = Math.floor(viewport.height * 0.08);
              const pw = Math.floor(viewport.width  * 0.29);
              const ph = Math.floor(viewport.height * 0.18);
              const cropCanvas = document.createElement("canvas");
              cropCanvas.width  = pw;
              cropCanvas.height = ph;
              cropCanvas.getContext("2d").drawImage(fullCanvas, px, py, pw, ph, 0, 0, pw, ph);
              extractedImageBase64 = cropCanvas.toDataURL("image/jpeg", 0.92);
            }
          }
        } catch (e) {
          console.warn("Fotoğraf çıkarılırken hata (gormezden geliniyor):", e);
        }
      }

      // Geçersiz XML kontrol karakterlerini temizleyerek Word'ün bozuk dosya uyarısını engelliyoruz
      const cleanFullText = fullText.replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\x7F-\x9F]/g, "");
      const lines = cleanFullText.split(" \n ").map(l => l.trim()).filter(l => l);
      
      const getValueAfter = (key) => {
        const idx = lines.findIndex(l => l.toUpperCase() === key.toUpperCase());
        if (idx !== -1 && idx + 1 < lines.length) return lines[idx + 1];
        return "KAYIT YOK_NOT_FOUND";
      };

      // PDF'teki İŞ-MESLEK alanını tam olarak çıkart ("4a - Beden İşçisi (Genel) - 2026/05" gibi)
      const getIsMeslekFull = () => {
        const idx = lines.findIndex(l => l.toUpperCase().replace(/\s/g, "") === "İŞ-MESLEK" || l.toUpperCase().replace(/\s/g, "") === "IS-MESLEK");
        if (idx === -1) return "KAYIT YOK_NOT_FOUND";

        // Bilinen bölüm başlıkları — bu satırlardan biri gelince dur
        const STOP_WORDS = [
          "T.C. NO", "AD SOYAD", "DOĞUM TARİHİ", "DOĞUM YERİ", "BABA ADI", "ANNE ADI",
          "MEDENİ HALİ", "MERNİS İLİ", "NKO İL/İLÇE", "MERNİS ADRESİ", "İŞ-MESLEK", "TCKN",
          "AKRABALIK", "AİLE KÜTÜĞÜ", "SUÇ KAYITLARI", "TELEFON", "ARAÇ KAYITLARI",
          "PASAPORT", "SİLAH", "KONAKLAMA", "UÇUŞ", "YOLCU"
        ];

        let parts = [];
        for (let i = idx + 1; i < Math.min(idx + 8, lines.length); i++) {
          const l = lines[i].trim();
          if (!l) break;
          // Bilinen başlık içeriyorsa dur
          if (STOP_WORDS.some(sw => l.toUpperCase().includes(sw.toUpperCase()))) break;
          // Tamamen büyük harf ve uzun satır = bölüm başlığı, dur
          if (l.length > 6 && l === l.toUpperCase() && /^[A-ZÇĞİÖŞÜ\s\/\-]+$/.test(l)) break;
          parts.push(l);
          // YYYY/MM formatı yakalandıysa artık değer tamamdır, dur
          if (/\d{4}\/\d{2}/.test(l)) break;
        }
        return parts.join(" ").trim() || "KAYIT YOK_NOT_FOUND";
      };

      /**
       * "4a - Beden İşçisi (Genel) - 2026/05" → "Beden İşçisi (Genel)"
       * Yani: ilk " - " ve son " - YYYY/MM" kısımlarını çıkarır, ortadaki meslek adını döndürür.
       * Eşleşme olmazsa ham değerin tamamını döndürür.
       */
      const isMeslekKisaAyikla = (ham) => {
        if (!ham || ham === "KAYIT YOK_NOT_FOUND") return ham;
        const s = ham.trim();

        // Format 1 — tireli: "4a - Beden İşçisi (Genel) - 2026/05"
        const m1 = s.match(/^\S+\s*-\s*(.+?)\s*-\s*\d{4}\/\d{2}\s*$/i);
        if (m1) return m1[1].trim();

        // Format 2 — tiresiz sonda tarih: "4a Beden İşçisi (genel) 2026/05"
        // Baştaki kodu (boşluk içermeyen token) ve sondaki YYYY/MM'i kırp
        const m2 = s.match(/^\S+\s+(.+?)\s+\d{4}\/\d{2}\s*$/i);
        if (m2) return m2[1].trim();

        // Format 3 — sadece " - " ayracı varsa ikinci parça
        const parcalar = s.split(" - ").map(p => p.trim()).filter(Boolean);
        if (parcalar.length >= 2) return parcalar[1];

        // Hiçbiri tutmazsa ham değeri döndür
        return s;
      };

      const tckn = getValueAfter("T.C. NO");
      const fullName = getValueAfter("AD SOYAD");
      let ad = "", soyad = fullName;
      if (fullName && fullName !== "KAYIT YOK") {
         const parts = fullName.split(" ");
         if (parts.length > 1) {
            soyad = parts.pop();
            ad = parts.join(" ");
         }
      }

      const getMernisAdresiFull = () => {
        const idx = lines.findIndex(l => l.toUpperCase() === "MERNİS ADRESİ");
        if (idx === -1) return "KAYIT YOK_NOT_FOUND";

        const STOP_WORDS = [
          "T.C. NO", "AD SOYAD", "DOĞUM TARİHİ", "DOĞUM YERİ", "BABA ADI", "ANNE ADI",
          "MEDENİ HALİ", "MERNİS İLİ", "NKO İL/İLÇE", "MERNİS ADRESİ", "İŞ-MESLEK", "TCKN",
          "AKRABALIK", "AİLE KÜTÜĞÜ", "SUÇ KAYITLARI", "TELEFON", "ARAÇ KAYITLARI",
          "PASAPORT", "SİLAH", "KONAKLAMA", "UÇUŞ", "YOLCU", "KİMLİK BİLGİLERİ"
        ];

        let parts = [];
        // Maksimum 20 satıra bak — adres alanı il adı gelmeden bitmemeli
        for (let i = idx + 1; i < Math.min(idx + 20, lines.length); i++) {
          const l = lines[i].trim();
          // Boş satırı atla (dur değil) — PDF'te satırlar arası boşluk olabilir
          if (!l) continue;
          // Bilinen bölüm başlığı içeriyorsa adres kesinlikle bitmiştir
          if (STOP_WORDS.some(sw => l.toUpperCase().includes(sw.toUpperCase()))) break;

          parts.push(l);

          // "İLÇE / İL" veya "İLÇE / İL" formatındaki satır il adıdır — adres tamamdır
          // Örn: "MERKEZ / TOKAT", "ADAPAZARI / SAKARYA"
          if (/^[A-ZÇĞİÖŞÜa-zçğıöşü\s\-]+\s*\/\s*[A-ZÇĞİÖŞÜa-zçğıöşü\s\-]+$/.test(l)) {
            break;
          }
        }
        return parts.join(" ").trim() || "KAYIT YOK_NOT_FOUND";
      };


      const formatDate = (dateStr) => {
        if (!dateStr || dateStr === "KAYIT YOK") return "KAYIT YOK";
        const parts = dateStr.split(".");
        if (parts.length === 3) {
          const d = parts[0].padStart(2, "0");
          const m = parts[1].padStart(2, "0");
          const y = parts[2];
          return `${d}.${m}.${y}`;
        }
        const partsSlash = dateStr.split("/");
        if (partsSlash.length === 3) {
          const d = partsSlash[0].padStart(2, "0");
          const m = partsSlash[1].padStart(2, "0");
          const y = partsSlash[2];
          return `${d}.${m}.${y}`;
        }
        return dateStr;
      };


      const nkoIlRaw = getValueAfter("NKO İL/İLÇE");

      // Türkiye'nin 81 ili — büyük harf, Türkçe karakter korunmuş
      const TURKIYE_ILLERI = new Set([
        "ADANA", "ADIYAMAN", "AFYONKARAHİSAR", "AĞRI", "AKSARAY", "AMASYA",
        "ANKARA", "ANTALYA", "ARDAHAN", "ARTVİN", "AYDIN", "BALIKESİR",
        "BARTIN", "BATMAN", "BAYBURT", "BİLECİK", "BİNGÖL", "BİTLİS",
        "BOLU", "BURDUR", "BURSA", "ÇANAKKALE", "ÇANKIRI", "ÇORUM",
        "DENİZLİ", "DİYARBAKIR", "DÜZCE", "EDİRNE", "ELAZIĞ", "ERZİNCAN",
        "ERZURUM", "ESKİŞEHİR", "GAZİANTEP", "GİRESUN", "GÜMÜŞHANE",
        "HAKKARİ", "HATAY", "IĞDIR", "ISPARTA", "İSTANBUL", "İZMİR",
        "KAHRAMANMARAŞ", "KARABÜK", "KARAMAN", "KARS", "KASTAMONU",
        "KAYSERİ", "KIRIKKALE", "KIRKLARELİ", "KIRŞEHİR", "KİLİS",
        "KOCAELİ", "KONYA", "KÜTAHYA", "MALATYA", "MANİSA", "MARDİN",
        "MERSİN", "MUĞLA", "MUŞ", "NEVŞEHİR", "NİĞDE", "ORDU", "OSMANİYE",
        "RİZE", "SAKARYA", "SAMSUN", "SİİRT", "SİNOP", "SİVAS",
        "ŞANLIURFA", "ŞIRNAK", "TEKİRDAĞ", "TOKAT", "TRABZON", "TUNCELİ",
        "UŞAK", "VAN", "YALOVA", "YOZGAT", "ZONGULDAK"
      ]);

      /**
       * "YENİŞEHİR / DİYARBAKIR" gibi bir değerden il adını çıkarır.
       * "/" ile böler, her parçayı 81 il listesiyle karşılaştırır.
       * Hiçbiri eşleşmezse ham değeri döndürür.
       */
      function nkoIldenIlAyikla(raw) {
        if (!raw || raw === "KAYIT YOK_NOT_FOUND") return raw;
        const parcalar = raw.split("/").map(p => p.trim().toUpperCase());
        for (const parca of parcalar) {
          if (TURKIYE_ILLERI.has(parca)) return parca;
        }
        // 81 il listesinde hiçbir parça eşleşmedi → boş bırak (ilçe adı yazılmasın)
        return "KAYIT YOK_NOT_FOUND";
      }

      const personData = {
        tckn: tckn !== "KAYIT YOK" ? tckn : "Bilinmiyor",
        ad: ad ? trSentenceCase(ad) : "Bilinmiyor",
        soyad: soyad || "Bilinmiyor",
        fullName: fullName !== "KAYIT YOK" ? fullName : "Bilinmiyor",
        anneAdi: trSentenceCase(getValueAfter("ANNE ADI")),
        babaAdi: trSentenceCase(getValueAfter("BABA ADI")),
        dogumTarihi: formatDate(getValueAfter("DOĞUM TARİHİ")),
        dogumYeri: getValueAfter("DOĞUM YERİ"),
        nkoIl: nkoIldenIlAyikla(nkoIlRaw),
        medeniDurum: trSentenceCase(getValueAfter("MEDENİ HALİ")),
        adres: getMernisAdresiFull(),
        isMeslek: getIsMeslekFull(),
        isMeslekKisa: "", // getIsMeslekFull() çağrıldıktan sonra aşağıda doldurulur
        cocukSayisi: 0,
        telefonlar: null,
        babaMeslek: getValueAfter("BABA MESLEĞİ"),
        anneMeslek: getValueAfter("ANNE MESLEĞİ"),
        silah: null,
        araclar: null,
        yurtDisi: null,
        konaklama: null,
        suclar: null,
        photoBase64: extractedImageBase64,
        rawLines: lines
      };
      // Ham isMeslek değerinden kısa meslek adını türet
      personData.isMeslekKisa = isMeslekKisaAyikla(personData.isMeslek);

      // Extract specific tables
      personData.telefonlar = extractTable(lines, "TELEFON NUMARALARI", "ARAÇ KAYITLARI");
      personData.araclar = extractTable(lines, "ARAÇ KAYITLARI", "PASAPORT BİLGİSİ");
      personData.suclar = extractTable(lines, "SUÇ KAYITLARI", "TELEFON NUMARALARI");
      personData.yurtDisi = extractTable(lines, "YOLCU GİRİŞ KAYITLARI", "SİLAH RUHSAT BİLGİSİ");
      personData.silah = extractTable(lines, "SİLAH RUHSAT BİLGİSİ", "KONAKLAMA KAYITLARI");
      personData.konaklama = extractTable(lines, "KONAKLAMA KAYITLARI", "UÇUŞ KAYITLARI");
      
      personData.cocukSayisi = extractCocukSayisi(lines, "AKRABALIK İLİŞKİSİ / AİLE KÜTÜĞÜ", "SUÇ KAYITLARI");

      // Anne ve Baba mesleğini AİLE KÜTÜĞÜ tablosundan gerçek parse ile çek
      const aileMeslekleri = extractEbeveynMeslekleri(lines);
      personData.babaMeslek = aileMeslekleri.babaMeslek;
      personData.anneMeslek = aileMeslekleri.anneMeslek;

      setPerson(personData);
    } catch (err) {
      console.error(err);
      setError(`PDF okunurken bir hata oluştu. Lütfen geçerli bir kişi PDF'i yüklediğinizden emin olun.${err && err.message ? ` (Teknik detay: ${err.message})` : ""}`);
    } finally {
      setIsParsing(false);
      if (fileInputRef.current) fileInputRef.current.value = "";
    }
  };

  const extractTable = (lines, startWord, endWord) => {
    const startIdx = lines.findIndex(l => l.toUpperCase() === startWord.toUpperCase());
    const endIdx = lines.findIndex(l => l.toUpperCase() === endWord.toUpperCase());
    
    if (startIdx === -1) return null;
    
    let tableLines = [];
    if (endIdx !== -1 && endIdx > startIdx) {
      tableLines = lines.slice(startIdx + 1, endIdx);
    } else {
      tableLines = lines.slice(startIdx + 1);
    }
    
    if (tableLines.length === 1 && tableLines[0].toLowerCase() === "kayıt yok") return [];
    return tableLines;
  };

  const extractCocukSayisi = (lines, startWord, endWord) => {
      const tableLines = extractTable(lines, startWord, endWord);
      if (!tableLines) return 0;
      let count = 0;
      for (let i = 0; i < tableLines.length; i++) {
          if (tableLines[i].toLowerCase() === "oğlu" || tableLines[i].toLowerCase() === "kızı") {
              count++;
          }
      }
      return count;
  };

  /**
   * AİLE KÜTÜĞÜ tablosundan anne ve baba mesleğini bulur.
   * PDF metin satırları şu sırada gelir:
   *   SIRA | TCKN | AD & SOYAD | YAKINLIK | DOĞUM TARİHİ | İŞ-MESLEK
   * Her kayıt için satırlar arka arkaya gelir.
   * YAKINLIK sütununda "Anne" veya "Baba" yazıyorsa bir sonraki
   * meslek bilgisini okur.
   */
  const extractEbeveynMeslekleri = (lines) => {
    const sonuc = { babaMeslek: "KAYIT YOK_NOT_FOUND", anneMeslek: "KAYIT YOK_NOT_FOUND" };

    // Tablonun başlangıcını bul — "AKRABALIK İLİŞKİSİ / AİLE KÜTÜĞÜ" satırı
    const baslikVariantlari = [
      "AKRABALIK İLİŞKİSİ / AİLE KÜTÜĞÜ",
      "AKRABALIK İLİŞKİSİ",
      "AİLE KÜTÜĞÜ"
    ];
    let startIdx = -1;
    for (const variant of baslikVariantlari) {
      const idx = lines.findIndex(l => l.toUpperCase().includes(variant.toUpperCase()));
      if (idx !== -1) { startIdx = idx; break; }
    }
    if (startIdx === -1) return sonuc;

    // Tablonun bitiş sınırı — bilinen bir bölüm başlığı gelince dur
    const TABLO_BITIS = [
      "SUÇ KAYITLARI", "TELEFON NUMARALARI", "ARAÇ KAYITLARI",
      "PASAPORT BİLGİSİ", "SİLAH RUHSAT BİLGİSİ",
      "KONAKLAMA KAYITLARI", "UÇUŞ KAYITLARI", "YOLCU GİRİŞ KAYITLARI"
    ];
    let endIdx = lines.length;
    for (let i = startIdx + 1; i < lines.length; i++) {
      const up = lines[i].toUpperCase();
      if (TABLO_BITIS.some(s => up === s)) { endIdx = i; break; }
    }

    const tableLines = lines.slice(startIdx + 1, endIdx);

    // Doğum tarihi formatlarını tanı: YYYY-MM-DD, DD.MM.YYYY, YYYY.MM.DD
    const isDateLine = (s) =>
      /^\d{4}-\d{2}-\d{2}$/.test(s) ||
      /^\d{2}\.\d{2}\.\d{4}$/.test(s) ||
      /^\d{4}\.\d{2}\.\d{2}$/.test(s);

    // Yeni kayıt başlangıcı mı? (TCKN: 11 rakam, sıra no: 1-2 rakam)
    const isYeniKayitBaslangici = (s) =>
      /^\d{11}$/.test(s) || /^\d{1,2}$/.test(s);

    // Bilinen yakınlık değerleri — bu gelince yeni kişiye geçildi
    const YAKINLIK_DEGERLERI = new Set([
      "baba", "anne", "kardeşi", "oğlu", "kızı", "kendisi", "eşi",
      "kardeş", "oğul", "kız", "eş", "büyükbaba", "büyükanne",
      "babaannesi", "anneannesi", "dedesi", "ninesi", "torunu",
      "amca", "hala", "dayı", "teyze", "yeğeni"
    ]);

    const TABLO_BASLIKLAR = new Set([
      "SIRA", "TCKN", "AD & SOYAD", "AD SOYAD", "YAKINLIK",
      "DOĞUM TARİHİ", "İŞ-MESLEK"
    ]);

    /**
     * Yakınlık satırından sonra doğum tarihini atlayıp
     * YYYY/MM ile biten satıra kadar tüm meslek parçalarını toplar.
     * Örn:  "4a - Tatlı Ustası (Baklava)"  ← satır 1
     *       "2023/07"                         ← satır 2 (YYYY/MM) → dur
     * Sonuç: "4a - Tatlı Ustası (Baklava) - 2023/07"
     */
    const getMeslekAfterYakinlik = (fromIdx) => {
      let j = fromIdx;

      // Doğum tarihi satırını(larını) atla
      while (j < tableLines.length && isDateLine(tableLines[j].trim())) j++;

      const parts = [];

      for (; j < Math.min(fromIdx + 12, tableLines.length); j++) {
        const s = tableLines[j].trim();
        if (!s) continue;

        // Yeni TCKN veya sıra no → yeni kişi başladı, dur
        if (isYeniKayitBaslangici(s)) break;

        // Başka bir yakınlık değeri geldiyse yeni kişi başladı, dur
        if (YAKINLIK_DEGERLERI.has(trKucuk(s))) break;

        // Tablo başlık satırı gelince dur
        if (TABLO_BASLIKLAR.has(s.toUpperCase())) break;

        // "Kayıt yok" → meslek yok
        if (/^kayıt\s*yok$/i.test(trKucuk(s))) return "KAYIT YOK";

        parts.push(s);

        // Bu satır YYYY/MM ile bitiyorsa meslek tamamdır
        if (/\d{4}\/\d{2}$/.test(s)) break;
      }

      if (parts.length === 0) return "KAYIT YOK_NOT_FOUND";
      if (parts.length === 1) return parts[0];

      // Son parça sadece YYYY/MM kodu ise " - " ile birleştir
      const sonParca = parts[parts.length - 1];
      if (/^\d{4}\/\d{2}$/.test(sonParca)) {
        return parts.slice(0, -1).join(" ") + " - " + sonParca;
      }
      return parts.join(" ");
    };

    for (let i = 0; i < tableLines.length; i++) {
      const sat = tableLines[i].trim();
      const satLower = trKucuk(sat);

      if (satLower === "baba" && sonuc.babaMeslek === "KAYIT YOK_NOT_FOUND") {
        sonuc.babaMeslek = getMeslekAfterYakinlik(i + 1);
      }
      if (satLower === "anne" && sonuc.anneMeslek === "KAYIT YOK_NOT_FOUND") {
        sonuc.anneMeslek = getMeslekAfterYakinlik(i + 1);
      }
    }

    return sonuc;
  };




  const formatTelefonlar = (telefonLines) => {
     if (telefonLines === null) return "KAYIT YOK_NOT_FOUND";
     if (!telefonLines || telefonLines.length === 0) return "KAYIT YOK";
     const gsmList = [];
     for (let i = 0; i < telefonLines.length; i++) {
         const line = telefonLines[i];
         if (line.startsWith("5") && line.length === 10) {
             if (i + 1 < telefonLines.length && telefonLines[i+1].includes("AKTİF")) {
                 gsmList.push(line);
             }
         }
     }
     if (gsmList.length > 0) return gsmList.join(", ");
     return "KAYIT YOK";
  };

  const formatAraclar = (aracLines) => {
      if (aracLines === null) return "KAYIT YOK_NOT_FOUND";
      if (!aracLines || aracLines.length === 0 || (aracLines.length === 1 && aracLines[0] === "Kayıt yok")) return "KAYIT YOK";
      const araclarFormatted = [];
      for (let i=0; i<aracLines.length; i++) {
          if (aracLines[i].length >= 5 && aracLines[i].length < 10 && !isNaN(parseInt(aracLines[i][0]))) {
              const plaka = aracLines[i];
              
              let isAktif = false;
              let nextPlakaIdx = aracLines.length;
              for (let j = i + 1; j < aracLines.length; j++) {
                  if (j > i + 1 && aracLines[j].length >= 5 && aracLines[j].length < 10 && !isNaN(parseInt(aracLines[j][0]))) {
                      nextPlakaIdx = j;
                      break; 
                  }
                  if (aracLines[j].toUpperCase() === "AKTİF") {
                      isAktif = true;
                  }
              }

              if (isAktif) {
                 if (i + 4 < aracLines.length && (aracLines[i+3].match(/^\d{4}$/) || aracLines[i+4].length > 0)) {
                     let marka = aracLines[i+4];
                     if (i + 5 < aracLines.length && !aracLines[i+5].match(/^\d{2}\.\d{2}\.\d{4}$/) && aracLines[i+5].toUpperCase() !== "AKTİF" && aracLines[i+5].toUpperCase() !== "PASİF") {
                          marka += " " + aracLines[i+5];
                     }
                     araclarFormatted.push(`${plaka} Plaka Sayılı ${aracLines[i+3]} Model ${marka},`);
                 }
              }
          }
      }
      if (araclarFormatted.length > 0) return araclarFormatted.map(a => `- ${a}`).join("\n");
      return "KAYIT YOK";
  };

  const formatYurtdisi = (yurtdisiLines) => {
      if (yurtdisiLines === "KAYIT YOK_NOT_FOUND") return "KAYIT YOK_NOT_FOUND";
      if (yurtdisiLines === "KAYIT YOK" || !yurtdisiLines || yurtdisiLines.length === 0 || (yurtdisiLines.length === 1 && yurtdisiLines[0].toLowerCase() === "kayıt yok")) return "KAYIT YOK";
      const formated = [];
      for (let i=0; i<yurtdisiLines.length; i++) {
          if (yurtdisiLines[i].includes("Sınır Kapısı")) continue;
          if (yurtdisiLines[i].match(/^\d{2}\.\d{2}\.\d{4}$/)) {
              let kapisiParts = [];
              let j = i + 1;
              while (j < yurtdisiLines.length) {
                  if (yurtdisiLines[j].match(/^\d+$/) && j + 1 < yurtdisiLines.length && yurtdisiLines[j+1].match(/^\d{2}\.\d{2}\.\d{4}$/)) {
                      break;
                  }
                  if (yurtdisiLines[j].match(/^\d{2}\.\d{2}\.\d{4}$/)) {
                      break;
                  }
                  kapisiParts.push(yurtdisiLines[j]);
                  j++;
              }
              const kapiText = kapisiParts.join(" ").replace(/\s*\/\s*/g, "/").trim();
              formated.push(`${yurtdisiLines[i]} - ${kapiText}`);
          }
      }
      if (formated.length > 0) return formated.map(f => `- ${f}`).join("\n");
      return "KAYIT YOK";
  };

  const formatOteller = (otelLines) => {
      if (otelLines === "KAYIT YOK_NOT_FOUND") return "KAYIT YOK_NOT_FOUND";
      if (otelLines === "KAYIT YOK" || !otelLines || otelLines.length === 0 || (otelLines.length === 1 && otelLines[0].toLowerCase() === "kayıt yok")) return "KAYIT YOK";
      const now = new Date();
      const onikAyOnce = new Date(now);
      onikAyOnce.setFullYear(onikAyOnce.getFullYear() - 1);
      const formated = [];
      
      let i = 0;
      while (i < otelLines.length) {
          if (otelLines[i].match(/^\d{2}\.\d{2}\.\d{4}$/)) {
               if (i + 1 < otelLines.length && otelLines[i+1].match(/^\d{2}\.\d{2}\.\d{4}$/)) {
                   let il = i - 1 >= 0 ? otelLines[i - 1] : "";
                   let otelParts = [];
                   let k = i - 2;
                   
                   while (k >= 0) {
                       if (otelLines[k].match(/^\d{2}\.\d{2}\.\d{4}$/) || otelLines[k].toUpperCase() === "ÇIKIŞ") break;
                       if (otelLines[k].match(/^\d+$/)) break;
                       
                       if (!["SIRA", "OTEL ADI", "İL", "GİRİŞ"].includes(otelLines[k].toUpperCase())) {
                           otelParts.unshift(otelLines[k]);
                       }
                       k--;
                   }
                   
                   const otelAdi = otelParts.join(" ").trim();
                   const [gun, ay, yil] = otelLines[i].split(".").map(Number);
                   const kayitTarihi = new Date(yil, ay - 1, gun);
                   
                   if (kayitTarihi >= onikAyOnce) {
                       formated.push(`${otelAdi} - ${il} - ${otelLines[i]} - ${otelLines[i+1]}`);
                   }
                   i += 2;
                   continue;
               }
          }
          i++;
      }
      if (formated.length > 0) return formated.map(f => `- ${f}`).join("\n");
      return "KAYIT YOK";
  };

  const formatSuclar = (sucLines) => {
      if (sucLines === "KAYIT YOK_NOT_FOUND") return "KAYIT YOK_NOT_FOUND";
      if (sucLines === "KAYIT YOK" || !sucLines || sucLines.length === 0 || (sucLines.length === 1 && sucLines[0] === "Kayıt yok")) return "KAYIT YOK";
      const formated = [];
      let tempSuc = "";
      
      const isRelevant = (text) => {
          const upper = text.toUpperCase();
          const trUpper = text.toLocaleUpperCase("tr-TR");
          return upper.includes("ŞÜPHELİ") || trUpper.includes("ŞÜPHELİ") ||
                 upper.includes("SSÇ") || upper.includes("S.S.Ç") || 
                 upper.includes("KİMLİK TESBİTİ") || trUpper.includes("KİMLİK TESBİTİ") || 
                 upper.includes("KİMLİK TESPİTİ") || trUpper.includes("KİMLİK TESPİTİ") ||
                 upper.includes("KİMLİK TESPİTİ YAPILAN") || trUpper.includes("KİMLİK TESPİTİ YAPILAN") ||
                 upper.includes("SUÇA SÜRÜKLENEN ÇOCUK") || trUpper.includes("SUÇA SÜRÜKLENEN ÇOCUK");
      };

      for (let i=0; i<sucLines.length; i++) {
          if (sucLines[i].match(/^\d{2}\.\d{2}\.\d{4}$/)) {
              if (tempSuc && isRelevant(tempSuc)) formated.push(tempSuc);
              tempSuc = sucLines[i];
          } else {
              tempSuc += " - " + sucLines[i];
          }
      }
      if (tempSuc && isRelevant(tempSuc)) formated.push(tempSuc);
      
      if (formated.length > 0) return formated.map(f => `- ${f}`).join("\n");
      return "KAYIT YOK";
  };

  const formatSilah = (silahLines) => {
      if (silahLines === "KAYIT YOK_NOT_FOUND") return "KAYIT YOK_NOT_FOUND";
      if (silahLines === "KAYIT YOK" || !silahLines || silahLines.length === 0 || (silahLines.length === 1 && silahLines[0].toLowerCase() === "kayıt yok")) return "KAYIT YOK";
      const formated = [];
      for (let i = 0; i < silahLines.length; i++) {
          if (silahLines[i].match(/^\d{4}-\d{2}-\d{2}$/)) {
              if (i + 1 < silahLines.length) {
                  const [yil, ay, gun] = silahLines[i].split("-");
                  formated.push(`Veriliş Tarihi: ${gun}.${ay}.${yil} - Belge No: ${trBuyuk(silahLines[i+1])}`);
              }
          } 
          else if (silahLines[i].match(/^\d{2}\.\d{2}\.\d{4}$/)) {
              if (i + 1 < silahLines.length) {
                  formated.push(`Veriliş Tarihi: ${silahLines[i]} - Belge No: ${trBuyuk(silahLines[i+1])}`);
              }
          }
      }
      if (formated.length > 0) return formated.map(f => `- ${f}`).join("\n");
      return "KAYIT YOK";
  };

  // İndirme klasörü seçme
  const klasorSec = async () => {
    try {
      if (!window.showDirectoryPicker) {
        setError("Tarayıcınız klasör seçmeyi desteklemiyor. Lütfen Chrome/Edge kullanın.");
        return;
      }
      const handle = await window.showDirectoryPicker({ mode: "readwrite" });
      setDownloadDirHandle(handle);
      setDownloadDirName(handle.name);
    } catch (e) {
      if (e.name !== "AbortError") {
        console.error("Klasör seçme hatası:", e);
      }
    }
  };

  // Blob'u seçili klasöre veya tarayıcı indirmesine kaydet
  const dosyaKaydet = async (blob, dosyaAdi) => {
    if (downloadDirHandle) {
      try {
        const fileHandle = await downloadDirHandle.getFileHandle(dosyaAdi, { create: true });
        const writable = await fileHandle.createWritable();
        await writable.write(blob);
        await writable.close();
        return true;
      } catch (e) {
        console.error("Klasöre yazma hatası, tarayıcı indirmesine geçiliyor:", e);
      }
    }
    // Yedek: normal tarayıcı indirmesi
    const link = document.createElement("a");
    link.href = URL.createObjectURL(blob);
    link.download = dosyaAdi;
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    setTimeout(() => URL.revokeObjectURL(link.href), 1000);
    return false;
  };

  const generateWordDocument = async (p) => {
    
    // Geçersiz XML kontrol karakterlerini temizleyen yardımcı
    const safeText = (val) => {
      if (val === undefined || val === null) return "";
      return String(val).replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\x7F-\x9F]/g, "");
    };

    // Fotoğrafı Word uyumlu uint8 formatına dönüştür (varsa)
    let photoData = null;
    if (p.photoBase64) {
      try {
        const base64String = p.photoBase64.split(",")[1];
        if (base64String) {
          photoData = Uint8Array.from(atob(base64String), c => c.charCodeAt(0));
        }
      } catch (imgErr) {
        console.warn("Fotoğraf dönüştürme hatası:", imgErr);
        photoData = null;
      }
    }

    const doc = new Document({
      creator: "Tokat Siber",
      title: "Kişi Kartı",
      sections: [{
        properties: {
          page: {
            margin: {
              top: 850,      // 1,5 cm
              bottom: 850,   // 1,5 cm
              left: 1440,    // 2,54 cm
              right: 850,    // 1,5 cm
            },
          },
        },
        children: [
          new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: { after: 200 },
            children: [
              new TextRun({
                text: "ŞÜPHELİ PROFİL BİLGİLERİ",
                bold: true,
                size: 28,
                font: "Times New Roman",
              }),
            ],
          }),
          new Table({
            width: { size: 100, type: WidthType.PERCENTAGE },
            borders: {
              top: { style: BorderStyle.SINGLE, size: 6, color: "000000" },
              bottom: { style: BorderStyle.SINGLE, size: 6, color: "000000" },
              left: { style: BorderStyle.SINGLE, size: 6, color: "000000" },
              right: { style: BorderStyle.SINGLE, size: 6, color: "000000" },
              insideHorizontal: { style: BorderStyle.SINGLE, size: 6, color: "000000" },
              insideVertical: { style: BorderStyle.SINGLE, size: 6, color: "000000" },
            },
            rows: [
              // Satır 1: Fotoğraf (rowSpan: 7), TCKN Etiket, TCKN Değer
              new TableRow({
                children: [
                  new TableCell({
                    rowSpan: 7,
                    width: { size: 30, type: WidthType.PERCENTAGE },
                    margins: { top: 0, bottom: 0, left: 0, right: 0 },
                    verticalAlign: VerticalAlign.CENTER,
                    children: photoData ? [
                      new Paragraph({
                        alignment: AlignmentType.CENTER,
                        children: [
                          new ImageRun({
                            data: photoData,
                            type: "jpg",
                            transformation: { width: 180, height: 235 }
                          })
                        ]
                      })
                    ] : [
                       new Paragraph({ children: [new TextRun({ text: "FOTOĞRAF YOK", font: "Times New Roman" })], alignment: AlignmentType.CENTER })
                    ],
                  }),
                  new TableCell({
                    width: { size: 25, type: WidthType.PERCENTAGE },
                    verticalAlign: VerticalAlign.CENTER,
                    margins: { top: 100, bottom: 100, left: 100, right: 100 },
                    children: [new Paragraph({ children: [new TextRun({ text: "TCKN/YKN", bold: true, size: 22, font: "Times New Roman" })] })],
                  }),
                  new TableCell({
                    width: { size: 45, type: WidthType.PERCENTAGE },
                    verticalAlign: VerticalAlign.CENTER,
                    margins: { top: 100, bottom: 100, left: 100, right: 100 },
                    children: [new Paragraph({ children: [new TextRun({ text: safeText(p.tckn).replace("_NOT_FOUND",""), bold: safeText(p.tckn) === "KAYIT YOK_NOT_FOUND", size: 22, font: "Times New Roman" })] })],
                  })
                ]
              }),
              // Satır 2: ADI
              new TableRow({
                children: [
                  new TableCell({
                    verticalAlign: VerticalAlign.CENTER,
                    margins: { top: 100, bottom: 100, left: 100, right: 100 },
                    children: [new Paragraph({ children: [new TextRun({ text: "ADI", bold: true, size: 22, font: "Times New Roman" })] })],
                  }),
                  new TableCell({
                    verticalAlign: VerticalAlign.CENTER,
                    margins: { top: 100, bottom: 100, left: 100, right: 100 },
                    children: [new Paragraph({ children: [new TextRun({ text: safeText(p.ad).replace("_NOT_FOUND",""), bold: safeText(p.ad) === "KAYIT YOK_NOT_FOUND", size: 22, font: "Times New Roman" })] })],
                  })
                ]
              }),
              // Satır 3: SOYADI
              new TableRow({
                children: [
                  new TableCell({
                    verticalAlign: VerticalAlign.CENTER,
                    margins: { top: 100, bottom: 100, left: 100, right: 100 },
                    children: [new Paragraph({ children: [new TextRun({ text: "SOYADI", bold: true, size: 22, font: "Times New Roman" })] })],
                  }),
                  new TableCell({
                    verticalAlign: VerticalAlign.CENTER,
                    margins: { top: 100, bottom: 100, left: 100, right: 100 },
                    children: [new Paragraph({ children: [new TextRun({ text: safeText(p.soyad).replace("_NOT_FOUND",""), bold: safeText(p.soyad) === "KAYIT YOK_NOT_FOUND", size: 22, font: "Times New Roman" })] })],
                  })
                ]
              }),
              // Satır 4: ANNE-BABA ADI
              new TableRow({
                children: [
                  new TableCell({
                    verticalAlign: VerticalAlign.CENTER,
                    margins: { top: 100, bottom: 100, left: 100, right: 100 },
                    children: [new Paragraph({ children: [new TextRun({ text: "ANNE-BABA ADI", bold: true, size: 22, font: "Times New Roman" })] })],
                  }),
                  new TableCell({
                    verticalAlign: VerticalAlign.CENTER,
                    margins: { top: 100, bottom: 100, left: 100, right: 100 },
                    children: [new Paragraph({ children: [new TextRun({ text: safeText(`${p.anneAdi} - ${p.babaAdi}`).replace("_NOT_FOUND","").replace("_NOT_FOUND",""), bold: safeText(`${p.anneAdi} - ${p.babaAdi}`) === "KAYIT YOK_NOT_FOUND - KAYIT YOK_NOT_FOUND", size: 22, font: "Times New Roman" })] })],
                  })
                ]
              }),
              // Satır 5: DOĞUM TARİHİ/YERİ
              new TableRow({
                children: [
                  new TableCell({
                    verticalAlign: VerticalAlign.CENTER,
                    margins: { top: 100, bottom: 100, left: 100, right: 100 },
                    children: [new Paragraph({ children: [new TextRun({ text: "DOĞUM TARİHİ/YERİ", bold: true, size: 22, font: "Times New Roman" })] })],
                  }),
                  new TableCell({
                    verticalAlign: VerticalAlign.CENTER,
                    margins: { top: 100, bottom: 100, left: 100, right: 100 },
                    children: [new Paragraph({ children: [new TextRun({ text: safeText(`${p.dogumTarihi} / ${p.dogumYeri}`).replace("_NOT_FOUND","").replace("_NOT_FOUND",""), bold: safeText(`${p.dogumTarihi} / ${p.dogumYeri}`) === "KAYIT YOK_NOT_FOUND / KAYIT YOK_NOT_FOUND", size: 22, font: "Times New Roman" })] })],
                  })
                ]
              }),
              // Satır 6: NÜFUSA KAYITLI OLDUĞU İL
              new TableRow({
                children: [
                  new TableCell({
                    verticalAlign: VerticalAlign.CENTER,
                    margins: { top: 100, bottom: 100, left: 100, right: 100 },
                    children: [new Paragraph({ children: [new TextRun({ text: "NÜFUSA KAYITLI OLDUĞU İL", bold: true, size: 22, font: "Times New Roman" })] })],
                  }),
                  new TableCell({
                    verticalAlign: VerticalAlign.CENTER,
                    margins: { top: 100, bottom: 100, left: 100, right: 100 },
                    children: [new Paragraph({ children: [new TextRun({ text: safeText(p.nkoIl).replace("_NOT_FOUND",""), bold: safeText(p.nkoIl) === "KAYIT YOK_NOT_FOUND", size: 22, font: "Times New Roman" })] })],
                  })
                ]
              }),
              // Satır 7: MEDENİ DURUM/ ÇOCUK BİLGİSİ
              new TableRow({
                children: [
                  new TableCell({
                    verticalAlign: VerticalAlign.CENTER,
                    margins: { top: 100, bottom: 100, left: 100, right: 100 },
                    children: [new Paragraph({ children: [new TextRun({ text: "MEDENİ DURUM/ ÇOCUK BİLGİSİ", bold: true, size: 22, font: "Times New Roman" })] })],
                  }),
                  new TableCell({
                    verticalAlign: VerticalAlign.CENTER,
                    margins: { top: 100, bottom: 100, left: 100, right: 100 },
                    children: [new Paragraph({ children: [new TextRun({ text: safeText(`${p.medeniDurum} - ${p.cocukSayisi || "0"}`).replace("_NOT_FOUND",""), bold: safeText(`${p.medeniDurum} - ${p.cocukSayisi || "0"}`) === "KAYIT YOK_NOT_FOUND - 0", size: 22, font: "Times New Roman" })] })],
                  })
                ]
              }),
              // Aşağıdaki Satırlar
              ...[
                ["İLETİŞİM BİLGİSİ", formatTelefonlar(p.telefonlar)],
                ["ADRES", p.adres],
                showParentsJob ? ["BABA MESLEĞİ", p.babaMeslek] : null,
                showParentsJob ? ["ANNE MESLEĞİ", p.anneMeslek] : null,
                ["SAĞLIK BİLGİSİ (Kanser hastası, Yatalak, Engelli)", "KAYIT YOK_NOT_FOUND"],
                ["EĞİTİM DURUMU", "KAYIT YOK_NOT_FOUND"],
                ["İŞ BİLGİSİ (Bilinen)", p.isMeslekKisa],
                ["SGK KAYDI", p.isMeslek],
                ["CEZA EVİ", "KAYIT YOK_NOT_FOUND"],
                ["SİLAH RUHSAT BİLGİSİ", formatSilah(p.silah)],
                ["ARAÇ", formatAraclar(p.araclar)],
                ["ARAÇ PTS KAYDI ( 3 AYLIK)", "KAYIT YOK_NOT_FOUND"],
                ["YURTDIŞI GİRİŞ ÇIKIŞ KAYDI", formatYurtdisi(p.yurtDisi)],
                ["OTEL KAYDI 12 AYLIK", formatOteller(p.konaklama)],
                ["TAPU BİLGİSİ", "KAYIT YOK_NOT_FOUND"],
                ["ARANMA KAYDI", "KAYIT YOK_NOT_FOUND"],
                ["SUÇ KAYDI", formatSuclar(p.suclar)]
              ].filter(Boolean).map(([label, value], idx) => {
                let finalVal = (value && typeof value === "string" && value.includes("_NOT_FOUND")) 
                    ? value 
                    : (idx >= 1 ? turkishSentenceCase(safeText(value)) : safeText(value));
                    
                if (typeof value === "string" && value === "KAYIT YOK_NOT_FOUND") {
                   // _NOT_FOUND will be stripped below, we just need to bypass uppercase rule
                } else if (typeof finalVal === "string" && finalVal.toUpperCase() === "KAYIT YOK") {
                  finalVal = "KAYIT YOK";
                } else if (label === "ARAÇ" && finalVal && finalVal !== "KAYIT YOK_NOT_FOUND") {
                  finalVal = finalVal.split('\n').map(line => 
                    line.replace(/^- ([^\s]+)/, (match, p1) => '- ' + trBuyuk(p1))
                  ).join('\n');
                } else if (label === "SİLAH RUHSAT BİLGİSİ" && value) {
                  finalVal = safeText(value);
                }

                return new TableRow({
                  children: [
                    new TableCell({
                      width: { size: 30, type: WidthType.PERCENTAGE },
                      verticalAlign: VerticalAlign.CENTER,
                      margins: { top: 100, bottom: 100, left: 100, right: 100 },
                      children: [new Paragraph({ children: [new TextRun({ text: label, bold: true, size: 22, font: "Times New Roman" })] })],
                    }),
                    new TableCell({
                      columnSpan: 2,
                      width: { size: 70, type: WidthType.PERCENTAGE },
                      verticalAlign: VerticalAlign.CENTER,
                      margins: { top: 100, bottom: 100, left: 100, right: 100 },
                      children: finalVal === "KAYIT YOK_NOT_FOUND" 
                        ? [new Paragraph({ 
                            alignment: label === "SUÇ KAYDI" ? AlignmentType.JUSTIFIED : undefined,
                            children: [new TextRun({ text: "KAYIT YOK", bold: true, size: 22, font: "Times New Roman" })] 
                          })]
                        : finalVal.split("\n").map(line => 
                        new Paragraph({ 
                          alignment: label === "SUÇ KAYDI" ? AlignmentType.JUSTIFIED : undefined,
                          children: [new TextRun({ text: line.replace("_NOT_FOUND", ""), size: 22, font: "Times New Roman" })] 
                        })
                      ),
                    })
                  ]
                });
              })
            ],
          }),
        ],
      }],
    });

    const temizAd = safeText(p.ad).replace(/[<>:"/\\|?*]/g, "").trim();
    const temizSoyad = trBuyuk(safeText(p.soyad)).replace(/[<>:"/\\|?*]/g, "").trim();
    const dosyaOnEki = `${temizAd} ${temizSoyad}`;

    // 1) Word belgesini indir
    const blob = await Packer.toBlob(doc);
    await dosyaKaydet(blob, `${dosyaOnEki} Kişi Kartı.docx`);

    // 2) Fotoğrafı JPG olarak indir (varsa)
    if (p.photoBase64) {
      try {
        const fetchRes = await fetch(p.photoBase64);
        const jpgBlob = await fetchRes.blob();
        await dosyaKaydet(jpgBlob, `${dosyaOnEki}.jpg`);
      } catch (imgErr) {
        console.warn("Fotoğraf indirilemedi:", imgErr);
      }
    }
  };

  // ─── RENDER ───────────────────────────────────────────────────────────────
  return (
    <div style={{
      display: "flex",
      flexDirection: "column",
      width: "100%",
      height: "100%",
      minHeight: 0,
      background: "#111827"
    }}>

      {/* ── Üst Bar ── */}
      <div style={{
        display: "flex",
        alignItems: "center",
        justifyContent: "space-between",
        padding: "0.6rem 1.25rem",
        background: "#1f2937",
        borderBottom: "1px solid #374151",
        flexShrink: 0,
        gap: "1rem",
        flexWrap: "wrap"
      }}>
        <div style={{ display: "flex", alignItems: "center", gap: "0.75rem" }}>
          {/* PDF Yükle butonu */}
          <label style={{
            display: "inline-flex",
            alignItems: "center",
            gap: "0.4rem",
            padding: "0.42rem 1rem",
            background: "#3b82f6",
            border: "none",
            borderRadius: "6px",
            color: "#fff",
            fontSize: "0.85rem",
            fontWeight: "600",
            cursor: "pointer",
            whiteSpace: "nowrap"
          }}>
            <span>📄</span> PDF Seç
            <input
              type="file"
              accept=".pdf"
              onChange={handleFileUpload}
              ref={fileInputRef}
              style={{ display: "none" }}
            />
          </label>

          {pdfObjectUrl && (
            <span style={{ fontSize: "0.8rem", color: "#9ca3af" }}>
              {isParsing ? "⏳ Ayrıştırılıyor..." : "✅ PDF yüklendi"}
            </span>
          )}
        </div>

        <div style={{ display: "flex", alignItems: "center", gap: "0.75rem", flexWrap: "wrap" }}>
          {/* Klasör seç */}
          <button
            onClick={klasorSec}
            style={{
              padding: "0.42rem 0.85rem",
              background: downloadDirHandle ? "#166534" : "#374151",
              border: `1px solid ${downloadDirHandle ? "#16a34a" : "#4b5563"}`,
              borderRadius: "6px",
              cursor: "pointer",
              fontSize: "0.82rem",
              fontWeight: "600",
              color: downloadDirHandle ? "#d1fae5" : "#e5e7eb",
              display: "flex",
              alignItems: "center",
              gap: "0.35rem",
              whiteSpace: "nowrap"
            }}
          >
            <span>📁</span>
            {downloadDirHandle ? (downloadDirName ? `✓ ${downloadDirName}` : "Klasör Değiştir") : "İndirme Klasörü Seç"}
          </button>

          {/* Anne-Baba Mesleği */}
          <label style={{
            display: "inline-flex",
            alignItems: "center",
            gap: "0.4rem",
            cursor: "pointer",
            userSelect: "none",
            fontSize: "0.82rem",
            color: "#e5e7eb",
            whiteSpace: "nowrap"
          }}>
            <input
              type="checkbox"
              id="showParentsJob"
              checked={showParentsJob}
              onChange={(e) => setShowParentsJob(e.target.checked)}
              style={{ cursor: "pointer", accentColor: "#3b82f6" }}
            />
            Anne-Baba Mesleği
          </label>

          {/* Word İndir */}
          {person && (
            <button
              onClick={() => generateWordDocument(person)}
              style={{
                padding: "0.42rem 1rem",
                background: "#16a34a",
                border: "none",
                borderRadius: "6px",
                color: "#fff",
                fontSize: "0.85rem",
                fontWeight: "600",
                cursor: "pointer",
                whiteSpace: "nowrap"
              }}
            >
              📥 Word İndir
            </button>
          )}
        </div>
      </div>

      {/* ── Hata Mesajı ── */}
      {error && (
        <div style={{
          background: "#7f1d1d",
          color: "#fecaca",
          padding: "0.6rem 1.25rem",
          fontSize: "0.85rem",
          flexShrink: 0
        }}>
          {error}
        </div>
      )}

      {/* ── Split Panel ── */}
      <div style={{
        display: "flex",
        flex: 1,
        minHeight: 0,
        overflow: "hidden"
      }}>

        {/* ── Sol Panel: Orijinal PDF ── */}
        <div style={{
          flex: "0 0 50%",
          display: "flex",
          flexDirection: "column",
          borderRight: "1px solid #374151",
          background: "#1a1f2e",
          minHeight: 0
        }}>
          <div style={{
            padding: "0.5rem 1rem",
            background: "#1f2937",
            borderBottom: "1px solid #374151",
            display: "flex",
            alignItems: "center",
            gap: "0.5rem",
            flexShrink: 0
          }}>
            <input
              type="checkbox"
              id="origPdfChk"
              defaultChecked
              readOnly
              style={{ accentColor: "#3b82f6" }}
            />
            <label htmlFor="origPdfChk" style={{ fontSize: "0.82rem", fontWeight: "600", color: "#e5e7eb", cursor: "default" }}>
              Orijinal PDF
            </label>
          </div>

          <div style={{
            flex: 1,
            display: "flex",
            alignItems: "center",
            justifyContent: "center",
            minHeight: 0,
            overflow: "hidden"
          }}>
            {pdfObjectUrl ? (
              <iframe
                src={`${pdfObjectUrl}#toolbar=0&navpanes=0&scrollbar=1&view=FitH`}
                title="PDF Önizleme"
                style={{
                  width: "100%",
                  height: "100%",
                  border: "none",
                  display: "block"
                }}
              />
            ) : (
              <div style={{
                display: "flex",
                flexDirection: "column",
                alignItems: "center",
                gap: "1rem",
                color: "#6b7280"
              }}>
                <svg width="56" height="56" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.2">
                  <path d="M14 2H6a2 2 0 00-2 2v16a2 2 0 002 2h12a2 2 0 002-2V8z"/>
                  <polyline points="14 2 14 8 20 8"/>
                  <line x1="12" y1="12" x2="12" y2="16"/>
                  <line x1="10" y1="14" x2="14" y2="14"/>
                </svg>
                <p style={{ margin: 0, fontSize: "0.88rem", textAlign: "center" }}>
                  Kişi PDF dosyasını yükleyin
                </p>
                <label style={{
                  padding: "0.45rem 1.25rem",
                  background: "#2563eb",
                  color: "#fff",
                  borderRadius: "6px",
                  cursor: "pointer",
                  fontSize: "0.85rem",
                  fontWeight: "600"
                }}>
                  PDF Seç
                  <input
                    type="file"
                    accept=".pdf"
                    onChange={handleFileUpload}
                    style={{ display: "none" }}
                  />
                </label>
              </div>
            )}
          </div>
        </div>

        {/* ── Sağ Panel: Kişi Kartı Önizlemesi ── */}
        <div style={{
          flex: "0 0 50%",
          display: "flex",
          flexDirection: "column",
          background: "#111827",
          minHeight: 0
        }}>
          <div style={{
            padding: "0.5rem 1rem",
            background: "#1f2937",
            borderBottom: "1px solid #374151",
            display: "flex",
            alignItems: "center",
            gap: "0.5rem",
            flexShrink: 0
          }}>
            <input
              type="checkbox"
              id="wordOnizlemeChk"
              defaultChecked
              readOnly
              style={{ accentColor: "#3b82f6" }}
            />
            <label htmlFor="wordOnizlemeChk" style={{ fontSize: "0.82rem", fontWeight: "600", color: "#e5e7eb", cursor: "default" }}>
              Kişi Kartı Önizlemesi
            </label>
            <div style={{ marginLeft: "auto", display: "flex", alignItems: "center", gap: "0.5rem" }}>
              <button 
                onClick={() => setZoomLevel(z => Math.max(0.5, z - 0.1))}
                style={{ background: "#374151", color: "#fff", border: "none", borderRadius: "4px", width: "24px", height: "24px", cursor: "pointer", display: "flex", alignItems: "center", justifyContent: "center" }}
                title="Uzaklaştır"
              >-</button>
              <span style={{ color: "#e5e7eb", fontSize: "0.82rem", minWidth: "40px", textAlign: "center" }}>{Math.round(zoomLevel * 100)}%</span>
              <button 
                onClick={() => setZoomLevel(z => Math.min(2, z + 0.1))}
                style={{ background: "#374151", color: "#fff", border: "none", borderRadius: "4px", width: "24px", height: "24px", cursor: "pointer", display: "flex", alignItems: "center", justifyContent: "center" }}
                title="Yakınlaştır"
              >+</button>
            </div>
          </div>

          <div style={{
            flex: 1,
            overflowY: "auto",
            padding: "1rem",
            minHeight: 0
          }}>
            {isParsing && (
              <div style={{
                display: "flex",
                flexDirection: "column",
                alignItems: "center",
                justifyContent: "center",
                height: "100%",
                color: "#9ca3af",
                gap: "0.75rem"
              }}>
                <div style={{
                  width: "36px",
                  height: "36px",
                  border: "3px solid #374151",
                  borderTop: "3px solid #3b82f6",
                  borderRadius: "50%",
                  animation: "spin 0.8s linear infinite"
                }} />
                <p style={{ margin: 0, fontSize: "0.85rem" }}>PDF ayrıştırılıyor...</p>
              </div>
            )}

            {!isParsing && !person && (
              <div style={{
                display: "flex",
                flexDirection: "column",
                alignItems: "center",
                justifyContent: "center",
                height: "100%",
                color: "#6b7280",
                gap: "0.75rem"
              }}>
                <svg width="48" height="48" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.2">
                  <rect x="3" y="3" width="18" height="18" rx="2"/>
                  <path d="M7 7h10M7 11h10M7 15h6"/>
                </svg>
                <p style={{ margin: 0, fontSize: "0.88rem", textAlign: "center" }}>
                  Kart önizlemesi burada görünecek
                </p>
                <p style={{ margin: 0, fontSize: "0.78rem", color: "#4b5563", textAlign: "center" }}>
                  PDF yüklendiğinde kişi kartı otomatik oluşturulur
                </p>
              </div>
            )}

            {person && (() => {
              const renderVal = (v) => {
                if (typeof v === "string" && v === "KAYIT YOK_NOT_FOUND") return <strong style={{ color: "#dc2626" }}>KAYIT YOK</strong>;
                if (typeof v === "string") return v.replace("_NOT_FOUND", "");
                return v;
              };

              return (
                <div style={{
                  background: "#fff",
                  borderRadius: "8px",
                  overflow: "hidden",
                  boxShadow: "0 4px 12px rgba(0,0,0,0.3)",
                  zoom: zoomLevel,
                  width: "850px",
                  maxWidth: "100%",
                  margin: "0 auto"
                }}>
                  {/* DİKKAT Uyarısı */}
                  <div style={{
                    background: "#fef2f2",
                    color: "#dc2626",
                    border: "1px solid #f87171",
                    padding: "0.75rem 1rem",
                    fontSize: "0.82rem",
                    lineHeight: "1.5"
                  }}>
                    <strong>DİKKAT:</strong> Bu sayfadaki verilerin doğruluğu/kesinliği ayrıca ilgili projelerden teyit edilmelidir. Koyu renkli olarak <strong>"KAYIT YOK"</strong> ibareli veriler kaynak PDF dosyasında bu alana ait veri bölümünün mevcut olmadığı anlamına gelmektedir. Bu verilerin ayrıca projelerden araştırılması gerekmektedir.
                  </div>

                  {/* Kişi Kartı Tablosu */}
                  <div style={{ padding: "1rem" }}>
                    <h3 style={{
                      textAlign: "center",
                      fontSize: "1.15rem",
                      fontWeight: "bold",
                      marginBottom: "0.75rem",
                      color: "#000",
                      fontFamily: "'Times New Roman', Times, serif"
                    }}>ŞÜPHELİ PROFİL BİLGİLERİ</h3>

                    <table style={{
                      width: "100%",
                      tableLayout: "fixed",
                      wordWrap: "break-word",
                      borderCollapse: "collapse",
                      border: "1px solid #000",
                      fontFamily: "'Times New Roman', Times, serif",
                      fontSize: "0.85rem"
                    }}>
                      <tbody>
                        <tr>
                          <td rowSpan={7} style={{ width: "30%", border: "1px solid #000", padding: 0, verticalAlign: "top" }}>
                            {person.photoBase64 ? (
                              <img
                                src={person.photoBase64}
                                alt="Kişi"
                                style={{ display: "block", width: "100%", height: "auto" }}
                              />
                            ) : (
                              <div style={{ minHeight: "180px", display: "flex", alignItems: "center", justifyContent: "center", color: "#6b7280", fontSize: "0.8rem" }}>FOTOĞRAF YOK</div>
                            )}
                          </td>
                          <td style={{ width: "25%", border: "1px solid #000", padding: "5px", fontWeight: "bold" }}>TCKN/YKN</td>
                          <td style={{ width: "45%", border: "1px solid #000", padding: "5px" }}>{renderVal(person.tckn)}</td>
                        </tr>
                        <tr>
                          <td style={{ border: "1px solid #000", padding: "5px", fontWeight: "bold" }}>ADI</td>
                          <td style={{ border: "1px solid #000", padding: "5px" }}>{renderVal(person.ad)}</td>
                        </tr>
                        <tr>
                          <td style={{ border: "1px solid #000", padding: "5px", fontWeight: "bold" }}>SOYADI</td>
                          <td style={{ border: "1px solid #000", padding: "5px" }}>{renderVal(person.soyad)}</td>
                        </tr>
                        <tr>
                          <td style={{ border: "1px solid #000", padding: "5px", fontWeight: "bold" }}>ANNE-BABA ADI</td>
                          <td style={{ border: "1px solid #000", padding: "5px" }}>
                            {(() => {
                              const b = `${person.anneAdi} - ${person.babaAdi}`;
                              return b === "KAYIT YOK_NOT_FOUND - KAYIT YOK_NOT_FOUND"
                                ? <strong style={{ color: "#dc2626" }}>KAYIT YOK - KAYIT YOK</strong>
                                : b.replace(/_NOT_FOUND/g, "");
                            })()}
                          </td>
                        </tr>
                        <tr>
                          <td style={{ border: "1px solid #000", padding: "5px", fontWeight: "bold" }}>DOĞUM TARİHİ/YERİ</td>
                          <td style={{ border: "1px solid #000", padding: "5px" }}>
                            {(() => {
                              const b = `${person.dogumTarihi} / ${person.dogumYeri}`;
                              return b === "KAYIT YOK_NOT_FOUND / KAYIT YOK_NOT_FOUND"
                                ? <strong style={{ color: "#dc2626" }}>KAYIT YOK / KAYIT YOK</strong>
                                : b.replace(/_NOT_FOUND/g, "");
                            })()}
                          </td>
                        </tr>
                        <tr>
                          <td style={{ border: "1px solid #000", padding: "5px", fontWeight: "bold" }}>NÜFUSA KAYITLI OLDUĞU İL</td>
                          <td style={{ border: "1px solid #000", padding: "5px" }}>{renderVal(person.nkoIl)}</td>
                        </tr>
                        <tr>
                          <td style={{ border: "1px solid #000", padding: "5px", fontWeight: "bold" }}>MEDENİ DURUM/ ÇOCUK BİLGİSİ</td>
                          <td style={{ border: "1px solid #000", padding: "5px" }}>
                            {(() => {
                              const b = `${person.medeniDurum} - ${person.cocukSayisi || "0"}`;
                              return b === "KAYIT YOK_NOT_FOUND - 0"
                                ? <strong style={{ color: "#dc2626" }}>KAYIT YOK - 0</strong>
                                : b.replace(/_NOT_FOUND/g, "");
                            })()}
                          </td>
                        </tr>

                        {[
                          ["İLETİŞİM BİLGİSİ", formatTelefonlar(person.telefonlar)],
                          ["ADRES", person.adres],
                          showParentsJob ? ["BABA MESLEĞİ", person.babaMeslek] : null,
                          showParentsJob ? ["ANNE MESLEĞİ", person.anneMeslek] : null,
                          ["SAĞLIK BİLGİSİ (Kanser hastası, Yatalak, Engelli)", "KAYIT YOK_NOT_FOUND"],
                          ["EĞİTİM DURUMU", "KAYIT YOK_NOT_FOUND"],
                          ["İŞ BİLGİSİ (Bilinen)", person.isMeslekKisa],
                          ["SGK KAYDI", person.isMeslek],
                          ["CEZA EVİ", "KAYIT YOK_NOT_FOUND"],
                          ["SİLAH RUHSAT BİLGİSİ", formatSilah(person.silah)],
                          ["ARAÇ", formatAraclar(person.araclar)],
                          ["ARAÇ PTS KAYDI ( 3 AYLIK)", "KAYIT YOK_NOT_FOUND"],
                          ["YURTDIŞI GİRİŞ ÇIKIŞ KAYDI", formatYurtdisi(person.yurtDisi)],
                          ["OTEL KAYDI 12 AYLIK", formatOteller(person.konaklama)],
                          ["TAPU BİLGİSİ", "KAYIT YOK_NOT_FOUND"],
                          ["ARANMA KAYDI", "KAYIT YOK_NOT_FOUND"],
                          ["SUÇ KAYDI", formatSuclar(person.suclar)]
                        ].filter(Boolean).map(([label, value], idx) => (
                          <tr key={idx}>
                            <td style={{ border: "1px solid #000", padding: "5px", width: "30%", fontWeight: "bold" }}>
                              {label}
                            </td>
                            <td colSpan={2} style={{
                              border: "1px solid #000",
                              padding: "5px",
                              width: "70%",
                              whiteSpace: "pre-wrap",
                              textAlign: label === "SUÇ KAYDI" ? "justify" : "left"
                            }}>
                              {(() => {
                                let finalVal = idx >= 1 ? turkishSentenceCase(value) : value;
                                if (typeof value === "string" && value === "KAYIT YOK_NOT_FOUND") {
                                  return <strong style={{ color: "#dc2626" }}>KAYIT YOK</strong>;
                                } else if (typeof finalVal === "string" && finalVal.toUpperCase() === "KAYIT YOK") {
                                  finalVal = "KAYIT YOK";
                                } else if (label === "ARAÇ" && finalVal) {
                                  finalVal = finalVal.split('\n').map(line =>
                                    line.replace(/^- ([^\s]+)/, (match, p1) => '- ' + trBuyuk(p1))
                                  ).join('\n');
                                } else if (label === "SİLAH RUHSAT BİLGİSİ" && value) {
                                  finalVal = value;
                                }
                                if (typeof finalVal === "string") return finalVal.replace(/_NOT_FOUND/g, "");
                                return finalVal;
                              })()}
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>

                    {/* Alt Butonlar */}
                    <div style={{ display: "flex", justifyContent: "flex-end", gap: "0.75rem", marginTop: "1rem" }}>
                      <button
                        style={{
                          padding: "0.4rem 1.1rem",
                          background: "#f1f5f9",
                          border: "1px solid #cbd5e1",
                          borderRadius: "6px",
                          color: "#475569",
                          fontSize: "0.82rem",
                          fontWeight: "500",
                          cursor: "pointer"
                        }}
                        onClick={() => setPerson(null)}
                      >
                        İptal / Yeni Yükle
                      </button>
                      <button
                        style={{
                          padding: "0.4rem 1.1rem",
                          background: "#e11d48",
                          border: "2px solid #9f1239",
                          borderRadius: "6px",
                          color: "#fff",
                          fontSize: "0.82rem",
                          fontWeight: "600",
                          cursor: "pointer"
                        }}
                        onClick={() => generateWordDocument(person)}
                      >
                        📥 Word + Fotoğraf İndir
                      </button>
                    </div>
                  </div>
                </div>
              );
            })()}
          </div>
        </div>
      </div>

      {/* Spinner animasyonu için style */}
      <style>{`
        @keyframes spin {
          to { transform: rotate(360deg); }
        }
      `}</style>
    </div>
  );
};

export default PdfKisiKartiModal;
