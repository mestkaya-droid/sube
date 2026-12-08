import * as pdfjsLib from 'pdfjs-dist'

// PDF.js worker yolunu ayarla (JBIG2 WASM dosyalarını bulabilmesi için public/pdfjs kullanıyoruz)
pdfjsLib.GlobalWorkerOptions.workerSrc = '/pdfjs/pdf.worker.min.mjs'

export interface ParsedPdfRecord {
  kullanici?: string
  platform?: string
  ad_soyad?: string
  tc_kimlik?: string
  url?: string
  adres?: string
  dogum_tarihi?: string
  suc_konusu?: string
  rapor_tarihi?: string
  rawText: string
  isScanned: boolean
  previewBase64?: string[]
}

/**
 * PDF dosyasından tüm metni çeker (sayfa sayfa)
 */
export async function extractTextFromPdf(file: File): Promise<string> {
  const arrayBuffer = await file.arrayBuffer()
  const pdf = await pdfjsLib.getDocument({ 
    data: arrayBuffer.slice(0),
    wasmUrl: '/pdfjs/',
    standardFontDataUrl: '/pdfjs/standard_fonts/',
  }).promise
  const pageTexts: string[] = []

  for (let i = 1; i <= pdf.numPages; i++) {
    const page = await pdf.getPage(i)
    const content = await page.getTextContent()
    
    // İçeriği sadece metin olanları al ve gereksiz boşlukları kırpma, ancak tamamen boş olanları atla
    const items = content.items.filter((item: any) => 'str' in item && item.str.trim().length > 0)
    
    // PDF koordinat sisteminde (0,0) genellikle sol alt köşededir.
    // Yani Y değeri büyük olan daha yukarıdadır.
    // X değeri küçük olan daha soldadır.
    items.sort((a: any, b: any) => {
      const yA = a.transform[5]
      const yB = b.transform[5]
      
      // 5 birimden küçük farkları aynı satır olarak değerlendir
      if (Math.abs(yA - yB) > 5) {
        return yB - yA // Büyük Y önce (Yukarıdan Aşağıya)
      }
      
      const xA = a.transform[4]
      const xB = b.transform[4]
      return xA - xB // Küçük X önce (Soldan Sağa)
    })

    let text = ''
    let lastY = -1
    for (const rawItem of items) {
      const item: any = rawItem
      const currentY = item.transform[5]
      if (lastY !== -1 && Math.abs(lastY - currentY) > 5) {
        text += '\n' // Farklı satıra geçildi
      } else if (lastY !== -1) {
        text += ' ' // Aynı satır
      }
      text += item.str.trim()
      lastY = currentY
    }
    
    pageTexts.push(text)
  }

  return pageTexts.join('\n\n')
}

/**
 * Metinden çeşitli alan örüntülerini çeker
 * "Alan Adı: Değer" formatını ve tablo/form yapılarını destekler
 */
function extract(text: string, patterns: RegExp[]): string | undefined {
  for (const pattern of patterns) {
    const match = text.match(pattern)
    if (match?.[1]?.trim()) return match[1].trim()
  }
  return undefined
}

/**
 * Ham metni parse ederek yapılandırılmış kayıt oluşturur
 */
export function parsePdfText(rawText: string): ParsedPdfRecord {
  const t = rawText.replace(/\s+/g, ' ')

  // Metin yeterince kısa/boşsa taranmış PDF olabilir
  const isScanned = rawText.replace(/\s/g, '').length < 100

  // Kullanıcı / Hesap: "KONU: <hesap> İsimli" veya "<hesap> isimli/rumuzlu" kalıbından
  const kullanici = (() => {
    // Kullanıcı talebi: KONU kısmından sonra tırnak ("") içindeki metni öncelikli al
    const mQuotes = t.match(/KONU\s*:.*?["“”](.+?)["“”]/i)
    if (mQuotes?.[1]?.trim()) return mQuotes[1].trim()
    
    // Fallback 1: KONU: ... İsimli → aralarındaki her şeyi al, trim et
    const m = t.match(/KONU\s*[:;|\-]?\s*(.+?)\s+[İiIı]simli/i)
    if (m?.[1]?.trim()) return m[1].replace(/["“”]/g, '').trim()

    // Fallback 2: Paragraf başındaki "... isimli/rumuzlu" kalıbı
    const mRumuz = t.match(/(?:hakk[ıiIİ]nda\s+)?([A-ZÇĞİÖŞÜa-zçğıöşü0-9@._\-\s()]{2,70}?)\s+[İiIı]simli\s*[\/|]\s*rumuzlu/i)
    if (mRumuz?.[1]?.trim()) return mRumuz[1].replace(/^(?:hesab[ıiIİ]|hakk[ıiIİ]nda)\s+/i, '').replace(/["“”]/g, '').trim()

    // Fallback 3: bilinen etiket formatları
    const fallback = extract(t, [
      /[Kk]ullan[ıi]c[ıi]\s*(?:Ad[ıi]|URL)?\s*[:\-]\s*([\w\d._@]+)/,
      /[Hh]esap\s*[:\-]\s*([\w\d._@]+)/,
      /(@[\w\d._]{3,})/,
    ])
    return fallback
  })()

  const platform = extract(t, [
    // Kullanıcı talebi: "Kullanıcı Hesabı" kelimesinden önceki kelimeyi al
    /([A-ZÇĞİÖŞÜa-zçğıöşü0-9]+)\s+Kullan[ıi]c[ıi]\s*Hesab[ıi]/i,
    /[Pp]latform\s*[:\-]\s*([\w\s]+?)(?:\s{2,}|\n|,|$)/,
    /\b(Telegram|Twitter|Instagram|Facebook|TikTok|YouTube|WhatsApp|Discord|Reddit|LinkedIn|Onlyfans|VK|Snapchat)\b/i,
  ])

  // Ad Soyad: "doğumlu Cihan KAYA (TC:...)" veya etiket tabanlı kalıplar
  const ad_soyad = extract(t, [
    // POLNET EKİP BİLGİLERİ tablosu: "Adı Soyadı Ahmet Mehmet Doğum Tarihi..."
    /[Aa]d[ıi]\s*[Ss]oyad[ıi]\s*[:\-]?\s*([A-ZÇĞİÖŞÜa-zçğıöşü]+(?:\s+[A-ZÇĞİÖŞÜa-zçğıöşü]+){1,4})\s*(?:Do[gğ]um|Anne|Baba|TC|Vatanda|N[üu]fus)/i,
    /[Aa]d[ıi]\s*[Ss]oyad[ıi]\s*[:\-]\s*([A-ZÇĞİÖŞÜa-zçğıöşü]+(?:\s+[A-ZÇĞİÖŞÜa-zçğıöşü]+){1,3})/,
    /[İi]sim\s*[:\-]\s*([A-ZÇĞİÖŞÜa-zçğıöşü]+(?:\s+[A-ZÇĞİÖŞÜa-zçğıöşü]+)+)/,
    /[Ss]üpheli\s*[:\-]\s*([A-ZÇĞİÖŞÜa-zçğıöşü]+(?:\s+[A-ZÇĞİÖŞÜa-zçğıöşü]+)+)/,
    // "doğumlu Ad SOYAD (TC:" kalıbı – Siber İstihbarat Notu formatı
    /do[gğ]umlu\s+([A-ZÇĞİÖŞÜa-zçğıöşü]+(?:\s+[A-ZÇĞİÖŞÜ][A-ZÇĞİÖŞÜa-zçğıöşü]*){1,3})\s*(?:\(|TC)/,
  ])

  const tc_kimlik = extract(t, [
    /[Tt][Cc]\s*(?:[Kk]imlik\s*[Nn]o)?\s*[:\-]?\s*(\d{11})/,
    /[Vv]atanda[sş]l[ıi]k\s*[Nn]o\s*[:\-]?\s*(\d{11})/i,
    /(\b\d{11}\b)/,
  ])

  // URL Çıkarma: Birden fazla satıra bölünmüş olabilir. Boşlukları temizleyerek al.
  let url = (() => {
    const lines = rawText.split('\n').map(l => l.trim()).filter(l => l.length > 0);
    for (let i = 0; i < lines.length; i++) {
      const match = lines[i].match(/https?:\/\//);
      if (match) {
        let combined = lines[i].substring(match.index!);
        // Sadece bir alt satıra kadar kontrol et (kullanıcı talebi)
        for (let j = 1; j <= 1; j++) {
          if (i + j < lines.length) {
            const nextLine = lines[i + j];
            // Durma koşulları (yeni bir alana geçildiyse)
            if (/^(Do[gğ]um|TC|Adres|Ad|Soyad|[İi]kamet|Su[çc]|Tarih|Rapor|Platform|Hesap|Kimlik)/i.test(nextLine)) break;
            if (/^.{1,20}:/.test(nextLine)) break; // Etiket (örn: "Adı Soyadı:")
            if (/^\d{11}$/.test(nextLine.replace(/\s+/g, ''))) break; // TC Kimlik
            if (/^\d{1,2}[\/\.\-]\d{1,2}[\/\.\-]\d{2,4}/.test(nextLine)) break; // Tarih
            if (/[ÇĞİÖŞÜçğışöşü]/.test(nextLine)) break; // URL'de Türkçe karakter olmaz
            
            combined += nextLine;
          }
        }
        return combined.replace(/\s+/g, '');
      }
    }
    
    // Fallback
    return extract(t, [
      /[Uu][Rr][Ll]\s*[:\-]\s*(https?:\/\/\S+)/,
      /(https?:\/\/[^\s,;]+)/,
      /[Ss]ite\s*[:\-]\s*((?:www\.)?[\w\-]+\.[\w.]+)/,
    ]);
  })();

  const adres = (() => {
    const ikametMatch = t.match(/şahs[ıi]n\s+([^\n,;.]+?)\s+adresinde\s+ikamet/i);
    const nufusMatch = t.match(/n[üu]fusa\s+kay[ıi]tl[ıi]\s+oldu[ğg]u\s+yer\s+([^\n,;.]+?)\s+adresinde/i);
    if (ikametMatch && ikametMatch[1]) {
      const ikametAdr = ikametMatch[1].split('|')[0].trim();
      const nufusAdr = nufusMatch?.[1]?.split('|')[0]?.trim();
      if (nufusAdr && /k[ıi]br[ıi]s|yurt\s*d[ıi][şs][ıi]|almanya|fransa|hollanda|ingiltere|bel[çc]ika|avusturya/i.test(ikametAdr)) {
        return `${ikametAdr} (Nüfus: ${nufusAdr})`;
      }
      return ikametAdr;
    }
    if (nufusMatch && nufusMatch[1]) {
      return nufusMatch[1].split('|')[0].trim();
    }
    const m = t.match(/şahs[ıi]n\s+([^\n,;.]+?)\s+adresinde/i);
    if (m && m[1]) {
      const parts = m[1].split('|');
      const addressPart = parts[0].trim();
      const ilIlceMatch = addressPart.match(/([a-zA-ZÇĞİÖŞÜçğışöşü]+(?:\s+[a-zA-ZÇĞİÖŞÜçğışöşü]+)?\s*\/\s*[a-zA-ZÇĞİÖŞÜçğışöşü]+(?:\s+[a-zA-ZÇĞİÖŞÜçğışöşü]+)?)\s*$/);
      if (ilIlceMatch && ilIlceMatch[1]) {
        return ilIlceMatch[1].trim();
      }
      return addressPart;
    }
    return extract(t, [
      /[Mm]ernis\s*[Aa]dresi\/?(?:[Tt]arihi)?\s*[:\-]?\s*(.*?)\s*[Nn]üfusa/i,
      /[Aa]dres\s*[:\-]\s*(.{10,80}?)(?:\n|[A-Z]{2,}|$)/,
      /[İi]kamet\s*[:\-]\s*(.{10,80}?)(?:\n|$)/,
    ]);
  })();

  // Rapor tarihi: doğum tarihiyle karışmasın – önce hesapla
  const rapor_tarihi = (() => {
    // Öncelik: "Arz." ifadesinden sonra gelen tarih (rapor tarihi)
    const arz = t.match(/\bArz\s*[.:]?\s*(\d{1,2})\s*[\/\.\-]\s*(\d{1,2})\s*[\/\.\-]\s*(\d{4})/i)
    if (arz) return `${arz[1].padStart(2, '0')}.${arz[2].padStart(2, '0')}.${arz[3]}`
    // Sonra açık etiketle ara
    const labeled = extract(t, [
      /[Rr]apor\s*[Tt]arihi\s*[:\-]\s*(\d{1,2}[\/\.\-]\d{1,2}[\/\.\-]\d{2,4})/,
      /[Tt]arih\s*[:\-]\s*(\d{1,2}[\/\.\-]\d{1,2}[\/\.\-]\d{2,4})/,
    ])
    if (labeled) return labeled
    // Etiket yoksa: doğum tarihi bağlamı dışındaki tarihleri bul
    const allDates = [...t.matchAll(/(\d{1,2}[\/\.\-]\d{1,2}[\/\.\-]\d{4})/g)]
    for (const m of allDates) {
      const idx = m.index ?? 0
      const ctx = t.slice(Math.max(0, idx - 30), idx + 30)
      if (!ctx.match(/do[gğ]um/i)) return m[1].replace(/[\/\-]/g, '.')
    }
    return undefined
  })()

  const rawDogum = extract(t, [
    /(\d{1,2}[\/\.\-]\d{1,2}[\/\.\-]\d{4})\s+[A-ZÇĞİÖŞÜa-zçğışöşü\s\/\-]{1,40}?\s*do[gğ]umlu/i,
    /[Dd]o[gğ]um\s*(?:[Tt]arihi|Y[ıi]l[ıi]|Yeri)?(?:[^\d]*)\s*(\d{1,2}[\/\.\-]\d{1,2}[\/\.\-]\d{2,4})/i,
    /[Dd]o[gğ]um\s*[Tt]arihi\s*[:\-]\s*(\d{1,2}[\/\.\-]\d{1,2}[\/\.\-]\d{2,4})/,
    /[Dd][:\-]\s*(\d{1,2}[\/\.\-]\d{1,2}[\/\.\-]\d{2,4})/,
  ]) || (() => {
    // "1979/Kurucaşile doğumlu" veya "1979 Kurucaşile doğumlu"
    const yearOnly = t.match(/\b(19\d{2}|20[012]\d)\s*(?:[\/\-]\s*[A-ZÇĞİÖŞÜa-zçğıöşü\s]{2,35}|\s+[A-ZÇĞİÖŞÜa-zçğıöşü\s]{2,35}?)\s*do[gğ]umlu/i)
    if (yearOnly) return `01.01.${yearOnly[1]}`
    // Serbest arama: Eğer raporda 19xx veya 20xx ile biten 3 parçalı bir tarih varsa (ve rapor tarihi değilse)
    const dates = [...t.matchAll(/(\d{1,2}[/.-]\d{1,2}[/.-](?:19\d{2}|20\d{2}))/g)]
    if (dates.length > 0) {
      const d = dates[0][1].replace(/[\/\-]/g, '.')
      if (d !== rapor_tarihi) return d
    }
    return undefined
  })()
  const dogum_tarihi = rawDogum ? rawDogum.replace(/[\/\-]/g, '.') : undefined

  // Geçmiş adli sicil / arşiv kayıtlarını ("... suçlarından hakkında işlem yapıldığı") suç konusu aramasından çıkar
  const cleanTextForCrime = t.replace(/(?:adresinde\s+kayd[ıi]n[ıi]n\s+bulundu[ğg]u\s*,\s*)?["'(].+?su[çc]lar[ıi]ndan\s+hakk[ıi]nda\s+i[şs]lem\s+yap[ıi]ld[ıi][ğg][ıi]/ig, '')

  // Suç konusu: doğrudan etiket veya KONU satırı + anahtar kelimeler
  const suc_konusu = extract(cleanTextForCrime, [
    /[Ss]u[çc]\s*[Kk]onusu\s*[:\-]\s*(.{5,60}?)(?:\n|[A-Z]{2,}|$)/,
    /[Ss]u[çc]\s*T[üu]r[üu]\s*[:\-]\s*(.{5,60}?)(?:\n|$)/,
    // "KONU: ... Propaganda" veya "Terör Propagandası" gibi kapsamlı KONU satırı
    /[Kk][Oo][Nn][Uu]\s*:\s*.{0,80}?(Terör Propagandas[ıi]|Yasa D[ıi][şs][ıi] Bahis|Müstehcenlik|Doland[ıi]r[ıi]c[ıi]l[ıi]k|Fidye|DDoS|FETÖ|PKK|DEAŞ|[Ss]iber Suç|[Hh]acker|Propaganda)/i,
    // KONU satırının tamamını al (platform/hesap bilgisinin sonrasındaki konu kısmı)
    /[Kk][Oo][Nn][Uu]\s*:.*?[İi]simli.*?(?:[Pp]latform|[Hh]esabı)\s+([A-ZÇĞİÖŞÜa-zçğışöşü\s]+Propaganda[a-zçğışöşü\s]*)/,
  ])

  return {
    kullanici,
    platform,
    ad_soyad,
    tc_kimlik,
    url,
    adres,
    dogum_tarihi,
    suc_konusu,
    rapor_tarihi,
    rawText,
    isScanned,
  }
}

export async function parsePdfFile(file: File): Promise<ParsedPdfRecord> {
  const rawText = await extractTextFromPdf(file)
  const parsed = parsePdfText(rawText)

  // Önizleme için sayfaların küçük görüntülerini oluştur
  try {
    const arrayBuffer = await file.arrayBuffer()
    const pdf = await pdfjsLib.getDocument({ 
      data: arrayBuffer.slice(0),
      wasmUrl: '/pdfjs/',
      standardFontDataUrl: '/pdfjs/standard_fonts/',
    }).promise
    
    parsed.previewBase64 = []
    const numPages = Math.min(pdf.numPages, 10) // En fazla 10 sayfa
    
    for (let i = 1; i <= numPages; i++) {
      const page = await pdf.getPage(i)
      const scale = 750 / page.getViewport({ scale: 1 }).width
      const viewport = page.getViewport({ scale })
      
      const canvas = document.createElement('canvas')
      canvas.width = viewport.width
      canvas.height = viewport.height
      
      const ctx = canvas.getContext('2d')
      if (ctx) {
        await page.render({ canvasContext: ctx, viewport }).promise
        parsed.previewBase64.push(canvas.toDataURL('image/jpeg', 0.5))
      }
    }
  } catch (e) {
    console.error('PDF Önizleme oluşturulamadı:', e)
  }

  return parsed
}
