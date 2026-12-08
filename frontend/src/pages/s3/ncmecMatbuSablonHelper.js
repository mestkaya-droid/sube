import { s3Storage } from "./s3Storage.js";
import { SYNC_ANAHTAR_NCMEC_MATBU_SABLONLAR } from "./syncArsivAnahtarlari.js";

export const ORIJINAL_FORMAT_ID = "standart_orijinal";
export const AKTIF_FORMAT_YEREL_ANAHTAR = "ncmec_secili_format_id_v1";

/**
 * Oturumdaki kullanıcının Büro Amiri (chief / buro_amiri) veya Sistem Yöneticisi (admin)
 * yetkisine sahip olup olmadığını kontrol eder.
 */
export function buroAmiriYetkiliMi() {
  try {
    const authRaw = localStorage.getItem("auth-storage");
    if (authRaw) {
      const parsed = JSON.parse(authRaw);
      const user = parsed?.state?.user || parsed?.user;
      if (user) {
        const rol = String(user.role || user.roles?.[0]?.name || "").toLowerCase().trim();
        if (rol === "admin" || rol === "chief" || rol === "buro_amiri" || rol === "amir") {
          return true;
        }
        return false;
      }
    }
    return localStorage.getItem("tokat_admin_mi") === "true";
  } catch {
    return false;
  }
}

/** Şablon düzenleyicide tek tıkla eklenebilen dinamik veri etiketleri */
export const DINAMIK_DEGISKENLER = [
  { kod: "{{raporNo}}", etiket: "Rapor No", aciklama: "CyberTipline rapor numarası" },
  { kod: "{{platform}}", etiket: "Platform / ESP", aciklama: "Bildiren sosyal medya / hizmet sağlayıcı adı" },
  { kod: "{{kurumTuru}}", etiket: "Kurum Türü", aciklama: "sosyal medya platformu / çevrimiçi hizmet sağlayıcısı" },
  { kod: "{{olayTuru}}", etiket: "Olay Türü", aciklama: "Rapor konusu olay sınıflandırması" },
  { kod: "{{olayTarihiTsi}}", etiket: "Olay Tarihi (TSİ)", aciklama: "Olayın gerçekleştiği TSİ tarih ve saat" },
  { kod: "{{ncmecAlisTarihi}}", etiket: "Rapor Alış (TSİ)", aciklama: "Raporun sisteme intikal ettiği TSİ zaman" },
  { kod: "{{kullaniciAdi}}", etiket: "Kullanıcı Adı", aciklama: "Şüpheli ekran / kullanıcı adı" },
  { kod: "{{espId}}", etiket: "ESP Kullanıcı ID", aciklama: "Platform içi benzersiz hesap kimliği" },
  { kod: "{{telefon}}", etiket: "Telefon (GSM)", aciklama: "Şüpheli birincil telefon numarası" },
  { kod: "{{telefonDogrulama}}", etiket: "GSM + Doğrulama", aciklama: "Doğrulama zamanıyla birlikte GSM numarası" },
  { kod: "{{eposta}}", etiket: "E-Posta", aciklama: "Şüpheli e-posta adresi" },
  { kod: "{{epostaPrefix}}", etiket: "E-Posta Kökü", aciklama: "E-posta adresinin @ işaretinden önceki kısmı" },
  { kod: "{{profilUrl}}", etiket: "Profil URL", aciklama: "Şüpheli profil bağlantısı" },
  { kod: "{{ipAdresi}}", etiket: "Erişim IP (:Port)", aciklama: "Şüpheli birincil erişim IP adresi ve varsa portu" },
  { kod: "{{yuklemeIp}}", etiket: "Yükleme IP", aciklama: "Dosyanın yüklendiği kaynak IP adresi" },
  { kod: "{{yuklemeTarihiTsi}}", etiket: "Yükleme Tarihi (TSİ)", aciklama: "Dosyanın yüklendiği TSİ tarih ve saat" },
  { kod: "{{dosyaAdi}}", etiket: "Dosya Adı", aciklama: "İncelenen medya / ek dosyanın adı" },
  { kod: "{{dosyaMd5}}", etiket: "MD5 Hash", aciklama: "Dosyanın MD5 özet değeri" },
  { kod: "{{kategori}}", etiket: "Kategori (A1/B1)", aciklama: "Dosya sınıflandırma kodu" },
  { kod: "{{dosyaSayisi}}", etiket: "Dosya Sayısı", aciklama: "Raporda yer alan toplam dosya adedi" },
  { kod: "{{videoSuresi}}", etiket: "Medya Süresi", aciklama: "KDM panelinden girilen medya süresi" },
  { kod: "{{hatSahibi}}", etiket: "Hat Sahibi Adı", aciklama: "Sorgu panelindeki hat sahibi ad soyadı" },
  { kod: "{{tckn}}", etiket: "Hat Sahibi TCKN", aciklama: "Sorgu panelindeki T.C. Kimlik Numarası" },
  { kod: "{{dogumYeriYili}}", etiket: "Doğum Yeri/Tarihi", aciklama: "Hat sahibi doğum yeri ve tarihi" },
  { kod: "{{mernisAdresi}}", etiket: "MERNİS Adresi", aciklama: "Şahsın açık adres bilgisi" },
  { kod: "{{fiiliAdSoyad}}", etiket: "Fiili Kullanıcı", aciklama: "Varsa fiili kullanıcı, yoksa hat sahibi adı" },
  { kod: "{{fiiliTckn}}", etiket: "Fiili TCKN", aciklama: "Varsa fiili kullanıcı TCKN, yoksa hat sahibi TCKN" },
  { kod: "{{sayfaSayisi}}", etiket: "Sayfa Sayısı", aciklama: "Düzenlenen raporun sayfa adedi" },
  { kod: "{{gununTarihi}}", etiket: "Günün Tarihi", aciklama: "Rapor tanzim tarihi (GG.AA.YYYY)" }
];

/** Rapor içerisinde matbu metin bağlanabilen hedef bölümler */
export const HEDEF_BOLUMLER = [
  { id: "header", ad: "Rapor Üst Bilgisi (Header) Altı" },
  { id: "execSummary", ad: "Yönetici Özeti Altı" },
  { id: "esp", ad: "Elektronik Servis Sağlayıcı (ESP) Bilgileri Altı" },
  { id: "incident", ad: "Olay Bilgileri Altı" },
  { id: "webpage", ad: "Web Sayfası / URL Bölümü Altı" },
  { id: "chat", ad: "Sohbet / Anlık Mesajlaşma Bölümü Altı" },
  { id: "supheli", ad: "Şüpheli Bilgileri Tablosu Altı" },
  { id: "alici", ad: "Alıcı (Recipient) Bilgileri Tablosu Altı" },
  { id: "cocukMagdur", ad: "Mağdur Bilgileri Tablosu Altı" },
  { id: "additionalInfo", ad: "Raporlama ESP Ek Bilgiler Bölümü Altı" },
  { id: "ufSummary", ad: "Yüklenen Dosya Özeti Altı" },
  { id: "secBExplanation", ad: "Bölüm B — Coğrafi Konum Açıklaması Altı" },
  { id: "secBFurtherInfo", ad: "Bölüm B — Yüklenen Dosyalar Ek Bilgiler Altı" },
  { id: "geo", ad: "Bölüm B — Geo-Lookup (IP Konum) Tablosu Altı" },
  { id: "secBDeconfliction", ad: "Bölüm B — Sistem Eşleşme Sorgulaması Altı" },
  { id: "secCIntro", ad: "Bölüm C — Giriş Bölümü Altı" },
  { id: "secCFilesNotViewed", ad: "Bölüm C — Görüntülenmeyen Dosyalar Altı" },
  { id: "secCNote", ad: "Bölüm C — Analist Notu Altı" },
  { id: "sectionD", ad: "Bölüm D — Kolluk Temas Bilgileri Altı" }
];

export function bolumIdEslesiyorMu(gercekBolumId, sablonBolumId) {
  if (!gercekBolumId || !sablonBolumId) return false;
  if (gercekBolumId === sablonBolumId) return true;
  if (sablonBolumId === "supheli" && /^(supheli|sahis)[-_]/i.test(gercekBolumId)) return true;
  if (sablonBolumId === "alici" && /^alici[-_]/i.test(gercekBolumId)) return true;
  if (sablonBolumId === "cocukMagdur" && /^cocukMagdur[-_]/i.test(gercekBolumId)) return true;
  if (sablonBolumId === "geo" && /^geo[-_]/i.test(gercekBolumId)) return true;
  if (sablonBolumId === "secCNote" && /^secCNote[-_]/i.test(gercekBolumId)) return true;
  return false;
}

export function orijinalStandartFormatOlustur() {
  return {
    id: ORIJINAL_FORMAT_ID,
    ad: "📌 Standart (Orijinal) Format",
    aciklama: "Sistemin orijinal kurumsal inceleme ve analiz raporu düzeni (Silinemez / her zaman geri dönülebilir).",
    yerlesik: true,
    kilitli: true,
    giris: {
      mod: "orijinal",
      baslik: "İNCELEME VE ANALİZ RAPORU",
      altBaslik: "{{raporNo}} Numaralı NCMEC Raporuna Konu Hesap, Dosya ve Diğer Bilgiler;",
      maddeler: []
    },
    dosyaAlt: {
      mod: "orijinal",
      aktifSablonId: "orijinal",
      sablonlar: []
    },
    bolumEkleri: [],
    sonuc: {
      mod: "orijinal",
      baslik: "{{raporNo}} Numaralı NCMEC Raporu Analizinde;",
      ekKonum: "kapanis_oncesi",
      maddeler: []
    }
  };
}

export function hazirKisaOnIncelemeFormatiOlustur() {
  return {
    id: "hazir_kisa_on_inceleme",
    ad: "📄 Kısa Ön İnceleme Formatı",
    aciklama: "Özet giriş ve temel teknik bulgu maddelerinden oluşan hızlı ön değerlendirme şablonu.",
    yerlesik: true,
    kilitli: false,
    giris: {
      mod: "ozel",
      baslik: "ÖN İNCELEME VE TEKNİK ANALİZ TUTANAĞI",
      altBaslik: "{{raporNo}} Numaralı Uluslararası Bildirim Raporuna İlişkin Teknik Bulgular;",
      maddeler: [
        {
          id: "g_kisa_1",
          aktif: true,
          kirmizi: false,
          metin:
            "Siber Suçlarla Mücadele Daire Başkanlığının ilgi sayılı yazısı ekinde Şube Müdürlüğümüze gönderilen **{{raporNo}}** numaralı uluslararası bildirim raporu üzerinde yapılan teknik incelemede; raporda yer alan UTC zaman damgaları +3 saat eklenerek Türkiye Saati (TSİ) dilimine dönüştürülmüş ve açık/kapalı kaynak sorgulamaları aşağıda çıkarılmıştır."
        }
      ]
    },
    dosyaAlt: {
      mod: "ozel",
      aktifSablonId: "dosya_kisa_1",
      sablonlar: [
        {
          id: "dosya_kisa_1",
          ad: "Kısa Teknik Dosya Özeti",
          paragraflar: [
            "{{platform}} adlı {{kurumTuru}} tarafından bildirilen {{dosyaAdi}} (MD5: {{dosyaMd5}}) isimli dosyanın {{yuklemeTarihiTsi}} tarihinde {{kullaniciAdi}} (ID: {{espId}}) hesabı üzerinden {{yuklemeIp}} IP adresi kullanılarak işlem gördüğü tespit edilmiştir."
          ]
        }
      ]
    },
    bolumEkleri: [],
    sonuc: {
      mod: "ozel",
      baslik: "{{raporNo}} Numaralı Raporun Genel Değerlendirmesinde;",
      ekKonum: "kapanis_oncesi",
      maddeler: [
        {
          id: "s_kisa_1",
          aktif: true,
          kirmizi: false,
          metin:
            "**{{raporNo}}** numaralı raporun **{{platform}}** adlı {{kurumTuru}} tarafından oluşturulduğu, olayın **{{olayTarihiTsi}}** tarihinde gerçekleştiği, bildirilen **{{kullaniciAdi}}** (ID: {{espId}}) hesabında **{{telefon}}** iletişim numarası ile **{{eposta}}** adresinin kayıtlı olduğu ve hesaba **{{ipAdresi}}** IP adresi üzerinden erişim sağlandığı anlaşılmıştır."
        },
        {
          id: "s_kisa_2",
          aktif: true,
          kirmizi: true,
          metin:
            "Hesaba girişin yapıldığı {{ipAdresi}} IP adresinin abone ve CGNAT/port bilgilerinin tespiti amacıyla ilgili erişim sağlayıcı kuruma müzekkere yazılması değerlendirilmiştir."
        },
        {
          id: "s_kisa_3",
          aktif: true,
          kirmizi: false,
          metin:
            "Kayıtlı **{{telefon}}** numaralı hattın yapılan sistem sorgusunda **{{dogumYeriYili}}** doğumlu, **{{tckn}}** T.C. Kimlik Numaralı **{{hatSahibi}}** adına kayıtlı olduğu ve MERNİS adresinin **{{mernisAdresi}}** olduğu tespit edilmiştir."
        },
        {
          id: "s_kisa_4",
          aktif: true,
          kirmizi: false,
          metin:
            "İşbu ön inceleme ve analiz raporu {{sayfaSayisi}} sayfa olarak tanzim edilerek imza altına alınmıştır. {{gununTarihi}}"
        }
      ]
    }
  };
}

export function varsayilanSablonVeritabaniOlustur() {
  return {
    version: 1,
    varsayilanFormatId: ORIJINAL_FORMAT_ID,
    formatlar: [orijinalStandartFormatOlustur(), hazirKisaOnIncelemeFormatiOlustur()]
  };
}

export function matbuSablonVeritabaniOku() {
  const temel = varsayilanSablonVeritabaniOlustur();
  try {
    const ham = s3Storage.getItem(SYNC_ANAHTAR_NCMEC_MATBU_SABLONLAR);
    if (!ham) return temel;
    const parsed = JSON.parse(ham);
    if (!parsed || !Array.isArray(parsed.formatlar)) return temel;

    // Orijinal standart format her zaman ilk sırada ve bozulmamış olarak korunur
    const digerFormatlar = parsed.formatlar.filter((f) => f && f.id && f.id !== ORIJINAL_FORMAT_ID);
    const kisaVarMi = digerFormatlar.some((f) => f.id === "hazir_kisa_on_inceleme");
    const tumFormatlar = [
      orijinalStandartFormatOlustur(),
      ...(!kisaVarMi && !parsed.kisaSilindi ? [hazirKisaOnIncelemeFormatiOlustur()] : []),
      ...digerFormatlar
    ];

    const varsayilanId = tumFormatlar.some((f) => f.id === parsed.varsayilanFormatId)
      ? parsed.varsayilanFormatId
      : ORIJINAL_FORMAT_ID;

    return {
      version: Number(parsed.version || 1),
      varsayilanFormatId: varsayilanId,
      kisaSilindi: Boolean(parsed.kisaSilindi),
      formatlar: tumFormatlar
    };
  } catch {
    return temel;
  }
}

export function matbuSablonVeritabaniKaydet(yeniDb) {
  const kisaVarMi = (yeniDb?.formatlar || []).some((f) => f?.id === "hazir_kisa_on_inceleme");
  const diger = (yeniDb?.formatlar || []).filter((f) => f && f.id && f.id !== ORIJINAL_FORMAT_ID);
  const temizFormatlar = [orijinalStandartFormatOlustur(), ...diger];
  const varsayilanFormatId = temizFormatlar.some((f) => f.id === yeniDb?.varsayilanFormatId)
    ? yeniDb.varsayilanFormatId
    : ORIJINAL_FORMAT_ID;

  const kaydedilecek = {
    version: Number(yeniDb?.version || 1) + 1,
    guncellemeTarihi: new Date().toISOString(),
    varsayilanFormatId,
    kisaSilindi: !kisaVarMi,
    formatlar: temizFormatlar
  };
  s3Storage.setItem(SYNC_ANAHTAR_NCMEC_MATBU_SABLONLAR, JSON.stringify(kaydedilecek));
  return kaydedilecek;
}

const CEVRIMICI_HIZMET_SAGLAYICI_RE =
  /\b(Google|Gmail|Google\s+Photos|Google\s+Drive|Microsoft|OneDrive|Bing|Outlook|Hotmail|Live\.com|Yahoo|Oath|Apple|iCloud|Dropbox|MEGA|Mega\s+Limited|Cloudflare|Amazon|AWS|Yandex|Proton|ProtonMail|MediaFire|4shared|Imgur|Adobe)\b/i;

/**
 * Bildirim yapan kuruluşun sosyal medya platformu mu yoksa çevrimiçi hizmet sağlayıcısı mı
 * olduğunu ve standart metinlerde kullanılacak kurumsal ibareleri çözümler.
 */
export function espKurumBilgisiCoz(veri, dosyaObj = null, zorlaEspAdi = "") {
  const hamEsp = String(
    zorlaEspAdi || veri?.esp?.gonderen || veri?.esp?.gondenici || veri?.espAdi || ""
  ).trim();

  let espAdi = hamEsp || "_____";
  const espM = espAdi.match(
    /(Instagram|Facebook|WhatsApp|Snapchat|TikTok|Discord|Telegram|Pinterest|Threads|Reddit|YouTube|Twitch|Bigo\s*Live|Bigo|Tango|Azar|Yubo|Omegle|Kik|Viber|Google|Microsoft|OneDrive|Bing|Outlook|Skype|Yahoo|Apple|iCloud|Dropbox|MEGA|Cloudflare|Amazon|Yandex|Proton|MediaFire|Twitter|X\s+Corp|\bX\b|Meta)/i
  );
  if (espM) {
    const yakalanan = espM[1].trim();
    if (/^X\s+Corp$/i.test(yakalanan)) espAdi = "X";
    else if (/^Bigo$/i.test(yakalanan)) espAdi = "Bigo Live";
    else if (/^mega$/i.test(yakalanan)) espAdi = "MEGA";
    else espAdi = yakalanan;
  } else if (/Snap\s+Inc/i.test(espAdi)) {
    espAdi = "Snapchat";
  }

  let urunAdi = String(veri?.urunAdi || "").trim();
  if (!urunAdi && dosyaObj?.ekBilgi) {
    const urunM =
      dosyaObj.ekBilgi.match(/Sent\s+in\s+product:\s*([^\n\r]+)/i) ||
      dosyaObj.ekBilgi.match(/Üründe\s+[Gg]önderildi:\s*([^\n\r]+)/i);
    if (urunM) urunAdi = urunM[1].trim();
  }
  if (!urunAdi) {
    const ekKaynak = `${veri?.additionalMetin || ""}\n${veri?.ekBilgiAciklamaTr || ""}`;
    const googleAltM =
      ekKaynak.match(/stored\s+in\s+(Google\s+[A-Za-z0-9_ -]+?)\s+infrastructure/i) ||
      ekKaynak.match(/içeriğin\s+(Google\s+[A-Za-z0-9_ -]+?)\s+altyapısında/i);
    if (googleAltM) {
      urunAdi = googleAltM[1].trim();
    }
  }

  // YouTube tek başına ESP olarak geçtiyse sosyal medya/video platformu kabul et; Google vb. ise çevrimiçi hizmet sağlayıcısı
  const cevrimiciHizmetMi =
    !/^YouTube$/i.test(espAdi) &&
    (CEVRIMICI_HIZMET_SAGLAYICI_RE.test(espAdi) || CEVRIMICI_HIZMET_SAGLAYICI_RE.test(hamEsp));

  const kurumTuru = cevrimiciHizmetMi ? "çevrimiçi hizmet sağlayıcısı" : "sosyal medya platformu";

  const dosyaGirisCumlesi = `${espAdi} adlı ${kurumTuru} tarafından raporlanarak NCMEC isimli STK’ ya bildirilen, yukarıda ekran görüntüsü sunulan dosya üzerinde yapılan incelemede;`;

  let dosyaUygulamaIbaresi = "";
  if (cevrimiciHizmetMi) {
    if (urunAdi && urunAdi.toLowerCase() !== espAdi.toLowerCase()) {
      dosyaUygulamaIbaresi = `${espAdi} adlı çevrimiçi hizmet sağlayıcısına ait ${urunAdi} hizmeti üzerinden`;
    } else {
      dosyaUygulamaIbaresi = `${espAdi} adlı çevrimiçi hizmet sağlayıcısı üzerinden`;
    }
  } else {
    const gosterilenUrun = urunAdi || espAdi;
    dosyaUygulamaIbaresi = `${espAdi} adlı sosyal medya platformu uygulaması olan ${gosterilenUrun} uygulaması üzerinden`;
  }

  return {
    espAdi,
    urunAdi: urunAdi || espAdi,
    cevrimiciHizmetMi,
    kurumTuru,
    dosyaGirisCumlesi,
    dosyaUygulamaIbaresi
  };
}

/** Rapordaki gerçek alan değerlerinden şablon sözlüğü üretir */
export function raporDegiskenSozluguOlustur(veri, kdmBilgi = {}, dosyaObj = null) {
  const s = (veri?.supheliler && veri.supheliler[0]) || (veri?.sahislar && veri.sahislar[0]) || {};
  const ilkDosya = dosyaObj || (veri?.dosyalar && veri.dosyalar[0]) || {};

  const kurumBilgi = espKurumBilgisiCoz(veri, ilkDosya);
  const platform = kurumBilgi.espAdi !== "_____" ? kurumBilgi.espAdi : "________";

  const telefonHam = String(s.telefon || "").split("\n")[0].trim();
  const telefonSade = (telefonHam.match(/\+?\d[\d\s()-]{6,}/) || [telefonHam])[0]?.trim() || "________";
  const telefonDogrulama = telefonHam || "________";

  const epostaTam = String(s.eposta || "").split("\n")[0].trim() || "________";
  const epostaTemiz = (epostaTam.match(/[^\s()]+@[^\s()]+/) || [epostaTam])[0];
  const epostaPrefix = epostaTemiz.includes("@") ? `${epostaTemiz.split("@")[0]}@` : epostaTemiz;

  const ipAna = s.ipAdresi
    ? `${s.ipAdresi}${s.ipPort ? `:${s.ipPort}` : ""}`
    : ilkDosya.yuklemeIp || "________";

  const profilUrl = Array.isArray(s.profilUrl)
    ? s.profilUrl[0] || "________"
    : String(s.profilUrl || "________");

  const hatSahibi = String(kdmBilgi?.adSoyad || "").trim() || "________";
  const tckn = String(kdmBilgi?.tckn || "").trim() || "________";
  const dogumYeriYili = String(kdmBilgi?.dogumYeriYili || "").trim() || "________";
  const mernisAdresi = String(kdmBilgi?.mernisAdresi || "").trim() || "________";
  const fiiliAdSoyad = String(kdmBilgi?.fiiliAdSoyad || "").trim() || hatSahibi;
  const fiiliTckn = String(kdmBilgi?.fiiliTckn || "").trim() || tckn;

  const simdi = new Date();
  const gununTarihi = `${String(simdi.getDate()).padStart(2, "0")}.${String(simdi.getMonth() + 1).padStart(2, "0")}.${simdi.getFullYear()}`;

  return {
    "{{raporNo}}": String(veri?.raporNo || "--------"),
    "{{platform}}": platform,
    "{{kurumTuru}}": kurumBilgi.kurumTuru,
    "{{olayTuru}}": String(veri?.olay?.turTr || veri?.olayTuru || "________"),
    "{{olayTarihiTsi}}": String(veri?.olay?.tarihTsi || veri?.olay?.tarihSaat || "________"),
    "{{ncmecAlisTarihi}}": String(veri?.ncmecAlisTarihi || "________"),
    "{{kullaniciAdi}}": String(s.ekranAdi || s.ad || "________"),
    "{{espId}}": String(s.espId || s.espKullaniciId || "________"),
    "{{telefon}}": telefonSade,
    "{{telefonDogrulama}}": telefonDogrulama,
    "{{eposta}}": epostaTam,
    "{{epostaPrefix}}": epostaPrefix,
    "{{profilUrl}}": profilUrl,
    "{{ipAdresi}}": ipAna,
    "{{yuklemeIp}}": String(ilkDosya.yuklemeIp || ipAna || "________"),
    "{{yuklemeTarihiTsi}}": String(ilkDosya.yuklemeZamaniTsi || ilkDosya.yuklemeZamani || veri?.olay?.tarihTsi || "________"),
    "{{dosyaAdi}}": String(ilkDosya.dosyaAdi || ilkDosya.orijinalDosyaAdi || "________"),
    "{{dosyaMd5}}": String(ilkDosya.md5 || "________"),
    "{{kategori}}": String(ilkDosya.kategoriKodu || ilkDosya.siniflandirma || "________"),
    "{{dosyaSayisi}}": String((veri?.dosyalar && veri.dosyalar.length) || 0),
    "{{videoSuresi}}": String(kdmBilgi?.videoSuresi || "00:00:__"),
    "{{hatSahibi}}": hatSahibi,
    "{{tckn}}": tckn,
    "{{dogumYeriYili}}": dogumYeriYili,
    "{{mernisAdresi}}": mernisAdresi,
    "{{fiiliAdSoyad}}": fiiliAdSoyad,
    "{{fiiliTckn}}": fiiliTckn,
    "{{sayfaSayisi}}": String(kdmBilgi?.sayfaSayisi || "6 (altı)"),
    "{{gununTarihi}}": gununTarihi
  };
}

/** Şablon metnindeki {{...}} etiketlerini rapordaki gerçek verilerle doldurur */
export function sablonMetniDoldur(sablonMetni, veri, kdmBilgi = {}, dosyaObj = null) {
  if (!sablonMetni) return "";
  const sozluk = raporDegiskenSozluguOlustur(veri, kdmBilgi, dosyaObj);
  let sonuc = String(sablonMetni);
  for (const [etiket, deger] of Object.entries(sozluk)) {
    sonuc = sonuc.split(etiket).join(deger);
  }
  return sonuc;
}

/**
 * Açık bir rapordaki canlı metinleri şablon olarak kopyalarken somut değerleri
 * otomatik olarak {{raporNo}}, {{telefon}}, {{ipAdresi}} vb. değişkenlere dönüştürür.
 */
export function canliMetniSablonaDonustur(metin, veri, kdmBilgi = {}, dosyaObj = null) {
  if (!metin || !veri) return String(metin || "");
  const sozluk = raporDegiskenSozluguOlustur(veri, kdmBilgi, dosyaObj);
  let s = String(metin);
  const sirali = [
    ["{{raporNo}}", sozluk["{{raporNo}}"]],
    ["{{telefonDogrulama}}", sozluk["{{telefonDogrulama}}"]],
    ["{{telefon}}", sozluk["{{telefon}}"]],
    ["{{eposta}}", sozluk["{{eposta}}"]],
    ["{{ipAdresi}}", sozluk["{{ipAdresi}}"]],
    ["{{yuklemeIp}}", sozluk["{{yuklemeIp}}"]],
    ["{{dosyaMd5}}", sozluk["{{dosyaMd5}}"]],
    ["{{dosyaAdi}}", sozluk["{{dosyaAdi}}"]],
    ["{{espId}}", sozluk["{{espId}}"]],
    ["{{kullaniciAdi}}", sozluk["{{kullaniciAdi}}"]],
    ["{{tckn}}", sozluk["{{tckn}}"]],
    ["{{hatSahibi}}", sozluk["{{hatSahibi}}"]],
    ["{{platform}}", sozluk["{{platform}}"]],
    ["{{gununTarihi}}", sozluk["{{gununTarihi}}"]]
  ];
  for (const [etiket, deger] of sirali) {
    if (deger && deger !== "________" && deger !== "--------" && deger.length >= 4) {
      s = s.split(deger).join(etiket);
    }
  }
  return s;
}

/**
 * Metin içindeki **kalın** ve *italik* işaretlerini hem önizleme hem Word çıktısı için parçalara ayırır.
 */
export function metinBicimParcalari(metin) {
  const kaynak = String(metin || "");
  if (!kaynak) return [{ text: "", bold: false, italic: false }];
  const parcalar = [];
  const re = /(\*\*[^*]+\*\*|\*[^*]+\*)/g;
  let sonIdx = 0;
  let m;
  while ((m = re.exec(kaynak)) !== null) {
    if (m.index > sonIdx) {
      parcalar.push({ text: kaynak.slice(sonIdx, m.index), bold: false, italic: false });
    }
    const token = m[0];
    if (token.startsWith("**") && token.endsWith("**")) {
      parcalar.push({ text: token.slice(2, -2), bold: true, italic: false });
    } else if (token.startsWith("*") && token.endsWith("*")) {
      parcalar.push({ text: token.slice(1, -1), bold: false, italic: true });
    }
    sonIdx = re.lastIndex;
  }
  if (sonIdx < kaynak.length) {
    parcalar.push({ text: kaynak.slice(sonIdx), bold: false, italic: false });
  }
  return parcalar.length > 0 ? parcalar : [{ text: kaynak, bold: false, italic: false }];
}

/** İlgili rapor bölümü (bolumId) için aktif formatta ve rapora özel eklerde tanımlı matbu paragrafları döndürür */
export function bolumAltMatbuParagraflariGetir(bolumId, aktifFormat, veri, kdmBilgi = {}, raporBolumEkleri = {}) {
  if (!bolumId) return [];
  const ozelDuzenleme = raporBolumEkleri?.[bolumId];
  if (Array.isArray(ozelDuzenleme)) {
    return ozelDuzenleme.map((s) => sablonMetniDoldur(s, veri, kdmBilgi)).filter(Boolean);
  }
  const ekler = Array.isArray(aktifFormat?.bolumEkleri) ? aktifFormat.bolumEkleri : [];
  const eslesenler = ekler.filter((ek) => ek && ek.aktif !== false && bolumIdEslesiyorMu(bolumId, ek.bolumId));
  const sonuc = [];
  for (const ek of eslesenler) {
    const satirlar = Array.isArray(ek.paragraflar)
      ? ek.paragraflar
      : String(ek.metin || "")
          .split("\n")
          .map((x) => x.trim())
          .filter(Boolean);
    for (const s of satirlar) {
      const dolu = sablonMetniDoldur(s, veri, kdmBilgi);
      if (dolu) sonuc.push(dolu);
    }
  }
  return sonuc;
}

/** Dosya altı değerlendirme paragraflarını aktif formata göre üretir */
export function formatliDosyaYorumuOlustur(aktifFormat, orijinalUreticiFn, veri, dosyaObj, kdmBilgi = {}) {
  if (!aktifFormat || aktifFormat.id === ORIJINAL_FORMAT_ID || aktifFormat.dosyaAlt?.mod !== "ozel") {
    return orijinalUreticiFn(veri, dosyaObj, kdmBilgi);
  }
  const sablonlar = Array.isArray(aktifFormat.dosyaAlt?.sablonlar) ? aktifFormat.dosyaAlt.sablonlar : [];
  const seciliId = dosyaObj?.seciliSablonId || aktifFormat.dosyaAlt?.aktifSablonId;
  const seciliSablon = sablonlar.find((x) => x.id === seciliId) || sablonlar[0];
  if (!seciliSablon || !Array.isArray(seciliSablon.paragraflar) || seciliSablon.paragraflar.length === 0) {
    return orijinalUreticiFn(veri, dosyaObj, kdmBilgi);
  }
  return seciliSablon.paragraflar
    .map((p) => sablonMetniDoldur(p, veri, kdmBilgi, dosyaObj).replace(/\*\*|\*/g, ""))
    .filter(Boolean);
}

/** Rapor sonu analiz sonuç paragraflarını aktif formata göre üretir */
export function formatliSonucMetniOlustur(aktifFormat, orijinalParagraflar, veri, kdmBilgi = {}) {
  if (!aktifFormat || aktifFormat.id === ORIJINAL_FORMAT_ID || !aktifFormat.sonuc || aktifFormat.sonuc.mod === "orijinal") {
    return orijinalParagraflar;
  }

  const aktifMaddeler = (aktifFormat.sonuc.maddeler || [])
    .filter((m) => m && m.aktif !== false && String(m.metin || "").trim())
    .map((m) => {
      const dolu = sablonMetniDoldur(m.metin, veri, kdmBilgi);
      return m.kirmizi ? `[KIRMIZI]${dolu}` : dolu;
    });

  if (aktifFormat.sonuc.mod === "ek_maddeli") {
    if (aktifMaddeler.length === 0) return orijinalParagraflar;
    const temel = [...(orijinalParagraflar || [])];
    if (aktifFormat.sonuc.ekKonum === "en_ust") {
      return [...aktifMaddeler, ...temel];
    }
    if (aktifFormat.sonuc.ekKonum === "en_alt" || temel.length === 0) {
      return [...temel, ...aktifMaddeler];
    }
    // Varsayılan: Kapanış ("İş bu...") paragrafından hemen önce ekle
    const sonIdx = temel.length - 1;
    return [...temel.slice(0, sonIdx), ...aktifMaddeler, temel[sonIdx]];
  }

  // mod === "ozel"
  if (aktifMaddeler.length === 0) return orijinalParagraflar;
  return aktifMaddeler;
}
