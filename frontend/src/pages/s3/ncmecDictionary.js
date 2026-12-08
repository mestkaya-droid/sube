/**
 * NCMEC CyberTipline Raporları — Kurumsal Türkçe Adli Terimler Sözlüğü ve Çeviri Motoru
 * Farklı ESP'lerden (Meta, Google, Snapchat, TikTok, X, Microsoft vb.) gelen raporların
 * terimlerini, başlıklarını, rollerini ve veri alanlarını standart Türkçeye çevirir.
 */

// ─── Sabit Rapor Metinleri ───

export const OZET_BASLIK_TR = "Yönetici Özeti";
export const OZET_GIRIS_TR = "Aşağıda, bu CyberTipline raporunda yer alan bilgilere ilişkin kısa bir genel bakış sunulmaktadır:";
export const OZET_NOT_TR = "NCMEC Olay Türü; NCMEC'in bu raporda yer alan bilgiler veya yüklenen dosyalar üzerinde yaptığı inceleme VEYA yüklenen bir ya da daha fazla dosyanın “Hash Eşleşmesi” esas alınarak belirlenmiştir.";

export const NCMEC_TANITIM_TR = "Ulusal Kayıp ve İstismara Uğramış Çocuklar Merkezi (NCMEC), 1984 yılında çocuk savunucuları tarafından kurulmuş, özel ve kâr amacı gütmeyen bir 501(c)(3) kuruluşudur. NCMEC; aileler, mağdurlar, özel kuruluşlar, kolluk kuvvetleri ve kamu için kayıp ve cinsel istismara uğramış çocuk konularında ulusal bir bilgi merkezi ve kaynak merkezi olarak hizmet verir. NCMEC, çocukların cinsel istismarını azaltmak ve gelecekteki mağduriyetleri önlemek amacıyla CyberTipline'ı işletmektedir. NCMEC, kamu üyeleri ile Elektronik Servis Sağlayıcıların CyberTipline'a ilettiği bilgileri kolluk kuvvetlerinin kullanımına sunar ve bu bilgileri, çocuk güvenliği ve önleme çalışmalarıyla ele alınabilecek, çocukları tehlikeye atan çevrimiçi eğilimleri belirlemek için kullanır. NCMEC, program ve hizmetlerini kendi özel misyonu ve ticari faaliyetleri doğrultusunda sunmaktadır. NCMEC, hükümetin veya kolluk kuvvetlerinin yetkisi ya da yönlendirmesi altında hareket etmemektedir. NCMEC, CyberTipline'a iletilen bilgileri araştırmaz ve bu bilgilerin doğruluğunu teyit edemez.";

export const BOLUM_A_BASLIK_TR = "Bölüm A: Bildirilen Bilgiler";
export const BOLUM_A_ACIKLAMA_TR = "Aşağıdaki bilgiler, Bildirimde Bulunan Kişi veya Bildirimde Bulunan Elektronik Servis Sağlayıcı (ESP) tarafından CyberTipline sistemine iletilmiştir. Bölüm A'da yer alan bilgiler, orijinal bildirim kapsamında alınan bilgilerdir. Bölüm A'da \"Olay Türü\" ve \"Olay Tarihi\" dışındaki bilgilerin bildirilmesi isteğe bağlı olup, Bildirimde Bulunan Kişi veya Bildirimde Bulunan ESP'nin inisiyatifiyle gerçekleştirilmiştir.";
export const BOLUM_A_KAPANIS_TR = "Bölüm A burada sona ermektedir. Bu bölümdeki tüm bilgiler CyberTipline sistemine elektronik olarak Bildirimde Bulunan Kişi, NCMEC Çağrı Merkezi veya Bildirimde Bulunan Elektronik Servis Sağlayıcı (ESP) tarafından iletilmiştir. Bölüm A'da yer alan bilgiler, ilk bildirimde alınan bilgilerdir. Bölüm A'daki bilgilerin bildirimi (\"Olay Türü\" ve \"Olay Tarihi\" hariç) isteğe bağlı olup Bildirimde Bulunan Kişi veya Bildirimde Bulunan ESP'nin inisiyatifiyle gerçekleştirilmiştir.";

export const BOLUM_B_BASLIK_TR = "Bölüm B: NCMEC Sistemleri Tarafından Eklenen Otomatik Bilgiler";
export const BOLUM_B_KUTU_TR = "Bir CyberTipline raporunun alınması üzerine NCMEC Sistemleri, Bölüm A'da bildirilen bilgiler üzerinde otomatik işlemler yürütebilir. Bu CyberTipline Raporunun Bölüm B'sinde yer alan bilgiler NCMEC Sistemleri tarafından otomatik olarak üretilmiştir. Siber İpucu Raporu bir kamu üyesi (vatandaş) tarafından gönderilmişse Bölüm B boş olacaktır.";
export const BOLUM_B_ACIKLAMA_BASLIK_TR = "Otomatik Bilgilerin Açıklaması (alfabetik sırayla)";
export const BOLUM_B_GEO_LOOKUP_TR = "Coğrafi Konum Tespiti (Geo-Lookup): Bildirimde bulunan taraf gönüllü olarak bir IP adresi ve/veya telefon numarası bildirdiğinde, NCMEC Sistemleri herkese açık çevrimiçi sorgular aracılığıyla IP adresinin ve/veya telefon numarasının coğrafi konumunu tespit eder. Sorgulama sonuçları aşağıda gösterilmektedir.";
export const BOLUM_B_GEO_NOT_TR = "Coğrafi konum verileri yaklaşık nitelikte olup bir kullanıcının tam konumunu göstermeyebilir. Sağlanan coğrafi konum bilgilerinin kesin olmadığını, ancak bildirimde bulunan tarafça gönüllü olarak sağlanan tanımlayıcılara dayalı olarak güvenilir bir konum tahmini sunduğunu lütfen dikkate alınız.";
export const BOLUM_B_DECONF_BASLIK_TR = "Sistem Eşleşme ve Çakışma Önleme Sorgulaması (Deconfliction)";
export const BOLUM_B_DECONF_NOT_TR = "NCMEC sistemleri, olası eşleşmeleri belirlemek amacıyla Bölüm A'da bildirilen seçilmiş tanımlayıcılar üzerinde, daha önce iletilmiş CyberTipline Raporlarına karşı otomatik sorgular yürütür. Aşağıda, bu raporun PDF'inin oluşturulduğu andaki sorgu sonuçları yer almaktadır. Lütfen aşağıda listelenmeyen tanımlayıcılar için otomatik çakışma önleme sorgularının yürütülmediğini dikkate alınız.";
export const BOLUM_B_KAPANIS_TR = "Bölüm B burada sona ermektedir. Bu CyberTipline Raporunun Bölüm B'sinde yer alan bilgiler, insan müdahalesi olmaksızın otomatik işlemler kullanılarak NCMEC Sistemleri tarafından otomatik olarak üretilmiştir.";

export const BOLUM_C_BASLIK_TR = "Bölüm C: NCMEC Tarafından Sağlanan Ek Bilgiler";
export const BOLUM_C_KUTU_TR = "Bölüm C; NCMEC tarafından toplanan, eklenen veya sağlanan bilgileri içerir. Bu raporla ilgili olarak NCMEC tarafından alınan işlem notlarını veya gerçekleştirilen eylemleri içerebilir. NCMEC'in tüm işlem notları veya eylemleri, NCMEC'in bağımsız politika ve prosedürlerine uygun olarak atılan adımları yansıtır. NCMEC, hiçbir hükümet kurumunun veya kolluk kuvvetinin adına ya da yönlendirmesi altında hareket etmemektedir.";
export const BOLUM_C_DIPNOT_TR = "*NCMEC Sınıflandırması, Bölüm A'da sağlanan bilgilere dayanmaktadır ve bir soruşturmanın tek dayanağı olarak kullanılmamalıdır. Hukuki bir kesinlik veya bağlayıcılık teşkil etmez.";
export const BOLUM_C_ILETISIM_TR = "Bu raporla ilgili daha fazla bilgiye ihtiyaç duymanız halinde lütfen ecuassistance@ncmec.org e-posta adresi veya 1-877-446-2632 (dahili 6702) telefon numarası üzerinden CyberTipline birimi ile iletişime geçiniz.";

export const AY_ADLARI_TR = ["Ocak","Şubat","Mart","Nisan","Mayıs","Haziran","Temmuz","Ağustos","Eylül","Ekim","Kasım","Aralık"];

// ─── Çeviri ve Sözlük Fonksiyonları ───

/**
 * NCMEC Olay Türü metnini kurumsal adli Türkçeye çevirir.
 */
export function olayTuruTr(str) {
  if (!str) return "";
  return str
    .replace(/Child Sexual Exploitation and Abuse/gi, "Çocuk Cinsel İstismarı ve Kötüye Kullanımı")
    .replace(/Child Sexual Abuse Material/gi, "Çocuk Cinsel İstismarı Materyali")
    .replace(/Child Pornography/gi, "Çocuk Pornografisi")
    .replace(/\bpossession\b/gi, "sahip olma")
    .replace(/\bmanufacture\b/gi, "üretim")
    .replace(/\bdistribution\b/gi, "dağıtım")
    .replace(/,\s*and\b/gi, " ve")
    .replace(/\band\b/gi, "ve")
    .replace(/Online Enticement of Children for Sexual Acts/gi, "Çocukların Cinsel Eylemler İçin Çevrimiçi Cezbedilmesi")
    .replace(/Online Enticement/gi, "Çevrimiçi Cezbetme")
    .replace(/PreTravel/gi, "Seyahat Öncesi")
    .replace(/Apparent Child Pornography \(Unconfirmed\)/gi, "Olası Çocuk Pornografisi (Doğrulanmamış)")
    .replace(/Child Images \(Clothed\)/gi, "Çocuk Görselleri (Giyinik)")
    .replace(/Sexual Exploitation/gi, "Cinsel İstismar")
    .replace(/Molestation/gi, "Taciz")
    .replace(/Auto-referred International(?:\s+Files Not Reviewed by NCMEC)?/gi, "Otomatik Sevk Edilen Uluslararası (NCMEC Tarafından İncelenmemiş Dosyalar)")
    .replace(/Files Not Reviewed by NCMEC,\s*Hash Match/gi, "NCMEC Tarafından İncelenmemiş Dosyalar, Hash Eşleşmesi")
    .replace(/Files Not Reviewed by NCMEC/gi, "NCMEC Tarafından İncelenmemiş Dosyalar")
    .replace(/Auto-referred/gi, "Otomatik Sevk Edilen")
    .replace(/Live-streaming/gi, "Canlı Yayın Akışı")
    .replace(/Commercial Sexual Exploitation/gi, "Ticari Cinsel İstismar")
    .trim();
}

/**
 * Şahıs Rollerini Türkçeleştirir.
 */
export function rolTr(rolStr) {
  if (!rolStr) return "Şahıs";
  const s = rolStr.toLowerCase().trim();
  if (s.includes("suspect")) return "Şüpheli";
  if (s.includes("child victim") || s.includes("victim")) return "Çocuk Mağdur";
  if (s.includes("recipient")) return "Alıcı (Recipient)";
  if (s.includes("reporter") || s.includes("submitter")) return "Bildirimde Bulunan (Reporter)";
  if (s.includes("witness")) return "Tanık";
  if (s.includes("associated")) return "İlişkili Hesap";
  return rolStr;
}

/**
 * Tablo Başlıklarını Türkçeleştirir.
 */
export function tabloBaslikTr(str) {
  if (!str) return "";
  const s = str.trim();
  if (/^IP Geo-Lookup\s*\(Suspect\)/i.test(s)) return "IP Coğrafi Konum Tespiti (Şüpheli) — IP Geo-Lookup (Suspect)";
  if (/^IP Geo-Lookup\s*\(Child Victim\)/i.test(s)) return "IP Coğrafi Konum Tespiti (Çocuk Mağdur) — IP Geo-Lookup (Child Victim)";
  if (/^IP Geo-Lookup/i.test(s)) return "IP Coğrafi Konum Tespiti — IP Geo-Lookup";
  if (/^Phone Number Geo-Lookup/i.test(s)) return "Telefon Numarası Coğrafi Konum Tespiti — Phone Number Geo-Lookup";
  if (/^Deconfliction/i.test(s)) return BOLUM_B_DECONF_BASLIK_TR;
  if (/^Summary of ESP Reported Files/i.test(s)) return "ESP Tarafından Bildirilen Dosyaların Özeti (Summary of ESP Reported Files)";
  if (/^Summary of NCMEC File Categorizations/i.test(s)) return "NCMEC Dosya Sınıflandırmaları Özeti (Summary of NCMEC File Categorizations)";
  if (/^Further Information on Uploaded Files/i.test(s)) return "Yüklenen Dosyalar Hakkında Ek Bilgiler — Further Information on Uploaded Files";
  if (/^Files and Categorization/i.test(s)) return "Dosyalar ve Sınıflandırma — Files and Categorization";
  if (/^Files Not Viewed by NCMEC/i.test(s)) return "NCMEC Tarafından Görüntülenmeyen Dosyalar — Files Not Viewed by NCMEC";
  if (/^Auto Refer/i.test(s)) return "Otomatik Sevk ve İntikal Sorgulaması — Auto Refer";
  if (/^Uploaded Files/i.test(s)) return "Yüklenen Medya Dosyaları (Uploaded Files)";
  return str;
}

/**
 * Tablo Sütun Başlıklarını Türkçeleştirir.
 */
export function kolonBaslikTr(str) {
  if (!str) return "";
  const s = str.trim();
  const harita = {
    "ip address": "IP Adresi",
    "ip": "IP Adresi",
    "country": "Ülke",
    "region": "Bölge",
    "city": "İl / Şehir",
    "metro": "Metropol",
    "postal code": "Posta Kodu",
    "area code": "Alan Kodu",
    "lat / long": "Enlem / Boylam",
    "latitude": "Enlem",
    "longitude": "Boylam",
    "isp": "ISP / Kuruluş",
    "organization": "Kuruluş",
    "phone": "Telefon No",
    "phone number": "Telefon No",
    "query number": "Sorgulanan No",
    "queried identifier": "Sorgulanan Tanımlayıcı",
    "first name": "Adı",
    "last name": "Soyadı",
    "address": "Adres",
    "state": "Eyalet / Bölge",
    "carrier": "Operatör",
    "line type": "Hat Türü",
    "party": "Taraf",
    "result": "Sorgu Sonucu",
    "system query result": "Sistem Sorgu Sonucu",
    "file name": "Dosya Adı",
    "filename": "Dosya Adı",
    "file hash": "Dosya Hash (MD5)",
    "hash": "MD5 Hash Değeri",
    "categorization": "Sınıflandırma",
    "classification": "Sınıflandırma",
    "viewed": "Görüntüleme Durumu",
    "status": "Durum / Not",
    "upload date": "Yükleme Tarihi",
    "uploaded": "Yükleme Tarihi",
    "count": "Adet",
    "quantity": "Adet",
    "description": "Açıklama / Tanım",
  };
  const key = s.toLowerCase();
  return harita[key] || str;
}

/**
 * Anahtar-Değer etiketlerini Türkçeleştirir.
 */
export function etiketTr(str) {
  if (!str) return "";
  const s = str.trim().replace(/:$/, "");
  const harita = {
    "name": "Adı",
    "full name": "Adı Soyadı",
    "screen name": "Ekran Kullanıcı Adı",
    "username": "Kullanıcı Adı",
    "user id": "Kullanıcı Kimliği (ID)",
    "esp id": "ESP Kullanıcı Kimliği",
    "esp group / thread id": "ESP Grup / Thread Kimliği",
    "thread id": "Görüşme (Thread) Kimliği",
    "email": "E-posta Adresi",
    "email address": "E-posta Adresi",
    "phone": "Telefon Numarası",
    "phone number": "Telefon Numarası",
    "date of birth": "Doğum Tarihi",
    "approximate age": "Yaklaşık Yaşı",
    "age": "Yaşı",
    "gender": "Cinsiyeti",
    "profile url": "Profil URL",
    "ip address": "IP Adresi",
    "registration ip": "Kayıt IP Adresi",
    "login ip": "Giriş IP Adresi",
    "additional ips": "Diğer IP Adresleri",
    "estimated location": "Tahmini Konum",
    "account created": "Hesap Açılış Tarihi",
    "last login": "Son Giriş Tarihi",
    "devices used": "Kullanılan Cihazlar",
    "account activity": "Hesap Hareketleri",
    "additional information": "Ek Bilgiler",
    "priority level": "Öncelik Seviyesi",
    "international country": "Uluslararası Hedef Ülke",
    "date processed": "NCMEC İşlem Tarihi",
    "made available": "Kolluk Kuvvetine Sunuldu",
    "law enforcement agency": "Yetkili Kolluk Teşkilatı",
    "division": "Görevli / Yetkili Birim",
    "official email": "Resmi E-posta Adresi",
    "date submitted": "İntikal / Teslim Tarihi"
  };
  const key = s.toLowerCase();
  return harita[key] ? harita[key] + ":" : str;
}

/**
 * ESP Sektör Kodlarını (B1, B2 vb.) Türkçeleştirir.
 */
export function espSektorKodTr(kod) {
  if (!kod) return "";
  const k = kod.toUpperCase().trim();
  if (k === "B1") return "B1 - CSAM (Çocuk Cinsel İstismarı Materyali)";
  if (k === "B2") return "B2 - Çevrimiçi Çocuk İstismarı / Grooming";
  if (k === "B3") return "B3 - Canlı Yayın / Üretim";
  if (k === "A1") return "A1 - Bariz Çocuk Cinsel İstismarı";
  return kod;
}

export function loginTurTr(str) {
  if (!str) return "";
  const clean = String(str).trim();
  const s = clean.toLowerCase();
  if (s.includes("registration") && s.includes("login")) return "Kayıt ve Oturum Açma";
  if (s.includes("registration") || s.includes("signup")) return "Hesap Kaydı";
  if (s.includes("login") || s.includes("sign in") || s.includes("oturum açma") || s.includes("oturum acma") || s.includes("giriş") || s.includes("giris")) return "Oturum Açma";
  if (s.includes("upload") || s.includes("post") || s.includes("yükleme") || s.includes("yukleme")) return "Dosya Yükleme";
  if (s.includes("message") || s.includes("chat") || s.includes("mesajlaşma") || s.includes("mesajlasma")) return "Mesajlaşma";
  if (s.includes("other") || s.includes("diğer") || s.includes("diger")) return "Diğer";
  return clean.replace(/\s*\((?:Login|Other|Upload|Registration)\)/gi, "").trim() || clean;
}

export function dogrulandiTr(str) {
  if (!str) return "";
  const s = str.toLowerCase().trim();
  if (s === "true" || s === "yes" || s === "verified") return "Doğrulandı";
  if (s === "false" || s === "no" || s === "unverified") return "Doğrulanmadı";
  return str
    .replace(/\(\s*Verified\s+(\d{4})-(\d{2})-(\d{2})\s+(\d{2}:\d{2}:\d{2})\s*UTC\s*\)/gi, (match, y, m, d, t) => {
      try {
        const dt = new Date(`${y}-${m}-${d}T${t}Z`);
        if (!isNaN(dt.getTime())) {
          const trDate = new Date(dt.getTime() + 3 * 3600 * 1000);
          const gun = String(trDate.getUTCDate()).padStart(2, "0");
          const ay = String(trDate.getUTCMonth() + 1).padStart(2, "0");
          const yil = trDate.getUTCFullYear();
          const saat = String(trDate.getUTCHours()).padStart(2, "0");
          const dk = String(trDate.getUTCMinutes()).padStart(2, "0");
          const sn = String(trDate.getUTCSeconds()).padStart(2, "0");
          return `(Doğrulanmış ${gun}/${ay}/${yil} ${saat}:${dk}:${sn} TSİ)`;
        }
      } catch {}
      return `(Doğrulanmış ${d}/${m}/${y} ${t} UTC)`;
    })
    .replace(/\(\s*Verified\s+(\d{2})-(\d{2})-(\d{4})\s+(\d{2}:\d{2}:\d{2})\s+UTC\s*\)/gi, (match, m, d, y, t) => {
      try {
        const dt = new Date(`${y}-${m}-${d}T${t}Z`);
        if (!isNaN(dt.getTime())) {
          const trDate = new Date(dt.getTime() + 3 * 3600 * 1000);
          const gun = String(trDate.getUTCDate()).padStart(2, "0");
          const ay = String(trDate.getUTCMonth() + 1).padStart(2, "0");
          const yil = trDate.getUTCFullYear();
          const saat = String(trDate.getUTCHours()).padStart(2, "0");
          const dk = String(trDate.getUTCMinutes()).padStart(2, "0");
          const sn = String(trDate.getUTCSeconds()).padStart(2, "0");
          return `(Doğrulanmış ${gun}/${ay}/${yil} ${saat}:${dk}:${sn} TSİ)`;
        }
      } catch {}
      return `(Doğrulanmış ${d}/${m}/${y} ${t} UTC)`;
    })
    .replace(/\(\s*Not\s+Verified\s*\)/gi, "(Doğrulanmamış)")
    .replace(/\(\s*Unverified\s*\)/gi, "(Doğrulanmamış)")
    .replace(/\(\s*Verified\s*\)/gi, "(Doğrulanmış)");
}

export function tahminiKonumTr(str) {
  if (!str) return "";
  let s = str;
  // at YYYY-MM-DD HH:mm:ss UTC kalıbını TSİ'ye çevir
  s = s.replace(/at\s+(\d{4})-(\d{2})-(\d{2})\s+(\d{2}:\d{2}:\d{2})\s*UTC/gi, (match, y, m, d, t) => {
    try {
      const iso = `${y}-${m}-${d}T${t}Z`;
      const dt = new Date(iso);
      if (!isNaN(dt.getTime())) {
        const trDate = new Date(dt.getTime() + 3 * 3600 * 1000);
        const gun = String(trDate.getUTCDate()).padStart(2, "0");
        const ay = String(trDate.getUTCMonth() + 1).padStart(2, "0");
        const yil = trDate.getUTCFullYear();
        const saat = String(trDate.getUTCHours()).padStart(2, "0");
        const dk = String(trDate.getUTCMinutes()).padStart(2, "0");
        const sn = String(trDate.getUTCSeconds()).padStart(2, "0");
        return `— ${gun}/${ay}/${yil} ${saat}:${dk}:${sn} TSİ`;
      }
    } catch {}
    return `— ${d}/${m}/${y} ${t} UTC`;
  });
  // at MM-DD-YYYY HH:mm:ss UTC kalıbını TSİ'ye çevir
  s = s.replace(/at\s+(\d{2})-(\d{2})-(\d{4})\s+(\d{2}:\d{2}:\d{2})\s*UTC/gi, (match, m, d, y, t) => {
    try {
      const iso = `${y}-${m}-${d}T${t}Z`;
      const dt = new Date(iso);
      if (!isNaN(dt.getTime())) {
        const trDate = new Date(dt.getTime() + 3 * 3600 * 1000);
        const gun = String(trDate.getUTCDate()).padStart(2, "0");
        const ay = String(trDate.getUTCMonth() + 1).padStart(2, "0");
        const yil = trDate.getUTCFullYear();
        const saat = String(trDate.getUTCHours()).padStart(2, "0");
        const dk = String(trDate.getUTCMinutes()).padStart(2, "0");
        const sn = String(trDate.getUTCSeconds()).padStart(2, "0");
        return `— ${gun}/${ay}/${yil} ${saat}:${dk}:${sn} TSİ`;
      }
    } catch {}
    return `— ${d}/${m}/${y} ${t} UTC`;
  });
  s = s.replace(/\(Not Verified\)/gi, "(Doğrulanmamış)");
  s = s.replace(/\(Verified\)/gi, "(Doğrulanmış)");
  s = s.replace(/\bTR\b(?!\s*\(Türkiye\))/g, "TR (Türkiye)");
  s = s.replace(/\bUS\b(?!\s*\(US\))/g, "Amerika Birleşik Devletleri (US)");
  s = s.replace(/\bDE\b(?!\s*\(DE\))/g, "Almanya (DE)");
  s = s.replace(/\bGB\b(?!\s*\(GB\))/g, "Birleşik Krallık (GB)");
  s = s.replace(/\bFR\b(?!\s*\(FR\))/g, "Fransa (FR)");
  s = s.replace(/\bNL\b(?!\s*\(NL\))/g, "Hollanda (NL)");
  return s;
}
