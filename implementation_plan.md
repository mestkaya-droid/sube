# Siber Suçlarla Mücadele Şube Müdürlüğü — Kapsamlı Yönetim Sistemi

## Proje Özeti

Siber Suçlarla Mücadele Şube Müdürlüğü için **SUÇ/soruşturma takibi, evrak yönetimi, dijital delil takibi, istatistik/raporlama, personel görev atama ve büro bazlı veri girişi** yapılabilecek kapsamlı bir web + masaüstü uygulaması.

---

## Teknoloji Kararları (Onaylandı)

| Bileşen | Teknoloji | Not |
|---|---|---|
| **Frontend** | React 18 + TypeScript + Vite | Ant Design UI framework |
| **Backend** | Node.js + Express + TypeScript | REST API |
| **Veritabanı** | PostgreSQL 16 | Türkçe collation, JSONB |
| **ORM** | Prisma | Tip güvenli, migration |
| **Grafikler** | Apache ECharts | Zengin grafik türleri |
| **Tablolar** | TanStack Table v8 | Filtreleme, sayfalama |
| **Masaüstü** | Tauri v2 | Hafif (~10MB), düşük RAM |
| **Dağıtım** | Docker Compose + Nginx | İntranet/yerel ağ |
| **Tema** | Koyu + Açık (kullanıcı seçimi) | — |

---

## Uygulama Modülleri

```mermaid
flowchart LR
    subgraph Sistem["Şube Yönetim Sistemi"]
        direction TB
        A["🔐 Kimlik Doğrulama\nGiriş / Çıkış / Profil"]
        B["📊 Dashboard\nÖzet Kartlar / Grafikler"]
        C["📁 SUÇ Takibi\nSoruşturma Yönetimi"]
        D["📄 Evrak Yönetimi\nGelen/Giden/Müzekkere"]
        E["🔍 Dijital Delil\nChain of Custody"]
        F["📈 İstatistik & Rapor\nTrend / Dağılım / Export"]
        G["📝 Veri Girişi\nBüro Bazlı Özel Veriler"]
        H["⚙️ Admin Paneli\nRol/Kullanıcı/Sistem"]
    end
```

---

## 1. SUÇ/Soruşturma Takip Modülü

---

### 1.1 Büro Akış Türleri

Her büronun iş süreci farklıdır. Sistem üç farklı temel akış türünü destekler:

| Akış Türü | Geçerli Bürolar | Açıklama |
|---|---|---|
| **Soruşturma Akışı** | S1, S2, S3, S4, S5 | İhbar → Soruşturma → Adli İşlem → Sonuç |
| **Destek/Talep Akışı** | TOD | Talep → Atama → Çalışma → Kapatma |
| **Adli İşlem Akışı** | AI | Savcılık evrakı → Hazırlık → Gönderim |

> [!NOTE]
> Her büro kendi akış türünü kullanır. Büro oluşturulurken akış türü seçilir. Admin panelinden sonradan değiştirilebilir.

---

### 1.2 Temel Akış 1 — Soruşturma (S1, S2, S3, S4, S5)

Bu akış yalnızca **soruşturma büroları (S1-S5)** için geçerlidir. Her büro bu temel akışa kendi özel adımlarını ekler.

```mermaid
stateDiagram-v2
    [*] --> Yeni: İhbar/Şikayet Geldi
    Yeni --> Atandi: Büro/Personele Atandı
    Atandi --> Sorusturma: Soruşturma Başlatıldı
    Sorusturma --> AdliIslem: Adli İşlem Başlatıldı
    Sorusturma --> Beklemede: Müzekkere/Cevap Bekleniyor
    Beklemede --> Sorusturma: Cevap Geldi
    AdliIslem --> Sonuclandi: Soruşturma Tamamlandı
    Sonuclandi --> Arsiv: Arşivlendi
    Yeni --> Iptal: İptal Edildi
    Atandi --> Iptal: İptal Edildi
```

**Soruşturma Akışı Durum Listesi:**

| Durum | Açıklama |
|---|---|
| Yeni | İhbar/şikayet kaydedildi, henüz atama yapılmadı |
| Atandı | Büro ve personel atandı |
| Soruşturma | Aktif soruşturma devam ediyor |
| Beklemede | Müzekkere/bilgi bekleniyor |
| Adli İşlem | Savcılığa sevk / adli süreç başlatıldı |
| Sonuçlandı | Soruşturma kapatıldı |
| Arşiv | Arşive kaldırıldı |
| İptal | İptal edildi / yetkisizlik |

---

### 1.2 Büro Bazlı İş Akışları

> [!IMPORTANT]
> Aşağıdaki büro akışları **ortak temel akışı genişletir**. Her büro yalnızca kendine ait ek adımları ve form alanlarını görür. Sistem hangi büronun hangi akışı kullandığını `bureau_workflow` tablosundan belirler.

---

#### 🔵 S1 — Çevrimiçi Dolandırıcılıkla Mücadele

```mermaid
stateDiagram-v2
    [*] --> Yeni: Şikayet/İhbar
    Yeni --> MagdurIrtibat: Mağdurla İrtibat Kuruldu
    MagdurIrtibat --> SiberAnaliz: Siber İz Analizi Başlatıldı
    SiberAnaliz --> Atandi: Büro/Personele Atandı
    Atandi --> Sorusturma: Soruşturma Başlatıldı
    Sorusturma --> BankaYazisi: Banka/Fintek Müzekkere Gönderildi
    BankaYazisi --> Beklemede: Cevap Bekleniyor
    Beklemede --> Sorusturma: Cevap Geldi
    Sorusturma --> AdliIslem: Savcılığa Sevk
    AdliIslem --> Sonuclandi: Tamamlandı
    Sonuclandi --> Arsiv: Arşivlendi
```

**S1'e Özel Ek Adımlar:** Mağdurla İrtibat, Siber İz Analizi, Banka/Fintek Müzekkere

**S1'e Özel Form Alanları:**
- Dolandırıcılık türü (Kripto, IBAN transferi, SMS phishing, sahte alışveriş sitesi, vb.)
- Mağdur kayıp miktarı (TL / Kripto)
- Kullanılan banka / fintek (Papara, IBAN bilgisi)
- Sahte hesap/site bilgileri
- İlgili kripto cüzdan adresleri

---

#### 🟢 S2 — Çevrimiçi Yasa Dışı Bahis ve Kumarla Mücadele

```mermaid
stateDiagram-v2
    [*] --> Yeni: Şikayet/İhbar/OSINT
    Yeni --> SiteAnaliz: Site/Platform Tespiti
    SiteAnaliz --> Atandi: Büro/Personele Atandı
    Atandi --> Sorusturma: Soruşturma Başlatıldı
    Sorusturma --> BTKYazisi: BTK'ya Engelleme Yazısı Gönderildi
    BTKYazisi --> Beklemede: Engelleme Bekleniyor
    Beklemede --> Sorusturma: Engelleme Gerçekleşti
    Sorusturma --> AdliIslem: Savcılığa Sevk
    AdliIslem --> Sonuclandi: Tamamlandı
    Sonuclandi --> Arsiv: Arşivlendi
```

**S2'ye Özel Ek Adımlar:** Site/Platform Tespiti, BTK'ya Engelleme Yazısı

**S2'ye Özel Form Alanları:**
- Platform türü (Bahis sitesi, poker, sanal casino)
- Site adresleri / ayna domainler
- BTK engelleme talep numarası
- Engelleme tarihi
- Operatör/sunucu bilgisi

---

#### 🟠 S3 — Çevrimiçi Çocuk Müstehcenliği ve Tacizi İle Mücadele

> [!CAUTION]
> S3 kayıtları en üst düzey gizlilik (GIZLI) ile işaretlenir. Yalnızca S3 bürosu personeli ve şube müdürü erişebilir. Audit log zorunludur.

```mermaid
stateDiagram-v2
    [*] --> Yeni: İhbar (NCMEC/İhbarWeb/Direkt)
    Yeni --> IhbarDogrulama: İhbar Doğrulandı
    IhbarDogrulama --> Atandi: Personele Atandı
    Atandi --> DelilTespiti: Dijital Delil Tespit Edildi
    DelilTespiti --> Sorusturma: Soruşturma Başlatıldı
    Sorusturma --> AdliYardim: Adli Bilişim'e Gönderildi
    AdliYardim --> Beklemede: Adli Rapor Bekleniyor
    Beklemede --> Sorusturma: Adli Rapor Geldi
    Sorusturma --> AdliIslem: Savcılığa Sevk / Tutuklama
    AdliIslem --> Sonuclandi: Tamamlandı
    Sonuclandi --> Arsiv: Arşivlendi (Gizli)
```

**S3'e Özel Ek Adımlar:** İhbar Doğrulama, Delil Tespiti, Adli Bilişim Sevki

**S3'e Özel Form Alanları:**
- İhbar kaynağı (NCMEC, İhbarWeb, Vatandaş, Resen)
- Platform / uygulama adı
- Şüpheli profil/hesap bilgileri
- İçerik hash değerleri (MD5/SHA256 — dosya açılmaz, sadece hash)
- Mağdur yaş grubu (0-6, 7-12, 13-17)
- Adli Bilişim rapor numarası

---

#### 🟣 S4 — Suç Gelirleriyle Mücadele

```mermaid
stateDiagram-v2
    [*] --> Yeni: İhbar / MASAK Bildirimi
    Yeni --> MasakAnaliz: Finansal Analiz Başlatıldı
    MasakAnaliz --> Atandi: Personele Atandı
    Atandi --> Sorusturma: Soruşturma Başlatıldı
    Sorusturma --> BankaBloke: Banka Hesabı Bloke Talebi
    BankaBloke --> Beklemede: Karar Bekleniyor
    Beklemede --> Sorusturma: Karar Geldi
    Sorusturma --> MalVarligi: Mal Varlığı Tespiti
    MalVarligi --> AdliIslem: Savcılığa Sevk / El Koyma
    AdliIslem --> Sonuclandi: Tamamlandı
    Sonuclandi --> Arsiv: Arşivlendi
```

**S4'e Özel Ek Adımlar:** MASAK Finansal Analiz, Banka Hesabı Bloke Talebi, Mal Varlığı Tespiti

**S4'e Özel Form Alanları:**
- MASAK bildirim numarası
- Şüpheli hesap bilgileri (IBAN, banka, bakiye)
- Toplam suç geliri tahmini (TL)
- El konulan mal varlıkları listesi
- Kripto varlık bilgileri (borsa, cüzdan)
- İlgili şirket/tüzel kişilik bilgisi

---

#### 🔴 S5 — Bilişim Suçlarıyla Mücadele

```mermaid
stateDiagram-v2
    [*] --> Yeni: Şikayet / Resen Tespit
    Yeni --> SiberTarama: Siber Tarama / Log Analizi
    SiberTarama --> Atandi: Personele Atandı
    Atandi --> Sorusturma: Soruşturma Başlatıldı
    Sorusturma --> AdliBilisim: Adli Bilişim'e Sevk
    AdliBilisim --> Beklemede: Rapor Bekleniyor
    Beklemede --> Sorusturma: Rapor Geldi
    Sorusturma --> AdliIslem: Savcılığa Sevk
    AdliIslem --> Sonuclandi: Tamamlandı
    Sonuclandi --> Arsiv: Arşivlendi
```

**S5'e Özel Ek Adımlar:** Siber Tarama/Log Analizi, Adli Bilişim Sevki

**S5'e Özel Form Alanları:**
- Suç türü (Hacking, DDoS, Fidye yazılımı, Kimlik avı, Veri ihlali, vb.)
- Hedef sistem/kurum bilgisi
- Kullanılan saldırı vektörü
- Log dosyaları referansı
- CVE / güvenlik açığı numarası (varsa)
- Zarara uğrayan sistem sayısı / etki alanı

---

#### 🟤 ONL — Önleme Büro Amirliği (Siber Devriye)

Önleme bürosu (Siber Devriye), ihbarlardan ziyade resen (kendiliğinden) yapılan açık kaynak taramalarını, erişim engelleme süreçlerini ve diğer birimlerden gelen araştırma taleplerini yönetir.

```mermaid
stateDiagram-v2
    [*] --> Yeni: Resen Tespit / Tarama / Talep
    Yeni --> Analiz: İstihbarat & Risk Analizi
    Analiz --> Atandi: Personele Atandı
    Atandi --> Calisma: Rapor Düzenleniyor / Araştırma
    Calisma --> Islem: İlgili Birime Gönderildi
    Calisma --> Engelleme: Erişim Engelleme Talebi
    Engelleme --> Beklemede: Mahkeme/BTK Kararı Bekleniyor
    Beklemede --> Engelleme: Karar Geldi
    Islem --> Sonuclandi: Tamamlandı
    Engelleme --> Sonuclandi: Tamamlandı
    Sonuclandi --> Arsiv: Arşivlendi
```

**ONL'ye Özel Ek Adımlar:** Siber Devriye Taraması, Erişim Engelleme Talebi, Kurum/Birim İçi Rapor Gönderimi.

**ONL'ye Özel Form Alanları (`CASE_CUSTOM_FIELDS`):**
- **Faaliyet Türü:** Resen Çalışma (Siber Devriye), Gelen Adli Evrak, Gelen Diğer Birim Evrakı
- **İncelenen Platform:** Twitter, Telegram, Instagram, Web vb.
- **İncelenen Kullanıcı Adı / URL**
- **Suç Konusu (TCK Madde):** Terör (Örgüt: PKK, FETÖ, DEAŞ vb.), Yasa Dışı Bahis, Müstehcenlik, Dolandırıcılık vb.
- **Adli Akıbet Durumu:** Gözaltı, Tutuklandı, Adli Kontrol, vb.
- **Erişim Engelleme Talebi:** Talep Edilen URL Sayısı, Kabul Edilen/Reddedilen Sayı, Mahkeme Karar No
- **Kontrol Edilen Hesap Sayısı:** Sadece istatistik amaçlı tutulan sayı.

---

#### ⚙️ TOD — Teknik ve Operasyonel Destek

```mermaid
stateDiagram-v2
    [*] --> Talep: Destek Talebi Alındı
    Talep --> Atandi: Teknisyene Atandı
    Atandi --> Calisiliyor: Çalışma Başlatıldı
    Calisiliyor --> Beklemede: Malzeme/Onay Bekleniyor
    Beklemede --> Calisiliyor: Devam Edildi
    Calisiliyor --> Tamamlandi: Tamamlandı
    Tamamlandi --> Kapatildi: Kapandı
    Talep --> Reddedildi: Talep Reddedildi
```

**TOD'a Özel Adımlar:** Destek Talebi, Teknisyen Atama, Çalışma/Bekleme döngüsü

**TOD'a Özel Form Alanları:**
- Talep türü (Donanım, Yazılım, Ağ, Sistem, Diğer)
- Talep eden büro / personel
- Öncelik (Acil, Normal, Düşük)
- Kullanılan ekipman / malzeme listesi
- Çözüm açıklaması

---

#### ⚖️ AI — Adli İşlemler

```mermaid
stateDiagram-v2
    [*] --> SavcılikEvrak: Savcılık Evrakı Alındı
    SavcılikEvrak --> Atandi: Personele Atandı
    Atandi --> Hazirlaniyor: İşlem Hazırlanıyor
    Hazirlaniyor --> Beklemede: Kurum/Bilgi Bekleniyor
    Beklemede --> Hazirlaniyor: Bilgi Geldi
    Hazirlaniyor --> Tamamlandi: Savcılığa Gönderildi
    Tamamlandi --> Arsiv: Arşivlendi
```

**AI'ya Özel Adımlar:** Savcılık Evrakı Alma, Hazırlık, Savcılığa Gönderim

**AI'ya Özel Form Alanları:**
- Savcılık / soruşturma numarası
- İlgili savcı / Cumhuriyet Savcısı adı
- Talep türü (Bilgi, Belge, Delil teslimi, Keşif, vb.)
- Gönderim tarihi / teslim tutanağı
- İade bilgisi (varsa)

---

### 1.3 Büro Bazlı Özelleştirilebilir Form Sistemi

Her büronun ek form alanları veritabanında dinamik olarak tanımlanır. Bu sayede yazılım değişikliği yapılmadan yeni alanlar eklenebilir.

**Veri Modeli:**

| Alan | Açıklama |
|---|---|
| `bureau_id` | Hangi büroya ait |
| `field_name` | Alan kodu (ör. `kayip_miktar`) |
| `field_label` | Görünen ad (ör. "Mağdur Kayıp Miktarı") |
| `field_type` | `text`, `number`, `date`, `select`, `multiselect`, `textarea` |
| `field_options` | Select için seçenekler (JSONB) |
| `is_required` | Zorunlu mu? |
| `sort_order` | Sıralama |
| `is_active` | Aktif mi? |

**Davranış:**
- Suç kaydı oluşturulurken büro tespit edilir → o büroya ait dinamik alanlar forma eklenir
- Dinamik alanların değerleri `CASE_CUSTOM_FIELDS` tablosunda `{field_id, value}` olarak saklanır
- Admin panelinden her büro yöneticisi kendi alanlarını ekleyip düzenleyebilir

---

### 1.4 SUÇ (Olay) Veri Modeli (Güncellenmiş)

- **Kayıt ve Temel Bilgiler:** Sistem No, Yıl, Sayı, Olay Adı (Başlık), Açıklama, Kategori, Soruşturma No
- **Tarih ve Zaman:** Olay Tarihi, Olay Saati, İntikal Tarihi, İntikal Saati
- **Olay Durum ve Nitelikleri:** Olay Durumu, İntikal Şekli (Örn: Dilekçe, CİMER, İhbar), İşlenme Durumu, Fail Durumu (Örn: Firar, Yakalandı, Meçhul), Delil Var Mı? (Evet/Hayır)
- **Maddi Kayıp:** TL / Döviz cinsinden tahmini maddi zarar
- **Büro & Akış:** Büro, Grup/Büro Amirliği, büro iş akışı türü, atanan personel, oluşturan kişi
- **Sistem Durumu & Öncelik:** yeni → atandı → soruşturma → adli işlem → sonuçlandı → arşiv | acil, yüksek, normal, düşük
- **SLA/Süre Takibi:** Teslim tarihi, kalan gün, süre aşımı uyarısı
- **Şüpheli/Mağdur Bilgileri:** İsim, TC, telefon, adres, notlar (ayrı tablo, birden fazla olabilir)
- **Siber Bilgiler:** IP adresleri, domain'ler, e-posta hesapları, sosyal medya hesapları, cüzdan adresleri (JSONB)
- **Büro Özel Alanlar:** Dinamik alanlar (CASE_CUSTOM_FIELDS tablosu)
- **Müzekkere/Bilgi Talepleri:** Soruşturma kapsamında kurumlara (Banka, GSM, BTK vb.) yazılan çoklu taleplerin bireysel takibi.
- **Bağlantılar:** İlişkili evraklar, dijital deliller, notlar/kronoloji
- **Tarihçe:** Tüm değişiklikler loglanır (kim, ne zaman, ne değiştirdi)

### 1.5 Çoklu Müzekkere ve Bilgi Talep Takip Sistemi

Bir soruşturma kapsamında onlarca farklı firmadan/kurumdan bilgi talep edilebilir. Suçun genel durumunu "Beklemede"ye çekmek yerine, her bir bilgi talebi kendi içinde takip edilir.

**Talep Veri Modeli (`CASE_REQUESTS` Tablosu):**
- İlgili Kurum / Firma (Örn. X Bankası, Y GSM Operatörü)
- Giden Evrak Numarası ve Tarihi
- Talep Türü (IP tespiti, hesap dökümü, kimlik tespiti, log)
- Hedef Veri (Hangi IP, hangi IBAN soruldu)
- **Durum:** `Hazırlanıyor` → `Gönderildi` → `Kısmi Cevap Geldi` → `Cevap Geldi` → `Sonuçsuz / Red`
- **Gelişmiş Süre ve Uyarı Takibi:**
  - Admin tarafından belirlenen varsayılan cevap bekleme süresi (örn. 30 gün).
  - Kullanıcı bu süreyi talep bazlı değiştirebilir (Acil durumlar için 7 gün vb.)
  - Süre dolduğunda sisteme "Tekit (Hatırlatma) Yazılması Gerekiyor" uyarısı düşer.
- İlgili Gelen Evrak Numarası (Cevap geldiğinde eşleşir)

### 1.6 SUÇ Sayfası Özellikleri
- **Liste:** Tablo görünümü, kolon bazlı filtreleme, durum/öncelik badge'leri, arama, toplu işlem
- **Detay:** Tab yapısında:
  - **Genel Bilgi:** Özet ve tarihler
  - **Kişiler:** Şüpheli/Mağdurlar
  - **Siber Bilgiler & Büro Özelleri:** Büroya özel veri giriş alanı
  - **Bilgi Talepleri (Müzekkereler):** Kurumlara yazılan yazıların tablo halinde listesi, durumları ve kalan süreleri. Tek tıkla yeni talep oluşturma.
  - **Evraklar:** Gelen/Giden genel yazışmalar
  - **Deliller:** Bağlı dijital deliller
  - **Notlar & Tarihçe:** Kronoloji
- **Form:** Adım adım oluşturma wizard'ı (Temel Bilgi → Kişiler → Siber Bilgiler → Büro Özel Alanlar → Evrak/Delil Bağlama)

---

## 2. Evrak Yönetim Modülü

### İş Akışı

```mermaid
stateDiagram-v2
    [*] --> GelenEvrak: Gelen Yazı
    [*] --> GidenEvrak: Giden Yazı  
    [*] --> DahiliYazi: Dahili Yazışma
    [*] --> Muzekkere: Müzekkere

    GelenEvrak --> Beklemede
    Beklemede --> Isleniyor: İşleme Alındı
    Isleniyor --> Tamamlandi: Tamamlandı
    Tamamlandi --> Arsivlendi: Arşivlendi

    GidenEvrak --> Gonderildi: Gönderildi

    Muzekkere --> CevapBekliyor: Gönderildi
    CevapBekliyor --> CevapGeldi: Cevap Geldi
    CevapGeldi --> Tamamlandi
```

### Evrak Veri Modeli
- **Temel Bilgiler:** Evrak numarası (otomatik, format: `YYYY-BÜRO-SIRA`), başlık, konu
- **Tür:** Gelen, Giden, Dahili, Müzekkere
- **Gelen Evrak:** Gönderen kurum/kişi, geliş tarihi, evrak tarihi
- **Giden Evrak:** Alıcı kurum/kişi, gönderim tarihi
- **Müzekkere:** Gönderilen kurum, gönderim tarihi, beklenen cevap tarihi, cevap geldi mi? (Bu alanlar artık detaylı `CASE_REQUESTS` alt sistemi ile entegre çalışır)
- **Durum:** Beklemede → İşleniyor → Tamamlandı → Arşivlendi
- **Dosya:** PDF/Word/Excel yükleme (çoklu dosya desteği, taranmış evraklar)
- **Bağlantı:** SUÇ ile ilişkilendirme ve spesifik bir Bilgi Talebi kaydıyla eşleşme (Opsiyonel)

### Evrak Sayfası Özellikleri
- **Liste:** Tür bazlı sekmeler (Tümü | Gelen | Giden | Dahili | Müzekkere), filtreleme, arama
- **Müzekkere / Kurum Takip Panosu:** Suçlardan bağımsız olarak, şubeden çıkan ve cevap beklenen tüm kurum/firma yazılarının (müzekkerelerin) merkezi takip panosu. Süresi dolanlar kırmızıya döner.
- **Toplu Eşleştirme:** Gelen evrak kaydedilirken, sistem bekleyen bilgi taleplerini önerir. Evrak seçilip kaydedildiğinde, ilgili suç dosyasındaki talebin durumu otomatik "Cevap Geldi" olarak güncellenir.
- **Yazdırma:** Evrak detayının yazdırılabilir formatı
- **Toplu işlem:** Çoklu seçim + durum güncelleme

### Akıllı Evrak Yükleme ve OCR (Optik Karakter Tanıma) Sistemi
Zaman kazanmak ve manuel veri girişini azaltmak için sisteme OCR modülü dahil edilmiştir:
- **Otomatik Metin Çıkarma:** Yüklenen PDF belgeleri veya taranmış görseller (JPG/PNG) arka planda Tesseract OCR veya bulut tabanlı bir OCR servisi ile taranır.
- **Akıllı Veri Eşleştirme:** Çıkarılan metin üzerinde Regex (düzenli ifadeler) çalıştırılarak kritik bilgiler aranır. Örneğin:
  - Belge içinde "Soruşturma No: 2023/1234" veya "Olay No: 12345" geçerse, sistem evrak formundaki **Soruşturma No** ve **Olay No** alanlarını otomatik olarak doldurur.
  - T.C. Kimlik numarası formatındaki 11 haneli sayılar veya İBAN numaraları tespit edilirse "Şahıs/Siber Bilgileri" olarak önerilir.
- **Kullanıcı Onayı:** Sistem bilgileri otomatik çıkarır ancak kaydetmeden önce kullanıcının onayına veya düzeltmesine sunar (Olası OCR hatalarını önlemek için).
- **Aranabilir Dosyalar:** OCR'dan geçen belgelerin metin halleri veritabanına kaydedilir, böylece `Dosya İçeriğinden` arama sekmesinde belgenin içindeki bir kelimeyi aratarak evrak bulunabilir.

---

## 3. Dijital Delil Takip Modülü

### İş Akışı (Chain of Custody)

```mermaid
stateDiagram-v2
    [*] --> TeslimAlindi: Delil Teslim Alındı
    TeslimAlindi --> Inceleniyor: İncelemeye Alındı
    Inceleniyor --> RaporYazildi: Rapor Hazırlandı
    RaporYazildi --> TeslimEdildi: Delil Teslim Edildi
    RaporYazildi --> Depolanıyor: Depoya Kaldırıldı
    Depolanıyor --> TeslimEdildi: Delil Teslim Edildi
```

### Dijital Delil Veri Modeli
- **Temel:** Delil numarası (otomatik), ad, açıklama
- **Tür:** Disk (HDD/SSD), Telefon, Tablet, USB, SD Kart, Log Dosyası, Ekran Görüntüsü, E-posta, Diğer
- **Teknik:** Hash değerleri (MD5, SHA256), boyut, marka/model, seri numarası
- **Depo:** Saklanma yeri/raf/dolap numarası
- **Chain of Custody:** Her el değiştirme kaydı (tarih, teslim eden, teslim alan, açıklama) — ayrı tablo
- **Durum:** Teslim alındı → İnceleniyor → Rapor yazıldı → Teslim edildi
- **Bağlantı:** İlgili SUÇ

### Dijital Delil Sayfası Özellikleri
- **Liste:** Delil türü bazlı filtreleme, durum takibi, depo bilgisi
- **Detay:** Delil bilgileri + chain of custody zaman çizelgesi (timeline)
- **Form:** Delil ekleme, hash girişi, fotoğraf yükleme
- **QR/Barkod:** Delil etiketleme için yazdırılabilir QR kod (ileride)

---

## 4. İstatistik & Raporlama Modülü

### Dashboard Kartları (Özet)
| Kart | Açıklama | Grafik Türü |
|---|---|---|
| Toplam SUÇ | Aktif + tamamlanan | Sayı kartı |
| Açık SUÇLAR | Devam eden soruşturmalar | Sayı kartı + sparkline |
| Bugünkü Evrak | Gelen + Giden | Sayı kartı |
| Süresi Dolan | SLA aşımı olan SUÇLAR | Kırmızı uyarı kartı |
| Büro Karşılaştırma | Büro bazlı SUÇ sayıları | Bar chart |
| Aylık Trend | Son 12 ay SUÇ/evrak trendi | Line chart |
| Suç Türü Dağılımı | Kategori bazlı pasta grafik | Pie chart |
| Evrak Giriş/Çıkış | Gelen vs giden evrak | Stacked bar |

### Önleme Büro (ONL) - Özel Siber Devriye İstatistikleri
Sisteme aktarılacak olan Excel formatındaki her bir sekme (sayfa) için ayrıntılı istatistik planlaması aşağıdaki gibi olacaktır:

#### 1. GELEN - GİDEN ADLİ - DİĞER EVRAK Takibi
- **Veri Sütunları:** Gelen Evrak Tarihi, Talep Eden Birim, Suç Konusu, Tespit Durumu, Rapor Düzenleyen Personel, Gönderilme Tarihi, Giden Evrak Sayısı, Gönderilen Birim, Setap Kaydı.
- **Raporlama Çıktısı:** Tarih, birim ve personel bazında filtrelenebilen, evrakların girişten çıkışa kadar olan yaşam döngüsünü gösteren detaylı performans ve hacim tablosu.

#### 2. RESEN ÇALIŞMALAR VE AKIBETLERİ (Siber Devriye Raporu)
- **Veri Sütunları:** Rapor Tarihi ve Numarası, Suç Konusu (TCK Madde), Hedef (Platform, Kullanıcı Adı, URL), Şüpheli Kimlik ve Adres Bilgileri, Adli Tedbir/Akıbet, Düzenleyen Personel.
- **Raporlama Çıktısı:** Tespit edilen suçların (TCK bazlı) dağılımı, platform bazlı tespit oranları, ele geçirilen materyal sayıları, uygulanan idari para cezaları toplamları ve birimlere gönderilen rapor sayılarının grafiksel analizi.

##### 📄 Siber İstihbarat Notu — Akıllı PDF Okuma (OCR + Otomatik Alan Doldurma)

Personel, doldurduğu "Siber İstihbarat Notu" PDF dosyasını (veya bir klasör içindeki birden fazla PDF'i) sisteme yükler. Sistem belgeyi analiz ederek **Resen Çalışmalar formundaki** alanları otomatik doldurur.

**Yükleme Yöntemi:**
- Tek PDF yükleme (sürükle-bırak veya dosya seçici)
- Klasör yükleme → klasördeki tüm PDF'ler sırayla işlenir (toplu aktarım)

**Otomatik Çıkarılacak Alanlar & Regex Kuralları:**

| Hedef Alan | Kaynak (PDF'teki konum) | Regex / Çıkarma Kuralı |
|---|---|---|
| **Kullanıcı Adı** | `KONU:` satırı — platform adından önceki ilk kelime | `KONU:\s*(\S+)\s+İsimli` |
| **Platform** | `KONU:` satırı — "İsimli" kelimesinden sonra gelen platform adı | `İsimli\s+(Facebook|Twitter|Instagram|Telegram\|TikTok\|YouTube)/Hesabı?` |
| **Adı Soyadı** | `doğumlu` ifadesinin hemen ardından gelen büyük harfli ad-soyad | `doğumlu\s+([A-ZÇŞĞÜÖİ][a-zçşğüöı]+\s+[A-ZÇŞĞÜÖİ]+)` |
| **TC Kimlik No** | Belgede geçen 11 haneli rakam — `TC:` öneki **olmadan** doğrudan aranır (Türkçe metinde yalnız duran 11 basamaklı sayı) | `(?<!\d)(\d{11})(?!\d)` |
| **URL Adresi** | Belgede `https://` ile başlayan tam URL | `https://[^\s"'<>]+` |
| **Adres** | `şahsın` veya `ikamet` kelimesinden sonra, `\|` pipe karakterine veya `Taşınma` ibaresine kadar olan metin | `şahsın\s+(.+?)(?:\s*\||\s*Taşınma)` |
| **Doğum Tarihi** | `GG/AA/YYYY` veya `GG.AA.YYYY` formatındaki tarih, "doğumlu" öncesinde | `(\d{2}[./]\d{2}[./]\d{4})\s+\w+\s+doğumlu` |
| **Suç Konusu** | `KONU:` satırının tamamı | `KONU:\s*(.+)` |
| **Rapor Tarihi** | Belgede tek başına bulunan `GG.AA.YYYY` veya `GG/AA/YYYY` formatındaki tarih — `Arz.` öneki **olmadan** aranır | `(?<!\d)(\d{2}[./]\d{2}[./]\d{4})(?!\d)` (birden fazla tarih varsa en sondaki alınır) |

**Akıllı Doldurma Akışı:**

```mermaid
flowchart TD
    A[📂 PDF / Klasör Yüklendi] --> B[OCR ile Metin Çıkar]
    B --> C{Regex ile Alan Tespiti}
    C -->|Başarılı| D[Alan Otomatik Dolduruldu\nSarı ile vurgulandı]
    C -->|Bulunamadı / Belirsiz| E[❓ Kullanıcıya Sor\nPopup ile ilgili metin gösterilir]
    E --> F[Kullanıcı Manuel Girer / Onaylar]
    D --> G[Kullanıcı Önizleme Ekranında\nTüm Alanları Gözden Geçirir]
    F --> G
    G -->|Onayla| H[✅ Kayıt Sisteme Eklendi]
    G -->|Düzenle| D
```

**Kullanıcıya Soru Sorma Mekanizması:**
- Sistem çıkaramadığı veya birden fazla eşleşme bulduğu alanlarda, PDF'in ilgili kısmını sarı renkle vurgulayarak kullanıcıya **"Bu kısım [ALAN ADI] için kullanılsın mı?"** diye sorar.
- Toplu klasör yüklemesinde, her PDF işlendikten sonra önizleme ekranı açılır; kullanıcı "Onayla & Sonraki" diyerek sıradaki PDF'e geçer.
- Tüm işlemler tamamlandıktan sonra kaç kaydın başarıyla aktarıldığı, kaçında sorun oluştuğu özet olarak gösterilir.

#### 3. ERİŞİM ENGELLENMESİ (USOM/BTK Bildirimleri)
- **Veri Sütunları:** Talep Tarihi, Suç Konusu, Talep Edilen URL Sayısı, Kabul/Ret Oranı, Mahkeme Karar Numaraları.
- **Raporlama Çıktısı:** Engelleme taleplerinin başarı oranı (Kabul/Red pie chart), suç konularına göre en çok engelleme talep edilen URL'ler ve kararların kronolojik takibi.

#### 4. HAFTALIK İSTATİSTİK (Özet Pano)
- **Ana Metrikler:** Gelen Adli Evrak, Gelen Diğer Birim Evrakı, Resen Çalışmalar, Toplam Araştırma Raporu, Tespit Edilen Kişi Sayısı, Kontrol Edilen Hesap Sayısı.
- **Ek Tablolar:** Suç Konusu -> Tespit Sayısı Dağılımı ve İl/Birim -> Rapor Tespit Sayısı.
- **Raporlama Çıktısı:** Seçilen bir haftalık periyotta şubenin genel iş yükünü gösteren anlık skor kartları (scorecards). Ayrıca haftalık suç eğilimini ve en çok rapor gönderilen il/birimleri gösteren mini sıralama listeleri (leaderboards).

#### 5. AYLIK İSTATİSTİK (Trend Analizi)
- **Veri Sütunları:** Yıl ve aylar bazında; Siber Devriye Faaliyeti, İşlem Yapılan Rapor Sayısı, Terör İltisaklı İşlem Sayısı.
- **Raporlama Çıktısı:** Yılın 12 ayını kapsayan, önceki yıllarla (Örn: 2024 vs 2025) karşılaştırmalı çizgi grafikler (Line charts). Terör ve genel suçların aylara göre artış/azalış eğilimi.

#### 6. YILLIK İSTATİSTİK (Yönetici Özeti / Valilik Raporu)
- **Veri Sütunları:** Siber devriye kontrol sayıları, adli akıbetler (Gözaltı, Tutuklama, Adli Kontrol), Terör örgütlerine göre (PKK, FETÖ, DEAŞ vb.) tespit sayıları, İl bazında (81 İl) tespit sayıları ve yüzdelik artış/azalış.
- **Raporlama Çıktısı:**
  - Önceki yıla göre net büyüme küçülme oranları (%).
  - Gözaltı/Tutuklama oranlarını gösteren huni (Funnel) grafiği.
  - Örgütlere göre tespitlerin pasta (Pie) grafiği.
  - İl bazlı tespitlerin "Türkiye Isı Haritası" (Heatmap) üzerinde görselleştirilmesi.

### Raporlama Özellikleri (Dinamik Filtreleme)
> [!IMPORTANT]
> Yukarıda sayılan **TÜM istatistikler ve grafikler dinamik yapıdadır**. Excel'deki gibi verileri ayrı ayrı "Haftalık" veya "Aylık" sayfalara ayırmaya gerek yoktur. Sistem, girilen tekil kayıtlardan tüm bu raporları anlık olarak üretir.

- **Dinamik Zaman Filtresi:** Tüm rapor ve Dashboard ekranlarında sayfanın üst kısmında küresel bir tarih seçici (Date Picker) bulunur. Kullanıcı tek tıkla;
  - **Günlük:** Sadece bugünün verileri
  - **Haftalık:** Bu hafta / Geçen hafta
  - **Aylık:** Bu ay / Geçen ay
  - **Yıllık:** Bu yıl / Geçen yıl
  - **Özel Tarih Aralığı:** İstenilen herhangi iki tarih (Örn: 15 Şubat - 3 Mart) arası seçilerek TÜM grafikleri (Gözaltı sayıları, Örgüt dağılımı, İl haritası vb.) o tarih aralığına göre anında güncelleyebilir.
- **Büro filtresi:** Sadece yetkili olunan büro(lar) veya tüm bürolar
- **Suç türüne göre dağılım:** Oltalama, yasa dışı bahis, müstehcenlik vb. alt kırılımlar
- **Trend analizi:** Seçilen tarih aralığını bir önceki eşdeğer dönemle (Örn: Bu hafta vs Geçen hafta) karşılaştırıp artış/azalış yüzdesi verme
- **Özel metrik tanımlama:** Her büro kendi metriğini oluşturabilir
- **Export:** Ekranda filtrelenen o anki verileri Excel (.xlsx) ve PDF formatında rapor olarak indirme
- **Yazdırma:** Dashboard'un yazdırılabilir (antetli) versiyonu

---

## 5. Esnek Rol & Yetki Sistemi

### Rol Yapısı

```mermaid
flowchart TD
    SA["Süper Admin\n(Tüm yetkiler)"]
    SM["Şube Müdürü\n(Tüm büroları görür)"]
    BA["Büro Amiri\n(Kendi bürosunu yönetir)"]
    ES["Ekip Sorumlusu\n(Ekibini yönetir)"]
    P["Personel\n(Atanan işleri yapar)"]
    
    SA --> SM
    SM --> BA
    BA --> ES
    ES --> P
```

> [!IMPORTANT]
> Roller sabit değil, **dinamik** olarak tanımlanabilir. Admin panelinden yeni roller eklenip, her role özel yetkiler atanabilir.

### Yetki Grupları (Permissions)

| Yetki Grubu | Alt Yetkiler |
|---|---|
| **SUÇ** | SUÇ.goruntule, SUÇ.olustur, SUÇ.duzenle, SUÇ.sil, SUÇ.ata, SUÇ.kapat |
| **Evrak** | evrak.goruntule, evrak.olustur, evrak.duzenle, evrak.sil |
| **Dijital Delil** | delil.goruntule, delil.olustur, delil.duzenle, delil.sil, delil.teslim |
| **İstatistik** | istatistik.kendi_buro, istatistik.tum_burolar, istatistik.export |
| **Kategori** | kategori.goruntule, kategori.olustur, kategori.duzenle, kategori.sil |
| **Kullanıcı** | kullanici.goruntule, kullanici.olustur, kullanici.duzenle, kullanici.sil |
| **Sistem** | sistem.ayarlar, sistem.yedekleme, sistem.audit_log |

### Onay Mekanizması
Kritik işlemler için büro amiri onayı gerekir:
- **SUÇ silme** → Büro amiri onayı
- **SUÇ kapatma** → Büro amiri onayı
- **Evrak silme** → Büro amiri onayı
- **Dışa aktarma (export)** → Büro amiri onayı
- **Delil teslim** → Büro amiri onayı

Onay akışı: Personel istek oluşturur → Büro amirine bildirim gider → Amiri onaylar/reddeder → İşlem gerçekleşir/iptal olur

### Büro İzolasyonu
- Her kullanıcı bir büroya atanır
- Personel yalnızca kendi bürosunun verilerini görür
- Büro amiri kendi bürosunun tüm verilerini yönetir
- Şube müdürü / admin tüm büroların verilerini görür
- PostgreSQL RLS (Row Level Security) ile veritabanı seviyesinde izolasyon

---

## 6. Bildirim Sistemi

### Bildirim Türleri
| Olay | Alıcı | Öncelik |
|---|---|---|
| Yeni SUÇ atandı | Atanan personel | Yüksek |
| SUÇ SLA süresi dolmak üzere (2 gün kala) | Atanan personel + Büro amiri | Yüksek |
| SUÇ SLA süresi doldu | Atanan personel + Büro amiri + Şube müdürü | Acil |
| Müzekkere cevabı bekleniyor (süre doluyor) | İlgili personel | Yüksek |
| Onay bekleyen işlem var | Büro amiri | Normal |
| Onay sonucu (kabul/red) | İstek sahibi personel | Normal |
| Yeni evrak geldi | İlgili büro personeli | Normal |
| Dijital delil durumu değişti | İlgili personel | Normal |

### Bildirim Mekanizması
- Uygulama içi bildirim (çan simgesi + sayaç)
- Bildirimleri okundu/okunmadı olarak işaretleme
- Bildirim geçmişi

---

## 7. Gelişmiş Arama, Filtreleme ve Yazdırma

### 7.1 Sekmeli Gelişmiş Arama (Advanced Search)
Kullanıcıların suç ve evrak kayıtlarını detaylı kriterlerle bulabilmesi için UYAP benzeri "Gelişmiş Arama" ekranı tasarlanacaktır. Arama ekranı sekmeli bir yapıda olacaktır:

**Sekme 1: Olay Bilgilerinden (Temel Filtreler)**
- Olay Adı (Metin arama)
- Olay Yılı / No (Açılır liste ve metin kutusu)
- Soruşturma / Hazırlık Sorgu No
- Başlangıç ve Bitiş Tarihi (Tarih aralığı seçimi)
- Defter / Kategori Türü (Açılır liste)
- İntikal Şekli (Açılır liste)
- İşlenme Durumu (Açılır liste)
- Fail Durumu (Açılır liste)
- Olay Durumu (Açılır liste)
- Sistem No
- **Hızlı Filtreler:** "Birim Olay Defterim" (Sadece kullanıcının bürosu), "Açık Olan Dosyalarım" (Kapanmamış dosyalar)

**Sekme 2: Şahıs Bilgilerinden**
- Şahıs Rolü (Şüpheli, Mağdur, Tanık)
- T.C. Kimlik No
- Ad Soyad
- Telefon / E-Posta

**Sekme 3: Dosya / Siber İçeriğinden**
- IP Adresi, Domain, Kripto Cüzdan Adresi
- Evrak numarası, konu veya açıklamalar içinde geçen kelimeler

### 7.2 Full-Text Search (Hızlı Arama)
- Uygulamanın üst menüsünden ulaşılan genel hızlı arama kutusu.
- PostgreSQL `tsvector` + `tsquery` ile tüm sistemde tek seferde arama yapar.
- Sonuçlar türe göre gruplandırılır (SUÇLAR | Evraklar | Deliller | Kişiler)
- Arama geçmişi

### Yazdırma
- Evrak detay sayfasının yazdırılabilir versiyonu (kurum antetli)
- SUÇ özet raporu yazdırma
- Delil teslim tutanağı yazdırma
- Dashboard yazdırma

---

## 8. Excel Import / Export

### Import (Veri Aktarma ve Sütun Eşleştirme)
- **Toplu Veri Yükleme:** Kullanıcılar (personeller) Excel (.xlsx) veya CSV formatında çok sayıda suçu, evrakı veya şüpheli/mağdur listesini tek seferde yükleyebilir.
- **Dinamik Sütun Eşleştirme (Mapping):** Yüklenen dosyadaki kolonlar (ör. "T.C. Kimlik", "İsim", "Olay Tarihi") sistemin beklediği veritabanı alanlarıyla arayüz üzerinden görsel olarak eşleştirilir.
- **Önizleme ve Doğrulama:** Eşleştirme sonrası sistem verileri tarar, hatalı veya eksik formatlı satırları (Örn: Hatalı TC, eksik tarih) listeler.
- **Amir Onay Mekanizması:** Yüklenen veriler doğrudan sisteme aktif kayıt olarak geçmez. Bunun yerine bir **"Toplu Yükleme Havuzuna (Draft)"** alınır.
  - Sisteme "Toplu yükleme onaya gönderildi" şeklinde bir onay isteği düşer.
  - **Büro Amiri veya Admin**, yüklenmek istenen veri önizlemesini inceler.
  - Onay verilirse veriler gerçek kayda dönüşür (suçlar/evraklar oluşturulur). Reddedilirse havuzdan silinir.

### Export (Dışa Aktarma)
- SUÇ listesini Excel'e aktarma (filtrelenmiş sonuçlar)
- Evrak listesini Excel'e aktarma
- Delil listesini Excel'e aktarma
- İstatistik raporu Excel/PDF olarak indirme
- Export işlemi onay gerektirir (büro amiri)

---

## Veritabanı Şeması (Detaylı)

```mermaid
erDiagram
    USERS {
        int id PK
        string username UK
        string password_hash
        string full_name
        string sicil_no UK
        string email
        string phone
        int bureau_id FK
        boolean is_active
        datetime created_at
        datetime updated_at
    }

    ROLES {
        int id PK
        string name UK
        string display_name
        string description
        int level "hiyerarşi seviyesi"
        boolean is_system "silinemeyen sistem rolü"
        datetime created_at
    }

    ROLE_PERMISSIONS {
        int id PK
        int role_id FK
        string permission "ör: SUÇ.olustur"
    }

    USER_ROLES {
        int id PK
        int user_id FK
        int role_id FK
    }

    BUREAUS {
        int id PK
        string name UK
        string short_name
        string description
        string color
        boolean is_active
        datetime created_at
    }

    CATEGORIES {
        int id PK
        string name
        string type "SUÇ | evrak | delil | ozel"
        int bureau_id FK "NULL ise genel"
        string color
        string icon
        int sort_order
        boolean is_active
        datetime created_at
    }

    CASES {
        int id PK
        string case_number UK "Sistem No"
        int year "Yıl"
        int sequence_no "Sayı"
        string title "Olay Adı"
        text description
        string investigation_no "Soruşturma No"
        date event_date "Olay Tarihi"
        time event_time "Olay Saati"
        date report_date "İntikal Tarihi"
        time report_time "İntikal Saati"
        string event_status "Olay Durumu"
        string report_method "İntikal Şekli"
        string commit_status "İşlenme Durumu"
        string suspect_status "Fail Durumu"
        boolean has_evidence "Delil Var Mı"
        float financial_loss "Maddi Kayıp"
        int category_id FK
        int bureau_id FK
        int assigned_to FK
        int created_by FK
        string status "yeni|atandi|sorusturma|adli_islem|sonuclandi|arsiv|iptal"
        string priority "acil|yuksek|normal|dusuk"
        date due_date
        date closed_date
        json cyber_info "IP, domain, hesap bilgileri"
        int inactivity_timeout_days "varsayılan null, null ise sistem ayarı kullanılır"
        datetime last_action_date "hareketsizlik hesaplaması için"
        datetime created_at
        datetime updated_at
    }

    CASE_PERSONS {
        int id PK
        int case_id FK
        string person_type "supheli | magdur | tanik | diger"
        string full_name
        string tc_no
        string phone
        string email
        string address
        text notes
        datetime created_at
    }

    CASE_NOTES {
        int id PK
        int case_id FK
        int user_id FK
        text content
        datetime created_at
    }

    CASE_HISTORY {
        int id PK
        int case_id FK
        int user_id FK
        string action
        string field_changed
        text old_value
        text new_value
        datetime created_at
    }

    CASE_REQUESTS {
        int id PK
        int case_id FK
        int document_out_id FK "giden evrak ID"
        int document_in_id FK "gelen evrak ID (cevap gelince)"
        string institution_name "Banka/Firma/Kurum adı"
        string request_type "ip_tespiti|hesap_dokumu|kimlik_tespiti|log|diger"
        string target_data "sorulan değer (örn. IP adresi)"
        string status "hazirlaniyor|gonderildi|kismi_cevap|cevap_geldi|sonucsuz"
        date sent_date
        date expected_reply_date
        date reply_date
        datetime created_at
        datetime updated_at
    }

    DOCUMENTS {
        int id PK
        string doc_number UK
        string title
        text subject
        string doc_type "gelen|giden|dahili|muzekkere"
        int category_id FK
        int bureau_id FK
        int case_id FK "opsiyonel"
        int created_by FK
        string status "beklemede|isleniyor|tamamlandi|arsivlendi"
        string sender "gelen için"
        string receiver "giden için"
        date doc_date
        date received_date
        date sent_date
        date expected_reply_date "müzekkere için"
        boolean reply_received "müzekkere için"
        date reply_date "müzekkere için"
        datetime created_at
        datetime updated_at
    }

    DOCUMENT_FILES {
        int id PK
        int document_id FK
        string file_name
        string file_path
        string file_type
        int file_size
        int uploaded_by FK
        datetime created_at
    }

    EVIDENCES {
        int id PK
        string evidence_number UK
        string name
        text description
        string evidence_type "disk|telefon|tablet|usb|sd_kart|log|ekran_goruntusu|eposta|diger"
        int case_id FK
        int bureau_id FK
        int created_by FK
        string status "teslim_alindi|inceleniyor|rapor_yazildi|depolanıyor|teslim_edildi"
        string hash_md5
        string hash_sha256
        string size_info
        string brand_model
        string serial_number
        string storage_location "raf/dolap numarası"
        datetime created_at
        datetime updated_at
    }

    EVIDENCE_CUSTODY {
        int id PK
        int evidence_id FK
        string action "teslim_alindi|incelemeye_alindi|depolandi|teslim_edildi"
        int from_user_id FK
        int to_user_id FK
        string from_external "dış kişi/kurum"
        string to_external "dış kişi/kurum"
        text notes
        datetime action_date
        datetime created_at
    }

    EVIDENCE_FILES {
        int id PK
        int evidence_id FK
        string file_name
        string file_path
        string file_type
        int uploaded_by FK
        datetime created_at
    }

    NOTIFICATIONS {
        int id PK
        int user_id FK
        string type
        string title
        text message
        string link "uygulama içi yönlendirme"
        boolean is_read
        datetime created_at
    }

    APPROVAL_REQUESTS {
        int id PK
        int requested_by FK
        int approved_by FK
        string entity_type "case|document|evidence|export|bulk_import"
        int entity_id "bulk_import ise import görev ID'si"
        string action "sil|kapat|teslim_et|export|import_onay"
        string status "bekliyor|onaylandi|reddedildi"
        text request_note
        text response_note
        datetime created_at
        datetime responded_at
    }

    BULK_IMPORTS {
        int id PK
        int bureau_id FK
        int uploaded_by FK
        string entity_target "CASES|DOCUMENTS|PERSONS"
        string file_name
        json mapping_config "hangi sütun nereye eşleşti"
        json raw_data "yüklenen satırların JSON hali (onay bekleyen veriler)"
        int total_rows
        string status "bekliyor|onaylandi|reddedildi|isleniyor|tamamlandi|hata"
        datetime created_at
        datetime processed_at
    }

    CUSTOM_METRICS {
        int id PK
        string name
        string description
        int bureau_id FK
        string unit "adet|saat|yuzde|diger"
        boolean is_active
        datetime created_at
    }

    METRIC_ENTRIES {
        int id PK
        int metric_id FK
        int bureau_id FK
        int user_id FK
        float value
        date period_date
        text notes
        datetime created_at
    }

    CUSTOM_DATA_ENTRIES {
        int id PK
        int bureau_id FK
        int category_id FK
        int created_by FK
        string title
        json data
        datetime created_at
        datetime updated_at
    }

    AUDIT_LOG {
        int id PK
        int user_id FK
        string action "GIRIS|OKUMA|EKLEME|GUNCELLEME|SILME|EXPORT"
        string entity_type
        int entity_id
        json old_data
        json new_data
        string ip_address
        datetime created_at
    }

    SYSTEM_SETTINGS {
        int id PK
        string key UK
        string value
        string description
        datetime updated_at
    }

    %% İlişkiler
    BUREAUS ||--o{ USERS : "personel"
    USERS ||--o{ USER_ROLES : "roller"
    ROLES ||--o{ USER_ROLES : "kullanıcılar"
    ROLES ||--o{ ROLE_PERMISSIONS : "yetkiler"
    
    BUREAUS ||--o{ CATEGORIES : "kategoriler"
    BUREAUS ||--o{ CASES : "SUÇLAR"
    CATEGORIES ||--o{ CASES : "SUÇ kategorisi"
    USERS ||--o{ CASES : "atanan"
    
    CASES ||--o{ CASE_PERSONS : "kişiler"
    CASES ||--o{ CASE_NOTES : "notlar"
    CASES ||--o{ CASE_HISTORY : "tarihçe"
    CASES ||--o{ CASE_REQUESTS : "bilgi talepleri"
    CASES ||--o{ DOCUMENTS : "evraklar"
    CASES ||--o{ EVIDENCES : "deliller"
    
    DOCUMENTS ||--o{ CASE_REQUESTS : "giden/gelen bağ"
    
    BUREAUS ||--o{ DOCUMENTS : "evraklar"
    DOCUMENTS ||--o{ DOCUMENT_FILES : "dosyalar"
    
    BUREAUS ||--o{ EVIDENCES : "deliller"
    EVIDENCES ||--o{ EVIDENCE_CUSTODY : "zincir"
    EVIDENCES ||--o{ EVIDENCE_FILES : "dosyalar"
    
    USERS ||--o{ NOTIFICATIONS : "bildirimler"
    USERS ||--o{ APPROVAL_REQUESTS : "onay istekleri"
    BUREAUS ||--o{ BULK_IMPORTS : "toplu yuklemeler"
    USERS ||--o{ BULK_IMPORTS : "yukleyen"
    
    BUREAUS ||--o{ CUSTOM_METRICS : "metrikler"
    CUSTOM_METRICS ||--o{ METRIC_ENTRIES : "değerler"
    
    USERS ||--o{ AUDIT_LOG : "işlem geçmişi"
```

---

## API Endpoint Listesi

### Kimlik Doğrulama (`/api/auth`)
| Method | Endpoint | Açıklama |
|---|---|---|
| POST | `/api/auth/login` | Giriş (username + password) |
| POST | `/api/auth/logout` | Çıkış |
| POST | `/api/auth/refresh` | Token yenileme |
| GET | `/api/auth/me` | Aktif kullanıcı bilgisi |
| PUT | `/api/auth/password` | Şifre değiştirme |

### SUÇLAR (`/api/cases`)
| Method | Endpoint | Açıklama |
|---|---|---|
| GET | `/api/cases` | SUÇ listesi (filtrelenmiş, sayfalı) |
| GET | `/api/cases/:id` | SUÇ detayı |
| POST | `/api/cases` | Yeni SUÇ oluştur |
| PUT | `/api/cases/:id` | SUÇ güncelle |
| PATCH | `/api/cases/:id/status` | Durum değiştir |
| PATCH | `/api/cases/:id/assign` | Personele ata |
| DELETE | `/api/cases/:id` | SUÇ sil (onay gerekir) |
| GET | `/api/cases/:id/persons` | Şüpheli/mağdur listesi |
| POST | `/api/cases/:id/persons` | Kişi ekle |
| PUT | `/api/cases/:id/persons/:pid` | Kişi güncelle |
| DELETE | `/api/cases/:id/persons/:pid` | Kişi sil |
| GET | `/api/cases/:id/notes` | Notlar listesi |
| POST | `/api/cases/:id/notes` | Not ekle |
| GET | `/api/cases/:id/history` | Tarihçe |
| GET | `/api/cases/export` | Excel export (onay gerekir) |

### Evraklar (`/api/documents`)
| Method | Endpoint | Açıklama |
|---|---|---|
| GET | `/api/documents` | Evrak listesi (filtrelenmiş, sayfalı) |
| GET | `/api/documents/:id` | Evrak detayı |
| POST | `/api/documents` | Yeni evrak oluştur |
| PUT | `/api/documents/:id` | Evrak güncelle |
| PATCH | `/api/documents/:id/status` | Durum değiştir |
| DELETE | `/api/documents/:id` | Evrak sil (onay gerekir) |
| POST | `/api/documents/:id/files` | Dosya yükle |
| DELETE | `/api/documents/:id/files/:fid` | Dosya sil |
| GET | `/api/documents/:id/print` | Yazdırılabilir format |
| GET | `/api/documents/export` | Excel export |

### Dijital Deliller (`/api/evidences`)
| Method | Endpoint | Açıklama |
|---|---|---|
| GET | `/api/evidences` | Delil listesi |
| GET | `/api/evidences/:id` | Delil detayı + custody zinciri |
| POST | `/api/evidences` | Yeni delil ekle |
| PUT | `/api/evidences/:id` | Delil güncelle |
| PATCH | `/api/evidences/:id/status` | Durum değiştir |
| POST | `/api/evidences/:id/custody` | Custody kaydı ekle |
| POST | `/api/evidences/:id/files` | Fotoğraf/dosya yükle |
| GET | `/api/evidences/export` | Excel export |

### Bürolar (`/api/bureaus`)
| Method | Endpoint | Açıklama |
|---|---|---|
| GET | `/api/bureaus` | Büro listesi |
| GET | `/api/bureaus/:id` | Büro detayı + istatistik |
| POST | `/api/bureaus` | Yeni büro (admin) |
| PUT | `/api/bureaus/:id` | Büro güncelle (admin) |
| DELETE | `/api/bureaus/:id` | Büro sil (admin) |

### Kullanıcılar (`/api/users`)
| Method | Endpoint | Açıklama |
|---|---|---|
| GET | `/api/users` | Kullanıcı listesi |
| GET | `/api/users/:id` | Kullanıcı detayı |
| POST | `/api/users` | Yeni kullanıcı (admin) |
| PUT | `/api/users/:id` | Kullanıcı güncelle |
| PATCH | `/api/users/:id/status` | Aktif/pasif |
| POST | `/api/users/:id/reset-password` | Şifre sıfırla (admin) |

### Roller ve Yetkiler (`/api/roles`)
| Method | Endpoint | Açıklama |
|---|---|---|
| GET | `/api/roles` | Rol listesi |
| POST | `/api/roles` | Yeni rol (admin) |
| PUT | `/api/roles/:id` | Rol güncelle |
| DELETE | `/api/roles/:id` | Rol sil |
| GET | `/api/permissions` | Tüm yetkiler listesi |

### Kategoriler (`/api/categories`)
| Method | Endpoint | Açıklama |
|---|---|---|
| GET | `/api/categories` | Kategori listesi (tür + büro filtreli) |
| POST | `/api/categories` | Yeni kategori |
| PUT | `/api/categories/:id` | Kategori güncelle |
| DELETE | `/api/categories/:id` | Kategori sil |

### İstatistikler (`/api/statistics`)
| Method | Endpoint | Açıklama |
|---|---|---|
| GET | `/api/statistics/dashboard` | Dashboard özet verileri |
| GET | `/api/statistics/cases` | SUÇ istatistikleri |
| GET | `/api/statistics/documents` | Evrak istatistikleri |
| GET | `/api/statistics/trends` | Trend analizi |
| GET | `/api/statistics/bureau/:id` | Büro bazlı istatistik |
| GET | `/api/statistics/export` | Rapor export (Excel/PDF) |

### Özel Metrikler (`/api/metrics`)
| Method | Endpoint | Açıklama |
|---|---|---|
| GET | `/api/metrics` | Metrik tanımları |
| POST | `/api/metrics` | Yeni metrik tanımla |
| POST | `/api/metrics/:id/entries` | Metrik değeri gir |
| GET | `/api/metrics/:id/entries` | Metrik değerleri |

### Bildirimler (`/api/notifications`)
| Method | Endpoint | Açıklama |
|---|---|---|
| GET | `/api/notifications` | Bildirim listesi |
| PATCH | `/api/notifications/:id/read` | Okundu işaretle |
| PATCH | `/api/notifications/read-all` | Tümünü okundu |
| GET | `/api/notifications/unread-count` | Okunmamış sayısı |

### Onay İstekleri (`/api/approvals`)
| Method | Endpoint | Açıklama |
|---|---|---|
| GET | `/api/approvals` | Bekleyen onay istekleri |
| PATCH | `/api/approvals/:id/approve` | Onayla |
| PATCH | `/api/approvals/:id/reject` | Reddet |

### Arama (`/api/search`)
| Method | Endpoint | Açıklama |
|---|---|---|
| GET | `/api/search?q=...` | Genel arama (SUÇLAR, evraklar, deliller, kişiler) |

### Sistem (`/api/system`)
| Method | Endpoint | Açıklama |
|---|---|---|
| GET | `/api/system/settings` | Sistem ayarları |
| PUT | `/api/system/settings` | Ayar güncelle |
| POST | `/api/system/backup` | Yedekleme başlat |
| GET | `/api/system/audit-log` | Audit log görüntüle |
| POST | `/api/system/import` | Excel import |

---

## Sayfa Yapısı ve UI Tasarımı

### Navigasyon (Sol Menü)

```
📊 Dashboard
📁 SUÇLAR
   ├── SUÇ Listesi
   ├── Yeni SUÇ
   └── SUÇ Haritası (ileride)
📄 Evraklar
   ├── Evrak Listesi
   ├── Yeni Evrak
   └── Müzekkere Takip
🔍 Dijital Deliller
   ├── Delil Listesi
   ├── Yeni Delil
   └── Depo Durumu
📈 İstatistikler
   ├── Genel Dashboard
   ├── SUÇ İstatistikleri
   ├── Evrak İstatistikleri
   └── Özel Metrikler
📝 Veri Girişi
   └── Büro Verileri
🔔 Bildirimler
⚙️ Yönetim (Admin)
   ├── Kullanıcılar
   ├── Bürolar
   ├── Roller ve Yetkiler
   ├── Kategoriler
   ├── Onay İstekleri
   ├── Audit Log
   ├── Sistem Ayarları
   ├── Yedekleme
   └── Veri Import
👤 Profil / Çıkış
```

### Sayfa Detayları

#### Dashboard (Ana Sayfa)
- **Üst kısım:** 4 özet kartı (Toplam SUÇ, Açık SUÇ, Bugünkü Evrak, Süresi Dolan)
- **Orta sol:** Büro bazlı SUÇ karşılaştırma bar grafiği
- **Orta sağ:** Suç türü dağılım pasta grafiği
- **Alt sol:** Son 12 ay trend çizgi grafiği
- **Alt sağ:** Son eklenen SUÇLAR + evraklar tablosu (5'er adet)
- **Süresi dolan uyarı bandı:** Kırmızı uyarı çubuğu (SLA aşımı varsa)

#### SUÇ Listesi
- **Üst:** Arama çubuğu + hızlı filtreler (Durum, Öncelik, Büro, Kategori, Tarih)
- **Tablo:** SUÇ No, Başlık, Büro, Kategori, Durum (badge), Öncelik (badge), Atanan, Son Güncelleme
- **Satır tıklama:** Detay sayfasına git
- **Sağ tıklama:** Hızlı işlem menüsü (durum değiştir, ata, sil)
- **Alt:** Sayfalama + toplam kayıt sayısı

#### SUÇ Detay
- **Tab 1 - Genel:** Başlık, açıklama, durum, öncelik, atanan, SLA, tarihler
- **Tab 2 - Kişiler:** Şüpheli/mağdur/tanık listesi, ekleme/düzenleme
- **Tab 3 - Siber Bilgiler:** IP, domain, hesap bilgileri (düzenlenebilir JSON form)
- **Tab 4 - Evraklar:** Bağlı evraklar listesi, evrak bağlama
- **Tab 5 - Deliller:** Bağlı dijital deliller, delil bağlama
- **Tab 6 - Notlar:** Kronolojik not listesi, not ekleme
- **Tab 7 - Tarihçe:** Tüm değişiklik logları (timeline görünümü)

---

## Geliştirme Fazları (Güncellenmiş)

### Faz 1 — Temel Altyapı (Hafta 1-2)
1. Proje yapısı, bağımlılıklar, yapılandırma dosyaları
2. PostgreSQL + Prisma şeması + migration + seed data
3. Backend: Express sunucu, hata yönetimi, CORS, helmet
4. JWT kimlik doğrulama (login/logout/refresh/me)
5. Esnek RBAC sistemi (roller, yetkiler, büro izolasyonu)
6. Frontend: Vite + React + Ant Design + Router kurulumu
7. Login sayfası + Auth store (Zustand)
8. Ana layout (sidebar, header, tema desteği)

### Faz 2 — SUÇ ve Evrak Modülleri (Hafta 3-4)
9. SUÇ CRUD API (tüm endpoint'ler)
10. SUÇ listesi sayfası (TanStack Table, filtreleme, arama)
11. SUÇ detay sayfası (tab yapısı, kişiler, notlar, tarihçe)
12. SUÇ oluşturma/düzenleme formu
13. Evrak CRUD API
14. Evrak listesi + form sayfaları
15. Müzekkere takip
16. Dosya yükleme sistemi (multer)

### Faz 3 — Dijital Delil ve Bildirimler (Hafta 5)
17. Dijital delil CRUD API
18. Chain of custody API
19. Delil listesi + detay + form sayfaları
20. Bildirim sistemi (backend + frontend)
21. Onay mekanizması (istek, onay, red)

### Faz 4 — Dashboard, İstatistik ve Raporlama (Hafta 6-7)
22. Dashboard API (özet verileri, grafikler)
23. Dashboard sayfası (ECharts entegrasyonu)
24. İstatistik sayfaları (SUÇ, evrak, trend)
25. Özel metrik tanımlama ve giriş
26. Excel export (exceljs)
27. PDF rapor (jspdf)
28. Yazdırma desteği
29. Full-text arama

### Faz 5 — Admin ve Tamamlama (Hafta 8-9)
30. Admin paneli (kullanıcı, büro, rol yönetimi)
31. Kategori yönetimi
32. Büro bazlı özel veri girişi
33. Audit log görüntüleme
34. Sistem ayarları
35. Excel import
36. Yedekleme arayüzü
37. Tauri masaüstü paketi
38. Performans optimizasyonu ve test

---

## Başlangıç Büroları (Seed Data)

| # | Büro Adı | Kısa Ad | Renk |
|---|---|---|---|
| 1 | Adli Bilişim Büro Amirliği | AB | 🔵 #1890ff |
| 2 | Adli İşlemler Büro Amirliği | AI | 🟢 #52c41a |
| 3 | Analiz Büro Amirliği | ANZ | 🟡 #faad14 |
| 4 | Bilgi Teknolojileri Büro Amirliği | BT | 🟣 #722ed1 |
| 5 | Güvenlik ve Nezarethane Büro Amirliği | GN | 🔴 #f5222d |
| 6 | İdari Büro Amirliği | IDARI | ⚫ #595959 |
| 7 | Önleme Büro Amirliği | ONL | 🟤 #8c6e4b |
| 8 | S1 (Çevrimiçi Dolandırıcılıkla Mücadele) Büro Amirliği | S1 | 🔵 #096dd9 |
| 9 | S2 (Çevrimiçi Yasa Dışı Bahis ve Kumarla Mücadele) Büro Amirliği | S2 | 🟢 #389e0d |
| 10 | S3 (Çevrimiçi Çocuk Müstehcenliği ve Tacizi İle Mücadele) Büro Amirliği | S3 | 🟠 #fa8c16 |
| 11 | S4 (Suç Gelirleriyle Mücadele) Büro Amirliği | S4 | 🟣 #531dab |
| 12 | S5 (Bilişim Suçlarıyla Mücadele) Büro Amirliği | S5 | 🔴 #cf1322 |
| 13 | Teknik ve Operasyonel Destek Büro Amirliği | TOD | ⚙️ #434343 |

> [!NOTE]
> Büro isimleri ve sayıları admin panelinden sonradan eklenebilir, düzenlenebilir veya silinebilir. Yukarıdaki liste sadece başlangıç verisidir.

---

## Verification Plan

### Automated Tests
- Backend unit testleri (Jest): Auth, RBAC, servis katmanı
- API entegrasyon testleri (Supertest): Tüm endpoint'ler
- `npx prisma migrate deploy` — Migration doğrulama

### Manual Verification
- Farklı roller ile giriş yapıp yetki kontrolü
- SUÇ oluşturma → atama → durum değiştirme → kapatma akışı
- Evrak oluşturma → dosya yükleme → müzekkere takip akışı
- Dijital delil ekleme → chain of custody akışı
- Onay mekanizması (istek → bildirim → onay/red)
- Dashboard grafiklerinin doğru veri göstermesi
- Excel import/export
- Full-text arama doğruluğu
- Koyu/açık tema geçişi
- Tauri masaüstü paketinin çalışması

