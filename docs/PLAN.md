# Siber Suçlarla Mücadele Şube Müdürlüğü — Kapsamlı Yönetim Sistemi

## Proje Özeti

Siber Suçlarla Mücadele Şube Müdürlüğü için **vaka/soruşturma takibi, evrak yönetimi, dijital delil takibi, istatistik/raporlama, personel görev atama ve büro bazlı veri girişi** yapılabilecek kapsamlı bir web + masaüstü uygulaması.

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
        C["📁 Vaka Takibi\nSoruşturma Yönetimi"]
        D["📄 Evrak Yönetimi\nGelen/Giden/Müzekkere"]
        E["🔍 Dijital Delil\nChain of Custody"]
        F["📈 İstatistik & Rapor\nTrend / Dağılım / Export"]
        G["📝 Veri Girişi\nBüro Bazlı Özel Veriler"]
        H["⚙️ Admin Paneli\nRol/Kullanıcı/Sistem"]
    end
```

---

## 1. Vaka/Soruşturma Takip Modülü

### İş Akışı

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

### Vaka Veri Modeli
- **Temel Bilgiler:** Vaka numarası (otomatik), başlık, açıklama, kategori
- **Atama:** Büro, atanan personel, oluşturan kişi
- **Durum & Öncelik:** yeni → atandı → soruşturma → adli işlem → sonuçlandı → arşiv | acil, yüksek, normal, düşük
- **SLA/Süre Takibi:** Teslim tarihi, kalan gün, süre aşımı uyarısı
- **Şüpheli/Mağdur Bilgileri:** İsim, TC, telefon, adres, notlar (ayrı tablo, birden fazla olabilir)
- **Siber Bilgiler:** IP adresleri, domain'ler, e-posta hesapları, sosyal medya hesapları, cüzdan adresleri (JSONB alanı — esnek)
- **Bağlantılar:** İlişkili evraklar, dijital deliller, notlar/kronoloji
- **Tarihçe:** Tüm değişiklikler loglanır (kim, ne zaman, ne değiştirdi)

### Vaka Sayfası Özellikleri
- **Liste:** Tablo görünümü, kolon bazlı filtreleme, durum/öncelik badge'leri, arama, toplu işlem
- **Detay:** Tab yapısında (Genel Bilgi | Şüpheliler/Mağdurlar | Siber Bilgiler | Evraklar | Deliller | Notlar | Tarihçe)
- **Form:** Adım adım oluşturma wizard'ı (Temel Bilgi → Kişiler → Siber Bilgiler → Evrak/Delil Bağlama)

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
- **Müzekkere:** Gönderilen kurum, gönderim tarihi, beklenen cevap tarihi, cevap geldi mi?
- **Durum:** Beklemede → İşleniyor → Tamamlandı → Arşivlendi
- **Dosya:** PDF/Word/Excel yükleme (çoklu dosya desteği)
- **Bağlantı:** Vaka ile ilişkilendirme (opsiyonel)

### Evrak Sayfası Özellikleri
- **Liste:** Tür bazlı sekmeler (Tümü | Gelen | Giden | Dahili | Müzekkere), filtreleme, arama
- **Müzekkere Takip:** Cevap beklenen müzekkerelerin süresi dolan/dolmak üzere olanlar vurgulanır
- **Yazdırma:** Evrak detayının yazdırılabilir formatı
- **Toplu işlem:** Çoklu seçim + durum güncelleme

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
- **Bağlantı:** İlgili vaka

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
| Toplam Vaka | Aktif + tamamlanan | Sayı kartı |
| Açık Vakalar | Devam eden soruşturmalar | Sayı kartı + sparkline |
| Bugünkü Evrak | Gelen + Giden | Sayı kartı |
| Süresi Dolan | SLA aşımı olan vakalar | Kırmızı uyarı kartı |
| Büro Karşılaştırma | Büro bazlı vaka sayıları | Bar chart |
| Aylık Trend | Son 12 ay vaka/evrak trendi | Line chart |
| Suç Türü Dağılımı | Kategori bazlı pasta grafik | Pie chart |
| Evrak Giriş/Çıkış | Gelen vs giden evrak | Stacked bar |

### Raporlama Özellikleri
- **Tarih aralığı** seçimi (bugün, bu hafta, bu ay, özel aralık)
- **Büro filtresi** (admin tüm büroları görebilir)
- **Suç türüne göre dağılım:** Oltalama, fidye yazılım, sosyal medya dolandırıcılığı, kripto dolandırıcılık, vb.
- **Trend analizi:** Artış/azalış yüzdesi, önceki dönemle karşılaştırma
- **Özel metrik tanımlama:** Her büro kendi metriğini oluşturabilir (ör. "İncelenen cihaz sayısı", "Yazılan rapor sayısı")
- **Export:** Excel (.xlsx) ve PDF formatında rapor indirme
- **Yazdırma:** Dashboard'un yazdırılabilir versiyonu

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
| **Vaka** | vaka.goruntule, vaka.olustur, vaka.duzenle, vaka.sil, vaka.ata, vaka.kapat |
| **Evrak** | evrak.goruntule, evrak.olustur, evrak.duzenle, evrak.sil |
| **Dijital Delil** | delil.goruntule, delil.olustur, delil.duzenle, delil.sil, delil.teslim |
| **İstatistik** | istatistik.kendi_buro, istatistik.tum_burolar, istatistik.export |
| **Kategori** | kategori.goruntule, kategori.olustur, kategori.duzenle, kategori.sil |
| **Kullanıcı** | kullanici.goruntule, kullanici.olustur, kullanici.duzenle, kullanici.sil |
| **Sistem** | sistem.ayarlar, sistem.yedekleme, sistem.audit_log |

### Onay Mekanizması
Kritik işlemler için büro amiri onayı gerekir:
- **Vaka silme** → Büro amiri onayı
- **Vaka kapatma** → Büro amiri onayı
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
| Yeni vaka atandı | Atanan personel | Yüksek |
| Vaka SLA süresi dolmak üzere (2 gün kala) | Atanan personel + Büro amiri | Yüksek |
| Vaka SLA süresi doldu | Atanan personel + Büro amiri + Şube müdürü | Acil |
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

## 7. Arama ve Yazdırma

### Full-Text Search
- PostgreSQL `tsvector` + `tsquery` ile Türkçe full-text arama
- Arama kapsamı: Vaka başlık/açıklama, evrak başlık/konu, delil açıklama, şüpheli/mağdur isim
- Sonuçlar türe göre gruplandırılır (Vakalar | Evraklar | Deliller | Kişiler)
- Arama geçmişi

### Yazdırma
- Evrak detay sayfasının yazdırılabilir versiyonu (kurum antetli)
- Vaka özet raporu yazdırma
- Delil teslim tutanağı yazdırma
- Dashboard yazdırma

---

## 8. Excel Import / Export

### Import (Veri Aktarma)
- Excel dosyası yükleme
- Kolon eşleştirme arayüzü (Excel kolonu ↔ Sistem alanı)
- Önizleme (ilk 10 satır gösterilir)
- Doğrulama hataları gösterimi
- Toplu ekleme (batch insert)

### Export (Dışa Aktarma)
- Vaka listesini Excel'e aktarma (filtrelenmiş sonuçlar)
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
        string permission "ör: vaka.olustur"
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
        string type "vaka | evrak | delil | ozel"
        int bureau_id FK "NULL ise genel"
        string color
        string icon
        int sort_order
        boolean is_active
        datetime created_at
    }

    CASES {
        int id PK
        string case_number UK
        string title
        text description
        int category_id FK
        int bureau_id FK
        int assigned_to FK
        int created_by FK
        string status "yeni|atandi|sorusturma|adli_islem|sonuclandi|arsiv|iptal"
        string priority "acil|yuksek|normal|dusuk"
        date due_date
        date closed_date
        json cyber_info "IP, domain, hesap bilgileri"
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
        string entity_type "case|document|evidence|export"
        int entity_id
        string action "sil|kapat|teslim_et|export"
        string status "bekliyor|onaylandi|reddedildi"
        text request_note
        text response_note
        datetime created_at
        datetime responded_at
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
    BUREAUS ||--o{ CASES : "vakalar"
    CATEGORIES ||--o{ CASES : "vaka kategorisi"
    USERS ||--o{ CASES : "atanan"
    
    CASES ||--o{ CASE_PERSONS : "kişiler"
    CASES ||--o{ CASE_NOTES : "notlar"
    CASES ||--o{ CASE_HISTORY : "tarihçe"
    CASES ||--o{ DOCUMENTS : "evraklar"
    CASES ||--o{ EVIDENCES : "deliller"
    
    BUREAUS ||--o{ DOCUMENTS : "evraklar"
    DOCUMENTS ||--o{ DOCUMENT_FILES : "dosyalar"
    
    BUREAUS ||--o{ EVIDENCES : "deliller"
    EVIDENCES ||--o{ EVIDENCE_CUSTODY : "zincir"
    EVIDENCES ||--o{ EVIDENCE_FILES : "dosyalar"
    
    USERS ||--o{ NOTIFICATIONS : "bildirimler"
    USERS ||--o{ APPROVAL_REQUESTS : "onay istekleri"
    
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

### Vakalar (`/api/cases`)
| Method | Endpoint | Açıklama |
|---|---|---|
| GET | `/api/cases` | Vaka listesi (filtrelenmiş, sayfalı) |
| GET | `/api/cases/:id` | Vaka detayı |
| POST | `/api/cases` | Yeni vaka oluştur |
| PUT | `/api/cases/:id` | Vaka güncelle |
| PATCH | `/api/cases/:id/status` | Durum değiştir |
| PATCH | `/api/cases/:id/assign` | Personele ata |
| DELETE | `/api/cases/:id` | Vaka sil (onay gerekir) |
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
| GET | `/api/statistics/cases` | Vaka istatistikleri |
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
| GET | `/api/search?q=...` | Genel arama (vakalar, evraklar, deliller, kişiler) |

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
📁 Vakalar
   ├── Vaka Listesi
   ├── Yeni Vaka
   └── Vaka Haritası (ileride)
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
   ├── Vaka İstatistikleri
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
- **Üst kısım:** 4 özet kartı (Toplam Vaka, Açık Vaka, Bugünkü Evrak, Süresi Dolan)
- **Orta sol:** Büro bazlı vaka karşılaştırma bar grafiği
- **Orta sağ:** Suç türü dağılım pasta grafiği
- **Alt sol:** Son 12 ay trend çizgi grafiği
- **Alt sağ:** Son eklenen vakalar + evraklar tablosu (5'er adet)
- **Süresi dolan uyarı bandı:** Kırmızı uyarı çubuğu (SLA aşımı varsa)

#### Vaka Listesi
- **Üst:** Arama çubuğu + hızlı filtreler (Durum, Öncelik, Büro, Kategori, Tarih)
- **Tablo:** Vaka No, Başlık, Büro, Kategori, Durum (badge), Öncelik (badge), Atanan, Son Güncelleme
- **Satır tıklama:** Detay sayfasına git
- **Sağ tıklama:** Hızlı işlem menüsü (durum değiştir, ata, sil)
- **Alt:** Sayfalama + toplam kayıt sayısı

#### Vaka Detay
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

### Faz 2 — Vaka ve Evrak Modülleri (Hafta 3-4)
9. Vaka CRUD API (tüm endpoint'ler)
10. Vaka listesi sayfası (TanStack Table, filtreleme, arama)
11. Vaka detay sayfası (tab yapısı, kişiler, notlar, tarihçe)
12. Vaka oluşturma/düzenleme formu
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
24. İstatistik sayfaları (vaka, evrak, trend)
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
| 1 | Bilişim Suçları Soruşturma Büro Amirliği | BSS | 🔵 #1890ff |
| 2 | Dijital Delil İnceleme Büro Amirliği | DDI | 🟢 #52c41a |
| 3 | Açık Kaynak İstihbarat (OSINT) Büro Amirliği | OSINT | 🟡 #faad14 |
| 4 | Sosyal Medya Analiz Büro Amirliği | SMA | 🟣 #722ed1 |
| 5 | Finansal Siber Suçlar Büro Amirliği | FSS | 🔴 #f5222d |
| 6 | Çocuk İstismarı ile Mücadele Büro Amirliği | CIM | 🟠 #fa8c16 |
| 7 | İdari Büro Amirliği | IDARI | ⚫ #595959 |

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
- Vaka oluşturma → atama → durum değiştirme → kapatma akışı
- Evrak oluşturma → dosya yükleme → müzekkere takip akışı
- Dijital delil ekleme → chain of custody akışı
- Onay mekanizması (istek → bildirim → onay/red)
- Dashboard grafiklerinin doğru veri göstermesi
- Excel import/export
- Full-text arama doğruluğu
- Koyu/açık tema geçişi
- Tauri masaüstü paketinin çalışması
