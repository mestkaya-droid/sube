# ŞUBE YÖNETİM SİSTEMİ - DERİNLEMESİNE MİMARİ VE TEKNİK ANALİZ RAPORU

**Analiz Tarihi:** 30 Eylül 2026
**Proje Adı:** Siber Suçlarla Mücadele Şube Müdürlüğü Yönetim Sistemi

---

## 1. GENEL MİMARİ (ARCHITECTURE)
Proje, "Client-Server" (İstemci-Sunucu) mimarisi üzerine modern web teknolojileri ile inşa edilmiş, tek sayfa uygulamasıdır (Single Page Application - SPA). Projede dış internet bağımlılığını en aza indiren, kurum içi intranet/lokal ağ üzerinde son derece hızlı, güvenli (HTTPS) ve otonom çalışabilen bir yapı hedeflenmiştir.

### 1.1. Frontend (İstemci - Arayüz)
* **Temel Çatı:** React 18 ve Vite (Hızlı Derleme Motoru).
* **Dil:** TypeScript (Tip güvenliği sağlanarak çalışma zamanı hataları minimize edilmiş).
* **UI/UX Kütüphanesi:** Ant Design (Kurumsal ve profesyonel arayüz bileşenleri için).
* **State Management (Durum Yönetimi):** Zustand kullanılarak kullanıcı oturumları (`useAuthStore`) ve genel ayarlar global hafızada performanslı şekilde yönetiliyor.
* **Tarihsel ve Analitik:** `dayjs` ile zaman/tarih işlemleri yapılırken, `echarts` kütüphanesi ile karmaşık istatistiksel veriler (Gelen evrak yoğunluğu, tamamlanma oranları) görselleştirilmiş.
* **Yapay Zeka & OCR:** Tarayıcı tabanlı çalışan `Tesseract.js` (WebAssembly çekirdekli) ve `pdfjs-dist` kullanılarak, evraklar uzak bir sunucuya gitmeden **tamamen çevrimdışı (offline)** ve güvenli bir şekilde tarayıcı içinde analiz edilmektedir.

### 1.2. Backend (Sunucu - API)
* **Temel Çatı:** Node.js tabanlı `Express.js` sunucusu.
* **Veri Yükü (Payload) Optimizasyonu:** Yüksek çözünürlüklü evrak/tarama resimlerinin transferi için payload limiti `50mb`'a yükseltilmiş.
* **Güvenlik (SSL/TLS):** `selfsigned` kütüphanesi kullanılarak uygulama ayağa kalkarken otomatik olarak yerel IP adresine tanımlı RSA Private Key ve X.509 Sertifikası üretiyor. Böylece ağ içindeki bilgisayarlar arasında iletişim şifreleniyor (HTTPS).
* **Akıllı Loglama Mekanizması (File Logger):** Konsol kirliliğini önlemek adına saniyede bir düşen `GET` istekleri yoksayılıp, sadece kritik işlemler (POST/DELETE/PUT) kalıcı olarak `server.log` dosyasına yazılıyor.

### 1.3. Veritabanı Yapısı (NoSQL / Flat File DB)
Sistem, hantal SQL sunucularına bağımlı kalmamak adına "JSON tabanlı Dosya Veritabanı" (Flat-file NoSQL) kullanmaktadır.
* Veriler bellekte tutulurken aynı anda senkron şekilde yerel JSON dosyasına yazılıyor (File I/O). 
* Bu yaklaşım, yedekleme (backup) işlemlerini sadece bir JSON dosyasını kopyalamak kadar kolaylaştırır.
* Ön yüz, her 5 saniyede bir (Polling) arka uçtan güncel JSON verisini çekerek tüm kullanıcıların ekranlarını anlık olarak güncel (Real-time) tutar.

---

## 2. MODÜLLER VE İŞ SÜREÇLERİ ANALİZİ

### 2.1. OCR ve Evrak Dijitalleştirme Motoru (Pro OCR)
Uygulamanın en karmaşık ve yetenekli modülüdür. 
* **Grayscale Contrast Stretching:** Fiziksel evraklar fotoğraflandığında üzerlerindeki filigranları (T.C. logoları vb.) tespit edip (threshold > 210) silen, çok silik olan "EBYS No" ve "Tarih" yazılarını matematiksel matris hesaplamasıyla (`val - 80`) karartan bir algoritma geliştirilmiştir.
* **Akıllı Halüsinasyon Giderici:** OCR motorlarının kronik sorunu olan benzer karakter karışıklığını çözen RegEx tabanlı bir "Auto-Corrector" yazılmıştır. (Örn: `EBYS-2O26` (O harfi) -> `EBYS-2026` (Sıfır) dönüşümü).

### 2.2. Otomatik Dağıtım ve İş Yükü Dengeleme (Zimmetleme) Sistemi
* Adli / Diğer Evraklar ekranında şube hiyerarşisine uygun olarak **"Büro Amiri"** veya **"Admin"** rolleri ile **"Otomatik Dağıtım Modu"** kurgulanmıştır.
* Sistem, evrakların bir havuza düşmesinin ardından, aktif personellerin üzerindeki "iş yükünü (aktif zimmet sayısı)" sayar ve algoritmik olarak **en az işi olan personele** otomatik olarak yeni evrak atamasını (Round-Robin & Load Balancing benzeri) yapar.

### 2.3. Resen Çalışmalar & Kontrol Edilenler Modülü
* Gelen evraklara bağlı adli raporlar veya siber devriye çalışmaları bu sistem üzerinden entegre takip edilir.
* Çıktı alma ihtiyaçları için `xlsx` kütüphanesi üzerinden Excel dökümü veya toplu PDF aktarımı özellikleri sisteme dahil edilmiştir.

### 2.4. Rol ve Yetkilendirme (RBAC - Role Based Access Control)
Kullanıcılar "Admin", "Chief (Büro Amiri)" ve standart personel olarak ayrılmıştır.
* Silme işlemleri, Otomatik Dağıtım ayarları gibi kritik modüllere salt Admin/Amir erişebilir.
* Personel sadece kendi üzerine zimmetli evrakları "İşleme Al", "Gönderildi" veya "Tamamlandı" statüsüne çekebilir.

### 2.5. Dinamik Bildirim ve İletişim Merkezi
* Uygulama içine rol bazlı, gerçek zamanlı (real-time polling) bir bildirim ve mesajlaşma sistemi entegre edilmiştir.
* **Çoklu Gönderim (Multi-Select):** Alıcı seçimi kutusu çoklu seçime izin verecek şekilde güncellenmiştir. Tek bir bildirim; aynı anda Admin, Büro Amiri ve istenilen personele (örneğin Ahmet ve Mehmet'e) eşzamanlı olarak iletilebilir.
* **Makam İletişimi:** Personeller "Sistem Yöneticisi (Admin)" dışında doğrudan "Büro Amiri"ne de istek, talep ve eksiklik bildirebilirler.
* **Akıllı Okunma Takibi (Read-Receipt):** Gönderilen bildirimler kullanıcı veya amir tarafından okunana kadar ana menüdeki zil ikonunda kırmızı rozet (badge) ve animasyon (sallanma efekti) ile belirtilir. Okunduğunda sayı anında düşer.

---

## 3. PROFESYONEL UI/UX VE TEMA REVİZYONU
Sistemin genel arayüzü, modern kurumsal yazılımlara (MIS) yaraşır biçimde CSS bazlı ciddi bir revizyondan geçirilmiştir:
* **Glassmorphism (Cam Efekti):** Uygulama içindeki tüm açılır pencereler (Modal) ve dropdown menüler, arka planı buzlu cam şeklinde gösteren (backdrop-filter: blur) şık bir tasarıma kavuşturulmuştur.
* **Zebra Tablolar ve Stagger Animasyonu:** Listeler okunabilirliği artırmak için çift/tek satır (Zebra Striping) renklendirmesine geçirilmiş, sayfa yüklendiğinde elemanların kademeli olarak (Staggered Fade-in) ekrana gelmesi sağlanmıştır.
* **Kusursuz Aydınlık Tema (Light Mode):** Ant Design bileşenlerinin (Tablolar, Seçim Kutuları, Modallar, Butonlar) aydınlık temadaki renk hiyerarşisi yeniden yazılarak tamamen uyumlu hale getirilmiştir.
* **Mikro Etkileşimler:** Buton parlamaları (Glow effect), aktif menü sol çizgisi, form kutularına odaklanıldığında (Focus) beliren mavi halka ve bildirim zili sallanma animasyonu gibi modern etkileşimler sisteme dahil edilmiştir.

---

## 4. GELECEK VİZYONU & GELİŞTİRİLEBİLİRLİK (SCALABILITY)
Sistem şu anki mimarisiyle orta ölçekli bir il emniyet / şube müdürlüğünün yükünü rahatlıkla çekecek seviyededir. Ancak ileride:
1. **WebSocket Entegrasyonu:** Mevcut 5 saniyelik HTTP Polling sistemi yerine `Socket.io` eklenerek gerçek zamanlı, sunucuyu hiç yormayan bildirim sistemine geçilebilir.
2. **Veritabanı Göçü:** JSON dosya sistemi, gelecekte milyonlarca satır veriye ulaşıldığında tek bir komutla MongoDB veya PostgreSQL sistemlerine kolayca entegre edilebilir bir API soyutlamasına sahiptir.
3. **Dockerizasyon:** `server.js` ve Vite build dosyaları tek bir Docker Image içine gömülerek tek tuşla farklı sunucularda anında ayağa kaldırılabilir yapıdadır.

---
*Geliştirici Notu: Bu sistem; sadece bir evrak kayıt programı değil, yapay zeka destekli metin ayrıştırma, iş yükü dengeleme algoritması ve asimetrik şifreleme alt yapısına sahip gelişmiş bir MIS (Management Information System) otomasyonudur.*
