# Şube Yönetim Sistemi - Yapılan Güncellemeler ve Değişiklikler

Bu dosya, projede yapılan son geliştirmeleri ve mimari değişiklikleri içermektedir. Projeyi başka bir bilgisayara taşırken veya geliştirme sürecine devam ederken referans olması amacıyla oluşturulmuştur.

## 1. Başlatma Betiği (baslat.bat) Düzeltmesi
- **Sorun:** Eski `baslat.bat` dosyası, Node.js'i sabit bir dosya yolu üzerinden (örn: `C:\Program Files\nodejs\node.exe`) çalıştırmaya çalışıyordu. Bu durum farklı bilgisayarlarda uygulamanın çökmesine yol açıyordu.
- **Çözüm:** Node.js yolu donanımdan bağımsız hale getirilerek doğrudan ortam değişkenleri üzerinden `node server.js` komutuna çevrildi.

## 2. Tema ve Arayüz (UI) İyileştirmeleri
- **Sorun:** Proje karanlık temadan açık temaya geçirilirken renkler bozuluyor ve karanlık moda ait arka plan renkleri (özellikle `#0d1117`) sabit bırakıldığı için okunaksız görünüyordu.
- **Çözüm:** `AppLayout.tsx`, `App.tsx` ve `global.css` dosyalarındaki tüm sabit renk kodları CSS değişkenleriyle (`var(--bg-surface)`, `var(--border-color)`, `var(--sidebar-bg)`) değiştirildi.
- **Ekstra:** Dashboard'daki stat kartlarına (`.stat-card`) modern bir gölge ve hover (üzerine gelince yukarı kalkma) efekti eklendi.

## 3. "Kontrol Edilen Hesaplar" Modülünün Oluşturulması
- Dashboard üzerinde sadece sabit bir sayı girilen eski inline-modal kaldırılarak, **tam teşekküllü bir takip menüsü** yazıldı (`ONLKontrolEdilen.tsx`).
- Bu modül; Tarih, Hesap Sayısı, Tespit Durumu (Tespitli/Tespitsiz), Şahıs Sayısı, Personel ve Notlar alanlarını barındıran gelişmiş bir tabloya dönüştürüldü.
- **Filtreleme Sistemi:** Günlük, Haftalık, Aylık, Yıllık, Tümü ve Tarih Aralığı seçimi gibi kapsamlı filtreleme mekanizmaları entegre edildi. Excel'e aktarma özelliği aktif hale getirildi.

## 4. Ana Sayfa (Dashboard) Dinamikleştirilmesi
- **Hızlı Bağlantılar Temizlendi:** Dashboard'un alt kısmında yer alan gereksiz "Hızlı Bağlantılar" alanı tamamen kaldırıldı.
- **Stat Kartları Tıklanabilir Yapıldı:** En üstte yer alan 4 ana stat kartı (Resen, Adli Evrak, Erişim Engelleme, Kontrol Edilen Hesap) interaktif hale getirildi ve tıklandığında ilgili alt menülere yönlendirmesi sağlandı.
- **Canlı Veri (Senkronizasyon):** Dashboard üzerindeki sayılar (`Resen Çalışma`, `Adli/Diğer Evrak`, `Kontrol Edilen Hesap`) daha önce sahte (mock) verilerdi. Bunların tamamı LocalStorage/API katmanına bağlanarak, kullanıcının girdiği kayıtlara göre canlı ve anlık olarak hesaplanması sağlandı (Örneğin, Kontrol edilen hesaplar tablosundaki hesap sayılarının toplamının hesaplanması `reduce` ile yapıldı).

## 5. Çapraz Modül Entegrasyonu (Eşzamanlı Veri Aktarımı)
Farklı pencerelerde/sayfalarda yapılan adli işlemlerin otomatik olarak "Kontrol Edilen Hesaplar" tablosuna düşmesi (senkronize olması) sağlandı.

**A. Resen Çalışmalar (`ONLResenForm.tsx`):**
- Formun 3. Adımına (Sonuç & Adli Akıbet) `Tespit Durumu` ve `Tespit Edilen Şahıs Sayısı` alanları eklendi (Tespitli seçilirse şahıs sayısı girmek zorunludur).
- Kayıt tamamlandığında bu bilgiler arka planda "Kontrol Edilen Hesaplar" tablosuna da otomatik olarak eklenir.
- **Geriye Dönük Düzenleme:** Eğer kullanıcı önceden "Tespitli" olarak kaydettiği bir dosyayı sonradan "Tespitsiz" olarak güncellerse; sistem Kontrol Edilen Hesaplar içerisindeki o ilgili kaydı (`kontrol_id` üzerinden) bulur, tespit durumunu "Tespitsiz" yapar ve **Şahıs Sayısını 0'a indirerek** veriyi temizler.

**B. Adli & Diğer Evraklar (`ONLEvrakList.tsx`):**
- Bir evrak "İşleniyor" durumundan **"Gönderildi / Sevk Edildi"** durumuna çekilirken ekrana açılan onay modalına `Tespit Durumu` ve `Şahıs Sayısı` sorusu entegre edildi.
- Burada yapılan işlem de aynen Resen çalışmalarda olduğu gibi otomatik olarak Kontrol Edilen Hesaplar tablosuna senkronize edilir. (Not alanına hangi evraktan veya makamdan geldiği sistem tarafından not düşülür).

**C. Senkronize Silme İşlemleri (Bağlantılı Kayıtların Silinmesi):**
- **Resen Çalışmalar** veya **Adli/Diğer Evraklar** ekranlarından bir kayıt silindiğinde (Çöp Kutusu butonu ile), sistem arka planda o kayda ait `kontrol_id`'yi arar.
- Eğer o kayda ait bir kontrol edilmiş hesap verisi varsa, **Kontrol Edilen Hesaplar** tablosundan da bu veriyi otomatik olarak (eş zamanlı) siler.
- Bu işlem sayesinde "Evrak silindi ama istatistikte hala hesap kontrol edilmiş görünüyor" hatasının (veri tutarsızlığının) tamamen önüne geçilmiştir. Her iki modüldeki silme işlemi de başarıyla Sistem Günlükleri'ne kaydedilir.

## 6. Kapsamlı Veritabanı Yönetim ve Bakım Modülü
- **Yönetim Paneline Yeni Sekme:** Yönetim paneline, yöneticilerin tüm sistemi kontrol edebileceği "Veritabanı Yönetimi" sekmesi eklendi.
- **Koleksiyon Görüntüleme ve CRUD (İncele):** Tüm veritabanı koleksiyonlarının (örn: `onl_resen_data`, `users`, vb.) veri tipleri ve kayıt sayılarıyla birlikte listelenmesi sağlandı. "İncele" butonu sayesinde koleksiyon içindeki tüm verilere tablo formatında erişilebilir, her bir satır üzerinde JSON formatında doğrudan yeni kayıt eklenebilir, silinebilir ve düzenlenebilir.
- **Otomatik Yedekleme ve Geri Yükleme:** Tek tıkla `backend/backups` klasörüne zaman damgalı veritabanı yedeği alma özelliği eklendi. Listelenen geçmiş yedekler bilgisayara indirilebilir, doğrudan sunucuya geri yüklenebilir veya silinebilir. Kritik veri kayıplarını önlemek amacıyla geri yükleme yapılmadan hemen önce otomatik "ön-yedek" (pre-backup) alınması sağlandı.
- **Tüm Veritabanına Ham JSON Müdahalesi:** İleri düzey müdahaleler için tüm `db.json` dosyasını kapsayan, JSON syntax (sözdizimi) hatalarını kontrol eden geniş bir metin editörü entegre edildi.
- **İşlem Günlüğü (Changelog):** Veritabanı üzerinde yapılan tüm ekleme, çıkarma, düzenleme, yedekleme ve geri yükleme işlemleri için `server.js` tarafında otomatik log mekanizması kuruldu. (Gelecekte Sistem Günlükleri ekranı için altyapı hazırlandı).

## 7. Giriş (Login) Ekranı İlk Yükleme Düzeltmesi
- **Sorun:** Proje farklı bir bilgisayara kopyalandığında veya tarayıcı geçmişi tamamen temizlendiğinde, tarayıcı önbelleğinde (Zustand store) kullanıcı listesi bulunmadığı için giriş ekranı başarısız oluyordu.
- **Çözüm:** `LoginPage.tsx` dosyası güncellenerek sisteme dinamik bir kontrol eklendi. Eğer giriş anında tarayıcı belleğinde kullanıcı listesi yoksa, giriş işleminden hemen önce doğrudan `db.json` API'sine istek atılarak en güncel kullanıcı listesi indirilir ve şifre doğrulaması bu taze liste üzerinden yapılır. Artık herhangi bir yeni bilgisayara geçildiğinde doğrudan giriş yapılabilir.

## 8. Profil ve Şifre Değiştirme Modülü
- **Özellik:** Sistemdeki tüm kullanıcıların (Büro Amiri, Büro Personeli vb.) kendi şifrelerini bağımsız olarak değiştirebilmeleri sağlandı.
- **Detaylar:** Sağ üst köşedeki kullanıcı menüsünden erişilebilen **Profil** sayfasına yeni bir "Şifre Değiştir" formu entegre edildi. Bu form üzerinden kullanıcılar, eski şifrelerini doğrulayarak (ilk girişlerde varsayılan `123` kabul edilir) yeni şifrelerini belirleyebilirler. Yapılan şifre değişikliği `db.json` dosyasına anında yazılır ve bir sonraki girişlerde yeni şifre geçerli olur.

## 9. Sistem Versiyon Güncelleme ve Patch İndirme Modülü
- **Versiyon Yükleme:** Yönetim paneli Sistem Bilgisi sekmesine **"Yükle"** (Güncelleme) butonu eklendi. Bu modül sayesinde, kullanıcılar (.zip veya .patch) uzantılı yeni sistem dosyalarını panele yükleyerek sürümü yükseltebilir. Bu işlem sırasında veri kaybı yaşanmaması için sistem, veritabanının otomatik olarak "ön-yedeğini" (`pre_update_...`) alır ve ardından sistem versiyonunu (`app_version`) günceller.
- **Değişiklikleri İndir (Patch Export):** Sistem Bilgisi sekmesine **"Değişiklikleri İndir (Patch)"** butonu eklendi. Bu özellik sayesinde arka planda (`server.js`) sistem logları süzgeçten geçirilir ve en son yapılan "Versiyon Güncelleme" işleminden sonra veritabanında gerçekleştirilen *tüm* veri girişleri, silmeler ve güncellemeler otomatik olarak toplanıp `.json` formatında bilgisayara "patch" paketi olarak indirilebilir hale getirildi. 
- **Güncellemeleri Denetle:** Dışa kapalı bir ağda güncelleme mekanizmasının çalışabilmesi adına sürüm kontrolü yapan sahte bir "Denetle" butonu eklendi ve kurum-içi ağ klasöründen indirme yapılabileceğine dair görsel notlar bırakıldı.

---
*Not: Başka bir bilgisayara geçerken bu `sube-yonetim` klasörünün tamamını kopyalamanız yeterlidir. Ancak LocalStorage (tarayıcı belleği) kullanan verilerinizi kaybetmemek için, projenizi gerçek bir veritabanına bağlayana kadar aynı tarayıcı profilinde çalışmanız veya LocalStorage verilerini taşımanız (veya kod üzerinden API endpointlerini tamamen aktif etmeniz) önerilir.*
