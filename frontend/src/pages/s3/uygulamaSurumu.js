/**
 * Sürüm notları — package.json sürüm numarası ile eşleşmeli.
 * Üst çubukta «Sürüm …» tıklanınca yalnızca bu kayıt gösterilir.
 */
export const UYGULAMA_SURUM_NOTLARI = {
  surum: "1.0.125",
  tarih: "12.08.2026",
  maddeler: [
    "PDF'ten Kişi Kartı: Uyarı kutusu kırmızı renge getirildi; mevcut başlıktan kaynaklanan KAYIT YOK (başlık var, veri yok) normal yazı, PDF'te hiç başlığı bulunmayan alanlar ise kalın (bold) KAYIT YOK olarak hem ön izlemede hem Word dosyasında gösterilmektedir.",
    "PDF'ten Kişi Kartı: TCKN alanı TCKN/YKN olarak güncellendi.",
    "PDF'ten Kişi Kartı: Word dosyasında KAYIT YOK_NOT_FOUND metninin bozuk görünmesi düzeltildi; ön izleme ile Word çıktısı artık birebir aynıdır.",
    "Op. Matbuu Form: Yakalama Formu Suç Maddeleri bölümüne özel suç maddesi ekleme (Kısa Ad / Tam Ad) özelliği getirildi; eklenen maddeler tüm sayfalarda seçilebilir hale gelir ve tarayıcı oturumları arasında kalıcı olarak saklanır.",
    "Sistem Kararlılığı: TUM_SUC_MADDELERI tanımı App bileşeni içine alınarak boş sayfa (white screen) hatası giderildi.",
    "Suç Maddesi Yönetimi: Eklenen veya düzenlenen suç maddeleri Operasyon ve Materyal Takip sayfasındaki Suç Maddesi alanında da otomatik olarak görünür; tüm değişiklikler tarayıcı oturumları arasında kalıcı olarak saklanır.",
    "PDF'ten Kişi Kartı: Suç kaydı verileri hem önizlemede hem de Word çıktısında iki yana yaslı (justified) olacak şekilde düzeltildi.",
    "PDF'ten Kişi Kartı: Bazı PDF'lerde adres okuma sırasında veya kayıt yok ibarelerinde eksik verilere bağlı karşılaşılan boş sayfa ve crash sorunları giderildi."
  ]
};
