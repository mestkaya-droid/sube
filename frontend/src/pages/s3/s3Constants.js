/**
 * S3 Büro Amirliği — Menü, Tablo ve Sütun Sabitleri
 */
export const UYGULAMA_SURUMU = "1.0.2";

export const MENULER = [
  { id: "ana_sayfa", ad: "Ana Sayfa" },
  { id: "op_matbuu_form", ad: "Op. Matbuu Form" },
  { id: "karar_talebi_savci", ad: "Karar Talebi" },
  { id: "savci_ilk_gozalti", ad: "Savcı İlk Gözaltı İşlemleri" },
  { id: "bankacilik_nakit", ad: "Operasyon ve Materyal Takip" },
  { id: "mahkeme_durumu_takip", ad: "Mahkeme Durumu Takip" },
  { id: "daire_o_ve_s_formlari", ad: "Daire O ve S Formları" },
  { id: "baglanti_analizi", ad: "Genel İstatistik" },
  { id: "ncmec_rapor", ad: "NCMEC Rapor Analizi" },
  { id: "ncmec_toplu_pdf", ad: "Toplu PDF Okuma" },
  { id: "pdf_kisi_karti", ad: "Pdf'den Kişi Kartı Oluştur" },
  { id: "word_excel_aktarim", ad: "Word'den Excel'e" },
  { id: "inceleme_analiz_raporlama", ad: "İnceleme ve Analiz Raporlama" },
  { id: "destek", ad: "Otel Birlikteliği Analizi" }
];

export const GENEL_ISTATISTIK_KOLONLARI = [
  "SIRA NO",
  "OPERASYON ADI-KODU",
  "OPERASYON TARİHİ",
  "OPERASYON ŞEKLİ",
  "SUÇ MADDESİ",
  "SUÇ ŞUBE BÜROSU",
  "İSTATİSTİĞE DAHİL EDİLEN BÜROSU",
  "SORUŞTURMA NO",
  "SUÇ NO",
  "ŞÜPHELİ SAYISI",
  "YAKALANAN",
  "TUTUKLU",
  "ADLİ KONTROL EV HAPSİ",
  "ADLİ KONTROL YURTDIŞI İMZA",
  "SERBEST",
  "KONUSU",
  "ÖRGÜTLÜ DURUMU",
  "TCK 135 UYGULANAN ŞAHIS SAYISI",
  "DÜZENLEME TARİHÇESİ"
];

export const GENEL_ISTATISTIK_EXCEL_STORAGE_KEY = "genel_istatistik_excel_satirlari_v1";
export const GENEL_ISTATISTIK_EXCEL_MUKERRER_TEMIZLIK_KEY = "genel_istatistik_excel_mukerrer_temizlendi_v1";
export const GENEL_ISTATISTIK_TOHUM_DUZELTME_KEY = "genel_istatistik_tohum_duzeltme_v6";
export const GENEL_ISTATISTIK_ADLI_KONTROL_AYRIM_KEY = "genel_istatistik_adli_kontrol_ayrim_v1";
export const GENEL_ISTATISTIK_TABLO_DUZENLEME_STORAGE_KEY = "genel_istatistik_tablo_duzenlemeleri_v1";
export const GENEL_ISTATISTIK_TABLO_ISLEM_KOLONU = "__ISLEMLER__";

export const GENEL_ISTATISTIK_EXCEL_ALAN_HARITASI = {
  "SIRA NO": "siraNo",
  "OPERASYON ADI-KODU": "operasyonAdiKodu",
  "OPERASYON TARİHİ": "operasyonTarihi",
  "OPERASYON ŞEKLİ": "operasyonSekli",
  "SUÇ MADDESİ": "sucMaddesi",
  "SUÇ ŞUBE BÜROSU": "sucSubeBurosu",
  "İSTATİSTİĞE DAHİL EDİLEN BÜROSU": "istatistigeDahilEdilenBurosu",
  "SORUŞTURMA NO": "sorusturmaNo",
  "SUÇ NO": "sucNo",
  "ŞÜPHELİ SAYISI": "supheliSayisi",
  "YAKALANAN": "yakalanan",
  "TUTUKLU": "tutuklu",
  "ADLİ KONTROL EV HAPSİ": "adliKontrolEvHapsi",
  "ADLİ KONTROL YURTDIŞI İMZA": "adliKontrolYurtdisiImza",
  "SERBEST": "serbest",
  "KONUSU": "konusu",
  "KONUSU (RUMUZ)": "konusu",
  "ÖRGÜTLÜ DURUMU": "orgutluDurumu",
  "TCK 135 UYGULANAN ŞAHIS SAYISI": "tck135UygulananSahisSayisi",
  "DÜZENLEME TARİHÇESİ": "duzenlemeTarihcesi"
};

export const GENEL_ISTATISTIK_KOLON_BASLIKLARI = {
  KONUSU: "KONUSU (RUMUZ)"
};

export const GENEL_ISTATISTIK_TABLO_KOLON_GENISLIK_PX = {
  "SIRA NO": 58,
  "OPERASYON ADI-KODU": 164,
  "OPERASYON TARİHİ": 116,
  "OPERASYON ŞEKLİ": 100,
  "SUÇ MADDESİ": 300,
  "SUÇ ŞUBE BÜROSU": 178,
  "İSTATİSTİĞE DAHİL EDİLEN BÜROSU": 124,
  "SORUŞTURMA NO": 168,
  "SUÇ NO": 108,
  "ŞÜPHELİ SAYISI": 68,
  YAKALANAN: 64,
  TUTUKLU: 64,
  "ADLİ KONTROL EV HAPSİ": 64,
  "ADLİ KONTROL YURTDIŞI İMZA": 64,
  SERBEST: 64,
  KONUSU: 330,
  "ÖRGÜTLÜ DURUMU": 142,
  "TCK 135 UYGULANAN ŞAHIS SAYISI": 96,
  "DÜZENLEME TARİHÇESİ": 250
};

export const GENEL_ISTATISTIK_SOLA_KOLONLAR = new Set([
  "OPERASYON ADI-KODU",
  "OPERASYON TARİHİ",
  "OPERASYON ŞEKLİ",
  "SUÇ MADDESİ",
  "SUÇ ŞUBE BÜROSU",
  "İSTATİSTİĞE DAHİL EDİLEN BÜROSU",
  "SORUŞTURMA NO",
  "SUÇ NO",
  "KONUSU",
  "ÖRGÜTLÜ DURUMU"
]);

export const GENEL_ISTATISTIK_SAYISAL_KOLONLAR = new Set([
  "SIRA NO",
  "ŞÜPHELİ SAYISI",
  "YAKALANAN",
  "TUTUKLU",
  "ADLİ KONTROL EV HAPSİ",
  "ADLİ KONTROL YURTDIŞI İMZA",
  "SERBEST",
  "TCK 135 UYGULANAN ŞAHIS SAYISI"
]);

export const GENEL_ISTATISTIK_SATIR_ALANLARI = [
  { kolon: "OPERASYON ADI-KODU", anahtar: "operasyonAdiKodu" },
  { kolon: "OPERASYON TARİHİ", anahtar: "operasyonTarihi" },
  { kolon: "OPERASYON ŞEKLİ", anahtar: "operasyonSekli" },
  { kolon: "SUÇ MADDESİ", anahtar: "sucMaddesi" },
  { kolon: "SUÇ ŞUBE BÜROSU", anahtar: "sucSubeBurosu" },
  { kolon: "İSTATİSTİĞE DAHİL EDİLEN BÜROSU", anahtar: "istatistigeDahilEdilenBurosu" },
  { kolon: "SORUŞTURMA NO", anahtar: "sorusturmaNo" },
  { kolon: "SUÇ NO", anahtar: "sucNo" },
  { kolon: "ŞÜPHELİ SAYISI", anahtar: "supheliSayisi" },
  { kolon: "YAKALANAN", anahtar: "yakalanan" },
  { kolon: "TUTUKLU", anahtar: "tutuklu" },
  { kolon: "ADLİ KONTROL EV HAPSİ", anahtar: "adliKontrolEvHapsi" },
  { kolon: "ADLİ KONTROL YURTDIŞI İMZA", anahtar: "adliKontrolYurtdisiImza" },
  { kolon: "SERBEST", anahtar: "serbest" },
  { kolon: "ÖRGÜTLÜ DURUMU", anahtar: "orgutluDurumu" },
  { kolon: "TCK 135 UYGULANAN ŞAHIS SAYISI", anahtar: "tck135UygulananSahisSayisi" }
];

export const GENEL_ISTATISTIK_TABLO_DUZENLEME_ALANLARI = [
  ...GENEL_ISTATISTIK_SATIR_ALANLARI.slice(0, 13),
  { kolon: "KONUSU (RUMUZ)", anahtar: "konusu" },
  ...GENEL_ISTATISTIK_SATIR_ALANLARI.slice(13)
];
