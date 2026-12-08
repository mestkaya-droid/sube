import React, { useState, useRef, useLayoutEffect } from "react";
import {
  ORIJINAL_FORMAT_ID,
  DINAMIK_DEGISKENLER,
  HEDEF_BOLUMLER,
  hazirKisaOnIncelemeFormatiOlustur,
  canliMetniSablonaDonustur,
  sablonMetniDoldur
} from "./ncmecMatbuSablonHelper.js";

function yeniId(onek = "m") {
  return `${onek}_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`;
}

/**
 * İçeriğin uzunluğuna göre otomatik boyunu uzatan (hiçbir satırı kırpmayan) ve
 * aynı zamanda sağ alt köşeden elle daha da büyütülebilen geniş metin düzenleme alanı.
 */
function GenisMetinAlani({
  value,
  onChange,
  onFocusInsert,
  placeholder,
  minHeight = 155,
  kirmizi = false,
  style = {}
}) {
  const areaRef = useRef(null);

  useLayoutEffect(() => {
    const el = areaRef.current;
    if (!el) return;
    if (el.scrollHeight > el.clientHeight) {
      el.style.height = `${Math.max(minHeight, el.scrollHeight + 14)}px`;
    }
  }, [value, minHeight]);

  return (
    <textarea
      ref={areaRef}
      rows={Math.max(5, Math.ceil(minHeight / 26))}
      placeholder={placeholder}
      value={value || ""}
      onFocus={(e) => {
        const el = e.target;
        if (onFocusInsert) {
          onFocusInsert((kod) => {
            const mevcut = value || "";
            const start = el.selectionStart ?? mevcut.length;
            const end = el.selectionEnd ?? start;
            const yeni = mevcut.slice(0, start) + kod + mevcut.slice(end);
            onChange(yeni);
          });
        }
      }}
      onChange={(e) => onChange(e.target.value)}
      style={{
        width: "100%",
        minHeight,
        boxSizing: "border-box",
        padding: "12px 14px",
        borderRadius: 8,
        border: "1px solid #94a3b8",
        fontFamily: "Times New Roman, serif",
        fontSize: 16,
        lineHeight: 1.55,
        resize: "vertical",
        color: kirmizi ? "#cc0000" : "#0f172a",
        background: "#ffffff",
        ...style
      }}
    />
  );
}

export default function NcmecMatbuSablonModal({
  sablonDb,
  aktifFormatId,
  onKaydetDb,
  onAktifFormatSec,
  onClose,
  onBilgi,
  veri,
  kdmBilgi,
  orijinalGirisParagraflari = [],
  orijinalDosyaParagraflari = [],
  orijinalSonucParagraflari = []
}) {
  const [taslakDb, setTaslakDb] = useState(() => JSON.parse(JSON.stringify(sablonDb)));
  const [duzenlenenId, setDuzenlenenId] = useState(() => aktifFormatId || sablonDb.varsayilanFormatId || ORIJINAL_FORMAT_ID);
  const [aktifSekme, setAktifSekme] = useState("giris"); // giris | dosya | bolum | sonuc
  const [seciliHedefBolum, setSeciliHedefBolum] = useState(HEDEF_BOLUMLER[5].id); // supheli
  const [onizlemeGoster, setOnizlemeGoster] = useState(false);
  const [tamEkran, setTamEkran] = useState(false);
  // { baslik, kirmizi, getMetin: () => string, setMetin: (yeni: string) => void } | null
  const [buyukDuzenleyici, setBuyukDuzenleyici] = useState(null);

  const sonOdakRef = useRef(null);
  const jsonInputRef = useRef(null);

  const seciliFormat =
    taslakDb.formatlar.find((f) => f.id === duzenlenenId) || taslakDb.formatlar[0];
  const kilitliMi = Boolean(seciliFormat?.kilitli || seciliFormat?.id === ORIJINAL_FORMAT_ID);

  const formatGuncelle = (id, guncelleyici) => {
    setTaslakDb((prev) => ({
      ...prev,
      formatlar: prev.formatlar.map((f) => (f.id === id ? guncelleyici(JSON.parse(JSON.stringify(f))) : f))
    }));
  };

  const kopyadanYeniFormatOlustur = (kaynakFormat, orijinaldenDoldur = false) => {
    const yeniFormatId = yeniId("fmt");
    const kopya = JSON.parse(JSON.stringify(kaynakFormat));
    kopya.id = yeniFormatId;
    kopya.ad =
      kaynakFormat.id === ORIJINAL_FORMAT_ID
        ? `Özel Format ${taslakDb.formatlar.length}`
        : `${kaynakFormat.ad} (Kopya)`;
    kopya.yerlesik = false;
    kopya.kilitli = false;

    if (orijinaldenDoldur || kaynakFormat.id === ORIJINAL_FORMAT_ID) {
      if (orijinalGirisParagraflari.length > 0) {
        kopya.giris = {
          mod: "ozel",
          baslik: "İNCELEME VE ANALİZ RAPORU",
          altBaslik: "{{raporNo}} Numaralı NCMEC Raporuna Konu Hesap, Dosya ve Diğer Bilgiler;",
          maddeler: orijinalGirisParagraflari.map((p) => ({
            id: yeniId("g"),
            aktif: true,
            kirmizi: false,
            metin: canliMetniSablonaDonustur(p, veri, kdmBilgi)
          }))
        };
      }
      if (orijinalDosyaParagraflari.length > 0) {
        const varId = yeniId("ds");
        kopya.dosyaAlt = {
          mod: "ozel",
          aktifSablonId: varId,
          sablonlar: [
            {
              id: varId,
              ad: "Standart Dosya Değerlendirmesi (Düzenlenebilir)",
              paragraflar: orijinalDosyaParagraflari.map((p) =>
                canliMetniSablonaDonustur(p, veri, kdmBilgi, veri?.dosyalar?.[0])
              )
            }
          ]
        };
      }
      if (orijinalSonucParagraflari.length > 0) {
        kopya.sonuc = {
          mod: "ozel",
          baslik: "{{raporNo}} Numaralı NCMEC Raporu Analizinde;",
          ekKonum: "kapanis_oncesi",
          maddeler: orijinalSonucParagraflari.map((p, idx) => ({
            id: yeniId("s"),
            aktif: true,
            kirmizi: /^\[KIRMIZI\]/i.test(p) || idx === 2,
            metin: canliMetniSablonaDonustur(String(p).replace(/^\[KIRMIZI\]/i, ""), veri, kdmBilgi)
          }))
        };
      } else {
        kopya.sonuc = {
          mod: "ek_maddeli",
          baslik: "{{raporNo}} Numaralı NCMEC Raporu Analizinde;",
          ekKonum: "kapanis_oncesi",
          maddeler: []
        };
      }
    }

    const yeniDb = {
      ...taslakDb,
      formatlar: [...taslakDb.formatlar, kopya]
    };
    setTaslakDb(yeniDb);
    setDuzenlenenId(yeniFormatId);
  };

  const bosYeniFormatOlustur = () => {
    const yeniFormatId = yeniId("fmt");
    const varId = yeniId("ds");
    const yeniFmt = {
      id: yeniFormatId,
      ad: `Yeni Rapor Formatı ${taslakDb.formatlar.length}`,
      aciklama: "Büro Amiri tarafından oluşturulan özel matbu rapor formatı.",
      yerlesik: false,
      kilitli: false,
      giris: {
        mod: "orijinal",
        baslik: "İNCELEME VE ANALİZ RAPORU",
        altBaslik: "{{raporNo}} Numaralı NCMEC Raporuna Konu Hesap, Dosya ve Diğer Bilgiler;",
        maddeler: []
      },
      dosyaAlt: {
        mod: "orijinal",
        aktifSablonId: varId,
        sablonlar: [
          {
            id: varId,
            ad: "Özel Dosya Değerlendirmesi",
            paragraflar: [
              "{{platform}} platformu tarafından bildirilen {{dosyaAdi}} dosyası üzerinde yapılan incelemede; içeriğin {{yuklemeTarihiTsi}} tarihinde {{kullaniciAdi}} (ID: {{espId}}) hesabı tarafından {{yuklemeIp}} IP adresi üzerinden işlem gördüğü anlaşılmıştır."
            ]
          }
        ]
      },
      bolumEkleri: [],
      sonuc: {
        mod: "ek_maddeli",
        baslik: "{{raporNo}} Numaralı NCMEC Raporu Analizinde;",
        ekKonum: "kapanis_oncesi",
        maddeler: []
      }
    };
    setTaslakDb((prev) => ({
      ...prev,
      formatlar: [...prev.formatlar, yeniFmt]
    }));
    setDuzenlenenId(yeniFormatId);
  };

  const formatSil = (id) => {
    if (id === ORIJINAL_FORMAT_ID) return;
    const hedef = taslakDb.formatlar.find((f) => f.id === id);
    if (!window.confirm(`"${hedef?.ad || id}" formatı silinsin mi?`)) return;
    const kalanlar = taslakDb.formatlar.filter((f) => f.id !== id);
    const yeniVarsayilan =
      taslakDb.varsayilanFormatId === id ? ORIJINAL_FORMAT_ID : taslakDb.varsayilanFormatId;
    setTaslakDb((prev) => ({
      ...prev,
      varsayilanFormatId: yeniVarsayilan,
      formatlar: kalanlar
    }));
    setDuzenlenenId(ORIJINAL_FORMAT_ID);
  };

  const kisaFormatiSifirla = () => {
    if (!window.confirm("Kısa Ön İnceleme Formatı ilk fabrika ayarlarına döndürülsün mü?")) return;
    formatGuncelle("hazir_kisa_on_inceleme", () => hazirKisaOnIncelemeFormatiOlustur());
  };

  const etiketEkle = (etiketKod) => {
    const info = sonOdakRef.current;
    if (info && typeof info.onInsert === "function") {
      info.onInsert(etiketKod);
      return;
    }
    navigator.clipboard?.writeText(etiketKod).catch(() => {});
    if (onBilgi) onBilgi(`${etiketKod} etiketi panoya kopyalandı (metin kutusuna tıklayıp ekleyebilirsiniz).`);
  };

  const kaydetVeUygula = (seciliOlarakUygula = true) => {
    const kaydedilen = onKaydetDb(taslakDb);
    if (seciliOlarakUygula && duzenlenenId) {
      onAktifFormatSec(duzenlenenId);
    }
    if (onBilgi) {
      const ad = kaydedilen.formatlar.find((f) => f.id === duzenlenenId)?.ad || "Şablonlar";
      onBilgi(`Matbu şablon ayarları kaydedildi ve tüm bilgisayarlarla eşitlendi (Aktif: ${ad}).`);
    }
    onClose();
  };

  const jsonDisaAktar = () => {
    const blob = new Blob([JSON.stringify(taslakDb, null, 2)], { type: "application/json;charset=utf-8" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = `S3_NCMEC_Matbu_Formatlar_${new Date().toISOString().slice(0, 10)}.json`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  };

  const jsonIceAktar = (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (ev) => {
      try {
        const parsed = JSON.parse(String(ev.target?.result || ""));
        if (!parsed || !Array.isArray(parsed.formatlar)) {
          alert("Geçersiz şablon dosyası formatı.");
          return;
        }
        const gelenDiger = parsed.formatlar.filter((f) => f && f.id && f.id !== ORIJINAL_FORMAT_ID);
        const mevcutMap = new Map(taslakDb.formatlar.map((f) => [f.id, f]));
        for (const gf of gelenDiger) {
          mevcutMap.set(gf.id, { ...gf, kilitli: false });
        }
        setTaslakDb((prev) => ({
          ...prev,
          formatlar: Array.from(mevcutMap.values())
        }));
        if (gelenDiger[0]?.id) setDuzenlenenId(gelenDiger[0].id);
      } catch {
        alert("JSON dosyası okunamadı.");
      }
    };
    reader.readAsText(file, "utf-8");
    e.target.value = "";
  };

  const siraDegistir = (dizi, idx, yon) => {
    const hedefIdx = idx + yon;
    if (hedefIdx < 0 || hedefIdx >= dizi.length) return dizi;
    const kopya = [...dizi];
    const tmp = kopya[idx];
    kopya[idx] = kopya[hedefIdx];
    kopya[hedefIdx] = tmp;
    return kopya;
  };

  const btnStil = {
    padding: "6px 11px",
    borderRadius: 6,
    border: "1px solid #cbd5e1",
    background: "#fff",
    color: "#0f172a",
    fontSize: 12,
    fontWeight: 600,
    cursor: "pointer"
  };

  return (
    <div
      style={{
        position: "fixed",
        inset: 0,
        zIndex: 10050,
        background: "rgba(15, 23, 42, 0.65)",
        display: "flex",
        alignItems: "center",
        justifyContent: "center",
        padding: tamEkran ? 0 : 12
      }}
      onClick={(e) => {
        if (e.target === e.currentTarget) onClose();
      }}
    >
      <div
        style={{
          width: tamEkran ? "100vw" : "min(1520px, 98vw)",
          height: tamEkran ? "100vh" : "min(930px, 96vh)",
          background: "#ffffff",
          color: "#0f172a",
          borderRadius: tamEkran ? 0 : 12,
          boxShadow: "0 20px 50px rgba(0,0,0,0.35)",
          display: "flex",
          flexDirection: "column",
          overflow: "hidden",
          fontFamily: "Segoe UI, Arial, sans-serif"
        }}
      >
        {/* Üst Başlık */}
        <div
          style={{
            padding: "12px 18px",
            background: "#0f172a",
            color: "#fff",
            display: "flex",
            alignItems: "center",
            justifyContent: "space-between",
            flexShrink: 0
          }}
        >
          <div>
            <div style={{ fontSize: 16, fontWeight: 700 }}>
              📝 NCMEC Rapor Analizi — Çoklu Format & Matbu Şablon Yönetimi (Büro Amiri / Yönetici)
            </div>
            <div style={{ fontSize: 12, color: "#94a3b8", marginTop: 2 }}>
              Orijinal formata her an tek tıkla dönebilir, farklı hazır rapor formatları oluşturabilir veya seçtiğiniz bölümlere matbu değerlendirme yazısı ekleyebilirsiniz.
            </div>
          </div>
          <div style={{ display: "flex", gap: 8, alignItems: "center" }}>
            <button
              type="button"
              onClick={() => setTamEkran((v) => !v)}
              style={{ ...btnStil, background: "#1e293b", color: "#93c5fd", borderColor: "#3b82f6" }}
              title="Pencereyi tam ekran yap veya normal boyuta döndür"
            >
              {tamEkran ? "🗗 Normal Boyut" : "⛶ Tam Ekran"}
            </button>
            <button
              type="button"
              onClick={jsonDisaAktar}
              style={{ ...btnStil, background: "#1e293b", color: "#e2e8f0", borderColor: "#334155" }}
              title="Tüm hazır format şablonlarını yedek dosyası olarak indir"
            >
              ⬇️ Formatları İndir
            </button>
            <button
              type="button"
              onClick={() => jsonInputRef.current?.click()}
              style={{ ...btnStil, background: "#1e293b", color: "#e2e8f0", borderColor: "#334155" }}
              title="Kaydedilmiş format şablon dosyasını içe aktar"
            >
              ⬆️ Format Yükle
            </button>
            <input
              ref={jsonInputRef}
              type="file"
              accept=".json"
              style={{ display: "none" }}
              onChange={jsonIceAktar}
            />
            <button
              type="button"
              onClick={onClose}
              style={{ ...btnStil, background: "#ef4444", color: "#fff", borderColor: "#dc2626" }}
            >
              ✕ Kapat
            </button>
          </div>
        </div>

        {/* Gövde: Sol Format Listesi + Sağ Şablon Düzenleyici */}
        <div style={{ flex: 1, minHeight: 0, display: "flex" }}>
          {/* Sol Sütun: Hazır Format Profilleri */}
          <div
            style={{
              width: 285,
              borderRight: "1px solid #e2e8f0",
              background: "#f8fafc",
              padding: 12,
              display: "flex",
              flexDirection: "column",
              gap: 8,
              overflowY: "auto",
              flexShrink: 0
            }}
          >
            <div style={{ fontSize: 12, fontWeight: 700, color: "#334155", textTransform: "uppercase" }}>
              📋 Kayıtlı Rapor Formatları ({taslakDb.formatlar.length})
            </div>

            {taslakDb.formatlar.map((fmt) => {
              const secili = fmt.id === seciliFormat?.id;
              const varsayilan = fmt.id === taslakDb.varsayilanFormatId;
              const rapordaAktif = fmt.id === aktifFormatId;
              return (
                <div
                  key={fmt.id}
                  onClick={() => setDuzenlenenId(fmt.id)}
                  style={{
                    padding: "9px 10px",
                    borderRadius: 8,
                    border: secili ? "2px solid #2563eb" : "1px solid #cbd5e1",
                    background: secili ? "#eff6ff" : "#ffffff",
                    cursor: "pointer"
                  }}
                >
                  <div style={{ fontWeight: 700, fontSize: 13, color: "#0f172a" }}>{fmt.ad}</div>
                  {fmt.aciklama && (
                    <div style={{ fontSize: 11, color: "#64748b", marginTop: 3, lineHeight: 1.3 }}>
                      {fmt.aciklama}
                    </div>
                  )}
                  <div style={{ display: "flex", gap: 5, flexWrap: "wrap", marginTop: 6 }}>
                    {varsayilan && (
                      <span style={{ fontSize: 10, background: "#dcfce7", color: "#166534", padding: "1px 6px", borderRadius: 4, fontWeight: 700 }}>
                        ⭐ Büro Varsayılanı
                      </span>
                    )}
                    {rapordaAktif && (
                      <span style={{ fontSize: 10, background: "#dbeafe", color: "#1e40af", padding: "1px 6px", borderRadius: 4, fontWeight: 700 }}>
                        ✓ Açık Raporda Seçili
                      </span>
                    )}
                    {fmt.kilitli && (
                      <span style={{ fontSize: 10, background: "#f1f5f9", color: "#475569", padding: "1px 6px", borderRadius: 4, fontWeight: 600 }}>
                        🔒 Korumalı Orijinal
                      </span>
                    )}
                  </div>
                </div>
              );
            })}

            <div style={{ borderTop: "1px solid #e2e8f0", paddingTop: 8, marginTop: 4, display: "flex", flexDirection: "column", gap: 6 }}>
              <button
                type="button"
                onClick={() => kopyadanYeniFormatOlustur(seciliFormat, seciliFormat?.id === ORIJINAL_FORMAT_ID)}
                style={{ ...btnStil, background: "#2563eb", color: "#fff", borderColor: "#1d4ed8", textAlign: "left" }}
              >
                📋 Seçili Formattan Kopyala & Düzenle
              </button>
              <button
                type="button"
                onClick={bosYeniFormatOlustur}
                style={{ ...btnStil, background: "#059669", color: "#fff", borderColor: "#047857", textAlign: "left" }}
              >
                ➕ Yeni Özel Format Oluştur
              </button>
              <button
                type="button"
                onClick={() => {
                  setTaslakDb((prev) => ({ ...prev, varsayilanFormatId: ORIJINAL_FORMAT_ID }));
                  setDuzenlenenId(ORIJINAL_FORMAT_ID);
                }}
                style={{ ...btnStil, background: "#fff7ed", color: "#9a3412", borderColor: "#fdba74", textAlign: "left" }}
                title="Eski orijinal kurumsal forma tek tıkla geri dön"
              >
                ↺ Orijinal (Eski) Forma Geri Dön
              </button>
            </div>
          </div>

          {/* Sağ Sütun: Seçili Formatın Düzenleyicisi */}
          <div style={{ flex: 1, minWidth: 0, display: "flex", flexDirection: "column", overflow: "hidden" }}>
            {/* Format Üst Bilgi ve İşlem Çubuğu */}
            <div
              style={{
                padding: "10px 16px",
                borderBottom: "1px solid #e2e8f0",
                background: "#f8fafc",
                display: "flex",
                flexWrap: "wrap",
                gap: 8,
                alignItems: "center",
                justifyContent: "space-between",
                flexShrink: 0
              }}
            >
              {kilitliMi ? (
                <div style={{ fontSize: 13, fontWeight: 700, color: "#0f172a" }}>
                  {seciliFormat.ad} — <span style={{ fontWeight: 500, color: "#475569" }}>Sistemin orijinal şablonudur; bozulmaması için doğrudan değiştirilemez.</span>
                </div>
              ) : (
                <div style={{ display: "flex", gap: 8, flex: 1, minWidth: 280, alignItems: "center" }}>
                  <input
                    value={seciliFormat.ad || ""}
                    onChange={(e) =>
                      formatGuncelle(seciliFormat.id, (f) => ({ ...f, ad: e.target.value }))
                    }
                    placeholder="Format Adı"
                    style={{
                      padding: "6px 10px",
                      borderRadius: 6,
                      border: "1px solid #94a3b8",
                      fontSize: 13,
                      fontWeight: 700,
                      width: 250
                    }}
                  />
                  <input
                    value={seciliFormat.aciklama || ""}
                    onChange={(e) =>
                      formatGuncelle(seciliFormat.id, (f) => ({ ...f, aciklama: e.target.value }))
                    }
                    placeholder="Kısa açıklama (isteğe bağlı)"
                    style={{
                      padding: "6px 10px",
                      borderRadius: 6,
                      border: "1px solid #cbd5e1",
                      fontSize: 12,
                      flex: 1
                    }}
                  />
                </div>
              )}

              <div style={{ display: "flex", gap: 6, alignItems: "center" }}>
                <button
                  type="button"
                  onClick={() =>
                    setTaslakDb((prev) => ({ ...prev, varsayilanFormatId: seciliFormat.id }))
                  }
                  disabled={taslakDb.varsayilanFormatId === seciliFormat.id}
                  style={{
                    ...btnStil,
                    background: taslakDb.varsayilanFormatId === seciliFormat.id ? "#dcfce7" : "#fff",
                    color: taslakDb.varsayilanFormatId === seciliFormat.id ? "#166534" : "#0f172a"
                  }}
                >
                  {taslakDb.varsayilanFormatId === seciliFormat.id ? "⭐ Varsayılan Format" : "⭐ Büro Varsayılanı Yap"}
                </button>
                {seciliFormat.id === "hazir_kisa_on_inceleme" && (
                  <button type="button" onClick={kisaFormatiSifirla} style={btnStil}>
                    ↺ Fabrika Ayarına Sıfırla
                  </button>
                )}
                {!seciliFormat.yerlesik && !kilitliMi && (
                  <button
                    type="button"
                    onClick={() => formatSil(seciliFormat.id)}
                    style={{ ...btnStil, background: "#fef2f2", color: "#dc2626", borderColor: "#fecaca" }}
                  >
                    🗑️ Formatı Sil
                  </button>
                )}
              </div>
            </div>

            {kilitliMi ? (
              <div style={{ padding: 28, overflowY: "auto", flex: 1 }}>
                <div
                  style={{
                    background: "#eff6ff",
                    border: "1px solid #bfdbfe",
                    borderRadius: 10,
                    padding: 20,
                    maxWidth: 760
                  }}
                >
                  <h3 style={{ margin: "0 0 8px 0", color: "#1e3a8a", fontSize: 16 }}>
                    📌 Standart (Orijinal) Format Koruması
                  </h3>
                  <p style={{ margin: "0 0 12px 0", fontSize: 13, lineHeight: 1.55, color: "#1e293b" }}>
                    Bu profil, mevcut kullandığınız standart NCMEC İnceleme ve Analiz Raporu düzenini hiçbir değişikliğe uğramadan korur.
                    Yeni oluşturduğunuz formatlardan istediğiniz an bu profile geçerek eski forma <strong>%100 kayıpsız</strong> geri dönebilirsiniz.
                  </p>
                  <p style={{ margin: "0 0 16px 0", fontSize: 13, lineHeight: 1.55, color: "#334155" }}>
                    Mevcut standart metinler üzerinde ekleme, çıkarma veya değişiklik yapmak için aşağıdaki butona tıklayarak düzenlenebilir bir kopyasını oluşturabilirsiniz:
                  </p>
                  <div style={{ display: "flex", gap: 10, flexWrap: "wrap" }}>
                    <button
                      type="button"
                      onClick={() => kopyadanYeniFormatOlustur(seciliFormat, true)}
                      style={{
                        ...btnStil,
                        padding: "9px 16px",
                        fontSize: 13,
                        background: "#2563eb",
                        color: "#fff",
                        borderColor: "#1d4ed8"
                      }}
                    >
                      📋 Standart Formattan Düzenlenebilir Kopya Oluştur
                    </button>
                    <button
                      type="button"
                      onClick={() => setDuzenlenenId("hazir_kisa_on_inceleme")}
                      style={{ ...btnStil, padding: "9px 16px", fontSize: 13 }}
                    >
                      📄 Hazır Kısa Ön İnceleme Formatını İncele
                    </button>
                  </div>
                </div>
              </div>
            ) : (
              <>
                {/* Sekmeler */}
                <div
                  style={{
                    display: "flex",
                    gap: 4,
                    padding: "8px 16px 0",
                    borderBottom: "1px solid #cbd5e1",
                    background: "#f1f5f9",
                    flexShrink: 0,
                    flexWrap: "wrap"
                  }}
                >
                  {[
                    { id: "giris", etiket: "1️⃣ Üst Giriş Bölümü" },
                    { id: "dosya", etiket: "2️⃣ Dosya Altı Matbu Yazılar" },
                    {
                      id: "bolum",
                      etiket: `3️⃣ Bölüm Seçerek Matbu Ekle (${(seciliFormat.bolumEkleri || []).length})`
                    },
                    { id: "sonuc", etiket: "4️⃣ Rapor Sonu Analiz Maddeleri" }
                  ].map((sk) => {
                    const aktif = aktifSekme === sk.id;
                    return (
                      <button
                        key={sk.id}
                        type="button"
                        onClick={() => setAktifSekme(sk.id)}
                        style={{
                          padding: "8px 14px",
                          borderRadius: "8px 8px 0 0",
                          border: "1px solid " + (aktif ? "#cbd5e1" : "transparent"),
                          borderBottom: aktif ? "2px solid #fff" : "none",
                          background: aktif ? "#ffffff" : "transparent",
                          color: aktif ? "#1d4ed8" : "#475569",
                          fontWeight: 700,
                          fontSize: 12.5,
                          cursor: "pointer"
                        }}
                      >
                        {sk.etiket}
                      </button>
                    );
                  })}
                  <div style={{ marginLeft: "auto", paddingBottom: 6 }}>
                    <label style={{ fontSize: 12, fontWeight: 600, color: "#334155", cursor: "pointer", display: "inline-flex", alignItems: "center", gap: 5 }}>
                      <input
                        type="checkbox"
                        checked={onizlemeGoster}
                        onChange={(e) => setOnizlemeGoster(e.target.checked)}
                      />
                      👁️ Açık Rapor Verisiyle Canlı Önizle
                    </label>
                  </div>
                </div>

                {/* Dinamik Değişken Etiket Çubuğu */}
                <div
                  style={{
                    padding: "8px 16px",
                    background: "#f8fafc",
                    borderBottom: "1px solid #e2e8f0",
                    flexShrink: 0
                  }}
                >
                  <div style={{ fontSize: 11, fontWeight: 700, color: "#475569", marginBottom: 5 }}>
                    🏷️ Tek Tıkla Dinamik Alan Ekle (İmlecin bulunduğu metin kutusuna ekler; kalın yazı için <code>**metin**</code>, italik için <code>*metin*</code> kullanabilirsiniz):
                  </div>
                  <div style={{ display: "flex", flexWrap: "wrap", gap: 4 }}>
                    {DINAMIK_DEGISKENLER.map((dg) => (
                      <button
                        key={dg.kod}
                        type="button"
                        onMouseDown={(e) => e.preventDefault()}
                        onClick={() => etiketEkle(dg.kod)}
                        title={`${dg.aciklama} (${dg.kod})`}
                        style={{
                          padding: "2px 7px",
                          fontSize: 11,
                          borderRadius: 4,
                          border: "1px solid #bfdbfe",
                          background: "#eff6ff",
                          color: "#1d4ed8",
                          cursor: "pointer",
                          fontWeight: 600
                        }}
                      >
                        + {dg.etiket}
                      </button>
                    ))}
                  </div>
                </div>

                {/* Sekme İçeriği */}
                <div style={{ flex: 1, overflowY: "auto", padding: 16 }}>
                  {/* SEKME 1: ÜST GİRİŞ BÖLÜMÜ */}
                  {aktifSekme === "giris" && (
                    <div style={{ display: "flex", flexDirection: "column", gap: 12 }}>
                      <div style={{ display: "flex", gap: 10, alignItems: "center", flexWrap: "wrap" }}>
                        <label style={{ fontWeight: 700, fontSize: 13 }}>Giriş Bölümü Modu:</label>
                        <select
                          value={seciliFormat.giris?.mod || "orijinal"}
                          onChange={(e) =>
                            formatGuncelle(seciliFormat.id, (f) => ({
                              ...f,
                              giris: { ...(f.giris || {}), mod: e.target.value }
                            }))
                          }
                          style={{ padding: "6px 10px", borderRadius: 6, border: "1px solid #94a3b8", fontSize: 13 }}
                        >
                          <option value="orijinal">📌 Orijinal Standart Giriş Metnini Kullan</option>
                          <option value="ozel">✏️ Özel Matbu Giriş Paragraflarını Kullan</option>
                        </select>

                        {orijinalGirisParagraflari.length > 0 && (
                          <button
                            type="button"
                            onClick={() =>
                              formatGuncelle(seciliFormat.id, (f) => ({
                                ...f,
                                giris: {
                                  mod: "ozel",
                                  baslik: f.giris?.baslik || "İNCELEME VE ANALİZ RAPORU",
                                  altBaslik:
                                    f.giris?.altBaslik ||
                                    "{{raporNo}} Numaralı NCMEC Raporuna Konu Hesap, Dosya ve Diğer Bilgiler;",
                                  maddeler: orijinalGirisParagraflari.map((p) => ({
                                    id: yeniId("g"),
                                    aktif: true,
                                    kirmizi: false,
                                    metin: canliMetniSablonaDonustur(p, veri, kdmBilgi)
                                  }))
                                }
                              }))
                            }
                            style={btnStil}
                          >
                            📄 Orijinal Giriş Paragraflarını Düzenlemek İçin Buraya Aktar
                          </button>
                        )}
                      </div>

                      {seciliFormat.giris?.mod === "ozel" ? (
                        <>
                          <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 10 }}>
                            <div>
                              <div style={{ fontSize: 12, fontWeight: 600, marginBottom: 4 }}>Rapor Ana Başlığı (Kırmızı Ortalanmış):</div>
                              <input
                                value={seciliFormat.giris?.baslik || ""}
                                onChange={(e) =>
                                  formatGuncelle(seciliFormat.id, (f) => ({
                                    ...f,
                                    giris: { ...f.giris, baslik: e.target.value }
                                  }))
                                }
                                style={{ width: "100%", padding: "7px 10px", borderRadius: 6, border: "1px solid #cbd5e1", fontSize: 13 }}
                              />
                            </div>
                            <div>
                              <div style={{ fontSize: 12, fontWeight: 600, marginBottom: 4 }}>Giriş Altı Kırmızı Alt Başlık:</div>
                              <input
                                value={seciliFormat.giris?.altBaslik || ""}
                                onChange={(e) =>
                                  formatGuncelle(seciliFormat.id, (f) => ({
                                    ...f,
                                    giris: { ...f.giris, altBaslik: e.target.value }
                                  }))
                                }
                                style={{ width: "100%", padding: "7px 10px", borderRadius: 6, border: "1px solid #cbd5e1", fontSize: 13 }}
                              />
                            </div>
                          </div>

                          {(seciliFormat.giris?.maddeler || []).map((md, idx) => (
                            <div
                              key={md.id || idx}
                              style={{
                                border: "1px solid #cbd5e1",
                                borderRadius: 8,
                                padding: 10,
                                background: md.aktif !== false ? "#fff" : "#f8fafc"
                              }}
                            >
                              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 8, gap: 8, flexWrap: "wrap" }}>
                                <div style={{ display: "flex", gap: 12, alignItems: "center", flexWrap: "wrap" }}>
                                  <strong style={{ fontSize: 13, whiteSpace: "nowrap" }}>Giriş Paragrafı #{idx + 1}</strong>
                                  <label style={{ fontSize: 12.5, whiteSpace: "nowrap", display: "inline-flex", alignItems: "center", gap: 5, cursor: "pointer" }}>
                                    <input
                                      type="checkbox"
                                      checked={md.aktif !== false}
                                      onChange={(e) =>
                                        formatGuncelle(seciliFormat.id, (f) => {
                                          f.giris.maddeler[idx].aktif = e.target.checked;
                                          return f;
                                        })
                                      }
                                    />
                                    Aktif
                                  </label>
                                  <label style={{ fontSize: 12.5, whiteSpace: "nowrap", color: "#dc2626", display: "inline-flex", alignItems: "center", gap: 5, cursor: "pointer" }}>
                                    <input
                                      type="checkbox"
                                      checked={Boolean(md.kirmizi)}
                                      onChange={(e) =>
                                        formatGuncelle(seciliFormat.id, (f) => {
                                          f.giris.maddeler[idx].kirmizi = e.target.checked;
                                          return f;
                                        })
                                      }
                                    />
                                    Kırmızı Yazı
                                  </label>
                                </div>
                                <div style={{ display: "flex", gap: 5, alignItems: "center" }}>
                                  <button
                                    type="button"
                                    style={{ ...btnStil, background: "#eff6ff", color: "#1d4ed8", borderColor: "#bfdbfe" }}
                                    onClick={() =>
                                      setBuyukDuzenleyici({
                                        baslik: `Giriş Paragrafı #${idx + 1}`,
                                        kirmizi: Boolean(md.kirmizi),
                                        getMetin: (fmt) => fmt?.giris?.maddeler?.[idx]?.metin || "",
                                        setMetin: (yeni) =>
                                          formatGuncelle(seciliFormat.id, (f) => {
                                            if (f.giris?.maddeler?.[idx]) f.giris.maddeler[idx].metin = yeni;
                                            return f;
                                          })
                                      })
                                    }
                                    title="Bu paragrafı tam boy geniş pencerede düzenle"
                                  >
                                    ⛶ Büyük Pencere
                                  </button>
                                  <button
                                    type="button"
                                    style={btnStil}
                                    onClick={() =>
                                      formatGuncelle(seciliFormat.id, (f) => {
                                        f.giris.maddeler = siraDegistir(f.giris.maddeler, idx, -1);
                                        return f;
                                      })
                                    }
                                  >
                                    ▲
                                  </button>
                                  <button
                                    type="button"
                                    style={btnStil}
                                    onClick={() =>
                                      formatGuncelle(seciliFormat.id, (f) => {
                                        f.giris.maddeler = siraDegistir(f.giris.maddeler, idx, 1);
                                        return f;
                                      })
                                    }
                                  >
                                    ▼
                                  </button>
                                  <button
                                    type="button"
                                    style={{ ...btnStil, color: "#dc2626" }}
                                    onClick={() =>
                                      formatGuncelle(seciliFormat.id, (f) => {
                                        f.giris.maddeler.splice(idx, 1);
                                        return f;
                                      })
                                    }
                                  >
                                    🗑️ Çıkar
                                  </button>
                                </div>
                              </div>
                              <GenisMetinAlani
                                minHeight={165}
                                kirmizi={Boolean(md.kirmizi)}
                                value={md.metin || ""}
                                onFocusInsert={(ins) => {
                                  sonOdakRef.current = { onInsert: ins };
                                }}
                                onChange={(yeniDeger) =>
                                  formatGuncelle(seciliFormat.id, (f) => {
                                    f.giris.maddeler[idx].metin = yeniDeger;
                                    return f;
                                  })
                                }
                              />
                              {onizlemeGoster && (
                                <div style={{ marginTop: 6, padding: "6px 10px", background: "#f8fafc", borderRadius: 6, fontSize: 12.5, fontFamily: "Times New Roman, serif" }}>
                                  <strong>Önizleme:</strong> {sablonMetniDoldur(md.metin, veri, kdmBilgi)}
                                </div>
                              )}
                            </div>
                          ))}

                          <div>
                            <button
                              type="button"
                              onClick={() =>
                                formatGuncelle(seciliFormat.id, (f) => {
                                  if (!Array.isArray(f.giris.maddeler)) f.giris.maddeler = [];
                                  f.giris.maddeler.push({
                                    id: yeniId("g"),
                                    aktif: true,
                                    kirmizi: false,
                                    metin: ""
                                  });
                                  return f;
                                })
                              }
                              style={{ ...btnStil, background: "#059669", color: "#fff", borderColor: "#047857" }}
                            >
                              ➕ Yeni Giriş Paragrafı Ekle
                            </button>
                          </div>
                        </>
                      ) : (
                        <div style={{ padding: 14, background: "#f8fafc", border: "1px solid #e2e8f0", borderRadius: 8, fontSize: 13, color: "#475569" }}>
                          Bu formatta üst giriş bölümü <strong>Orijinal Standart Giriş</strong> düzenini kullanmaktadır. Değişiklik yapmak için yukarıdan <em>"Özel Matbu Giriş Paragraflarını Kullan"</em> seçeneğini seçebilirsiniz.
                        </div>
                      )}
                    </div>
                  )}

                  {/* SEKME 2: DOSYA ALTI MATBU DEĞERLENDİRME */}
                  {aktifSekme === "dosya" && (
                    <div style={{ display: "flex", flexDirection: "column", gap: 12 }}>
                      <div style={{ display: "flex", gap: 10, alignItems: "center", flexWrap: "wrap" }}>
                        <label style={{ fontWeight: 700, fontSize: 13 }}>Dosya Altı Yazı Modu:</label>
                        <select
                          value={seciliFormat.dosyaAlt?.mod || "orijinal"}
                          onChange={(e) =>
                            formatGuncelle(seciliFormat.id, (f) => ({
                              ...f,
                              dosyaAlt: { ...(f.dosyaAlt || { sablonlar: [] }), mod: e.target.value }
                            }))
                          }
                          style={{ padding: "6px 10px", borderRadius: 6, border: "1px solid #94a3b8", fontSize: 13 }}
                        >
                          <option value="orijinal">📌 Orijinal Otomatik Dosya Değerlendirmesini Kullan</option>
                          <option value="ozel">✏️ Özel Dosya Altı Matbu Şablonlarını Kullan</option>
                        </select>

                        {orijinalDosyaParagraflari.length > 0 && (
                          <button
                            type="button"
                            onClick={() =>
                              formatGuncelle(seciliFormat.id, (f) => {
                                const yeniVarId = yeniId("ds");
                                const mevcutlar = Array.isArray(f.dosyaAlt?.sablonlar) ? f.dosyaAlt.sablonlar : [];
                                return {
                                  ...f,
                                  dosyaAlt: {
                                    mod: "ozel",
                                    aktifSablonId: yeniVarId,
                                    sablonlar: [
                                      ...mevcutlar,
                                      {
                                        id: yeniVarId,
                                        ad: `Açık Rapordan Aktarılan Şablon ${mevcutlar.length + 1}`,
                                        paragraflar: orijinalDosyaParagraflari.map((p) =>
                                          canliMetniSablonaDonustur(p, veri, kdmBilgi, veri?.dosyalar?.[0])
                                        )
                                      }
                                    ]
                                  }
                                };
                              })
                            }
                            style={btnStil}
                          >
                            📄 Açık Rapordaki Dosya Yazısını Şablon Olarak Ekle
                          </button>
                        )}

                        <button
                          type="button"
                          onClick={() =>
                            formatGuncelle(seciliFormat.id, (f) => {
                              const yeniVarId = yeniId("ds");
                              const mevcutlar = Array.isArray(f.dosyaAlt?.sablonlar) ? f.dosyaAlt.sablonlar : [];
                              return {
                                ...f,
                                dosyaAlt: {
                                  mod: "ozel",
                                  aktifSablonId: f.dosyaAlt?.aktifSablonId || yeniVarId,
                                  sablonlar: [
                                    ...mevcutlar,
                                    {
                                      id: yeniVarId,
                                      ad: `Dosya Altı Şablon ${mevcutlar.length + 1}`,
                                      paragraflar: [
                                        "{{platform}} adlı platform tarafından bildirilen ve yukarıda ekran görüntüsü sunulan dosya üzerinde yapılan incelemede;",
                                        "Bildirime konu dosyanın {{yuklemeTarihiTsi}} tarihinde {{kullaniciAdi}} (ID: {{espId}}) hesabı tarafından {{yuklemeIp}} IP adresi üzerinden yüklendiği tespit edilmiştir."
                                      ]
                                    }
                                  ]
                                }
                              };
                            })
                          }
                          style={{ ...btnStil, background: "#059669", color: "#fff", borderColor: "#047857" }}
                        >
                          ➕ Yeni Dosya Şablon Varyantı Ekle
                        </button>
                      </div>

                      {seciliFormat.dosyaAlt?.mod === "ozel" ? (
                        (seciliFormat.dosyaAlt?.sablonlar || []).map((sb, sIdx) => {
                          const varsayilanMi = seciliFormat.dosyaAlt?.aktifSablonId === sb.id || sIdx === 0 && !seciliFormat.dosyaAlt?.aktifSablonId;
                          return (
                            <div
                              key={sb.id}
                              style={{
                                border: varsayilanMi ? "2px solid #059669" : "1px solid #cbd5e1",
                                borderRadius: 8,
                                padding: 12,
                                background: "#fff"
                              }}
                            >
                              <div style={{ display: "flex", gap: 8, alignItems: "center", justifyContent: "space-between", marginBottom: 8 }}>
                                <input
                                  value={sb.ad || ""}
                                  onChange={(e) =>
                                    formatGuncelle(seciliFormat.id, (f) => {
                                      f.dosyaAlt.sablonlar[sIdx].ad = e.target.value;
                                      return f;
                                    })
                                  }
                                  style={{ padding: "5px 9px", borderRadius: 6, border: "1px solid #94a3b8", fontWeight: 700, fontSize: 13, width: 320 }}
                                />
                                <div style={{ display: "flex", gap: 6, alignItems: "center" }}>
                                  <button
                                    type="button"
                                    style={{ ...btnStil, background: "#eff6ff", color: "#1d4ed8", borderColor: "#bfdbfe" }}
                                    onClick={() =>
                                      setBuyukDuzenleyici({
                                        baslik: `Dosya Şablonu: ${sb.ad || `#${sIdx + 1}`}`,
                                        kirmizi: false,
                                        getMetin: (fmt) => (fmt?.dosyaAlt?.sablonlar?.[sIdx]?.paragraflar || []).join("\n"),
                                        setMetin: (yeni) =>
                                          formatGuncelle(seciliFormat.id, (f) => {
                                            if (f.dosyaAlt?.sablonlar?.[sIdx]) {
                                              f.dosyaAlt.sablonlar[sIdx].paragraflar = yeni.split("\n");
                                            }
                                            return f;
                                          })
                                      })
                                    }
                                    title="Bu dosya değerlendirme şablonunu tam boy geniş pencerede düzenle"
                                  >
                                    ⛶ Büyük Pencere
                                  </button>
                                  <button
                                    type="button"
                                    onClick={() =>
                                      formatGuncelle(seciliFormat.id, (f) => {
                                        f.dosyaAlt.aktifSablonId = sb.id;
                                        return f;
                                      })
                                    }
                                    style={{
                                      ...btnStil,
                                      background: varsayilanMi ? "#dcfce7" : "#fff",
                                      color: varsayilanMi ? "#166534" : "#0f172a"
                                    }}
                                  >
                                    {varsayilanMi ? "✓ Aktif Dosya Şablonu" : "Varsayılan Seç"}
                                  </button>
                                  <button
                                    type="button"
                                    onClick={() =>
                                      formatGuncelle(seciliFormat.id, (f) => {
                                        f.dosyaAlt.sablonlar.splice(sIdx, 1);
                                        return f;
                                      })
                                    }
                                    style={{ ...btnStil, color: "#dc2626" }}
                                  >
                                    🗑️ Sil
                                  </button>
                                </div>
                              </div>
                              <div style={{ fontSize: 12, color: "#64748b", marginBottom: 6 }}>
                                Her satır ayrı bir paragraf (`1.25 cm` satır başı girintili) olarak eklenir:
                              </div>
                              <GenisMetinAlani
                                minHeight={220}
                                value={(sb.paragraflar || []).join("\n")}
                                onFocusInsert={(ins) => {
                                  sonOdakRef.current = { onInsert: ins };
                                }}
                                onChange={(yeniDeger) =>
                                  formatGuncelle(seciliFormat.id, (f) => {
                                    f.dosyaAlt.sablonlar[sIdx].paragraflar = yeniDeger.split("\n");
                                    return f;
                                  })
                                }
                              />
                            </div>
                          );
                        })
                      ) : (
                        <div style={{ padding: 14, background: "#f8fafc", border: "1px solid #e2e8f0", borderRadius: 8, fontSize: 13, color: "#475569" }}>
                          Yüklenen dosya tablolarının altında sistemin standart otomatik değerlendirme metni kullanılmaktadır. Farklı şablon varyantları tanımlamak için yukarıdan <em>"Özel Dosya Altı Matbu Şablonlarını Kullan"</em> modunu seçin.
                        </div>
                      )}
                    </div>
                  )}

                  {/* SEKME 3: İLGİLİ BÖLÜMLERİ SEÇEREK MATBU YAZI EKLEME */}
                  {aktifSekme === "bolum" && (
                    <div style={{ display: "flex", flexDirection: "column", gap: 12 }}>
                      <div
                        style={{
                          padding: 12,
                          background: "#f0fdf4",
                          border: "1px solid #bbf7d0",
                          borderRadius: 8,
                          display: "flex",
                          gap: 10,
                          alignItems: "center",
                          flexWrap: "wrap"
                        }}
                      >
                        <strong style={{ fontSize: 13, color: "#166534" }}>Hedef Rapor Bölümü Seçin:</strong>
                        <select
                          value={seciliHedefBolum}
                          onChange={(e) => setSeciliHedefBolum(e.target.value)}
                          style={{ padding: "6px 10px", borderRadius: 6, border: "1px solid #86efac", fontSize: 13, minWidth: 320 }}
                        >
                          {HEDEF_BOLUMLER.map((hb) => (
                            <option key={hb.id} value={hb.id}>
                              {hb.ad}
                            </option>
                          ))}
                        </select>
                        <button
                          type="button"
                          onClick={() =>
                            formatGuncelle(seciliFormat.id, (f) => {
                              if (!Array.isArray(f.bolumEkleri)) f.bolumEkleri = [];
                              const hb = HEDEF_BOLUMLER.find((x) => x.id === seciliHedefBolum);
                              f.bolumEkleri.push({
                                id: yeniId("be"),
                                bolumId: seciliHedefBolum,
                                baslik: hb?.ad || seciliHedefBolum,
                                aktif: true,
                                metin: ""
                              });
                              return f;
                            })
                          }
                          style={{ ...btnStil, background: "#16a34a", color: "#fff", borderColor: "#15803d" }}
                        >
                          ➕ Seçili Bölüme Matbu Yazı Ekle
                        </button>
                      </div>

                      {(seciliFormat.bolumEkleri || []).length === 0 ? (
                        <div style={{ padding: 16, background: "#f8fafc", border: "1px dashed #cbd5e1", borderRadius: 8, fontSize: 13, color: "#64748b", textAlign: "center" }}>
                          Henüz özel bir rapor bölümüne bağlanmış ek matbu yazı bulunmuyor. Yukarıdaki listeden istediğiniz bölümü (ör. <em>Şüpheli Bilgileri Tablosu Altı</em>, <em>Sohbet Bölümü Altı</em>, <em>Geo-Lookup Altı</em> vb.) seçip ekleyebilirsiniz.
                        </div>
                      ) : (
                        (seciliFormat.bolumEkleri || []).map((ek, idx) => (
                          <div
                            key={ek.id || idx}
                            style={{
                              border: "1px solid #cbd5e1",
                              borderRadius: 8,
                              padding: 12,
                              background: ek.aktif !== false ? "#fff" : "#f8fafc"
                            }}
                          >
                            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 8, gap: 8, flexWrap: "wrap" }}>
                              <div style={{ display: "flex", gap: 8, alignItems: "center" }}>
                                <select
                                  value={ek.bolumId}
                                  onChange={(e) =>
                                    formatGuncelle(seciliFormat.id, (f) => {
                                      const hb = HEDEF_BOLUMLER.find((x) => x.id === e.target.value);
                                      f.bolumEkleri[idx].bolumId = e.target.value;
                                      f.bolumEkleri[idx].baslik = hb?.ad || e.target.value;
                                      return f;
                                    })
                                  }
                                  style={{ padding: "4px 8px", borderRadius: 6, border: "1px solid #94a3b8", fontWeight: 700, fontSize: 12.5 }}
                                >
                                  {HEDEF_BOLUMLER.map((hb) => (
                                    <option key={hb.id} value={hb.id}>
                                      {hb.ad}
                                    </option>
                                  ))}
                                </select>
                                <label style={{ fontSize: 12.5, whiteSpace: "nowrap", display: "inline-flex", alignItems: "center", gap: 5, cursor: "pointer" }}>
                                  <input
                                    type="checkbox"
                                    checked={ek.aktif !== false}
                                    onChange={(e) =>
                                      formatGuncelle(seciliFormat.id, (f) => {
                                        f.bolumEkleri[idx].aktif = e.target.checked;
                                        return f;
                                      })
                                    }
                                  />
                                  Raporda Göster
                                </label>
                              </div>
                              <div style={{ display: "flex", gap: 6, alignItems: "center" }}>
                                <button
                                  type="button"
                                  style={{ ...btnStil, background: "#eff6ff", color: "#1d4ed8", borderColor: "#bfdbfe" }}
                                  onClick={() =>
                                    setBuyukDuzenleyici({
                                      baslik: `Bölüm Altı Matbu Yazı — ${ek.baslik || ek.bolumId}`,
                                      kirmizi: false,
                                      getMetin: (fmt) => fmt?.bolumEkleri?.[idx]?.metin || "",
                                      setMetin: (yeni) =>
                                        formatGuncelle(seciliFormat.id, (f) => {
                                          if (f.bolumEkleri?.[idx]) f.bolumEkleri[idx].metin = yeni;
                                          return f;
                                        })
                                    })
                                  }
                                  title="Bu bölüm metnini tam boy geniş pencerede düzenle"
                                >
                                  ⛶ Büyük Pencere
                                </button>
                                <button
                                  type="button"
                                  onClick={() =>
                                    formatGuncelle(seciliFormat.id, (f) => {
                                      f.bolumEkleri.splice(idx, 1);
                                      return f;
                                    })
                                  }
                                  style={{ ...btnStil, color: "#dc2626" }}
                                >
                                  🗑️ Kaldır
                                </button>
                              </div>
                            </div>
                            <GenisMetinAlani
                              minHeight={170}
                              placeholder="Bu bölümün hemen altına eklenecek matbu değerlendirme metnini yazın (her satır ayrı bir paragraf olarak hem önizlemeye hem Word çıktısına eklenir)..."
                              value={ek.metin || ""}
                              onFocusInsert={(ins) => {
                                sonOdakRef.current = { onInsert: ins };
                              }}
                              onChange={(yeniDeger) =>
                                formatGuncelle(seciliFormat.id, (f) => {
                                  f.bolumEkleri[idx].metin = yeniDeger;
                                  return f;
                                })
                              }
                            />
                            {onizlemeGoster && ek.metin && (
                              <div style={{ marginTop: 6, padding: "6px 10px", background: "#f8fafc", borderRadius: 6, fontSize: 12.5, fontFamily: "Times New Roman, serif" }}>
                                <strong>Önizleme:</strong> {sablonMetniDoldur(ek.metin, veri, kdmBilgi)}
                              </div>
                            )}
                          </div>
                        ))
                      )}
                    </div>
                  )}

                  {/* SEKME 4: RAPOR SONU ANALİZ SONUÇ BÖLÜMÜ */}
                  {aktifSekme === "sonuc" && (
                    <div style={{ display: "flex", flexDirection: "column", gap: 12 }}>
                      <div style={{ display: "flex", gap: 10, alignItems: "center", flexWrap: "wrap" }}>
                        <label style={{ fontWeight: 700, fontSize: 13 }}>Sonuç Bölümü Modu:</label>
                        <select
                          value={seciliFormat.sonuc?.mod || "orijinal"}
                          onChange={(e) =>
                            formatGuncelle(seciliFormat.id, (f) => ({
                              ...f,
                              sonuc: { ...(f.sonuc || { maddeler: [] }), mod: e.target.value }
                            }))
                          }
                          style={{ padding: "6px 10px", borderRadius: 6, border: "1px solid #94a3b8", fontSize: 13 }}
                        >
                          <option value="orijinal">📌 Orijinal Standart Sonuç Metnini Kullan</option>
                          <option value="ek_maddeli">➕ Orijinal Sonuç Metni + Ek Matbu Maddeler Ekle</option>
                          <option value="ozel">✏️ Tamamen Özel Sonuç Maddeleri Listesi Kullan</option>
                        </select>

                        {seciliFormat.sonuc?.mod === "ek_maddeli" && (
                          <select
                            value={seciliFormat.sonuc?.ekKonum || "kapanis_oncesi"}
                            onChange={(e) =>
                              formatGuncelle(seciliFormat.id, (f) => ({
                                ...f,
                                sonuc: { ...f.sonuc, ekKonum: e.target.value }
                              }))
                            }
                            style={{ padding: "6px 10px", borderRadius: 6, border: "1px solid #cbd5e1", fontSize: 12.5 }}
                          >
                            <option value="kapanis_oncesi">Kapanış cümlesinden hemen önce ekle</option>
                            <option value="en_ust">Sonuç bölümünün en başına ekle</option>
                            <option value="en_alt">Sonuç bölümünün en sonuna ekle</option>
                          </select>
                        )}

                        {orijinalSonucParagraflari.length > 0 && (
                          <button
                            type="button"
                            onClick={() =>
                              formatGuncelle(seciliFormat.id, (f) => ({
                                ...f,
                                sonuc: {
                                  mod: "ozel",
                                  baslik: f.sonuc?.baslik || "{{raporNo}} Numaralı NCMEC Raporu Analizinde;",
                                  ekKonum: "kapanis_oncesi",
                                  maddeler: orijinalSonucParagraflari.map((p, idx) => ({
                                    id: yeniId("s"),
                                    aktif: true,
                                    kirmizi: /^\[KIRMIZI\]/i.test(p) || idx === 2,
                                    metin: canliMetniSablonaDonustur(String(p).replace(/^\[KIRMIZI\]/i, ""), veri, kdmBilgi)
                                  }))
                                }
                              }))
                            }
                            style={btnStil}
                          >
                            📄 Açık Rapordaki Sonuç Maddelerini Düzenlemek İçin Aktar
                          </button>
                        )}
                      </div>

                      {seciliFormat.sonuc?.mod !== "orijinal" ? (
                        <>
                          <div>
                            <div style={{ fontSize: 12, fontWeight: 600, marginBottom: 4 }}>Sonuç Bölümü Kırmızı Başlığı:</div>
                            <input
                              value={seciliFormat.sonuc?.baslik || "{{raporNo}} Numaralı NCMEC Raporu Analizinde;"}
                              onChange={(e) =>
                                formatGuncelle(seciliFormat.id, (f) => ({
                                  ...f,
                                  sonuc: { ...f.sonuc, baslik: e.target.value }
                                }))
                              }
                              style={{ width: "100%", padding: "7px 10px", borderRadius: 6, border: "1px solid #cbd5e1", fontSize: 13 }}
                            />
                          </div>

                          {(seciliFormat.sonuc?.maddeler || []).map((md, idx) => (
                            <div
                              key={md.id || idx}
                              style={{
                                border: "1px solid #cbd5e1",
                                borderRadius: 8,
                                padding: 10,
                                background: md.aktif !== false ? "#fff" : "#f8fafc"
                              }}
                            >
                              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 8, gap: 8, flexWrap: "wrap" }}>
                                <div style={{ display: "flex", gap: 12, alignItems: "center", flexWrap: "wrap" }}>
                                  <strong style={{ fontSize: 13, whiteSpace: "nowrap" }}>Madde #{idx + 1}</strong>
                                  <label style={{ fontSize: 12.5, whiteSpace: "nowrap", display: "inline-flex", alignItems: "center", gap: 5, cursor: "pointer" }}>
                                    <input
                                      type="checkbox"
                                      checked={md.aktif !== false}
                                      onChange={(e) =>
                                        formatGuncelle(seciliFormat.id, (f) => {
                                          f.sonuc.maddeler[idx].aktif = e.target.checked;
                                          return f;
                                        })
                                      }
                                    />
                                    Aktif
                                  </label>
                                  <label style={{ fontSize: 12.5, whiteSpace: "nowrap", color: "#dc2626", display: "inline-flex", alignItems: "center", gap: 5, cursor: "pointer" }}>
                                    <input
                                      type="checkbox"
                                      checked={Boolean(md.kirmizi)}
                                      onChange={(e) =>
                                        formatGuncelle(seciliFormat.id, (f) => {
                                          f.sonuc.maddeler[idx].kirmizi = e.target.checked;
                                          return f;
                                        })
                                      }
                                    />
                                    🔴 Kırmızı Vurgu
                                  </label>
                                </div>
                                <div style={{ display: "flex", gap: 5, alignItems: "center" }}>
                                  <button
                                    type="button"
                                    style={{ ...btnStil, background: "#eff6ff", color: "#1d4ed8", borderColor: "#bfdbfe" }}
                                    onClick={() =>
                                      setBuyukDuzenleyici({
                                        baslik: `Sonuç Analiz Maddesi #${idx + 1}`,
                                        kirmizi: Boolean(md.kirmizi),
                                        getMetin: (fmt) => fmt?.sonuc?.maddeler?.[idx]?.metin || "",
                                        setMetin: (yeni) =>
                                          formatGuncelle(seciliFormat.id, (f) => {
                                            if (f.sonuc?.maddeler?.[idx]) f.sonuc.maddeler[idx].metin = yeni;
                                            return f;
                                          })
                                      })
                                    }
                                    title="Bu sonuç maddesini tam boy geniş pencerede düzenle"
                                  >
                                    ⛶ Büyük Pencere
                                  </button>
                                  <button
                                    type="button"
                                    style={btnStil}
                                    onClick={() =>
                                      formatGuncelle(seciliFormat.id, (f) => {
                                        f.sonuc.maddeler = siraDegistir(f.sonuc.maddeler, idx, -1);
                                        return f;
                                      })
                                    }
                                  >
                                    ▲
                                  </button>
                                  <button
                                    type="button"
                                    style={btnStil}
                                    onClick={() =>
                                      formatGuncelle(seciliFormat.id, (f) => {
                                        f.sonuc.maddeler = siraDegistir(f.sonuc.maddeler, idx, 1);
                                        return f;
                                      })
                                    }
                                  >
                                    ▼
                                  </button>
                                  <button
                                    type="button"
                                    style={{ ...btnStil, color: "#dc2626" }}
                                    onClick={() =>
                                      formatGuncelle(seciliFormat.id, (f) => {
                                        f.sonuc.maddeler.splice(idx, 1);
                                        return f;
                                      })
                                    }
                                  >
                                    🗑️ Çıkar
                                  </button>
                                </div>
                              </div>
                              <GenisMetinAlani
                                minHeight={160}
                                kirmizi={Boolean(md.kirmizi)}
                                value={md.metin || ""}
                                onFocusInsert={(ins) => {
                                  sonOdakRef.current = { onInsert: ins };
                                }}
                                onChange={(yeniDeger) =>
                                  formatGuncelle(seciliFormat.id, (f) => {
                                    f.sonuc.maddeler[idx].metin = yeniDeger;
                                    return f;
                                  })
                                }
                              />
                              {onizlemeGoster && (
                                <div style={{ marginTop: 6, padding: "6px 10px", background: "#f8fafc", borderRadius: 6, fontSize: 12.5, fontFamily: "Times New Roman, serif", color: md.kirmizi ? "#cc0000" : "#0f172a" }}>
                                  <strong>Önizleme:</strong> {sablonMetniDoldur(md.metin, veri, kdmBilgi)}
                                </div>
                              )}
                            </div>
                          ))}

                          <div style={{ display: "flex", gap: 8 }}>
                            <button
                              type="button"
                              onClick={() =>
                                formatGuncelle(seciliFormat.id, (f) => {
                                  if (!Array.isArray(f.sonuc.maddeler)) f.sonuc.maddeler = [];
                                  f.sonuc.maddeler.push({
                                    id: yeniId("s"),
                                    aktif: true,
                                    kirmizi: false,
                                    metin: ""
                                  });
                                  return f;
                                })
                              }
                              style={{ ...btnStil, background: "#059669", color: "#fff", borderColor: "#047857" }}
                            >
                              ➕ Yeni Sonuç Maddesi Ekle
                            </button>
                            <button
                              type="button"
                              onClick={() =>
                                formatGuncelle(seciliFormat.id, (f) => {
                                  if (!Array.isArray(f.sonuc.maddeler)) f.sonuc.maddeler = [];
                                  f.sonuc.maddeler.push({
                                    id: yeniId("s"),
                                    aktif: true,
                                    kirmizi: false,
                                    metin:
                                      "[KARSILASTIRMA_TABLOSU] Ekran resmi 1 | Ekran resmi 2 | Emniyet Bilgi sistemleri Resmi | {{kullaniciAdi}} profil resmi"
                                  });
                                  return f;
                                })
                              }
                              style={btnStil}
                            >
                              🖼️ Yan Yana Fotoğraf Karşılaştırma Satırı Ekle
                            </button>
                          </div>
                        </>
                      ) : (
                        <div style={{ padding: 14, background: "#f8fafc", border: "1px solid #e2e8f0", borderRadius: 8, fontSize: 13, color: "#475569" }}>
                          Sonuç bölümü <strong>Orijinal Standart Sonuç</strong> düzenini kullanmaktadır. Mevcut sonuca ek paragraf eklemek için <em>"Orijinal Sonuç + Ek Matbu Maddeler Ekle"</em>, tamamen özelleştirmek için <em>"Tamamen Özel Sonuç Maddeleri Kullan"</em> modunu seçebilirsiniz.
                        </div>
                      )}
                    </div>
                  )}
                </div>
              </>
            )}
          </div>
        </div>

        {/* Alt Onay Çubuğu */}
        <div
          style={{
            padding: "12px 18px",
            borderTop: "1px solid #e2e8f0",
            background: "#f8fafc",
            display: "flex",
            justifyContent: "space-between",
            alignItems: "center",
            flexShrink: 0
          }}
        >
          <div style={{ fontSize: 12, color: "#475569" }}>
            Seçili Format: <strong>{seciliFormat?.ad}</strong> | Büro Varsayılanı:{" "}
            <strong>
              {taslakDb.formatlar.find((f) => f.id === taslakDb.varsayilanFormatId)?.ad || "Standart Format"}
            </strong>
          </div>
          <div style={{ display: "flex", gap: 8 }}>
            <button type="button" onClick={onClose} style={btnStil}>
              İptal
            </button>
            <button
              type="button"
              onClick={() => kaydetVeUygula(true)}
              style={{
                ...btnStil,
                padding: "8px 18px",
                fontSize: 13,
                background: "#059669",
                color: "#fff",
                borderColor: "#047857"
              }}
            >
              💾 Şablonları Kaydet ve Rapora Uygula
            </button>
          </div>
        </div>
      </div>

      {/* Tam Boy Odaklı Metin Düzenleme Penceresi */}
      {buyukDuzenleyici && (
        <div
          style={{
            position: "fixed",
            inset: 0,
            zIndex: 10070,
            background: "rgba(15, 23, 42, 0.72)",
            display: "flex",
            alignItems: "center",
            justifyContent: "center",
            padding: 20
          }}
          onClick={(e) => {
            if (e.target === e.currentTarget) setBuyukDuzenleyici(null);
          }}
        >
          <div
            style={{
              width: "min(1280px, 96vw)",
              height: "min(860px, 92vh)",
              background: "#ffffff",
              borderRadius: 12,
              boxShadow: "0 25px 60px rgba(0,0,0,0.45)",
              display: "flex",
              flexDirection: "column",
              overflow: "hidden",
              fontFamily: "Segoe UI, Arial, sans-serif"
            }}
          >
            <div
              style={{
                padding: "12px 18px",
                background: "#1e293b",
                color: "#fff",
                display: "flex",
                justifyContent: "space-between",
                alignItems: "center"
              }}
            >
              <div style={{ fontSize: 15, fontWeight: 700 }}>
                ✍️ Geniş Metin Düzenleyici — {buyukDuzenleyici.baslik}
              </div>
              <button
                type="button"
                onClick={() => setBuyukDuzenleyici(null)}
                style={{ ...btnStil, background: "#059669", color: "#fff", borderColor: "#047857", padding: "6px 14px" }}
              >
                ✓ Tamam (Kapat)
              </button>
            </div>

            <div style={{ padding: "10px 16px", background: "#f8fafc", borderBottom: "1px solid #e2e8f0" }}>
              <div style={{ fontSize: 11.5, fontWeight: 700, color: "#475569", marginBottom: 6 }}>
                🏷️ İmlecin Bulunduğu Yere Dinamik Veri Etiketi Ekle:
              </div>
              <div style={{ display: "flex", flexWrap: "wrap", gap: 5 }}>
                {DINAMIK_DEGISKENLER.map((dg) => (
                  <button
                    key={dg.kod}
                    type="button"
                    onMouseDown={(e) => e.preventDefault()}
                    onClick={() => etiketEkle(dg.kod)}
                    title={`${dg.aciklama} (${dg.kod})`}
                    style={{
                      padding: "3px 8px",
                      fontSize: 11.5,
                      borderRadius: 4,
                      border: "1px solid #bfdbfe",
                      background: "#eff6ff",
                      color: "#1d4ed8",
                      cursor: "pointer",
                      fontWeight: 600
                    }}
                  >
                    + {dg.etiket}
                  </button>
                ))}
              </div>
            </div>

            <div style={{ flex: 1, padding: 18, display: "flex", flexDirection: "column", gap: 12, minHeight: 0, overflowY: "auto" }}>
              <textarea
                autoFocus
                value={buyukDuzenleyici.getMetin(seciliFormat)}
                onFocus={(e) => {
                  const el = e.target;
                  sonOdakRef.current = {
                    onInsert: (kod) => {
                      const mevcut = buyukDuzenleyici.getMetin(seciliFormat) || "";
                      const start = el.selectionStart ?? mevcut.length;
                      const end = el.selectionEnd ?? start;
                      buyukDuzenleyici.setMetin(mevcut.slice(0, start) + kod + mevcut.slice(end));
                    }
                  };
                }}
                onChange={(e) => buyukDuzenleyici.setMetin(e.target.value)}
                style={{
                  flex: 1,
                  width: "100%",
                  minHeight: 360,
                  boxSizing: "border-box",
                  padding: "16px 18px",
                  borderRadius: 8,
                  border: "1.5px solid #64748b",
                  fontFamily: "Times New Roman, serif",
                  fontSize: 17.5,
                  lineHeight: 1.65,
                  resize: "vertical",
                  color: buyukDuzenleyici.kirmizi ? "#cc0000" : "#0f172a"
                }}
              />

              <div
                style={{
                  padding: "12px 16px",
                  background: "#f8fafc",
                  border: "1px solid #cbd5e1",
                  borderRadius: 8,
                  fontFamily: "Times New Roman, serif",
                  fontSize: 15,
                  lineHeight: 1.55,
                  whiteSpace: "pre-line",
                  color: buyukDuzenleyici.kirmizi ? "#cc0000" : "#0f172a"
                }}
              >
                <div style={{ fontFamily: "Segoe UI, Arial, sans-serif", fontSize: 11.5, fontWeight: 700, color: "#475569", marginBottom: 4 }}>
                  👁️ Canlı Önizleme (Açık Rapor Verileriyle):
                </div>
                {sablonMetniDoldur(buyukDuzenleyici.getMetin(seciliFormat), veri, kdmBilgi) || "—"}
              </div>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
