import React, { useState, useMemo, useRef, useEffect, useCallback } from "react";
import {
  Button,
  Input,
  Tag,
  Modal,
  Alert,
  Progress,
  DatePicker,
  Checkbox,
  Radio,
  Popconfirm,
  Space,
  Switch,
  message,
} from "antd";
import {
  FolderOpenOutlined,
  FilePdfOutlined,
  FileWordOutlined,
  CloudDownloadOutlined,
  SyncOutlined,
  DeleteOutlined,
  SettingOutlined,
  LinkOutlined,
  SearchOutlined,
  ArrowUpOutlined,
  CheckCircleOutlined,
} from "@ant-design/icons";
import dayjs from "dayjs";
import {
  ESLESME_ALANLARI,
  TUM_ESLESME_ALANLARI,
  alanAnahtarCikar,
  adresBuyuk,
  klasordenYilBul,
  pdfdenTamBilgiOku,
  ncmecIndeksOku,
  ncmecIndeksKaydet,
  topluPdfHaritasiOku,
  arsivKumeleriniOlustur,
} from "./ncmecArsivHelper.js";
import { ncmecPaketWordRaporuIndir } from "./ncmecWordRaporHelper.js";

const WORD_AYAR_KEY = "ncmec_paket_word_ayar_v1";

function sayisalPdfNoAl(pdfAdi) {
  const temiz = String(pdfAdi || "").replace(/\.pdf$/i, "").trim();
  const m = temiz.match(/^(?:ncmec[_\s-]*)?(?:rapor[_\s-]*)?(?:report[_\s-]*)?(\d{7,12})(?:\s*[\(\[\-_]\d+[\)\]]?)?$/i);
  if (!m) return "";
  const aday = m[1];
  if (/^(?:19|20)\d{2}(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01])$/.test(aday)) return "";
  return aday;
}

function raporNoAdaylariYerel(metin) {
  const adaylar = [];
  const re = /(?:^|[^0-9])(\d{7,12})(?=[^0-9]|$)/g;
  let m;
  while ((m = re.exec(String(metin || ""))) !== null) {
    if (!adaylar.includes(m[1])) adaylar.push(m[1]);
  }
  return adaylar;
}

export default function NcmecPaketRaporlama({ onIndeksDegisti } = {}) {
  const [indeks, setIndeks] = useState(() => ncmecIndeksOku());
  const [topluMap, setTopluMap] = useState(() => topluPdfHaritasiOku());

  // Yeni Paket Yükleme Alanları
  const [paketTarihi, setPaketTarihi] = useState(() => dayjs());
  const [paketAdi, setPaketAdi] = useState("");
  const [taraniyor, setTaraniyor] = useState(false);
  const [durumMetni, setDurumMetni] = useState("");
  const [ilerleme, setIlerleme] = useState({ mevcut: 0, toplam: 0, okunan: 0 });

  // Seçili Paketler ve Analiz Filtreleri
  const [seciliKaynakIdler, setSeciliKaynakIdler] = useState([]);
  const [kapsamModu, setKapsamModu] = useState("tumu"); // "tumu" | "paket_ici" | "gecmis_kesisim"
  const [seciliAlanlar, setSeciliAlanlar] = useState(ESLESME_ALANLARI.map((a) => a.key));
  const [arama, setArama] = useState("");

  // Word Rapor Özelleştirme Ayarları
  const [wordAyar, setWordAyar] = useState(() => {
    const varsayilan = {
      kurumBaslik: "T.C.\nİL EMNİYET MÜDÜRLÜĞÜ\nSiber Suçlarla Mücadele Şube Müdürlüğü",
      raporBaslik: "NCMEC PAKET DEĞERLENDİRME VE ÇAPRAZ EŞLEŞME ANALİZ RAPORU",
      duzenleyenAd: "",
      duzenleyenUnvan: "",
      onaylayanAd: "",
      onaylayanUnvan: "",
      sadeceEslesenler: true,
      yataySayfa: true,
    };
    try {
      const saved = localStorage.getItem(WORD_AYAR_KEY);
      if (saved) return { ...varsayilan, ...JSON.parse(saved) };
    } catch {}
    return varsayilan;
  });
  const [ayarModalAcik, setAyarModalAcik] = useState(false);
  const [wordUretiliyor, setWordUretiliyor] = useState(false);

  // Sunucu / Ağ Klasörü Gezgini Modalı
  const [yolModalAcik, setYolModalAcik] = useState(false);
  const [gezinti, setGezinti] = useState({
    path: "",
    parent: null,
    klasorler: [],
    hizliErisim: [],
    pdfSayisi: 0,
    kokMu: false,
  });
  const [gezintiYukleniyor, setGezintiYukleniyor] = useState(false);
  const [gezintiHata, setGezintiHata] = useState("");
  const [gezintiYolMetni, setGezintiYolMetni] = useState("");

  const folderInputRef = useRef(null);
  const filesInputRef = useRef(null);

  const yenile = useCallback(() => {
    setIndeks(ncmecIndeksOku());
    setTopluMap(topluPdfHaritasiOku());
  }, []);

  useEffect(() => {
    const h = () => yenile();
    window.addEventListener("ncmec-indeks-guncellendi", h);
    window.addEventListener("storage", h);
    return () => {
      window.removeEventListener("ncmec-indeks-guncellendi", h);
      window.removeEventListener("storage", h);
    };
  }, [yenile]);

  const guncelleVeKaydet = useCallback(
    (yeniIndeks) => {
      const kayitli = ncmecIndeksKaydet(yeniIndeks);
      setIndeks(kayitli);
      if (typeof onIndeksDegisti === "function") onIndeksDegisti(kayitli);
      return kayitli;
    },
    [onIndeksDegisti]
  );

  // Paketleri tarih sırasına göre listele
  const kaynaklarSirali = useMemo(() => {
    const list = [...(indeks.kaynaklar || [])];
    list.sort((a, b) => {
      const ta = a.paketTarihi ? dayjs(a.paketTarihi, "DD.MM.YYYY").valueOf() : 0;
      const tb = b.paketTarihi ? dayjs(b.paketTarihi, "DD.MM.YYYY").valueOf() : 0;
      if (tb !== ta) return tb - ta;
      return String(b.sonTarama || "").localeCompare(String(a.sonTarama || ""));
    });
    return list;
  }, [indeks.kaynaklar]);

  // ── Paket PDF Listesini Okuyup İndekse Ekle ────────────────────────────────
  const paketiIndeksle = async ({ kaynak, pdfler, sunucuKoku = "" }) => {
    const mevcutIndeks = ncmecIndeksOku();
    const yeniKayitlar = { ...(mevcutIndeks.kayitlar || {}) };

    // PDF'leri klasör bazlı grupla (aynı alt klasördeki aynı rapor birleştirilsin)
    const gruplar = new Map();
    for (const p of pdfler) {
      const gKey = p.kokteMi ? `__kok__/${p.name}` : p.parentRel;
      if (!gruplar.has(gKey)) {
        gruplar.set(gKey, {
          parentRel: p.kokteMi ? "" : p.parentRel,
          parentName: p.kokteMi ? kaynak.etiket : p.parentName,
          pdfler: [],
        });
      }
      gruplar.get(gKey).pdfler.push(p);
    }

    const grupListesi = Array.from(gruplar.values());
    let okunanPdf = 0;
    let eklenenRapor = 0;

    const diziEkle = (hedef, vals) => {
      for (const v of vals) if (v && !hedef.includes(v)) hedef.push(v);
    };

    for (let i = 0; i < grupListesi.length; i++) {
      const g = grupListesi[i];
      setDurumMetni(`[${kaynak.etiket}] Okunuyor (${i + 1} / ${grupListesi.length}): ${g.parentName}`);
      setIlerleme({ mevcut: i + 1, toplam: grupListesi.length, okunan: okunanPdf });

      const ncmecNolar = new Set();
      if (!g.pdfler[0]?.kokteMi) {
        const km = g.parentName.match(/^(?:\d+\s*[-_.\s]\s*)?(\d{7,12})(?=$|[^0-9])/);
        if (km) ncmecNolar.add(km[1]);
      }

      const alanGorunenList = {};
      for (const a of TUM_ESLESME_ALANLARI) alanGorunenList[a.key] = [];
      let pdfAdres = "";
      let pdfPlatform = "";
      let pdfOlayZamani = "";
      const rankingSet = new Set();

      for (const p of g.pdfler) {
        const dosyaNo = sayisalPdfNoAl(p.name);
        if (dosyaNo) ncmecNolar.add(dosyaNo);
        else {
          for (const a of raporNoAdaylariYerel(p.name)) ncmecNolar.add(a);
        }

        const buf = await p.arrayBufferFn();
        okunanPdf++;
        const icerik = await pdfdenTamBilgiOku(buf);
        if (icerik.raporNo) ncmecNolar.add(icerik.raporNo);
        if (icerik.adres && !pdfAdres) pdfAdres = adresBuyuk(icerik.adres);
        if (icerik.platform && !pdfPlatform) pdfPlatform = icerik.platform;
        if (icerik.olayZamani && !pdfOlayZamani) pdfOlayZamani = icerik.olayZamani;
        for (const alan of TUM_ESLESME_ALANLARI) {
          if (icerik[alan.key]) {
            diziEkle(alanGorunenList[alan.key], alanAnahtarCikar(alan.key, icerik[alan.key]).gorunen);
          }
        }
        if (Array.isArray(icerik.contentRanking)) {
          for (const cr of icerik.contentRanking) rankingSet.add(cr);
        }
      }

      const raporNolar = Array.from(ncmecNolar);
      if (raporNolar.length === 0) continue;

      const alanGorunen = {};
      const alanAnahtar = {};
      for (const alan of TUM_ESLESME_ALANLARI) {
        const birlesik = alanAnahtarCikar(alan.key, (alanGorunenList[alan.key] || []).join(", "));
        if (birlesik.gorunen.length > 0) alanGorunen[alan.key] = birlesik.gorunen.join(", ");
        if (birlesik.anahtarlar.length > 0) alanAnahtar[alan.key] = birlesik.anahtarlar;
      }

      const tamKlasorYolu = sunucuKoku
        ? g.parentRel
          ? `${sunucuKoku.replace(/[\\/]+$/, "")}\\${g.parentRel.replace(/\//g, "\\")}`
          : sunucuKoku
        : g.parentRel
        ? `${kaynak.yol || kaynak.etiket}/${g.parentRel}`
        : kaynak.yol || kaynak.etiket;

      const yil =
        kaynak.yil ||
        klasordenYilBul(tamKlasorYolu) ||
        (kaynak.paketTarihi ? kaynak.paketTarihi.slice(-4) : String(new Date().getFullYear()));

      for (const rNo of raporNolar) {
        yeniKayitlar[rNo] = {
          raporNo: rNo,
          yil,
          kaynakId: kaynak.id,
          kaynakEtiket: kaynak.etiket,
          paketTarihi: kaynak.paketTarihi || "",
          klasorYolu: tamKlasorYolu,
          klasorAdi: g.parentName,
          pdfAdlari: g.pdfler.map((x) => x.name),
          adres: pdfAdres,
          platform: pdfPlatform,
          olayZamani: pdfOlayZamani,
          contentRanking: Array.from(rankingSet),
          alanGorunen,
          alanAnahtar,
          dosyaImza: `${kaynak.id}|${rNo}`,
          indeksZamani: new Date().toISOString(),
        };
        eklenenRapor++;
      }
    }

    const guncelKaynak = {
      ...kaynak,
      raporSayisi: Object.values(yeniKayitlar).filter((r) => r.kaynakId === kaynak.id).length,
      sonTarama: new Date().toISOString(),
    };
    const kalanKaynaklar = (mevcutIndeks.kaynaklar || []).filter((k) => k.id !== kaynak.id);
    const sonIndeks = guncelleVeKaydet({
      kaynaklar: [guncelKaynak, ...kalanKaynaklar],
      kayitlar: yeniKayitlar,
    });
    return { okunanPdf, eklenenRapor, indeks: sonIndeks };
  };

  // ── Tarayıcıdan Klasör veya Çoklu PDF Seçimi ──────────────────────────────
  const handleYerelDosyalarYukle = async (fileList, isFolder = true) => {
    const rawFiles = Array.from(fileList || []).filter((f) => /\.pdf$/i.test(f.name));
    if (rawFiles.length === 0) {
      message.warning("Seçilen konumda PDF dosyası bulunamadı.");
      return;
    }

    const tarihStr = paketTarihi ? paketTarihi.format("DD.MM.YYYY") : dayjs().format("DD.MM.YYYY");
    const yilStr = tarihStr.slice(-4);
    const ilkKok = isFolder
      ? String(rawFiles[0].webkitRelativePath || "").split("/")[0] || "NCMEC Paketi"
      : `${tarihStr} Çoklu PDF`;
    const temizAd = paketAdi.trim() || `${tarihStr} — ${ilkKok}`;

    const kaynak = {
      id: `pkt_${Date.now().toString(36)}`,
      tur: "paket",
      etiket: temizAd,
      paketTarihi: tarihStr,
      yol: ilkKok,
      yil: yilStr,
    };

    const pdfler = rawFiles.map((f) => {
      const rel = String(f.webkitRelativePath || f.name).replace(/\\/g, "/");
      const parts = rel.split("/").filter(Boolean);
      const kokteMi = parts.length <= 2; // tekil dosya veya doğrudan ana klasör altında
      const parentRel = kokteMi ? "" : parts.slice(1, -1).join("/");
      const parentName = kokteMi ? temizAd : parts[parts.length - 2];
      return {
        name: f.name,
        parentRel,
        parentName,
        kokteMi,
        arrayBufferFn: () => f.arrayBuffer(),
      };
    });

    setTaraniyor(true);
    try {
      const sonuc = await paketiIndeksle({ kaynak, pdfler });
      setSeciliKaynakIdler((prev) => Array.from(new Set([kaynak.id, ...prev])));
      setPaketAdi("");
      message.success(
        `Paket yüklendi: "${temizAd}" — ${sonuc.okunanPdf} PDF okundu, ${sonuc.eklenenRapor} rapor indekslendi.`
      );
    } catch (err) {
      message.error("Paket yükleme hatası: " + err.message);
    } finally {
      setTaraniyor(false);
      setDurumMetni("");
    }
  };

  // ── Sunucu / Ağ Klasör Gezgini ─────────────────────────────────────────────
  const klasorGezintiYukle = useCallback(async (yol) => {
    setGezintiYukleniyor(true);
    setGezintiHata("");
    try {
      const res = await fetch(`/api/s3/ncmec-duzenleme/klasorler?path=${encodeURIComponent(yol || "")}`);
      const data = await res.json();
      if (!res.ok || !data.success) throw new Error(data.error || "Klasör listelenemedi.");
      setGezinti({
        path: data.path || "",
        parent: data.parent ?? null,
        klasorler: data.klasorler || [],
        hizliErisim: data.hizliErisim || [],
        pdfSayisi: data.pdfSayisi || 0,
        kokMu: !!data.kokMu,
      });
      setGezintiYolMetni(data.path || "");
    } catch (err) {
      setGezintiHata(err.message);
    } finally {
      setGezintiYukleniyor(false);
    }
  }, []);

  const handleSunucuPaketEkle = async () => {
    if (!gezinti.path || gezinti.kokMu) return;
    setYolModalAcik(false);
    setTaraniyor(true);
    setDurumMetni(`Sunucu klasörü taranıyor: ${gezinti.path}`);
    try {
      const res = await fetch("/api/s3/ncmec-duzenleme/tara", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ rootPath: gezinti.path }),
      });
      const data = await res.json();
      if (!res.ok || !data.success) throw new Error(data.error || "Klasör taranamadı.");

      const tarihStr = paketTarihi ? paketTarihi.format("DD.MM.YYYY") : dayjs().format("DD.MM.YYYY");
      const sonAd = gezinti.path.replace(/[\\/]+$/, "").split(/[\\/]/).pop() || "Sunucu Paketi";
      const temizAd = paketAdi.trim() || `${tarihStr} — ${sonAd}`;
      const kaynak = {
        id: `pkt_${Date.now().toString(36)}`,
        tur: "paket",
        etiket: temizAd,
        paketTarihi: tarihStr,
        yol: data.root,
        yil: tarihStr.slice(-4),
      };

      const pdfler = (data.pdfler || []).map((p) => ({
        name: p.name,
        parentRel: p.parentRel,
        parentName: p.parentName,
        kokteMi: p.kokteMi,
        arrayBufferFn: async () => {
          const r = await fetch(
            `/api/s3/ncmec-duzenleme/pdf-icerik?root=${encodeURIComponent(data.root)}&rel=${encodeURIComponent(p.rel)}`
          );
          if (!r.ok) throw new Error(`PDF okunamadı: ${p.rel}`);
          return r.arrayBuffer();
        },
      }));

      const sonuc = await paketiIndeksle({ kaynak, pdfler, sunucuKoku: data.root });
      setSeciliKaynakIdler((prev) => Array.from(new Set([kaynak.id, ...prev])));
      setPaketAdi("");
      message.success(
        `Paket yüklendi: "${temizAd}" — ${sonuc.okunanPdf} PDF okundu, ${sonuc.eklenenRapor} rapor indekslendi.`
      );
    } catch (err) {
      message.error(err.message);
    } finally {
      setTaraniyor(false);
      setDurumMetni("");
    }
  };

  const handleKaynakSil = (kaynakId) => {
    const yeniKayitlar = {};
    for (const [no, rec] of Object.entries(indeks.kayitlar || {})) {
      if (rec.kaynakId !== kaynakId) yeniKayitlar[no] = rec;
    }
    guncelleVeKaydet({
      kaynaklar: (indeks.kaynaklar || []).filter((k) => k.id !== kaynakId),
      kayitlar: yeniKayitlar,
    });
    setSeciliKaynakIdler((prev) => prev.filter((id) => id !== kaynakId));
    message.success("Paket / kaynak indeksten kaldırıldı.");
  };

  // ── Eşleşme Analizi (Seçili Paketler + Tüm Arşiv Havuzu) ──────────────────
  const tumKayitlar = useMemo(() => Object.values(indeks.kayitlar || {}), [indeks]);

  const seciliPaketKayitlari = useMemo(() => {
    if (seciliKaynakIdler.length === 0) return tumKayitlar;
    const set = new Set(seciliKaynakIdler);
    return tumKayitlar.filter((r) => set.has(r.kaynakId));
  }, [tumKayitlar, seciliKaynakIdler]);

  const tumKumeler = useMemo(() => {
    // Eğer yalnızca paket içi isteniyorsa sadece seçili paket kayıtları üzerinde kümele;
    // aksi halde tüm havuzda kümeleyip seçili pakete değen grupları göster
    const havuz = kapsamModu === "paket_ici" ? seciliPaketKayitlari : tumKayitlar;
    const rawKumeler = arsivKumeleriniOlustur(havuz, seciliAlanlar, topluMap);
    const seciliSet = new Set(seciliKaynakIdler);

    return rawKumeler
      .map((g) => {
        const paketlerArasiMi = new Set(g.kayitlar.map((k) => k.kaynakId).filter(Boolean)).size > 1;
        const seciliPaketIceriyorMu =
          seciliSet.size === 0 || g.kayitlar.some((k) => seciliSet.has(k.kaynakId));
        const gecmisleKesisiyorMu =
          seciliSet.size > 0 &&
          g.kayitlar.some((k) => seciliSet.has(k.kaynakId)) &&
          g.kayitlar.some((k) => !seciliSet.has(k.kaynakId));
        return {
          ...g,
          paketlerArasiMi,
          seciliPaketIceriyorMu,
          gecmisleKesisiyorMu,
        };
      })
      .filter((g) => {
        if (!g.seciliPaketIceriyorMu) return false;
        if (kapsamModu === "gecmis_kesisim") {
          return seciliSet.size > 0 ? g.gecmisleKesisiyorMu : g.yillarArasiMi || g.paketlerArasiMi;
        }
        return true;
      });
  }, [tumKayitlar, seciliPaketKayitlari, seciliKaynakIdler, kapsamModu, seciliAlanlar, topluMap]);

  const filtrelenmisKumeler = useMemo(() => {
    const q = arama.trim().toLocaleLowerCase("tr-TR");
    if (!q) return tumKumeler;
    return tumKumeler.filter((g) =>
      g.kayitlar.some((r) => {
        const alanMetin = Object.values(r.alanGorunen || {}).join(" ");
        return `${r.raporNo} ${r.adres} ${r.platform} ${r.kaynakEtiket} ${alanMetin}`
          .toLocaleLowerCase("tr-TR")
          .includes(q);
      })
    );
  }, [tumKumeler, arama]);

  const kpi = useMemo(() => {
    const eslesenRaporSet = new Set();
    let gecmisKesisen = 0;
    for (const g of filtrelenmisKumeler) {
      if (g.gecmisleKesisiyorMu || g.yillarArasiMi || g.paketlerArasiMi) gecmisKesisen++;
      for (const r of g.kayitlar) eslesenRaporSet.add(r.raporNo);
    }
    let telVar = 0;
    let telYok = 0;
    for (const r of seciliPaketKayitlari) {
      if ((r.alanAnahtar?.telefon || []).length > 0) telVar++;
      else telYok++;
    }
    return {
      pakettekiRapor: seciliPaketKayitlari.length,
      grupSayisi: filtrelenmisKumeler.length,
      eslesenRapor: eslesenRaporSet.size,
      gecmisKesisen,
      telVar,
      telYok,
    };
  }, [filtrelenmisKumeler, seciliPaketKayitlari]);

  // ── Word (.docx) İndirme ──────────────────────────────────────────────────
  const handleWordRaporIndir = async () => {
    setWordUretiliyor(true);
    try {
      const seciliKaynakObjeler = kaynaklarSirali.filter((k) => seciliKaynakIdler.includes(k.id));
      const paketEtiketi =
        seciliKaynakObjeler.length > 0
          ? seciliKaynakObjeler.map((k) => k.etiket).join(" + ")
          : "Tüm Yüklü Paketler ve Arşiv";
      const tarihler = seciliKaynakObjeler.map((k) => k.paketTarihi).filter(Boolean);
      const paketTarihAraligi =
        tarihler.length > 0 ? Array.from(new Set(tarihler)).join(", ") : dayjs().format("DD.MM.YYYY");

      await ncmecPaketWordRaporuIndir({
        ...wordAyar,
        paketEtiketi,
        paketTarihAraligi,
        kumeler: filtrelenmisKumeler,
        tumPakettekiKayitlar: seciliPaketKayitlari,
        seciliAlanlar,
      });
      message.success("Profesyonel Word (.docx) raporu indirildi.");
    } catch (err) {
      message.error("Word raporu oluşturulamadı: " + err.message);
    } finally {
      setWordUretiliyor(false);
    }
  };

  const handleWordAyarKaydet = () => {
    try {
      localStorage.setItem(WORD_AYAR_KEY, JSON.stringify(wordAyar));
    } catch {}
    setAyarModalAcik(false);
    message.success("Word rapor ayarları kaydedildi.");
  };

  const kartStil = {
    background: "var(--bg-surface)",
    border: "1px solid var(--border-color)",
    borderRadius: 10,
    padding: 16,
  };

  return (
    <div style={{ display: "flex", flexDirection: "column", gap: 14 }}>
      {/* 1. Yeni NCMEC Paketi Yükleme Paneli */}
      <div style={{ ...kartStil, display: "flex", flexDirection: "column", gap: 12 }}>
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", flexWrap: "wrap", gap: 10 }}>
          <div>
            <div style={{ fontSize: 15, fontWeight: 700, color: "#1d4ed8" }}>
              📦 Tarihli NCMEC Paket Yükleme &amp; Word Raporlama
            </div>
            <div style={{ fontSize: 12, color: "var(--text-secondary)" }}>
              Belirli tarihlerde gelen NCMEC rapor paketlerini yükleyin; telefon, isim, kullanıcı adı, ID ve URL eşleşmelerini kontrol edip kurumsal Word (.docx) raporu alın.
            </div>
          </div>

          <Space wrap>
            <Button
              icon={<SettingOutlined />}
              onClick={() => setAyarModalAcik(true)}
            >
              Word Rapor Ayarları
            </Button>
            <Button
              type="primary"
              icon={<FileWordOutlined />}
              loading={wordUretiliyor}
              disabled={seciliPaketKayitlari.length === 0}
              onClick={handleWordRaporIndir}
              style={{ background: "#1d4ed8", borderColor: "#1d4ed8", fontWeight: 600 }}
            >
              Word Raporu İndir (.docx)
            </Button>
          </Space>
        </div>

        {/* Yeni Paket Giriş Satırı */}
        <div
          style={{
            display: "flex",
            gap: 10,
            flexWrap: "wrap",
            alignItems: "center",
            padding: 12,
            background: "var(--bg-elevated)",
            borderRadius: 8,
            border: "1px solid var(--border-color)",
          }}
        >
          <div style={{ display: "flex", flexDirection: "column", gap: 2 }}>
            <span style={{ fontSize: 11, color: "var(--text-secondary)" }}>Paket Geliş Tarihi</span>
            <DatePicker
              format="DD.MM.YYYY"
              value={paketTarihi}
              onChange={(v) => setPaketTarihi(v || dayjs())}
              style={{ width: 135 }}
            />
          </div>
          <div style={{ display: "flex", flexDirection: "column", gap: 2, flex: "1 1 220px", maxWidth: 300 }}>
            <span style={{ fontSize: 11, color: "var(--text-secondary)" }}>Paket Adı (İsteğe Bağlı)</span>
            <Input
              value={paketAdi}
              onChange={(e) => setPaketAdi(e.target.value)}
              placeholder="Örn: 04.12.2026 - Aralık 1. Paket"
            />
          </div>

          <input
            ref={folderInputRef}
            type="file"
            webkitdirectory=""
            directory=""
            multiple
            style={{ display: "none" }}
            onChange={(e) => {
              if (e.target.files?.length) handleYerelDosyalarYukle(e.target.files, true);
              e.target.value = "";
            }}
          />
          <input
            ref={filesInputRef}
            type="file"
            multiple
            accept=".pdf"
            style={{ display: "none" }}
            onChange={(e) => {
              if (e.target.files?.length) handleYerelDosyalarYukle(e.target.files, false);
              e.target.value = "";
            }}
          />

          <div style={{ display: "flex", gap: 8, flexWrap: "wrap", alignItems: "flex-end", paddingTop: 14 }}>
            <Button
              type="primary"
              icon={<FolderOpenOutlined />}
              disabled={taraniyor}
              onClick={() => folderInputRef.current?.click()}
              style={{ background: "#ea580c", borderColor: "#ea580c", fontWeight: 600 }}
            >
              Paket Klasörü Seç
            </Button>
            <Button
              icon={<FilePdfOutlined />}
              disabled={taraniyor}
              onClick={() => filesInputRef.current?.click()}
            >
              Çoklu PDF Seç
            </Button>
            <Button
              icon={<CloudDownloadOutlined />}
              disabled={taraniyor}
              onClick={() => {
                setYolModalAcik(true);
                klasorGezintiYukle("");
              }}
            >
              Sunucu / Ağ Yolu Seç
            </Button>
          </div>
        </div>

        {/* Yüklü Paketler Zaman Çizelgesi */}
        {kaynaklarSirali.length > 0 ? (
          <div style={{ display: "flex", flexDirection: "column", gap: 6 }}>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", flexWrap: "wrap", gap: 8 }}>
              <span style={{ fontSize: 12, fontWeight: 600 }}>
                Yüklü Paketler / Arşiv Kaynakları ({kaynaklarSirali.length}) —{" "}
                <span style={{ fontWeight: 400, color: "var(--text-secondary)" }}>
                  {seciliKaynakIdler.length === 0
                    ? "Tümü seçili (karşılaştırma için belirli bir paket seçebilirsiniz)"
                    : `${seciliKaynakIdler.length} paket seçildi`}
                </span>
              </span>
              {seciliKaynakIdler.length > 0 && (
                <Button size="small" onClick={() => setSeciliKaynakIdler([])}>
                  Tüm Paketleri Göster
                </Button>
              )}
            </div>

            <div style={{ display: "flex", flexWrap: "wrap", gap: 8 }}>
              {kaynaklarSirali.map((k) => {
                const seciliMi = seciliKaynakIdler.includes(k.id);
                return (
                  <div
                    key={k.id}
                    onClick={() =>
                      setSeciliKaynakIdler((prev) =>
                        prev.includes(k.id) ? prev.filter((id) => id !== k.id) : [...prev, k.id]
                      )
                    }
                    style={{
                      display: "flex",
                      alignItems: "center",
                      gap: 8,
                      padding: "6px 10px",
                      borderRadius: 8,
                      cursor: "pointer",
                      border: seciliMi ? "1.5px solid #2563eb" : "1px solid var(--border-color)",
                      background: seciliMi ? "rgba(37, 99, 235, 0.1)" : "var(--bg-elevated)",
                    }}
                  >
                    <Checkbox checked={seciliMi} />
                    {k.paketTarihi && (
                      <Tag color="blue" style={{ margin: 0, fontFamily: "monospace" }}>
                        {k.paketTarihi}
                      </Tag>
                    )}
                    <span style={{ fontSize: 12.5, fontWeight: 600 }}>{k.etiket}</span>
                    <Tag style={{ margin: 0 }}>{k.raporSayisi || 0} Rapor</Tag>
                    <Popconfirm
                      title="Paketi İndeksten Kaldır"
                      description="Yalnızca sistem indeksinden kaldırılır, diskteki dosyalara dokunulmaz."
                      onConfirm={(e) => {
                        e?.stopPropagation?.();
                        handleKaynakSil(k.id);
                      }}
                      onCancel={(e) => e?.stopPropagation?.()}
                      okText="Kaldır"
                      cancelText="Vazgeç"
                    >
                      <Button
                        size="small"
                        type="text"
                        danger
                        icon={<DeleteOutlined />}
                        onClick={(e) => e.stopPropagation()}
                      />
                    </Popconfirm>
                  </div>
                );
              })}
            </div>
          </div>
        ) : (
          <Alert
            type="info"
            showIcon
            message="Henüz paket yüklenmedi."
            description="Yukarıdan paket geliş tarihini seçip klasör veya PDF dosyalarını yükleyin. Birden fazla tarihli paket yüklediğinizde hem paket içi hem geçmiş paketlerle otomatik çapraz kontrol yapılır."
          />
        )}

        {taraniyor && (
          <div style={{ padding: "10px 14px", background: "rgba(37, 99, 235, 0.06)", borderRadius: 8, border: "1px solid rgba(37, 99, 235, 0.2)" }}>
            <div style={{ display: "flex", justifyContent: "space-between", fontSize: 12.5, fontWeight: 600, color: "#2563eb", marginBottom: 6 }}>
              <span>
                <SyncOutlined spin style={{ marginRight: 6 }} />
                {durumMetni}
              </span>
              <span>
                {ilerleme.mevcut} / {ilerleme.toplam} (Okunan PDF: {ilerleme.okunan})
              </span>
            </div>
            <Progress
              percent={ilerleme.toplam > 0 ? Math.round((ilerleme.mevcut / ilerleme.toplam) * 100) : 0}
              status="active"
              showInfo={false}
            />
          </div>
        )}
      </div>

      {/* 2. KPI Özet Kartları */}
      <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(175px, 1fr))", gap: 12 }}>
        <div style={{ ...kartStil, padding: "12px 16px" }}>
          <div style={{ fontSize: 11.5, color: "var(--text-secondary)" }}>Seçili Kapsam Raporu</div>
          <div style={{ fontSize: 22, fontWeight: 700, color: "#2563eb" }}>{kpi.pakettekiRapor}</div>
        </div>
        <div style={{ ...kartStil, padding: "12px 16px" }}>
          <div style={{ fontSize: 11.5, color: "var(--text-secondary)" }}>Eşleşen Bağlantılı Grup</div>
          <div style={{ fontSize: 22, fontWeight: 700, color: "#ea580c" }}>{kpi.grupSayisi}</div>
          <div style={{ fontSize: 11, color: "var(--text-secondary)" }}>
            Toplam <b>{kpi.eslesenRapor}</b> rapor bağlantılı
          </div>
        </div>
        <div style={{ ...kartStil, padding: "12px 16px" }}>
          <div style={{ fontSize: 11.5, color: "var(--text-secondary)" }}>Önceki Paket / Yılla Kesişen</div>
          <div style={{ fontSize: 22, fontWeight: 700, color: "#dc2626" }}>{kpi.gecmisKesisen}</div>
        </div>
        <div style={{ ...kartStil, padding: "12px 16px" }}>
          <div style={{ fontSize: 11.5, color: "var(--text-secondary)" }}>Telefon Durumu</div>
          <div style={{ fontSize: 15, fontWeight: 700, marginTop: 6, display: "flex", gap: 10 }}>
            <span style={{ color: "#16a34a" }}>📞 Var: {kpi.telVar}</span>
            <span style={{ color: "var(--text-secondary)" }}>📵 Yok: {kpi.telYok}</span>
          </div>
        </div>
      </div>

      {/* 3. Eşleşme Filtreleri & Önizleme */}
      <div style={{ ...kartStil, display: "flex", flexDirection: "column", gap: 12 }}>
        <div style={{ display: "flex", gap: 10, flexWrap: "wrap", alignItems: "center" }}>
          <Input
            prefix={<SearchOutlined style={{ color: "var(--text-secondary)" }} />}
            value={arama}
            onChange={(e) => setArama(e.target.value)}
            allowClear
            placeholder="Eşleşenlerde ara: Telefon, İsim, Kullanıcı Adı, ID, URL, Rapor No..."
            style={{ flex: "1 1 280px", maxWidth: 420 }}
          />
          <Radio.Group value={kapsamModu} onChange={(e) => setKapsamModu(e.target.value)} optionType="button" buttonStyle="solid">
            <Radio.Button value="tumu">🔗 Tüm Eşleşmeler</Radio.Button>
            <Radio.Button value="paket_ici">📦 Sadece Paket İçi</Radio.Button>
            <Radio.Button value="gecmis_kesisim">🔥 Önceki Paketlerle Kesişen</Radio.Button>
          </Radio.Group>
        </div>

        <div style={{ display: "flex", gap: 12, flexWrap: "wrap", alignItems: "center", paddingTop: 6, borderTop: "1px dashed var(--border-color)" }}>
          <span style={{ fontSize: 12, fontWeight: 600 }}>Kontrol Edilen Alanlar:</span>
          <Checkbox.Group
            value={seciliAlanlar}
            onChange={(vals) => setSeciliAlanlar(vals.length > 0 ? vals : ["telefon"])}
            options={TUM_ESLESME_ALANLARI.map((a) => ({ label: `${a.ikon} ${a.etiket}`, value: a.key }))}
          />
        </div>
      </div>

      {/* 4. Eşleşen Grupların Canlı Önizlemesi */}
      {filtrelenmisKumeler.length === 0 ? (
        <div style={{ ...kartStil, textAlign: "center", padding: "38px 20px", color: "var(--text-secondary)" }}>
          <div style={{ fontSize: 28, marginBottom: 8 }}>🔎</div>
          <div style={{ fontSize: 14, fontWeight: 600, color: "var(--text-primary)" }}>
            Seçili kapsamda eşleşen ortak şüpheli grubu bulunamadı
          </div>
          <div style={{ fontSize: 12, marginTop: 4 }}>
            Farklı eşleşme alanlarını işaretleyebilir veya &quot;Tüm Paketleri Göster&quot; seçeneğini kullanabilirsiniz.
          </div>
        </div>
      ) : (
        <div style={{ display: "flex", flexDirection: "column", gap: 12 }}>
          {filtrelenmisKumeler.map((g) => (
            <div
              key={g.id}
              style={{
                ...kartStil,
                padding: 0,
                overflow: "hidden",
                borderLeft: g.yillarArasiMi || g.paketlerArasiMi ? "4px solid #dc2626" : "4px solid #ea580c",
              }}
            >
              <div
                style={{
                  padding: "10px 14px",
                  background: g.yillarArasiMi || g.paketlerArasiMi ? "rgba(220, 38, 38, 0.06)" : "var(--bg-elevated)",
                  borderBottom: "1px solid var(--border-color)",
                  display: "flex",
                  alignItems: "center",
                  gap: 8,
                  flexWrap: "wrap",
                }}
              >
                <Tag color={g.yillarArasiMi || g.paketlerArasiMi ? "red" : "volcano"} style={{ margin: 0, fontWeight: 700 }}>
                  <LinkOutlined /> Grup #{g.grupNo} ({g.toplamRapor} Rapor)
                </Tag>
                {g.yillarArasiMi ? (
                  <Tag color="red" style={{ margin: 0, fontWeight: 700 }}>
                    🔥 Yıllar Arası ({g.yillar.join(" ↔ ")})
                  </Tag>
                ) : g.paketlerArasiMi ? (
                  <Tag color="orange" style={{ margin: 0, fontWeight: 600 }}>
                    📦 Paketler Arası Kesişim
                  </Tag>
                ) : (
                  <Tag color="blue" style={{ margin: 0 }}>Paket İçi</Tag>
                )}
                {g.ortakAlanlar.map((a) => (
                  <Tag key={a.key} color={a.renk} style={{ margin: 0, fontWeight: 600 }}>
                    {a.ikon} {a.etiket}: {a.degerler.slice(0, 3).join(", ")}
                    {a.degerler.length > 3 ? ` +${a.degerler.length - 3}` : ""}
                  </Tag>
                ))}
              </div>

              <div style={{ width: "100%", overflowX: "auto" }}>
                <table style={{ width: "100%", minWidth: 920, borderCollapse: "collapse", fontSize: 12, textAlign: "left" }}>
                  <thead>
                    <tr style={{ background: "var(--bg-surface)", borderBottom: "1px solid var(--border-color)", fontSize: 11 }}>
                      <th style={{ padding: "6px 8px", width: 120 }}>Paket / Tarih</th>
                      <th style={{ padding: "6px 8px", width: 105 }}>Rapor No</th>
                      <th style={{ padding: "6px 8px", width: 65 }}>Sınıf</th>
                      <th style={{ padding: "6px 8px", width: 130 }}>Platform / Olay</th>
                      <th style={{ padding: "6px 8px", minWidth: 220 }}>Şüpheli Bilgileri</th>
                      <th style={{ padding: "6px 8px", width: 110 }}>Adres</th>
                      <th style={{ padding: "6px 8px", width: 150 }}>EBYS / Akıbet</th>
                    </tr>
                  </thead>
                  <tbody>
                    {g.kayitlar.map((r) => (
                      <tr key={r.raporNo} style={{ borderBottom: "1px solid var(--border-color)" }}>
                        <td style={{ padding: "6px 8px", fontSize: 11 }}>
                          {r.paketTarihi && <Tag color="blue" style={{ margin: 0 }}>{r.paketTarihi}</Tag>}
                          <div style={{ color: "var(--text-secondary)", marginTop: 2 }}>{r.kaynakEtiket}</div>
                        </td>
                        <td style={{ padding: "6px 8px", fontFamily: "monospace", fontWeight: 700 }}>{r.raporNo}</td>
                        <td style={{ padding: "6px 8px" }}>
                          {(r.contentRanking || []).length > 0
                            ? r.contentRanking.map((c) => (
                                <Tag key={c} color={c.startsWith("A") ? "red" : "orange"} style={{ margin: "0 2px 0 0", fontSize: 10.5 }}>
                                  {c}
                                </Tag>
                              ))
                            : "—"}
                        </td>
                        <td style={{ padding: "6px 8px", fontSize: 11 }}>
                          <div style={{ fontWeight: 600 }}>{r.platform || "—"}</div>
                          {r.olayZamani && <div style={{ color: "var(--text-secondary)" }}>{r.olayZamani}</div>}
                        </td>
                        <td style={{ padding: "6px 8px", fontSize: 11, lineHeight: 1.4, overflowWrap: "anywhere" }}>
                          {ESLESME_ALANLARI.filter((a) => r.alanGorunen?.[a.key]).map((a) => (
                            <div key={a.key}>
                              {a.ikon} {r.alanGorunen[a.key]}
                            </div>
                          ))}
                        </td>
                        <td style={{ padding: "6px 8px", fontWeight: 600 }}>{r.adres || "—"}</td>
                        <td style={{ padding: "6px 8px", fontSize: 11 }}>
                          {r.ebysNo && <div style={{ fontFamily: "monospace" }}>📄 {r.ebysNo}</div>}
                          {r.akibet && <Tag color="green" style={{ margin: "2px 0 0 0", fontSize: 10.5 }}>{r.akibet}</Tag>}
                          {!r.ebysNo && !r.akibet && "—"}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          ))}
        </div>
      )}

      {/* Word Raporu Özelleştirme Modalı */}
      <Modal
        open={ayarModalAcik}
        onCancel={() => setAyarModalAcik(false)}
        onOk={handleWordAyarKaydet}
        okText="Ayarları Kaydet"
        cancelText="İptal"
        width={620}
        zIndex={1260}
        title={
          <span>
            <FileWordOutlined style={{ color: "#1d4ed8", marginRight: 8 }} />
            Word (.docx) Rapor Ayarları
          </span>
        }
      >
        <div style={{ display: "flex", flexDirection: "column", gap: 12, marginTop: 8 }}>
          <div>
            <div style={{ fontSize: 12, fontWeight: 600, marginBottom: 4 }}>Kurum Üst Başlığı</div>
            <Input.TextArea
              rows={3}
              value={wordAyar.kurumBaslik}
              onChange={(e) => setWordAyar((p) => ({ ...p, kurumBaslik: e.target.value }))}
            />
          </div>
          <div>
            <div style={{ fontSize: 12, fontWeight: 600, marginBottom: 4 }}>Rapor Başlığı</div>
            <Input
              value={wordAyar.raporBaslik}
              onChange={(e) => setWordAyar((p) => ({ ...p, raporBaslik: e.target.value }))}
            />
          </div>
          <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 10 }}>
            <div>
              <div style={{ fontSize: 12, fontWeight: 600, marginBottom: 4 }}>Düzenleyen Adı Soyadı</div>
              <Input
                placeholder="Örn: Ahmet YILMAZ"
                value={wordAyar.duzenleyenAd}
                onChange={(e) => setWordAyar((p) => ({ ...p, duzenleyenAd: e.target.value }))}
              />
            </div>
            <div>
              <div style={{ fontSize: 12, fontWeight: 600, marginBottom: 4 }}>Düzenleyen Rütbe / Unvan</div>
              <Input
                placeholder="Örn: Polis Memuru - 123456"
                value={wordAyar.duzenleyenUnvan}
                onChange={(e) => setWordAyar((p) => ({ ...p, duzenleyenUnvan: e.target.value }))}
              />
            </div>
            <div>
              <div style={{ fontSize: 12, fontWeight: 600, marginBottom: 4 }}>Onaylayan Adı Soyadı</div>
              <Input
                placeholder="Örn: Mehmet KAYA"
                value={wordAyar.onaylayanAd}
                onChange={(e) => setWordAyar((p) => ({ ...p, onaylayanAd: e.target.value }))}
              />
            </div>
            <div>
              <div style={{ fontSize: 12, fontWeight: 600, marginBottom: 4 }}>Onaylayan Rütbe / Unvan</div>
              <Input
                placeholder="Örn: Komiser / Büro Amiri"
                value={wordAyar.onaylayanUnvan}
                onChange={(e) => setWordAyar((p) => ({ ...p, onaylayanUnvan: e.target.value }))}
              />
            </div>
          </div>
          <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", paddingTop: 6, borderTop: "1px solid var(--border-color)" }}>
            <span style={{ fontSize: 12.5 }}>Yalnızca eşleşen (bağlantılı) grupları rapora al</span>
            <Switch
              checked={wordAyar.sadeceEslesenler}
              onChange={(v) => setWordAyar((p) => ({ ...p, sadeceEslesenler: v }))}
            />
          </div>
          <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center" }}>
            <span style={{ fontSize: 12.5 }}>Yatay Sayfa Düzeni (A4 Landscape — Geniş Tablolar İçin Önerilen)</span>
            <Switch
              checked={wordAyar.yataySayfa}
              onChange={(v) => setWordAyar((p) => ({ ...p, yataySayfa: v }))}
            />
          </div>
        </div>
      </Modal>

      {/* Sunucu / Ağ Klasörü Gezgini Modalı */}
      <Modal
        open={yolModalAcik}
        onCancel={() => setYolModalAcik(false)}
        width={650}
        zIndex={1260}
        title={
          <span>
            <FolderOpenOutlined style={{ color: "#2563eb", marginRight: 8 }} />
            Paket Klasörü Seç (Sunucu / Ağ Yolu)
          </span>
        }
        footer={[
          <Button key="iptal" onClick={() => setYolModalAcik(false)}>
            Vazgeç
          </Button>,
          <Button
            key="ekle"
            type="primary"
            icon={<CheckCircleOutlined />}
            disabled={!gezinti.path || gezinti.kokMu}
            onClick={handleSunucuPaketEkle}
            style={{ background: "#10b981", borderColor: "#10b981", fontWeight: 600 }}
          >
            Paketi Yükle ve Analiz Et
          </Button>,
        ]}
      >
        <div style={{ display: "flex", flexDirection: "column", gap: 10 }}>
          <div style={{ display: "flex", gap: 8 }}>
            <Button
              icon={<ArrowUpOutlined />}
              disabled={gezinti.parent === null || gezintiYukleniyor}
              onClick={() => klasorGezintiYukle(gezinti.parent || "")}
            >
              Üst
            </Button>
            <Input
              value={gezintiYolMetni}
              onChange={(e) => setGezintiYolMetni(e.target.value)}
              onPressEnter={() => klasorGezintiYukle(gezintiYolMetni)}
              placeholder="Örn: \\120.60.1.226\arsiv\S3 MÜSTEHCENLİK\2026"
            />
            <Button onClick={() => klasorGezintiYukle(gezintiYolMetni)} loading={gezintiYukleniyor}>
              Git
            </Button>
          </div>
          {gezintiHata && <Alert type="error" showIcon message={gezintiHata} />}
          <div
            style={{
              maxHeight: 250,
              overflowY: "auto",
              border: "1px solid var(--border-color)",
              borderRadius: 6,
              background: "var(--bg-elevated)",
            }}
          >
            {gezintiYukleniyor ? (
              <div style={{ padding: 20, textAlign: "center" }}>
                <SyncOutlined spin /> Yükleniyor...
              </div>
            ) : (
              gezinti.klasorler.map((k) => (
                <div
                  key={k.path}
                  onClick={() => klasorGezintiYukle(k.path)}
                  style={{
                    padding: "7px 12px",
                    cursor: "pointer",
                    borderBottom: "1px solid var(--border-color)",
                    fontSize: 13,
                    display: "flex",
                    alignItems: "center",
                    gap: 8,
                  }}
                >
                  <span>{gezinti.path ? "📁" : "💽"}</span>
                  <span>{k.name}</span>
                </div>
              ))
            )}
          </div>
        </div>
      </Modal>
    </div>
  );
}
