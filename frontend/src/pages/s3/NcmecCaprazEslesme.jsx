import React, { useState, useMemo, useRef, useEffect, useCallback } from "react";
import {
  Button, Input, Tag, Modal, Alert, Progress, Tooltip, Typography, Checkbox,
  Select, Popconfirm, Switch, Radio, message
} from "antd";
import {
  FolderAddOutlined, SyncOutlined, SearchOutlined, FileExcelOutlined,
  DeleteOutlined, DatabaseOutlined, LinkOutlined, CloudDownloadOutlined,
  FolderOpenOutlined, ArrowUpOutlined, CheckCircleOutlined
} from "@ant-design/icons";
import * as XLSX from "xlsx";
import {
  ESLESME_ALANLARI,
  EK_ADLI_ALANLAR,
  TUM_ESLESME_ALANLARI,
  alanAnahtarCikar,
  adresBuyuk,
  klasordenYilBul,
  pdfdenTamBilgiOku,
  ncmecIndeksOku,
  ncmecIndeksKaydet,
  topluPdfHaritasiOku,
  arsivKumeleriniOlustur
} from "./ncmecArsivHelper.js";

const { Text } = Typography;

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

export default function NcmecCaprazEslesme({ onIndeksDegisti } = {}) {
  const [indeks, setIndeks] = useState(() => ncmecIndeksOku());
  const [topluMap, setTopluMap] = useState(() => topluPdfHaritasiOku());

  // İndeksleme durumu
  const [taraniyor, setTaraniyor] = useState(false);
  const [durumMetni, setDurumMetni] = useState("");
  const [ilerleme, setIlerleme] = useState({ mevcut: 0, toplam: 0, atlanan: 0, okunan: 0 });

  // Filtreler & görünüm
  const [arama, setArama] = useState("");
  const [yilFiltre, setYilFiltre] = useState("tumu");
  const [sadeceFarkliYil, setSadeceFarkliYil] = useState(false);
  const [sadeceFarkliKaynak, setSadeceFarkliKaynak] = useState(false);
  const [seciliAlanlar, setSeciliAlanlar] = useState(ESLESME_ALANLARI.map(a => a.key));
  const [gorunum, setGorunum] = useState("kumeler"); // "kumeler" | "tumu"

  // Sunucu / Ağ yolu ekleme modalı
  const [yolModalAcik, setYolModalAcik] = useState(false);
  const [gezinti, setGezinti] = useState({ path: "", parent: null, klasorler: [], hizliErisim: [], pdfSayisi: 0, kokMu: false });
  const [gezintiYukleniyor, setGezintiYukleniyor] = useState(false);
  const [gezintiHata, setGezintiHata] = useState("");
  const [gezintiYolMetni, setGezintiYolMetni] = useState("");
  const [yeniKaynakEtiket, setYeniKaynakEtiket] = useState("");
  const [yeniKaynakYil, setYeniKaynakYil] = useState("");

  const folderInputRef = useRef(null);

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

  const guncelleVeKaydet = useCallback((yeniIndeks) => {
    const kayitli = ncmecIndeksKaydet(yeniIndeks);
    setIndeks(kayitli);
    if (typeof onIndeksDegisti === "function") onIndeksDegisti(kayitli);
    return kayitli;
  }, [onIndeksDegisti]);

  // ── Sunucu klasör gezgini ──────────────────────────────────────────────────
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
        kokMu: !!data.kokMu
      });
      setGezintiYolMetni(data.path || "");
      if (data.path && !data.kokMu) {
        const parcalar = data.path.replace(/[\\/]+$/, "").split(/[\\/]/);
        const sonAd = parcalar[parcalar.length - 1] || data.path;
        setYeniKaynakEtiket(sonAd);
        setYeniKaynakYil(klasordenYilBul(data.path));
      }
    } catch (err) {
      setGezintiHata(err.message);
    } finally {
      setGezintiYukleniyor(false);
    }
  }, []);

  // ── Ortak PDF dizisini artımlı indeksleme motoru ───────────────────────────
  const pdfListesiniIndeksle = async ({ kaynak, pdfler, sunucuKoku = "", mevcutIndeks }) => {
    const yeniKayitlar = { ...(mevcutIndeks.kayitlar || {}) };
    const gruplar = new Map();
    for (const p of pdfler) {
      const gKey = p.kokteMi ? `__kok__/${p.name}` : p.parentRel;
      if (!gruplar.has(gKey)) {
        gruplar.set(gKey, {
          parentRel: p.kokteMi ? "" : p.parentRel,
          parentName: p.kokteMi ? kaynak.etiket : p.parentName,
          pdfler: []
        });
      }
      gruplar.get(gKey).pdfler.push(p);
    }

    // Artımlı kontrol için mevcut dosya imzaları (tamKlasor + pdfAdi + size + mtime)
    const imzaHaritasi = new Map();
    for (const rec of Object.values(yeniKayitlar)) {
      if (rec.dosyaImza) imzaHaritasi.set(rec.dosyaImza, rec);
    }

    const grupListesi = Array.from(gruplar.values());
    let okunanPdf = 0;
    let atlananPdf = 0;
    let eklenenGrup = 0;

    const diziEkle = (hedef, vals) => {
      for (const v of vals) if (v && !hedef.includes(v)) hedef.push(v);
    };

    for (let i = 0; i < grupListesi.length; i++) {
      const g = grupListesi[i];
      const tamKlasorYolu = sunucuKoku
        ? (g.parentRel ? `${sunucuKoku.replace(/[\\/]+$/, "")}\\${g.parentRel.replace(/\//g, "\\")}` : sunucuKoku)
        : (g.parentRel ? `${kaynak.yol || kaynak.etiket}/${g.parentRel}` : (kaynak.yol || kaynak.etiket));

      // İmza kontrolü: bu klasördeki PDF'lerin tamamı değişmemişse okumadan atla!
      const grupImza = g.pdfler
        .map(p => `${tamKlasorYolu.toLowerCase()}|${p.name.toLowerCase()}|${p.size || 0}|${p.mtimeMs || 0}`)
        .sort()
        .join(";;");

      if (imzaHaritasi.has(grupImza)) {
        atlananPdf += g.pdfler.length;
        eklenenGrup++;
        setIlerleme({ mevcut: i + 1, toplam: grupListesi.length, atlanan: atlananPdf, okunan: okunanPdf });
        continue;
      }

      setDurumMetni(`[${kaynak.etiket}] İndeksleniyor (${i + 1} / ${grupListesi.length}): ${g.parentName}`);
      setIlerleme({ mevcut: i + 1, toplam: grupListesi.length, atlanan: atlananPdf, okunan: okunanPdf });

      const ncmecNolar = new Set();
      const sayisalNolar = new Set();
      const genelNolar = new Set();
      const pdfAlan = {};
      for (const a of TUM_ESLESME_ALANLARI) pdfAlan[a.key] = [];
      const pdfRankings = [];
      let pdfAdres = "";
      let pdfPlatform = "";
      let pdfOlayZamani = "";

      for (const p of g.pdfler) {
        okunanPdf++;
        const sNo = sayisalPdfNoAl(p.name);
        let icerikNo = "";
        let ncmecMi = false;
        try {
          let buf = null;
          if (p.rawFile) {
            buf = await p.rawFile.arrayBuffer();
          } else if (sunucuKoku) {
            const r = await fetch(`/api/s3/ncmec-duzenleme/pdf?root=${encodeURIComponent(sunucuKoku)}&rel=${encodeURIComponent(p.relativePath)}`);
            if (r.ok) buf = await r.arrayBuffer();
          }
          if (buf) {
            const icerik = await pdfdenTamBilgiOku(buf);
            ncmecMi = Boolean(icerik.ncmecMi);
            if (icerik.raporNo) icerikNo = icerik.raporNo;
            if (icerik.adres && !pdfAdres) pdfAdres = icerik.adres;
            if (icerik.platform && !pdfPlatform) pdfPlatform = icerik.platform;
            if (icerik.olayZamani && !pdfOlayZamani) pdfOlayZamani = icerik.olayZamani;
            for (const a of TUM_ESLESME_ALANLARI) {
              if (icerik[a.key]) diziEkle(pdfAlan[a.key], alanAnahtarCikar(a.key, icerik[a.key]).gorunen);
            }
            if (Array.isArray(icerik.contentRanking)) diziEkle(pdfRankings, icerik.contentRanking);
          }
        } catch { /* sessiz */ }

        if (ncmecMi && (icerikNo || sNo)) ncmecNolar.add(icerikNo || sNo);
        else if (sNo) sayisalNolar.add(sNo);
        else {
          const yedek = icerikNo || p.raporAdaylari?.[0] || "";
          if (yedek) genelNolar.add(yedek);
        }
      }

      const secili = ncmecNolar.size > 0 ? ncmecNolar : sayisalNolar.size > 0 ? sayisalNolar : genelNolar;
      const nolar = [...secili];
      if (nolar.length !== 1) continue;

      const raporNo = nolar[0];
      const gorunen = {};
      const anahtar = {};
      for (const a of TUM_ESLESME_ALANLARI) {
        const obj = alanAnahtarCikar(a.key, pdfAlan[a.key].join(", "));
        gorunen[a.key] = obj.gorunen.join(", ");
        anahtar[a.key] = obj.anahtarlar;
      }
      pdfRankings.sort((a, b) => a.localeCompare(b, "en", { numeric: true }));

      // Klasör adında yazılı ilçe/adres varsa yedek olarak sakla (ör. "138-221717297-B2 ZİLE")
      const kayitYil = kaynak.yil || klasordenYilBul(tamKlasorYolu, pdfOlayZamani);

      yeniKayitlar[raporNo] = {
        raporNo,
        yil: kayitYil,
        kaynakId: kaynak.id,
        kaynakEtiket: kaynak.etiket,
        klasorYolu: tamKlasorYolu,
        klasorAdi: g.parentName,
        pdfAdi: g.pdfler.map(p => p.name).join(", "),
        dosyaImza: grupImza,
        platform: pdfPlatform,
        olayZamani: pdfOlayZamani,
        adres: pdfAdres,
        contentRanking: pdfRankings,
        telefonVar: (anahtar.telefon || []).length > 0,
        alanGorunen: gorunen,
        alanAnahtar: anahtar,
        guncellemeTarihi: new Date().toISOString()
      };
      eklenenGrup++;
    }

    const guncelKaynaklar = mevcutIndeks.kaynaklar.some(k => k.id === kaynak.id)
      ? mevcutIndeks.kaynaklar.map(k => k.id === kaynak.id
          ? { ...k, sonTarama: new Date().toISOString(), raporSayisi: eklenenGrup }
          : k)
      : [...mevcutIndeks.kaynaklar, { ...kaynak, sonTarama: new Date().toISOString(), raporSayisi: eklenenGrup }];

    return {
      indeks: { kaynaklar: guncelKaynaklar, kayitlar: yeniKayitlar },
      okunanPdf,
      atlananPdf,
      eklenenGrup
    };
  };

  // ── Sunucu / Ağ yolundaki tek kaynağı artımlı tara ─────────────────────────
  const handleSunucuKaynagiTara = async (kaynak, tabanIndeks = null) => {
    if (!kaynak?.yol) {
      message.warning("Bu kaynak yalnızca tarayıcı klasör seçimiyle eklendi; güncellemek için Windows penceresinden tekrar seçin.");
      return;
    }
    setTaraniyor(true);
    setDurumMetni(`[${kaynak.etiket}] Klasör taranıyor...`);
    setIlerleme({ mevcut: 0, toplam: 0, atlanan: 0, okunan: 0 });
    try {
      const res = await fetch("/api/s3/ncmec-duzenleme/tara", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ folderPath: kaynak.yol })
      });
      const data = await res.json();
      if (!res.ok || !data.success) throw new Error(data.error || "Klasör taranamadı.");
      if (data.count === 0) {
        message.info(`"${kaynak.etiket}" içinde PDF bulunamadı.`);
        return;
      }
      const aktifIndeks = tabanIndeks || ncmecIndeksOku();
      const sonuc = await pdfListesiniIndeksle({
        kaynak: { ...kaynak, yol: data.root },
        pdfler: data.pdfs,
        sunucuKoku: data.root,
        mevcutIndeks: aktifIndeks
      });
      guncelleVeKaydet(sonuc.indeks);
      message.success(
        `"${kaynak.etiket}" güncellendi: ${sonuc.eklenenGrup} rapor (${sonuc.okunanPdf} yeni PDF okundu, ${sonuc.atlananPdf} değişmemiş PDF atlandı).`
      );
      return sonuc.indeks;
    } catch (err) {
      Modal.error({ title: "Arşiv İndeksleme Hatası", content: err.message, okText: "Tamam" });
      return null;
    } finally {
      setTaraniyor(false);
      setDurumMetni("");
    }
  };

  // ── Tüm sunucu kaynaklarını tek tıkla artımlı güncelle ─────────────────────
  const handleTumArsiviGuncelle = async () => {
    const sunucuKaynaklari = indeks.kaynaklar.filter(k => k.yol && k.sunucuYoluMu !== false);
    if (sunucuKaynaklari.length === 0) {
      message.warning("Otomatik güncellenecek kayıtlı klasör yolu bulunmuyor. Önce arşiv klasörü ekleyin.");
      return;
    }
    let cur = ncmecIndeksOku();
    for (const k of sunucuKaynaklari) {
      const guncel = await handleSunucuKaynagiTara(k, cur);
      if (guncel) cur = guncel;
    }
  };

  // ── Windows klasör penceresinden doğrudan arşiv klasörü ekle ───────────────
  const handleWindowsKlasorSecildi = async (e) => {
    const tumDosyalar = Array.from(e.target.files || []);
    if (e.target) e.target.value = "";
    if (tumDosyalar.length === 0) return;

    const ilkRel = String(tumDosyalar[0].webkitRelativePath || tumDosyalar[0].name || "").replace(/\\/g, "/");
    const anaAd = ilkRel.includes("/") ? ilkRel.split("/")[0] : ilkRel;
    const prefix = anaAd + "/";

    const pdfler = [];
    const ornekRelYollar = [];
    for (const f of tumDosyalar) {
      const relHam = String(f.webkitRelativePath || f.name || "").replace(/\\/g, "/");
      const rel = relHam.startsWith(prefix) ? relHam.slice(prefix.length) : relHam;
      if (ornekRelYollar.length < 5 && rel) ornekRelYollar.push(rel);
      const adAlt = (f.name || "").toLowerCase();
      if (adAlt.endsWith(".pdf") && !adAlt.startsWith("~$")) {
        const parcalar = rel.split("/").filter(Boolean);
        parcalar.pop();
        const parentRel = parcalar.join("/");
        const parentName = parcalar.length > 0 ? parcalar[parcalar.length - 1] : anaAd;
        pdfler.push({
          name: f.name,
          relativePath: rel,
          parentRel,
          parentName,
          kokteMi: !parentRel,
          size: f.size || 0,
          mtimeMs: Math.round(f.lastModified || 0),
          raporAdaylari: [
            ...raporNoAdaylariYerel(f.name),
            ...raporNoAdaylariYerel(parentName)
          ].filter((v, i, a) => a.indexOf(v) === i),
          rawFile: f
        });
      }
    }

    if (pdfler.length === 0) {
      message.warning(`"${anaAd}" klasöründe hiç PDF bulunamadı.`);
      return;
    }

    setTaraniyor(true);
    setDurumMetni(`"${anaAd}" klasör yolu doğrulanıyor...`);

    let cozulenYol = "";
    try {
      const ipuclar = indeks.kaynaklar.map(k => k.yol).filter(Boolean);
      const res = await fetch("/api/s3/ncmec-duzenleme/klasor-bul", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ klasorAdi: anaAd, ornekRelYollar, ipucuYollar: ipuclar })
      });
      const data = await res.json();
      if (res.ok && data?.success && data.path) cozulenYol = data.path;
    } catch { /* sessiz */ }

    const yil = klasordenYilBul(cozulenYol || anaAd);
    const mevcutKaynak = indeks.kaynaklar.find(
      k => (cozulenYol && k.yol && k.yol.toLowerCase() === cozulenYol.toLowerCase()) || k.etiket.toLowerCase() === anaAd.toLowerCase()
    );
    const kaynak = mevcutKaynak || {
      id: `kaynak_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
      etiket: anaAd,
      yol: cozulenYol || anaAd,
      yil,
      sunucuYoluMu: Boolean(cozulenYol)
    };

    try {
      const sonuc = await pdfListesiniIndeksle({
        kaynak,
        pdfler,
        sunucuKoku: cozulenYol,
        mevcutIndeks: ncmecIndeksOku()
      });
      guncelleVeKaydet(sonuc.indeks);
      message.success(
        `"${kaynak.etiket}" (${yil}) arşive eklendi: ${sonuc.eklenenGrup} rapor (${sonuc.okunanPdf} yeni okundu, ${sonuc.atlananPdf} atlandı).`
      );
    } catch (err) {
      Modal.error({ title: "İndeksleme Hatası", content: err.message, okText: "Tamam" });
    } finally {
      setTaraniyor(false);
      setDurumMetni("");
    }
  };

  // ── Sunucu gezgininden seçilen klasörü arşive ekle ve tara ─────────────────
  const handleSunucuKaynakEkleOnayla = async () => {
    if (!gezinti.path || gezinti.kokMu) return;
    const etiket = (yeniKaynakEtiket || gezinti.path.split(/[\\/]/).pop() || "NCMEC Arşivi").trim();
    const yil = (yeniKaynakYil || klasordenYilBul(gezinti.path)).trim();
    const mevcut = indeks.kaynaklar.find(k => k.yol && k.yol.toLowerCase() === gezinti.path.toLowerCase());
    const kaynak = mevcut
      ? { ...mevcut, etiket, yil, sunucuYoluMu: true }
      : {
          id: `kaynak_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
          etiket,
          yol: gezinti.path,
          yil,
          sunucuYoluMu: true
        };
    setYolModalAcik(false);
    await handleSunucuKaynagiTara(kaynak);
  };

  // ── Toplu PDF Okuma (NCMEC) kayıtlarını arşive birleştir ───────────────────
  const handleTopluPdfDahilEt = () => {
    const tMap = topluPdfHaritasiOku();
    setTopluMap(tMap);
    const liste = Object.values(tMap);
    if (liste.length === 0) {
      message.info("Toplu PDF Okuma (NCMEC) bölümünde henüz kayıt bulunmuyor.");
      return;
    }

    const cur = ncmecIndeksOku();
    const yeniKayitlar = { ...cur.kayitlar };
    let eklenen = 0;
    let zenginlestirilen = 0;

    for (const t of liste) {
      const mevcut = yeniKayitlar[t.raporNo];
      const gorunen = { ...(mevcut?.alanGorunen || {}) };
      const anahtar = { ...(mevcut?.alanAnahtar || {}) };

      const alanEslestir = (key, deger) => {
        if (!deger) return;
        const birlesik = alanAnahtarCikar(key, [gorunen[key] || "", deger].filter(Boolean).join(", "));
        gorunen[key] = birlesik.gorunen.join(", ");
        anahtar[key] = birlesik.anahtarlar;
      };
      alanEslestir("telefon", t.telefon);
      alanEslestir("isim", t.adiSoyadi);
      alanEslestir("kullaniciAdi", t.kullaniciAdi);
      alanEslestir("eposta", t.eposta);

      if (mevcut) {
        yeniKayitlar[t.raporNo] = {
          ...mevcut,
          adres: mevcut.adres || t.adres || "",
          platform: mevcut.platform || t.platform || "",
          olayZamani: mevcut.olayZamani || t.olayZamani || "",
          telefonVar: (anahtar.telefon || []).length > 0,
          alanGorunen: gorunen,
          alanAnahtar: anahtar
        };
        zenginlestirilen++;
      } else {
        const yil = klasordenYilBul("", t.olayZamani);
        yeniKayitlar[t.raporNo] = {
          raporNo: t.raporNo,
          yil,
          kaynakId: "toplu_pdf_okuma",
          kaynakEtiket: "Toplu PDF Okuma",
          klasorYolu: "Toplu PDF Okuma (NCMEC)",
          klasorAdi: t.raporNo,
          pdfAdi: `${t.raporNo}.pdf`,
          platform: t.platform || "",
          olayZamani: t.olayZamani || "",
          adres: t.adres ? adresBuyuk(t.adres) : "",
          contentRanking: [],
          telefonVar: (anahtar.telefon || []).length > 0,
          alanGorunen: gorunen,
          alanAnahtar: anahtar,
          guncellemeTarihi: new Date().toISOString()
        };
        eklenen++;
      }
    }

    const kaynaklar = cur.kaynaklar.some(k => k.id === "toplu_pdf_okuma")
      ? cur.kaynaklar.map(k => k.id === "toplu_pdf_okuma" ? { ...k, sonTarama: new Date().toISOString(), raporSayisi: liste.length } : k)
      : [...cur.kaynaklar, { id: "toplu_pdf_okuma", etiket: "Toplu PDF Okuma (NCMEC)", yol: "", yil: "Tümü", sunucuYoluMu: false, sonTarama: new Date().toISOString(), raporSayisi: liste.length }];

    guncelleVeKaydet({ kaynaklar, kayitlar: yeniKayitlar });
    message.success(`Toplu PDF Okuma eşitlendi: ${eklenen} yeni kayıt eklendi, ${zenginlestirilen} mevcut kayıt EBYS/adres/şüpheli bilgileriyle zenginleştirildi.`);
  };

  // ── Kaynak sil ─────────────────────────────────────────────────────────────
  const handleKaynakSil = (kaynakId) => {
    const cur = ncmecIndeksOku();
    const yeniKayitlar = {};
    for (const [no, rec] of Object.entries(cur.kayitlar)) {
      if (rec.kaynakId !== kaynakId) yeniKayitlar[no] = rec;
    }
    const yeniKaynaklar = cur.kaynaklar.filter(k => k.id !== kaynakId);
    guncelleVeKaydet({ kaynaklar: yeniKaynaklar, kayitlar: yeniKayitlar });
    message.success("Arşiv kaynağı ve kayıtları indeksten kaldırıldı.");
  };

  const handleTumIndeksiTemizle = () => {
    guncelleVeKaydet({ kaynaklar: [], kayitlar: {} });
    message.success("Tüm NCMEC arşiv indeksi temizlendi.");
  };

  // ── İstatistikler ve Kümeler ───────────────────────────────────────────────
  const tumKayitlar = useMemo(() => Object.values(indeks.kayitlar || {}), [indeks]);

  const yilDagilimi = useMemo(() => {
    const map = {};
    for (const r of tumKayitlar) {
      const y = r.yil || "Bilinmiyor";
      map[y] = (map[y] || 0) + 1;
    }
    return Object.entries(map).sort((a, b) => a[0].localeCompare(b[0]));
  }, [tumKayitlar]);

  const tumKumeler = useMemo(
    () => arsivKumeleriniOlustur(tumKayitlar, seciliAlanlar, topluMap),
    [tumKayitlar, seciliAlanlar, topluMap]
  );

  const filtrelenmisKumeler = useMemo(() => {
    const q = arama.trim().toLocaleLowerCase("tr-TR");
    return tumKumeler.filter(k => {
      if (sadeceFarkliYil && !k.yillarArasiMi) return false;
      if (sadeceFarkliKaynak && !k.farkliKaynakMi) return false;
      if (yilFiltre !== "tumu" && !k.yillar.includes(yilFiltre)) return false;
      if (!q) return true;
      const metin = [
        ...k.ortakAlanlar.flatMap(a => a.degerler || []),
        ...k.kayitlar.flatMap(r => [
          r.raporNo, r.yil, r.kaynakEtiket, r.klasorYolu, r.adres, r.platform, r.ebysNo, r.akibet,
          ...TUM_ESLESME_ALANLARI.map(a => r.alanGorunen?.[a.key] || "")
        ])
      ].join(" ").toLocaleLowerCase("tr-TR");
      return metin.includes(q);
    });
  }, [tumKumeler, arama, yilFiltre, sadeceFarkliYil, sadeceFarkliKaynak]);

  const filtrelenmisTekilKayitlar = useMemo(() => {
    const q = arama.trim().toLocaleLowerCase("tr-TR");
    return tumKayitlar
      .map(r => {
        const t = topluMap[r.raporNo];
        return { ...r, adres: r.adres || t?.adres || "", ebysNo: t?.ebysNo || "", akibet: t?.akibet || "" };
      })
      .filter(r => {
        if (yilFiltre !== "tumu" && r.yil !== yilFiltre) return false;
        if (!q) return true;
        const metin = [
          r.raporNo, r.yil, r.kaynakEtiket, r.klasorYolu, r.adres, r.platform, r.ebysNo, r.akibet,
          (r.contentRanking || []).join(" "),
          ...TUM_ESLESME_ALANLARI.map(a => r.alanGorunen?.[a.key] || "")
        ].join(" ").toLocaleLowerCase("tr-TR");
        return metin.includes(q);
      })
      .sort((a, b) => String(b.yil || "").localeCompare(String(a.yil || "")) || (Number(b.raporNo) || 0) - (Number(a.raporNo) || 0));
  }, [tumKayitlar, topluMap, arama, yilFiltre]);

  const kpi = useMemo(() => ({
    toplam: tumKayitlar.length,
    telVar: tumKayitlar.filter(r => r.telefonVar).length,
    telYok: tumKayitlar.filter(r => !r.telefonVar).length,
    grupSayisi: tumKumeler.length,
    yillarArasiGrup: tumKumeler.filter(k => k.yillarArasiMi).length,
    eslesenRapor: tumKumeler.reduce((t, k) => t + k.toplamRapor, 0)
  }), [tumKayitlar, tumKumeler]);

  // ── Excel'e Aktar ──────────────────────────────────────────────────────────
  const handleExcelAktar = () => {
    const satirlar = [];
    if (gorunum === "kumeler") {
      if (filtrelenmisKumeler.length === 0) {
        message.warning("Dışa aktarılacak çapraz eşleşme grubu bulunmuyor.");
        return;
      }
      for (const g of filtrelenmisKumeler) {
        const ortakOzet = g.ortakAlanlar.map(a => `${a.etiket}: ${a.degerler.join(", ")}`).join(" | ");
        for (const r of g.kayitlar) {
          satirlar.push({
            "Grup No": `Grup #${g.grupNo}`,
            "Kapsam": g.yillarArasiMi ? `Yıllar Arası (${g.yillar.join(" - ")})` : g.farkliKaynakMi ? "Farklı Klasörler" : "Aynı Klasör",
            "Ortak Eşleşme Nedeni": ortakOzet,
            "Yıl": r.yil || "",
            "Rapor No": r.raporNo || "",
            "Sınıf": (r.contentRanking || []).join("-"),
            "Telefon Durumu": r.telefonVar ? "Telefon Var" : "Telefon Yok",
            "Telefon": r.alanGorunen?.telefon || "",
            "Adı Soyadı": r.alanGorunen?.isim || "",
            "Kullanıcı Adı": r.alanGorunen?.kullaniciAdi || "",
            "E-Posta": r.alanGorunen?.eposta || "",
            "ESP User ID": r.alanGorunen?.espId || "",
            "Profil URL": r.alanGorunen?.url || "",
            "Platform": r.platform || "",
            "Olay Zamanı": r.olayZamani || "",
            "Adres": r.adres || "",
            "EBYS No": r.ebysNo || "",
            "Akıbet": r.akibet || "",
            "Arşiv Kaynağı": r.kaynakEtiket || "",
            "Klasör Yolu": r.klasorYolu || ""
          });
        }
      }
    } else {
      if (filtrelenmisTekilKayitlar.length === 0) {
        message.warning("Dışa aktarılacak kayıt bulunmuyor.");
        return;
      }
      for (const r of filtrelenmisTekilKayitlar) {
        satirlar.push({
          "Yıl": r.yil || "",
          "Rapor No": r.raporNo || "",
          "Sınıf": (r.contentRanking || []).join("-"),
          "Telefon Durumu": r.telefonVar ? "Telefon Var" : "Telefon Yok",
          "Telefon": r.alanGorunen?.telefon || "",
          "Adı Soyadı": r.alanGorunen?.isim || "",
          "Kullanıcı Adı": r.alanGorunen?.kullaniciAdi || "",
          "E-Posta": r.alanGorunen?.eposta || "",
          "ESP User ID": r.alanGorunen?.espId || "",
          "Profil URL": r.alanGorunen?.url || "",
          "Platform": r.platform || "",
          "Olay Zamanı": r.olayZamani || "",
          "Adres": r.adres || "",
          "EBYS No": r.ebysNo || "",
          "Akıbet": r.akibet || "",
          "Arşiv Kaynağı": r.kaynakEtiket || "",
          "Klasör Yolu": r.klasorYolu || ""
        });
      }
    }

    const ws = XLSX.utils.json_to_sheet(satirlar);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, gorunum === "kumeler" ? "Capraz_Eslesmeler" : "NCMEC_Arsiv");
    const ad = gorunum === "kumeler"
      ? `NCMEC_Capraz_Eslesme_${new Date().toISOString().slice(0, 10)}.xlsx`
      : `NCMEC_Arsiv_Indeks_${new Date().toISOString().slice(0, 10)}.xlsx`;
    XLSX.writeFile(wb, ad);
    message.success(`${satirlar.length} satır Excel'e aktarıldı.`);
  };

  const kartStil = {
    background: "var(--bg-surface)",
    border: "1px solid var(--border-color)",
    borderRadius: 12,
    padding: "16px 20px",
    boxShadow: "var(--shadow-sm)"
  };

  return (
    <div style={{ display: "flex", flexDirection: "column", gap: 16 }}>
      <input
        ref={folderInputRef}
        type="file"
        webkitdirectory="true"
        directory="true"
        multiple
        style={{ display: "none" }}
        onChange={handleWindowsKlasorSecildi}
      />

      {/* 1. Arşiv Kaynakları ve İndeksleme Paneli */}
      <div style={{ ...kartStil, display: "flex", flexDirection: "column", gap: 12 }}>
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", flexWrap: "wrap", gap: 10 }}>
          <div>
            <div style={{ fontSize: 15, fontWeight: 700, color: "var(--text-primary)" }}>
              <DatabaseOutlined style={{ color: "#ea580c", marginRight: 8 }} />
              Merkezi NCMEC Arşiv İndeksi (2025 / 2026 / Tüm Klasörler)
            </div>
            <div style={{ fontSize: 12, color: "var(--text-secondary)", marginTop: 2 }}>
              Farklı yıl ve klasörlerdeki NCMEC PDF'leri bir kez okunup ortak veritabanına (`s3.sqlite`) indekslenir; sonraki güncellemelerde yalnızca yeni eklenen PDF'ler taranır.
            </div>
          </div>

          <div style={{ display: "flex", gap: 8, flexWrap: "wrap" }}>
            <Button
              type="primary"
              icon={<FolderAddOutlined />}
              onClick={() => folderInputRef.current?.click()}
              disabled={taraniyor}
              style={{ background: "linear-gradient(135deg, #ea580c, #c2410c)", borderColor: "#c2410c", fontWeight: 600 }}
            >
              Arşiv Klasörü Ekle (Windows)
            </Button>
            <Button
              icon={<FolderOpenOutlined style={{ color: "#2563eb" }} />}
              onClick={() => {
                setYolModalAcik(true);
                setYeniKaynakEtiket("");
                setYeniKaynakYil("");
                klasorGezintiYukle("");
              }}
              disabled={taraniyor}
            >
              Ağ / Sunucu Klasörü Ekle
            </Button>
            <Button
              icon={<SyncOutlined spin={taraniyor} />}
              onClick={handleTumArsiviGuncelle}
              disabled={taraniyor || indeks.kaynaklar.filter(k => k.yol && k.sunucuYoluMu !== false).length === 0}
            >
              Tüm Arşivi Güncelle
            </Button>
            <Tooltip title="Toplu PDF Okuma (NCMEC) bölümündeki kayıtları ve EBYS/Akıbet bilgilerini indekse dahil eder">
              <Button icon={<CloudDownloadOutlined style={{ color: "#16a34a" }} />} onClick={handleTopluPdfDahilEt} disabled={taraniyor}>
                Toplu PDF'ten Eşitle
              </Button>
            </Tooltip>
            {tumKayitlar.length > 0 && (
              <Popconfirm
                title="Tüm Arşiv İndeksini Temizle"
                description="Veritabanındaki indeks kayıtları silinecek (diskteki PDF/klasörlerinize dokunulmaz). Emin misiniz?"
                onConfirm={handleTumIndeksiTemizle}
                okText="Evet, Temizle"
                cancelText="Vazgeç"
                okButtonProps={{ danger: true }}
              >
                <Button danger icon={<DeleteOutlined />} disabled={taraniyor}>İndeksi Sıfırla</Button>
              </Popconfirm>
            )}
          </div>
        </div>

        {/* Kayıtlı kaynak klasörler listesi */}
        {indeks.kaynaklar.length > 0 ? (
          <div style={{ display: "flex", flexDirection: "column", gap: 6 }}>
            {indeks.kaynaklar.map(k => (
              <div
                key={k.id}
                style={{
                  display: "flex", alignItems: "center", gap: 10, flexWrap: "wrap",
                  padding: "8px 12px", borderRadius: 8, background: "var(--bg-elevated)", border: "1px solid var(--border-color)", fontSize: 12
                }}
              >
                <Tag color="orange" style={{ margin: 0, fontWeight: 700 }}>{k.yil || "—"}</Tag>
                <span style={{ fontWeight: 700 }}>{k.etiket}</span>
                {k.yol && (
                  <span style={{ color: "var(--text-secondary)", fontFamily: "monospace", fontSize: 11.5, flex: 1, minWidth: 180, overflowWrap: "anywhere" }}>
                    {k.yol}
                  </span>
                )}
                <Tag color="blue" style={{ margin: 0 }}>{k.raporSayisi || 0} rapor</Tag>
                {k.sonTarama && (
                  <span style={{ fontSize: 11, color: "var(--text-secondary)" }}>
                    Son: {new Date(k.sonTarama).toLocaleString("tr-TR")}
                  </span>
                )}
                {k.yol && k.sunucuYoluMu !== false && (
                  <Button size="small" icon={<SyncOutlined />} onClick={() => handleSunucuKaynagiTara(k)} disabled={taraniyor}>
                    Güncelle
                  </Button>
                )}
                <Popconfirm
                  title="Kaynağı İndeksten Kaldır"
                  description="Yalnızca indeksteki kayıtlar silinir, diskteki dosyalara dokunulmaz."
                  onConfirm={() => handleKaynakSil(k.id)}
                  okText="Kaldır"
                  cancelText="Vazgeç"
                >
                  <Button size="small" danger type="text" icon={<DeleteOutlined />} disabled={taraniyor} />
                </Popconfirm>
              </div>
            ))}
          </div>
        ) : (
          <Alert
            type="info"
            showIcon
            message="Henüz arşiv klasörü indekslenmedi."
            description='2025 ve 2026 NCMEC klasörlerinizi yukarıdaki "Arşiv Klasörü Ekle (Windows)" veya ağ paylaşımları (\\120.60.1.226\...) için "Ağ / Sunucu Klasörü Ekle" butonlarıyla ekleyin.'
          />
        )}

        {taraniyor && (
          <div style={{ padding: "10px 14px", background: "rgba(37, 99, 235, 0.06)", borderRadius: 8, border: "1px solid rgba(37, 99, 235, 0.2)" }}>
            <div style={{ display: "flex", justifyContent: "space-between", fontSize: 12.5, fontWeight: 600, color: "#2563eb", marginBottom: 6, flexWrap: "wrap", gap: 6 }}>
              <span><SyncOutlined spin style={{ marginRight: 6 }} />{durumMetni}</span>
              <span>
                {ilerleme.toplam > 0 ? `%${Math.round((ilerleme.mevcut / ilerleme.toplam) * 100)}` : ""}{" "}
                (Yeni okunan: {ilerleme.okunan}, Atlanan: {ilerleme.atlanan})
              </span>
            </div>
            <Progress
              percent={ilerleme.toplam > 0 ? Math.round((ilerleme.mevcut / ilerleme.toplam) * 100) : 0}
              status="active" showInfo={false} strokeColor={{ "0%": "#ea580c", "100%": "#2563eb" }}
            />
          </div>
        )}
      </div>

      {/* 2. KPI Kartları */}
      <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(185px, 1fr))", gap: 12 }}>
        <div style={{ ...kartStil, padding: "12px 16px" }}>
          <div style={{ fontSize: 11.5, color: "var(--text-secondary)" }}>İndekslenmiş Toplam Rapor</div>
          <div style={{ fontSize: 22, fontWeight: 700, color: "#2563eb" }}>{kpi.toplam}</div>
          <div style={{ display: "flex", gap: 4, flexWrap: "wrap", marginTop: 4 }}>
            {yilDagilimi.map(([y, c]) => <Tag key={y} style={{ margin: 0, fontSize: 11 }}>{y}: <b>{c}</b></Tag>)}
          </div>
        </div>
        <div style={{ ...kartStil, padding: "12px 16px" }}>
          <div style={{ fontSize: 11.5, color: "var(--text-secondary)" }}>Ortak Şüpheli Grubu</div>
          <div style={{ fontSize: 22, fontWeight: 700, color: "#ea580c" }}>{kpi.grupSayisi}</div>
          <div style={{ fontSize: 11.5, color: "var(--text-secondary)", marginTop: 4 }}>Toplam <b>{kpi.eslesenRapor}</b> rapor bağlantılı</div>
        </div>
        <div style={{ ...kartStil, padding: "12px 16px" }}>
          <div style={{ fontSize: 11.5, color: "var(--text-secondary)" }}>Yıllar Arası Eşleşen (2025 ↔ 2026)</div>
          <div style={{ fontSize: 22, fontWeight: 700, color: "#dc2626" }}>{kpi.yillarArasiGrup}</div>
          <div style={{ fontSize: 11.5, color: "var(--text-secondary)", marginTop: 4 }}>Farklı yıllarda tekrar eden şüpheliler</div>
        </div>
        <div style={{ ...kartStil, padding: "12px 16px" }}>
          <div style={{ fontSize: 11.5, color: "var(--text-secondary)" }}>Telefon Durumu</div>
          <div style={{ fontSize: 15, fontWeight: 700, marginTop: 6, display: "flex", gap: 10 }}>
            <span style={{ color: "#16a34a" }}>📞 Var: {kpi.telVar}</span>
            <span style={{ color: "var(--text-secondary)" }}>📵 Yok: {kpi.telYok}</span>
          </div>
        </div>
      </div>

      {/* 3. Çapraz Sorgu & Eşleşme Kriterleri */}
      <div style={{ ...kartStil, display: "flex", flexDirection: "column", gap: 12 }}>
        <div style={{ display: "flex", gap: 10, flexWrap: "wrap", alignItems: "center" }}>
          <Input
            prefix={<SearchOutlined style={{ color: "var(--text-secondary)" }} />}
            value={arama}
            onChange={e => setArama(e.target.value)}
            allowClear
            placeholder="Tüm yıllarda ara: Telefon, İsim, Kullanıcı Adı, E-Posta, ID, URL, Rapor No, IP, MD5, EBYS..."
            style={{ flex: "1 1 320px", maxWidth: 480 }}
          />
          <Select
            value={yilFiltre}
            onChange={setYilFiltre}
            style={{ minWidth: 135 }}
            options={[
              { value: "tumu", label: "Tüm Yıllar" },
              ...yilDagilimi.map(([y, c]) => ({ value: y, label: `${y} (${c})` }))
            ]}
          />
          <Radio.Group value={gorunum} onChange={e => setGorunum(e.target.value)} optionType="button" buttonStyle="solid">
            <Radio.Button value="kumeler">🔗 Eşleşen Kümeler ({filtrelenmisKumeler.length})</Radio.Button>
            <Radio.Button value="tumu">📋 Tüm Raporlar ({filtrelenmisTekilKayitlar.length})</Radio.Button>
          </Radio.Group>
          <Button
            icon={<FileExcelOutlined style={{ color: "#16a34a" }} />}
            onClick={handleExcelAktar}
            style={{ marginLeft: "auto", fontWeight: 600, borderColor: "#bbf7d0" }}
          >
            Excel'e Aktar (.xlsx)
          </Button>
        </div>

        {gorunum === "kumeler" && (
          <div style={{ display: "flex", gap: 14, flexWrap: "wrap", alignItems: "center", paddingTop: 4, borderTop: "1px dashed var(--border-color)" }}>
            <span style={{ fontSize: 12, fontWeight: 600 }}>Eşleşme Alanları:</span>
            <Checkbox.Group
              value={seciliAlanlar}
              onChange={(vals) => setSeciliAlanlar(vals.length > 0 ? vals : ["telefon"])}
              options={TUM_ESLESME_ALANLARI.map(a => ({ label: `${a.ikon} ${a.etiket}`, value: a.key }))}
            />
            <div style={{ display: "flex", gap: 12, marginLeft: "auto", flexWrap: "wrap", alignItems: "center" }}>
              <label style={{ fontSize: 12, display: "flex", alignItems: "center", gap: 6, cursor: "pointer" }}>
                <Switch size="small" checked={sadeceFarkliYil} onChange={setSadeceFarkliYil} />
                <b>Sadece Farklı Yıl (2025 ↔ 2026)</b>
              </label>
              <label style={{ fontSize: 12, display: "flex", alignItems: "center", gap: 6, cursor: "pointer" }}>
                <Switch size="small" checked={sadeceFarkliKaynak} onChange={setSadeceFarkliKaynak} />
                Sadece Farklı Klasörler
              </label>
            </div>
          </div>
        )}
      </div>

      {/* 4. Sonuç Görünümü */}
      {gorunum === "kumeler" ? (
        filtrelenmisKumeler.length === 0 ? (
          <div style={{ ...kartStil, textAlign: "center", padding: "42px 20px", color: "var(--text-secondary)" }}>
            <div style={{ fontSize: 30, marginBottom: 8 }}>🔎</div>
            <div style={{ fontSize: 14, fontWeight: 600, color: "var(--text-primary)" }}>
              {tumKayitlar.length === 0 ? "Henüz indekslenmiş rapor bulunmuyor" : "Seçili filtrelere uyan ortak şüpheli grubu bulunamadı"}
            </div>
            <div style={{ fontSize: 12, marginTop: 4 }}>
              Yukarıdan 2025 ve 2026 klasörlerinizi ekleyip indekslediğinizde tüm ortak şüpheliler otomatik gruplanır.
            </div>
          </div>
        ) : (
          <div style={{ display: "flex", flexDirection: "column", gap: 12 }}>
            {filtrelenmisKumeler.map(g => (
              <div
                key={g.id}
                style={{
                  ...kartStil,
                  padding: 0,
                  overflow: "hidden",
                  borderLeft: g.yillarArasiMi ? "4px solid #dc2626" : "4px solid #ea580c"
                }}
              >
                <div
                  style={{
                    padding: "10px 14px",
                    background: g.yillarArasiMi ? "rgba(220, 38, 38, 0.06)" : "var(--bg-elevated)",
                    borderBottom: "1px solid var(--border-color)",
                    display: "flex", alignItems: "center", gap: 8, flexWrap: "wrap"
                  }}
                >
                  <Tag color={g.yillarArasiMi ? "red" : "volcano"} style={{ margin: 0, fontWeight: 700 }}>
                    <LinkOutlined /> Grup #{g.grupNo} ({g.toplamRapor} Rapor)
                  </Tag>
                  {g.yillarArasiMi ? (
                    <Tag color="red" style={{ margin: 0, fontWeight: 700 }}>
                      🔥 Yıllar Arası ({g.yillar.join(" ↔ ")})
                    </Tag>
                  ) : g.farkliKaynakMi ? (
                    <Tag color="orange" style={{ margin: 0, fontWeight: 600 }}>📁 Farklı Klasörler</Tag>
                  ) : null}
                  {g.ortakAlanlar.map(a => (
                    <Tag key={a.key} color={a.renk} style={{ margin: 0, fontWeight: 600 }}>
                      {a.ikon} {a.etiket}: {a.degerler.slice(0, 3).join(", ")}{a.degerler.length > 3 ? ` +${a.degerler.length - 3}` : ""}
                    </Tag>
                  ))}
                </div>

                <div style={{ width: "100%", overflowX: "auto" }}>
                  <table style={{ width: "100%", minWidth: 960, borderCollapse: "collapse", fontSize: 12, textAlign: "left" }}>
                    <thead>
                      <tr style={{ background: "var(--bg-surface)", borderBottom: "1px solid var(--border-color)", fontSize: 11 }}>
                        <th style={{ padding: "6px 8px", width: 58 }}>Yıl</th>
                        <th style={{ padding: "6px 8px", width: 105 }}>Rapor No</th>
                        <th style={{ padding: "6px 8px", width: 70 }}>Sınıf</th>
                        <th style={{ padding: "6px 8px", width: 135 }}>Platform / Olay</th>
                        <th style={{ padding: "6px 8px", minWidth: 210 }}>Şüpheli Bilgileri</th>
                        <th style={{ padding: "6px 8px", width: 110 }}>Adres</th>
                        <th style={{ padding: "6px 8px", width: 165 }}>EBYS & Akıbet</th>
                        <th style={{ padding: "6px 8px" }}>Klasör Konumu</th>
                      </tr>
                    </thead>
                    <tbody>
                      {g.kayitlar.map(r => (
                        <tr key={r.raporNo} style={{ borderBottom: "1px solid var(--border-color)" }}>
                          <td style={{ padding: "6px 8px" }}><Tag color="blue" style={{ margin: 0, fontWeight: 700 }}>{r.yil || "—"}</Tag></td>
                          <td style={{ padding: "6px 8px", fontFamily: "monospace", fontWeight: 700 }}>{r.raporNo}</td>
                          <td style={{ padding: "6px 8px" }}>
                            {(r.contentRanking || []).length > 0
                              ? r.contentRanking.map(c => <Tag key={c} color={c.startsWith("A") ? "red" : "orange"} style={{ margin: "0 2px 0 0", fontSize: 10.5, fontWeight: 700 }}>{c}</Tag>)
                              : "—"}
                          </td>
                          <td style={{ padding: "6px 8px", fontSize: 11 }}>
                            <div style={{ fontWeight: 600 }}>{r.platform || "—"}</div>
                            {r.olayZamani && <div style={{ color: "var(--text-secondary)" }}>{r.olayZamani}</div>}
                          </td>
                          <td style={{ padding: "6px 8px", fontSize: 11, lineHeight: 1.4, overflowWrap: "anywhere" }}>
                            {ESLESME_ALANLARI.filter(a => r.alanGorunen?.[a.key]).map(a => (
                              <div key={a.key}>{a.ikon} {r.alanGorunen[a.key]}</div>
                            ))}
                          </td>
                          <td style={{ padding: "6px 8px", fontWeight: 600 }}>{r.adres || "—"}</td>
                          <td style={{ padding: "6px 8px", fontSize: 11 }}>
                            {r.ebysNo && <div style={{ fontFamily: "monospace" }}>📄 {r.ebysNo}</div>}
                            {r.akibet && <Tag color="green" style={{ margin: "2px 0 0 0", fontSize: 10.5, whiteSpace: "normal" }}>{r.akibet}</Tag>}
                            {!r.ebysNo && !r.akibet && <span style={{ color: "var(--text-secondary)", opacity: 0.5 }}>—</span>}
                          </td>
                          <td style={{ padding: "6px 8px", fontSize: 11, color: "var(--text-secondary)", overflowWrap: "anywhere" }} title={r.klasorYolu}>
                            <div style={{ fontWeight: 600, color: "var(--text-primary)" }}>{r.kaynakEtiket}</div>
                            <div>📁 {r.klasorYolu}</div>
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
            ))}
          </div>
        )
      ) : (
        /* Tüm Arşiv Kayıtları Tekil Arama Tablosu */
        <div style={{ ...kartStil, padding: 0, overflow: "hidden" }}>
          <div style={{ width: "100%", overflowX: "auto" }}>
            <table style={{ width: "100%", minWidth: 980, borderCollapse: "collapse", fontSize: 12, textAlign: "left" }}>
              <thead>
                <tr style={{ background: "var(--bg-elevated)", borderBottom: "2px solid var(--border-color)", fontSize: 11.5 }}>
                  <th style={{ padding: "8px", width: 58 }}>Yıl</th>
                  <th style={{ padding: "8px", width: 105 }}>Rapor No</th>
                  <th style={{ padding: "8px", width: 75 }}>Sınıf</th>
                  <th style={{ padding: "8px", width: 130 }}>Platform / Olay</th>
                  <th style={{ padding: "8px", minWidth: 220 }}>Şüpheli Bilgileri</th>
                  <th style={{ padding: "8px", width: 110 }}>Adres</th>
                  <th style={{ padding: "8px", width: 160 }}>EBYS & Akıbet</th>
                  <th style={{ padding: "8px" }}>Klasör Konumu</th>
                </tr>
              </thead>
              <tbody>
                {filtrelenmisTekilKayitlar.slice(0, 300).map(r => (
                  <tr key={r.raporNo} style={{ borderBottom: "1px solid var(--border-color)" }}>
                    <td style={{ padding: "7px 8px" }}><Tag color="blue" style={{ margin: 0, fontWeight: 700 }}>{r.yil || "—"}</Tag></td>
                    <td style={{ padding: "7px 8px", fontFamily: "monospace", fontWeight: 700 }}>{r.raporNo}</td>
                    <td style={{ padding: "7px 8px" }}>
                      {(r.contentRanking || []).length > 0
                        ? r.contentRanking.map(c => <Tag key={c} color={c.startsWith("A") ? "red" : "orange"} style={{ margin: "0 2px 0 0", fontSize: 10.5 }}>{c}</Tag>)
                        : "—"}
                    </td>
                    <td style={{ padding: "7px 8px", fontSize: 11 }}>
                      <div style={{ fontWeight: 600 }}>{r.platform || "—"}</div>
                      {r.olayZamani && <div style={{ color: "var(--text-secondary)" }}>{r.olayZamani}</div>}
                    </td>
                    <td style={{ padding: "7px 8px", fontSize: 11, lineHeight: 1.4, overflowWrap: "anywhere" }}>
                      {ESLESME_ALANLARI.filter(a => r.alanGorunen?.[a.key]).map(a => (
                        <div key={a.key}>{a.ikon} {r.alanGorunen[a.key]}</div>
                      ))}
                    </td>
                    <td style={{ padding: "7px 8px", fontWeight: 600 }}>{r.adres || "—"}</td>
                    <td style={{ padding: "7px 8px", fontSize: 11 }}>
                      {r.ebysNo && <div style={{ fontFamily: "monospace" }}>📄 {r.ebysNo}</div>}
                      {r.akibet && <Tag color="green" style={{ margin: "2px 0 0 0", fontSize: 10.5, whiteSpace: "normal" }}>{r.akibet}</Tag>}
                      {!r.ebysNo && !r.akibet && "—"}
                    </td>
                    <td style={{ padding: "7px 8px", fontSize: 11, color: "var(--text-secondary)", overflowWrap: "anywhere" }}>
                      📁 {r.klasorYolu}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
            {filtrelenmisTekilKayitlar.length > 300 && (
              <div style={{ padding: "10px 14px", fontSize: 12, color: "var(--text-secondary)", background: "var(--bg-elevated)" }}>
                İlk 300 kayıt gösteriliyor (toplam {filtrelenmisTekilKayitlar.length} kayıt). Daraltmak için arama kutusunu veya yıl filtresini kullanın.
              </div>
            )}
          </div>
        </div>
      )}

      {/* Ağ / Sunucu Klasörü Ekleme Modalı */}
      <Modal
        open={yolModalAcik}
        onCancel={() => setYolModalAcik(false)}
        width={650}
        zIndex={1260}
        title={<span><FolderOpenOutlined style={{ color: "#2563eb", marginRight: 8 }} />Arşiv Klasörü Ekle (Sunucu / Ağ Yolu)</span>}
        footer={[
          <Button key="iptal" onClick={() => setYolModalAcik(false)}>Vazgeç</Button>,
          <Button
            key="ekle"
            type="primary"
            icon={<CheckCircleOutlined />}
            disabled={!gezinti.path || gezinti.kokMu}
            onClick={handleSunucuKaynakEkleOnayla}
            style={{ background: "#10b981", borderColor: "#10b981", fontWeight: 600 }}
          >
            Ekle ve İndeksle
          </Button>
        ]}
      >
        <div style={{ display: "flex", flexDirection: "column", gap: 10 }}>
          <div style={{ display: "flex", gap: 8 }}>
            <Button icon={<ArrowUpOutlined />} disabled={gezinti.parent === null || gezintiYukleniyor} onClick={() => klasorGezintiYukle(gezinti.parent || "")}>
              Üst
            </Button>
            <Input
              value={gezintiYolMetni}
              onChange={e => setGezintiYolMetni(e.target.value)}
              onPressEnter={() => klasorGezintiYukle(gezintiYolMetni)}
              placeholder="Örn: \\120.60.1.226\arsiv\S3 MÜSTEHCENLİK\2025"
            />
            <Button onClick={() => klasorGezintiYukle(gezintiYolMetni)} loading={gezintiYukleniyor}>Git</Button>
          </div>

          {gezinti.hizliErisim.length > 0 && (
            <div style={{ display: "flex", gap: 6, flexWrap: "wrap", alignItems: "center" }}>
              <span style={{ fontSize: 11.5, color: "var(--text-secondary)" }}>Hızlı Erişim:</span>
              {gezinti.hizliErisim.map(h => (
                <Tag key={h.path} color="blue" style={{ cursor: "pointer", margin: 0 }} onClick={() => klasorGezintiYukle(h.path)}>
                  {h.name}
                </Tag>
              ))}
            </div>
          )}

          {gezintiHata && <Alert type="error" showIcon message={gezintiHata} />}

          <div style={{ maxHeight: 240, overflowY: "auto", border: "1px solid var(--border-color)", borderRadius: 6, background: "var(--bg-elevated)" }}>
            {gezintiYukleniyor ? (
              <div style={{ padding: 20, textAlign: "center", color: "var(--text-secondary)" }}><SyncOutlined spin /> Yükleniyor...</div>
            ) : gezinti.klasorler.length === 0 ? (
              <div style={{ padding: 20, textAlign: "center", color: "var(--text-secondary)", fontSize: 12 }}>Alt klasör yok.</div>
            ) : gezinti.klasorler.map(k => (
              <div
                key={k.path}
                onClick={() => klasorGezintiYukle(k.path)}
                style={{ padding: "7px 12px", cursor: "pointer", borderBottom: "1px solid var(--border-color)", fontSize: 13, display: "flex", alignItems: "center", gap: 8 }}
              >
                <span>{gezinti.path ? "📁" : "💽"}</span>
                <span style={{ overflowWrap: "anywhere" }}>{k.name}</span>
              </div>
            ))}
          </div>

          {gezinti.path && !gezinti.kokMu && (
            <div style={{ display: "grid", gridTemplateColumns: "1fr 120px", gap: 10, paddingTop: 4 }}>
              <div>
                <div style={{ fontSize: 11.5, fontWeight: 600, marginBottom: 4 }}>Kaynak Etiketi:</div>
                <Input value={yeniKaynakEtiket} onChange={e => setYeniKaynakEtiket(e.target.value)} placeholder="Örn: 2025 NCMEC Arşivi" />
              </div>
              <div>
                <div style={{ fontSize: 11.5, fontWeight: 600, marginBottom: 4 }}>Yıl:</div>
                <Input value={yeniKaynakYil} onChange={e => setYeniKaynakYil(e.target.value)} placeholder="2025" />
              </div>
            </div>
          )}
        </div>
      </Modal>
    </div>
  );
}
