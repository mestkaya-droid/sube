/**
 * S3 Büro Amirliği — İnceleme ve Analiz Raporlama Modülü
 * Word (.docx), Excel (.xlsx), PDF (.pdf) İmaj Alma Raporları & Telefon Ekranı Telegram Sohbet Analizi
 */
import React, { useState, useEffect, useMemo, useRef } from "react";
import { createPortal } from "react-dom";
import { s3Storage } from "./s3Storage.js";
import {
  VARSAYILAN_KRITER_CONFIG,
  trLower,
  metniKriterSegmentlerineAyir,
  dosyadanKriterListesiCikar,
  kaynakDosyalariAyikla,
  analizSonuclariniBagla,
  ekranTuruEtiketi,
  wordAnalizRaporuIndir,
  excelAnalizRaporuIndir,
  pdfAnalizRaporuIndir,
} from "./incelemeAnalizRaporHelper.js";

const KRITER_STORAGE_KEY = "s3_inceleme_analiz_kriterleri_v1";

function rotateImageDataUrl(dataUrl, deg) {
  return new Promise((resolve) => {
    const cleanDeg = ((Number(deg) || 0) % 360 + 360) % 360;
    if (!dataUrl || (cleanDeg !== 90 && cleanDeg !== 180 && cleanDeg !== 270)) {
      return resolve(null);
    }
    const img = new Image();
    img.onload = () => {
      try {
        const w = img.naturalWidth || img.width;
        const h = img.naturalHeight || img.height;
        const swap = cleanDeg === 90 || cleanDeg === 270;
        const outW = swap ? h : w;
        const outH = swap ? w : h;
        const canvas = document.createElement("canvas");
        canvas.width = outW;
        canvas.height = outH;
        const ctx = canvas.getContext("2d");
        ctx.translate(outW / 2, outH / 2);
        ctx.rotate((cleanDeg * Math.PI) / 180);
        ctx.drawImage(img, -w / 2, -h / 2);
        const isPng = dataUrl.startsWith("data:image/png");
        const rotatedUrl = canvas.toDataURL(isPng ? "image/png" : "image/jpeg", 0.92);
        resolve({ dataUrl: rotatedUrl, width: outW, height: outH });
      } catch {
        resolve(null);
      }
    };
    img.onerror = () => resolve(null);
    img.src = dataUrl;
  });
}

function HighlightedText({ segments }) {
  if (!Array.isArray(segments) || segments.length === 0) return null;
  return (
    <span>
      {segments.map((seg, idx) =>
        seg.hit ? (
          <span
            key={idx}
            style={{
              color: "#dc2626",
              fontWeight: 800,
              backgroundColor: "#fee2e2",
              padding: "1px 4px",
              borderRadius: 4,
            }}
            title={Array.isArray(seg.labels) ? `Kriter: ${seg.labels.join(", ")}` : "Kriter Eşleşmesi"}
          >
            {seg.text}
          </span>
        ) : (
          <span key={idx}>{seg.text}</span>
        )
      )}
    </span>
  );
}

export default function IncelemeAnalizRaporlama() {
  // 1) Kriter Ayarları (S3 Veritabanında Kalıcı)
  const [criteriaConfig, setCriteriaConfig] = useState(() => {
    try {
      const raw = s3Storage.getItem(KRITER_STORAGE_KEY);
      if (raw) {
        const parsed = JSON.parse(raw);
        if (parsed && typeof parsed === "object") {
          return {
            ...VARSAYILAN_KRITER_CONFIG,
            ...parsed,
            keywords: Array.isArray(parsed.keywords) ? parsed.keywords : VARSAYILAN_KRITER_CONFIG.keywords,
          };
        }
      }
    } catch {}
    return VARSAYILAN_KRITER_CONFIG;
  });

  useEffect(() => {
    try {
      s3Storage.setItem(KRITER_STORAGE_KEY, JSON.stringify(criteriaConfig));
    } catch {}
  }, [criteriaConfig]);

  const [newKeywordInput, setNewKeywordInput] = useState("");
  const criteriaFileRef = useRef(null);
  const evidenceFileRef = useRef(null);
  const pdfPrintRef = useRef(null);

  // 2) Rapor Künyesi & Ayıklanan Görseller/Metinler
  const [reportMeta, setReportMeta] = useState({
    requestingAuthority: "",
    decisionAuthority: "",
    suspectName: "",
    suspectAccount: "",
    materials: [],
  });
  const [rightSpeakerLabel, setRightSpeakerLabel] = useState("İncelenen Cihaz (Şüpheli)");
  const [items, setItems] = useState([]);
  const [textNotes, setTextNotes] = useState([]);

  // 3) İşlem & İlerleme Durumu
  const [statusText, setStatusText] = useState("");
  const [isProcessing, setIsProcessing] = useState(false);
  const [ocrProgress, setOcrProgress] = useState({ done: 0, total: 0 });
  const stopFlagRef = useRef(false);

  // 4) Filtre, Görünüm & Çıktı Seçenekleri
  const [filterMode, setFilterMode] = useState("all"); // all | hits | chats | profiles
  const [includeImagesInReport, setIncludeImagesInReport] = useState(true);
  const [onlyHitsInReport, setOnlyHitsInReport] = useState(false);
  const [zoomImage, setZoomImage] = useState(null);
  const [zoomScale, setZoomScale] = useState(1);
  const [zoomRotate, setZoomRotate] = useState(0);
  const [viewerPos, setViewerPos] = useState({ x: 248, y: 64 });
  const dragStateRef = useRef(null);
  const [editingMsgKey, setEditingMsgKey] = useState(null);
  const [exportBusy, setExportBusy] = useState("");

  useEffect(() => {
    if (!zoomImage) return;
    setZoomScale(1);
    setZoomRotate(0);
    const onKeyDown = (ev) => {
      if (ev.key === "Escape") setZoomImage(null);
    };
    window.addEventListener("keydown", onKeyDown);
    return () => window.removeEventListener("keydown", onKeyDown);
  }, [zoomImage]);

  useEffect(() => {
    const onMove = (ev) => {
      const ds = dragStateRef.current;
      if (!ds) return;
      const nx = Math.max(0, Math.min(window.innerWidth - 180, ds.origX + (ev.clientX - ds.startX)));
      const ny = Math.max(0, Math.min(window.innerHeight - 100, ds.origY + (ev.clientY - ds.startY)));
      setViewerPos({ x: nx, y: ny });
    };
    const onUp = () => {
      dragStateRef.current = null;
    };
    window.addEventListener("mousemove", onMove);
    window.addEventListener("mouseup", onUp);
    return () => {
      window.removeEventListener("mousemove", onMove);
      window.removeEventListener("mouseup", onUp);
    };
  }, []);

  // Materyal sahibi okunduğunda sağ balon konuşmacı etiketini otomatik güncelle
  useEffect(() => {
    if (reportMeta.suspectName) {
      const acc = reportMeta.suspectAccount ? ` (${reportMeta.suspectAccount})` : "";
      setRightSpeakerLabel(`${reportMeta.suspectName}${acc}`);
    } else if (reportMeta.suspectAccount) {
      setRightSpeakerLabel(`İncelenen Cihaz (${reportMeta.suspectAccount})`);
    }
  }, [reportMeta.suspectName, reportMeta.suspectAccount]);

  // ─── Kriter Yönetimi İşlevleri ─────────────────────────────────────────────
  const handleAddKeywords = () => {
    const raw = newKeywordInput.trim();
    if (!raw) return;
    const parts = raw
      .split(/[,;\n]+/)
      .map((s) => s.trim())
      .filter(Boolean);
    if (parts.length === 0) return;

    setCriteriaConfig((prev) => {
      const existingLower = new Set((prev.keywords || []).map((k) => trLower(k)));
      const next = [...(prev.keywords || [])];
      for (const p of parts) {
        if (!existingLower.has(trLower(p))) {
          existingLower.add(trLower(p));
          next.push(p);
        }
      }
      return { ...prev, keywords: next };
    });
    setNewKeywordInput("");
  };

  const handleRemoveKeyword = (kw) => {
    setCriteriaConfig((prev) => ({
      ...prev,
      keywords: (prev.keywords || []).filter((k) => k !== kw),
    }));
  };

  const handleCriteriaFileUpload = async (e) => {
    const file = e.target.files?.[0];
    e.target.value = "";
    if (!file) return;
    try {
      setStatusText(`Kriter dosyası okunuyor: ${file.name}...`);
      const extracted = await dosyadanKriterListesiCikar(file);
      if (extracted.length === 0) {
        setStatusText("Seçilen dosyada eklenecek kriter bulunamadı.");
        return;
      }
      setCriteriaConfig((prev) => {
        const existingLower = new Set((prev.keywords || []).map((k) => trLower(k)));
        const next = [...(prev.keywords || [])];
        let added = 0;
        for (const p of extracted) {
          if (!existingLower.has(trLower(p))) {
            existingLower.add(trLower(p));
            next.push(p);
            added++;
          }
        }
        setStatusText(`${file.name} dosyasından ${added} yeni kriter eklendi.`);
        return { ...prev, keywords: next };
      });
    } catch (err) {
      setStatusText(`Kriter dosyası okunamadı: ${err?.message || "Hata"}`);
    }
  };

  // ─── Kaynak Rapor / Görsel Yükleme ve OCR Akışı ────────────────────────────
  const runOcrQueue = async (targetItems, baseMeta) => {
    stopFlagRef.current = false;
    setIsProcessing(true);
    const pendingList = targetItems.filter((it) => it.ocrStatus !== "done");
    setOcrProgress({ done: targetItems.length - pendingList.length, total: targetItems.length });

    let workingItems = [...targetItems];

    for (let i = 0; i < workingItems.length; i++) {
      if (stopFlagRef.current) {
        setStatusText("Analiz kullanıcı tarafından duraklatıldı. Kaldığınız yerden 'Devam Et' diyebilirsiniz.");
        break;
      }
      const it = workingItems[i];
      if (it.ocrStatus === "done") continue;

      setStatusText(`OCR & Sohbet Analizi yapılıyor: (${i + 1} / ${workingItems.length}) — ${it.mediaName}`);
      try {
        const resp = await fetch("/api/s3/inceleme-analiz/ocr-image", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ imageBase64: it.imageDataUrl }),
        });
        const data = await resp.json();

        if (data && data.ok) {
          const msgs = Array.isArray(data.messages)
            ? data.messages.map((m, idx) => ({
                id: `m_${it.id}_${idx}_${Math.random().toString(36).slice(2, 5)}`,
                side: m.side || "left",
                time: m.time || "",
                text: m.text || "",
              }))
            : [];

          workingItems[i] = {
            ...it,
            ocrStatus: "done",
            ocrEngine: data.ocrEngine || "",
            ocrError: data.ocrError || "",
            screenType: data.screenType || "general_text",
            peerName: data.peerName || data.profile?.displayName || it.peerName || "",
            peerUsername: data.profile?.username || it.peerUsername || "",
            profile: data.profile || null,
            ownAccount: data.ownAccount || null,
            deviceInfo: data.deviceInfo || null,
            messages: msgs,
            rawText: data.rawText || "",
          };
        } else {
          workingItems[i] = {
            ...it,
            ocrStatus: "error",
            screenType: "general_text",
            rawText: data?.error || "OCR okunamadı",
          };
        }
      } catch (err) {
        workingItems[i] = {
          ...it,
          ocrStatus: "error",
          screenType: "general_text",
          rawText: err?.message || "Sunucu bağlantı hatası",
        };
      }

      // Ardışık profil -> sohbet bağlantısını canlı yenile
      const linked = analizSonuclariniBagla(workingItems, baseMeta);
      workingItems = linked.items;
      baseMeta = linked.reportMeta;
      setItems([...workingItems]);
      setReportMeta({ ...baseMeta });
      setOcrProgress({
        done: workingItems.filter((x) => x.ocrStatus === "done" || x.ocrStatus === "error").length,
        total: workingItems.length,
      });
    }

    setIsProcessing(false);
    if (!stopFlagRef.current) {
      setStatusText(`Analiz tamamlandı (${workingItems.length} görsel incelendi).`);
    }
  };

  const handleEvidenceFilesSelected = async (fileList) => {
    if (!fileList || fileList.length === 0) return;
    try {
      setIsProcessing(true);
      setStatusText("Dosyalar ve gömülü telefon görselleri ayıklanıyor...");
      const extracted = await kaynakDosyalariAyikla(fileList, (msg) => setStatusText(msg));

      const mergedMeta = {
        requestingAuthority: extracted.reportMeta.requestingAuthority || reportMeta.requestingAuthority,
        decisionAuthority: extracted.reportMeta.decisionAuthority || reportMeta.decisionAuthority,
        suspectName: extracted.reportMeta.suspectName || reportMeta.suspectName,
        suspectAccount: extracted.reportMeta.suspectAccount || reportMeta.suspectAccount,
        materials:
          extracted.reportMeta.materials.length > 0 ? extracted.reportMeta.materials : reportMeta.materials,
      };

      const startIdx = items.length;
      const newEvidence = extracted.evidenceItems.map((ev, idx) => ({
        ...ev,
        index: startIdx + idx + 1,
      }));
      const combinedItems = [...items, ...newEvidence];

      setReportMeta(mergedMeta);
      setTextNotes((prev) => [...prev, ...extracted.textNotes]);
      setItems(combinedItems);

      if (newEvidence.length > 0) {
        await runOcrQueue(combinedItems, mergedMeta);
      } else {
        setIsProcessing(false);
        setStatusText(
          extracted.textNotes.length > 0
            ? `${extracted.textNotes.length} metin bloğu okundu (gömülü görsel bulunamadı).`
            : "Dosyada analiz edilecek telefon görseli veya metin bulunamadı."
        );
      }
    } catch (err) {
      setIsProcessing(false);
      setStatusText(`Dosya ayıklama hatası: ${err?.message || "Bilinmeyen hata"}`);
    }
  };

  // ─── Sohbet Satırı Düzenleme / Ekleme / Silme / Yerel AI Düzeltme ──────────
  const updateItemField = (itemId, patch) => {
    setItems((prev) => prev.map((it) => (it.id === itemId ? { ...it, ...patch } : it)));
  };

  const updateMessage = (itemId, msgId, patch) => {
    setItems((prev) =>
      prev.map((it) => {
        if (it.id !== itemId) return it;
        return {
          ...it,
          messages: (it.messages || []).map((m) => (m.id === msgId ? { ...m, ...patch } : m)),
        };
      })
    );
  };

  const cycleMessageSide = (side) => {
    if (side === "left") return "right";
    if (side === "right") return "system";
    return "left";
  };

  const addNewMessage = (itemId, side = "left") => {
    const newMsg = {
      id: `m_manual_${Date.now()}_${Math.random().toString(36).slice(2, 5)}`,
      side,
      time: "",
      text: "Yeni mesaj...",
    };
    setItems((prev) =>
      prev.map((it) => (it.id === itemId ? { ...it, messages: [...(it.messages || []), newMsg] } : it))
    );
    setEditingMsgKey(newMsg.id);
  };

  const deleteMessage = (itemId, msgId) => {
    setItems((prev) =>
      prev.map((it) =>
        it.id === itemId ? { ...it, messages: (it.messages || []).filter((m) => m.id !== msgId) } : it
      )
    );
  };

  // ─── Canlı Kriter Hesaplaması & İstatistikler ──────────────────────────────
  const evaluatedItems = useMemo(() => {
    return items.map((it) => {
      const hitLabels = new Set();
      let hitCount = 0;

      const msgResults = (it.messages || []).map((m, idx) => {
        const prevTxt = idx > 0 ? it.messages[idx - 1].text : "";
        const ev = metniKriterSegmentlerineAyir(m.text, criteriaConfig, prevTxt);
        if (ev.hasHit) {
          hitCount++;
          ev.matchedLabels.forEach((l) => hitLabels.add(l));
        }
        return { msg: m, ev };
      });

      const profileBioEv = it.profile?.bio ? metniKriterSegmentlerineAyir(it.profile.bio, criteriaConfig) : null;
      if (profileBioEv?.hasHit) {
        hitCount++;
        profileBioEv.matchedLabels.forEach((l) => hitLabels.add(l));
      }

      const profileGroupEvs = (it.profile?.groups || []).map((g) => {
        const ev = metniKriterSegmentlerineAyir(g, criteriaConfig);
        if (ev.hasHit) {
          hitCount++;
          ev.matchedLabels.forEach((l) => hitLabels.add(l));
        }
        return { group: g, ev };
      });

      const rawEv =
        msgResults.length === 0 && it.rawText ? metniKriterSegmentlerineAyir(it.rawText, criteriaConfig) : null;
      if (rawEv?.hasHit && it.screenType !== "telegram_profile") {
        hitCount++;
        rawEv.matchedLabels.forEach((l) => hitLabels.add(l));
      }

      return {
        item: it,
        hasHit: hitCount > 0,
        hitCount,
        hitLabels: Array.from(hitLabels),
        msgResults,
        profileBioEv,
        profileGroupEvs,
        rawEv,
      };
    });
  }, [items, criteriaConfig]);

  const evaluatedNotes = useMemo(() => {
    return textNotes.map((tn) => ({
      ...tn,
      ev: metniKriterSegmentlerineAyir(tn.text, criteriaConfig),
    }));
  }, [textNotes, criteriaConfig]);

  const stats = useMemo(() => {
    let chatScreens = 0;
    let profileScreens = 0;
    let hitItems = 0;
    let totalHitLines = 0;
    for (const e of evaluatedItems) {
      if (e.item.screenType === "telegram_chat") chatScreens++;
      if (e.item.screenType === "telegram_profile" || e.item.screenType === "telegram_own_account") profileScreens++;
      if (e.hasHit) {
        hitItems++;
        totalHitLines += e.hitCount;
      }
    }
    return {
      total: evaluatedItems.length,
      chatScreens,
      profileScreens,
      hitItems,
      totalHitLines,
    };
  }, [evaluatedItems]);

  const filteredEvaluatedItems = useMemo(() => {
    return evaluatedItems.filter((e) => {
      if (filterMode === "hits") return e.hasHit;
      if (filterMode === "chats") return e.item.screenType === "telegram_chat";
      if (filterMode === "profiles")
        return e.item.screenType === "telegram_profile" || e.item.screenType === "telegram_own_account";
      return true;
    });
  }, [evaluatedItems, filterMode]);

  // ─── Çıktı Alma İşleyicileri ───────────────────────────────────────────────
  const handleExportWord = async () => {
    try {
      setExportBusy("word");
      await wordAnalizRaporuIndir({
        reportMeta,
        items,
        textNotes,
        criteriaConfig,
        rightSpeakerLabel,
        includeImages: includeImagesInReport,
        onlyHits: onlyHitsInReport,
      });
    } finally {
      setExportBusy("");
    }
  };

  const handleExportExcel = async () => {
    try {
      setExportBusy("excel");
      await excelAnalizRaporuIndir({
        reportMeta,
        items,
        criteriaConfig,
        rightSpeakerLabel,
        onlyHits: onlyHitsInReport,
      });
    } finally {
      setExportBusy("");
    }
  };

  const handleExportPdf = async () => {
    try {
      setExportBusy("pdf");
      await pdfAnalizRaporuIndir(pdfPrintRef.current, reportMeta.suspectName || "Analiz");
    } finally {
      setExportBusy("");
    }
  };

  const pendingCount = items.filter((x) => x.ocrStatus === "pending").length;

  return (
    <div style={{ display: "flex", flexDirection: "column", gap: 16, paddingBottom: 32 }}>
      {/* ÜST BAŞLIK & ÖZET KARTLARI */}
      <section
        className="kart"
        style={{
          background: "linear-gradient(135deg, #0f172a 0%, #1e293b 100%)",
          color: "#f8fafc",
          borderRadius: 12,
          padding: "18px 22px",
          border: "1px solid #334155",
        }}
      >
        <div style={{ display: "flex", flexWrap: "wrap", justifyContent: "space-between", alignItems: "center", gap: 12 }}>
          <div>
            <h2 style={{ margin: 0, fontSize: 20, fontWeight: 700, color: "#ffffff" }}>
              🔍 İmaj İnceleme Raporlama
            </h2>
            <p style={{ margin: "4px 0 0", fontSize: 13, color: "#cbd5e1" }}>
              Word / PDF / Excel İmaj Alma Raporları ile Telefon Ekranı Telegram Görüşmelerinden Sohbet Kaydı Çıkarma ve Kırmızı Kriter Vurgulama
            </p>
          </div>
          <div style={{ display: "flex", gap: 10, flexWrap: "wrap" }}>
            <div style={{ background: "rgba(255,255,255,0.08)", padding: "8px 14px", borderRadius: 8, textAlign: "center" }}>
              <div style={{ fontSize: 11, color: "#94a3b8" }}>Toplam Görsel</div>
              <div style={{ fontSize: 18, fontWeight: 700 }}>{stats.total}</div>
            </div>
            <div style={{ background: "rgba(59,130,246,0.18)", padding: "8px 14px", borderRadius: 8, textAlign: "center" }}>
              <div style={{ fontSize: 11, color: "#93c5fd" }}>Sohbet Ekranı</div>
              <div style={{ fontSize: 18, fontWeight: 700, color: "#bfdbfe" }}>{stats.chatScreens}</div>
            </div>
            <div style={{ background: "rgba(16,185,129,0.18)", padding: "8px 14px", borderRadius: 8, textAlign: "center" }}>
              <div style={{ fontSize: 11, color: "#6ee7b7" }}>Profil / Hesap</div>
              <div style={{ fontSize: 18, fontWeight: 700, color: "#a7f3d0" }}>{stats.profileScreens}</div>
            </div>
            <div
              style={{
                background: "rgba(239,68,68,0.24)",
                border: "1px solid rgba(248,113,113,0.45)",
                padding: "8px 14px",
                borderRadius: 8,
                textAlign: "center",
              }}
            >
              <div style={{ fontSize: 11, color: "#fecaca" }}>🔴 Kriter Yakalanan</div>
              <div style={{ fontSize: 18, fontWeight: 800, color: "#fca5a5" }}>
                {stats.hitItems} Görsel / {stats.totalHitLines} Satır
              </div>
            </div>
          </div>
        </div>
      </section>

      {/* 1. PANEL: KRİTER HAVUZU VE KIRMIZI VURGULAMA KURALLARI */}
      <section
        className="kart"
        style={{
          background: "#ffffff",
          borderRadius: 12,
          padding: 18,
          border: "1px solid #e2e8f0",
          boxShadow: "0 1px 3px rgba(15,23,42,0.05)",
        }}
      >
        <div style={{ display: "flex", flexWrap: "wrap", justifyContent: "space-between", alignItems: "center", gap: 10, marginBottom: 12 }}>
          <div>
            <h3 style={{ margin: 0, fontSize: 15, fontWeight: 700, color: "#0f172a" }}>
              🎯 Kırmızı İle Vurgulanacak Kriterler ve Akıllı Kurallar
            </h3>
            <span style={{ fontSize: 12, color: "#64748b" }}>
              Buraya eklediğiniz kelimeler veya yüklediğiniz kriter dosyasındaki ifadeler hem ekranda hem de Word / Excel / PDF raporlarında <strong style={{ color: "#dc2626" }}>KIRMIZI</strong> yazılır.
            </span>
          </div>
          <div style={{ display: "flex", gap: 8, flexWrap: "wrap" }}>
            <input
              ref={criteriaFileRef}
              type="file"
              accept=".docx,.xlsx,.xls,.csv,.pdf,.txt"
              style={{ display: "none" }}
              onChange={handleCriteriaFileUpload}
            />
            <button
              type="button"
              onClick={() => criteriaFileRef.current?.click()}
              style={{
                padding: "6px 12px",
                borderRadius: 7,
                border: "1px solid #cbd5e1",
                background: "#f8fafc",
                color: "#1e293b",
                fontSize: 12,
                fontWeight: 600,
                cursor: "pointer",
              }}
            >
              📄 Dosyadan Kriter Yükle (Word / Excel / PDF)
            </button>
            <button
              type="button"
              onClick={() => setCriteriaConfig(VARSAYILAN_KRITER_CONFIG)}
              style={{
                padding: "6px 10px",
                borderRadius: 7,
                border: "1px solid #e2e8f0",
                background: "#ffffff",
                color: "#475569",
                fontSize: 12,
                cursor: "pointer",
              }}
            >
              Varsayılana Dön
            </button>
            <button
              type="button"
              onClick={() => setCriteriaConfig((p) => ({ ...p, keywords: [] }))}
              style={{
                padding: "6px 10px",
                borderRadius: 7,
                border: "1px solid #fecaca",
                background: "#fef2f2",
                color: "#b91c1c",
                fontSize: 12,
                cursor: "pointer",
              }}
            >
              Kelimeleri Temizle
            </button>
          </div>
        </div>

        {/* Akıllı Kural Anahtarları */}
        <div style={{ display: "flex", flexWrap: "wrap", gap: 10, marginBottom: 12 }}>
          <label
            style={{
              display: "flex",
              alignItems: "center",
              gap: 6,
              padding: "6px 12px",
              borderRadius: 8,
              border: criteriaConfig.ruleUnder18 ? "1px solid #ef4444" : "1px solid #cbd5e1",
              background: criteriaConfig.ruleUnder18 ? "#fef2f2" : "#f8fafc",
              color: criteriaConfig.ruleUnder18 ? "#b91c1c" : "#475569",
              fontSize: 12.5,
              fontWeight: 600,
              cursor: "pointer",
            }}
          >
            <input
              type="checkbox"
              checked={Boolean(criteriaConfig.ruleUnder18)}
              onChange={(e) => setCriteriaConfig((p) => ({ ...p, ruleUnder18: e.target.checked }))}
            />
            🔴 +18 / 18 Yaş Altı ve Yaş Sorusu Tespiti (Örn: &quot;17 sen&quot;, &quot;Yaş kaç&quot;)
          </label>

          <label
            style={{
              display: "flex",
              alignItems: "center",
              gap: 6,
              padding: "6px 12px",
              borderRadius: 8,
              border: criteriaConfig.ruleEphemeral ? "1px solid #ef4444" : "1px solid #cbd5e1",
              background: criteriaConfig.ruleEphemeral ? "#fef2f2" : "#f8fafc",
              color: criteriaConfig.ruleEphemeral ? "#b91c1c" : "#475569",
              fontSize: 12.5,
              fontWeight: 600,
              cursor: "pointer",
            }}
          >
            <input
              type="checkbox"
              checked={Boolean(criteriaConfig.ruleEphemeral)}
              onChange={(e) => setCriteriaConfig((p) => ({ ...p, ruleEphemeral: e.target.checked }))}
            />
            🔴 Süresi Geçmiş / Silinen Fotoğraf &amp; Video Bildirimi
          </label>

          <label
            style={{
              display: "flex",
              alignItems: "center",
              gap: 6,
              padding: "6px 12px",
              borderRadius: 8,
              border: criteriaConfig.ruleContact ? "1px solid #ef4444" : "1px solid #cbd5e1",
              background: criteriaConfig.ruleContact ? "#fef2f2" : "#f8fafc",
              color: criteriaConfig.ruleContact ? "#b91c1c" : "#475569",
              fontSize: 12.5,
              fontWeight: 600,
              cursor: "pointer",
            }}
          >
            <input
              type="checkbox"
              checked={Boolean(criteriaConfig.ruleContact)}
              onChange={(e) => setCriteriaConfig((p) => ({ ...p, ruleContact: e.target.checked }))}
            />
            🔴 @KullanıcıAdı, t.me Bağlantısı ve GSM Numarası
          </label>
        </div>

        {/* Kelime Ekleme Kutusu */}
        <div style={{ display: "flex", gap: 8, marginBottom: 10 }}>
          <input
            type="text"
            value={newKeywordInput}
            onChange={(e) => setNewKeywordInput(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === "Enter") {
                e.preventDefault();
                handleAddKeywords();
              }
            }}
            placeholder="Kırmızı yazılacak kriter ekleyin (örn: +18, alet, gay, arayış, görüntülü, iban — virgülle çoklu ekleyebilirsiniz)"
            style={{
              flex: 1,
              padding: "8px 12px",
              borderRadius: 8,
              border: "1px solid #cbd5e1",
              fontSize: 13,
            }}
          />
          <button
            type="button"
            onClick={handleAddKeywords}
            style={{
              padding: "8px 16px",
              borderRadius: 8,
              border: "none",
              background: "#dc2626",
              color: "#ffffff",
              fontWeight: 700,
              fontSize: 13,
              cursor: "pointer",
            }}
          >
            + Kriter Ekle
          </button>
        </div>

        {/* Aktif Kriter Etiketleri */}
        <div style={{ display: "flex", flexWrap: "wrap", gap: 6 }}>
          {(criteriaConfig.keywords || []).map((kw) => (
            <span
              key={kw}
              style={{
                display: "inline-flex",
                alignItems: "center",
                gap: 6,
                padding: "3px 10px",
                borderRadius: 999,
                background: "#fee2e2",
                border: "1px solid #fca5a5",
                color: "#b91c1c",
                fontSize: 12,
                fontWeight: 700,
              }}
            >
              {kw}
              <button
                type="button"
                onClick={() => handleRemoveKeyword(kw)}
                title="Kriteri kaldır"
                style={{
                  border: "none",
                  background: "transparent",
                  color: "#991b1b",
                  fontWeight: 800,
                  cursor: "pointer",
                  padding: 0,
                  lineHeight: 1,
                }}
              >
                ×
              </button>
            </span>
          ))}
          {(criteriaConfig.keywords || []).length === 0 && (
            <span style={{ fontSize: 12, color: "#94a3b8" }}>Henüz özel kelime kriteri eklenmedi.</span>
          )}
        </div>
      </section>

      {/* 2. PANEL: KAYNAK RAPOR / FOTOĞRAF YÜKLEME VE SORUŞTURMA KÜNYESİ */}
      <section
        className="kart"
        style={{
          background: "#ffffff",
          borderRadius: 12,
          padding: 18,
          border: "1px solid #e2e8f0",
          boxShadow: "0 1px 3px rgba(15,23,42,0.05)",
        }}
      >
        <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(320px, 1fr))", gap: 18 }}>
          {/* Sürükle Bırak / Yükleme Kutusu */}
          <div
            onDragOver={(e) => e.preventDefault()}
            onDrop={(e) => {
              e.preventDefault();
              if (e.dataTransfer?.files?.length) {
                handleEvidenceFilesSelected(e.dataTransfer.files);
              }
            }}
            onClick={() => !isProcessing && evidenceFileRef.current?.click()}
            style={{
              border: "2px dashed #3b82f6",
              borderRadius: 10,
              background: "#eff6ff",
              padding: "20px 16px",
              textAlign: "center",
              cursor: isProcessing ? "default" : "pointer",
              display: "flex",
              flexDirection: "column",
              justifyContent: "center",
              alignItems: "center",
              gap: 8,
            }}
          >
            <input
              ref={evidenceFileRef}
              type="file"
              multiple
              accept=".docx,.pdf,.xlsx,.xls,.jpg,.jpeg,.png,.webp"
              style={{ display: "none" }}
              onChange={(e) => {
                if (e.target.files?.length) handleEvidenceFilesSelected(e.target.files);
                e.target.value = "";
              }}
            />
            <div style={{ fontSize: 28 }}>📂</div>
            <div style={{ fontSize: 14, fontWeight: 700, color: "#1e3a8a" }}>
              İmaj Alma Raporu (Word / PDF / Excel) veya Telefon Fotoğraflarını Yükleyin
            </div>
            <div style={{ fontSize: 12, color: "#475569" }}>
              Dosyaları buraya sürükleyip bırakın veya tıklayıp seçin (.docx, .pdf, .xlsx, .jpg, .png)
            </div>

            {/* İlerleme Çubuğu */}
            {(isProcessing || statusText) && (
              <div
                onClick={(e) => e.stopPropagation()}
                style={{ width: "100%", marginTop: 8, textAlign: "left" }}
              >
                <div style={{ fontSize: 12, fontWeight: 600, color: "#1e40af", marginBottom: 4 }}>{statusText}</div>
                {(() => {
                  const lastWithEngine = [...items].reverse().find((x) => x.ocrEngine);
                  if (!lastWithEngine) return null;
                  const isFallback = lastWithEngine.ocrEngine === "tesseract-fallback";
                  return (
                    <div
                      style={{
                        fontSize: 11,
                        fontWeight: 600,
                        marginBottom: 4,
                        color: isFallback ? "#b91c1c" : "#047857",
                      }}
                    >
                      OCR Motoru: {lastWithEngine.ocrEngine}
                      {lastWithEngine.ocrError ? ` — ${lastWithEngine.ocrError}` : ""}
                    </div>
                  );
                })()}
                {ocrProgress.total > 0 && (
                  <div style={{ width: "100%", height: 8, background: "#dbeafe", borderRadius: 99, overflow: "hidden" }}>
                    <div
                      style={{
                        width: `${Math.round((ocrProgress.done / Math.max(1, ocrProgress.total)) * 100)}%`,
                        height: "100%",
                        background: "#2563eb",
                        transition: "width 0.25s ease",
                      }}
                    />
                  </div>
                )}
                <div style={{ display: "flex", gap: 8, marginTop: 8 }}>
                  {isProcessing && (
                    <button
                      type="button"
                      onClick={() => {
                        stopFlagRef.current = true;
                      }}
                      style={{
                        padding: "4px 10px",
                        borderRadius: 6,
                        border: "1px solid #f59e0b",
                        background: "#fef3c7",
                        color: "#92400e",
                        fontSize: 12,
                        fontWeight: 600,
                        cursor: "pointer",
                      }}
                    >
                      ⏸ Duraklat
                    </button>
                  )}
                  {!isProcessing && pendingCount > 0 && (
                    <button
                      type="button"
                      onClick={() => runOcrQueue(items, reportMeta)}
                      style={{
                        padding: "4px 10px",
                        borderRadius: 6,
                        border: "none",
                        background: "#2563eb",
                        color: "#ffffff",
                        fontSize: 12,
                        fontWeight: 600,
                        cursor: "pointer",
                      }}
                    >
                      ▶ Kalan {pendingCount} Görsele Devam Et
                    </button>
                  )}
                  {!isProcessing && items.length > 0 && (
                    <button
                      type="button"
                      onClick={() => {
                        setItems([]);
                        setTextNotes([]);
                        setOcrProgress({ done: 0, total: 0 });
                        setStatusText("");
                      }}
                      style={{
                        padding: "4px 10px",
                        borderRadius: 6,
                        border: "1px solid #fecaca",
                        background: "#fef2f2",
                        color: "#b91c1c",
                        fontSize: 12,
                        fontWeight: 600,
                        cursor: "pointer",
                      }}
                    >
                      🗑️ Listeyi Temizle
                    </button>
                  )}
                </div>
              </div>
            )}
          </div>

          {/* Rapor Künyesi & Sağ Balon Konuşmacı Ayarı */}
          <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 10 }}>
            <div>
              <label style={{ display: "block", fontSize: 11.5, fontWeight: 700, color: "#475569", marginBottom: 3 }}>
                Talep Eden Makam / Soruşturma No
              </label>
              <input
                type="text"
                value={reportMeta.requestingAuthority}
                onChange={(e) => setReportMeta((p) => ({ ...p, requestingAuthority: e.target.value }))}
                style={{ width: "100%", padding: "7px 10px", borderRadius: 7, border: "1px solid #cbd5e1", fontSize: 12.5 }}
              />
            </div>
            <div>
              <label style={{ display: "block", fontSize: 11.5, fontWeight: 700, color: "#475569", marginBottom: 3 }}>
                Kararı Veren Makam
              </label>
              <input
                type="text"
                value={reportMeta.decisionAuthority}
                onChange={(e) => setReportMeta((p) => ({ ...p, decisionAuthority: e.target.value }))}
                style={{ width: "100%", padding: "7px 10px", borderRadius: 7, border: "1px solid #cbd5e1", fontSize: 12.5 }}
              />
            </div>
            <div>
              <label style={{ display: "block", fontSize: 11.5, fontWeight: 700, color: "#475569", marginBottom: 3 }}>
                Materyal Sahibi / Şüpheli Adı
              </label>
              <input
                type="text"
                value={reportMeta.suspectName}
                onChange={(e) => setReportMeta((p) => ({ ...p, suspectName: e.target.value }))}
                style={{ width: "100%", padding: "7px 10px", borderRadius: 7, border: "1px solid #cbd5e1", fontSize: 12.5 }}
              />
            </div>
            <div>
              <label style={{ display: "block", fontSize: 11.5, fontWeight: 700, color: "#475569", marginBottom: 3 }}>
                Sağ Balon Konuşmacı Etiketi (Cihaz Sahibi)
              </label>
              <input
                type="text"
                value={rightSpeakerLabel}
                onChange={(e) => setRightSpeakerLabel(e.target.value)}
                placeholder="İncelenen Cihaz (Şüpheli)"
                style={{ width: "100%", padding: "7px 10px", borderRadius: 7, border: "1px solid #cbd5e1", fontSize: 12.5 }}
              />
            </div>
            <div style={{ gridColumn: "1 / -1" }}>
              <label style={{ display: "block", fontSize: 11.5, fontWeight: 700, color: "#475569", marginBottom: 3 }}>
                Cihazda Kurulu Telegram Hesabı (Ayarlar ekranından otomatik okunur)
              </label>
              <input
                type="text"
                value={reportMeta.suspectAccount}
                onChange={(e) => setReportMeta((p) => ({ ...p, suspectAccount: e.target.value }))}
                style={{ width: "100%", padding: "7px 10px", borderRadius: 7, border: "1px solid #cbd5e1", fontSize: 12.5 }}
              />
            </div>
          </div>
        </div>
      </section>

      {/* 3. PANEL: FİLTRELEME VE WORD / EXCEL / PDF RAPOR İNDİRME ÇUBUĞU */}
      {(items.length > 0 || textNotes.length > 0) && (
        <section
          className="kart"
          style={{
            background: "#ffffff",
            borderRadius: 12,
            padding: "12px 18px",
            border: "1px solid #e2e8f0",
            display: "flex",
            flexWrap: "wrap",
            justifyContent: "space-between",
            alignItems: "center",
            gap: 12,
          }}
        >
          {/* Filtre Sekmeleri */}
          <div style={{ display: "flex", gap: 6, flexWrap: "wrap" }}>
            {[
              { key: "all", label: `Tümü (${stats.total})` },
              { key: "hits", label: `🔴 Sadece Kriter Yakalananlar (${stats.hitItems})` },
              { key: "chats", label: `💬 Sohbetler (${stats.chatScreens})` },
              { key: "profiles", label: `👤 Profiller (${stats.profileScreens})` },
            ].map((tab) => (
              <button
                key={tab.key}
                type="button"
                onClick={() => setFilterMode(tab.key)}
                style={{
                  padding: "6px 12px",
                  borderRadius: 8,
                  border: filterMode === tab.key ? "1px solid #1e40af" : "1px solid #cbd5e1",
                  background:
                    filterMode === tab.key
                      ? tab.key === "hits"
                        ? "#dc2626"
                        : "#1e40af"
                      : "#f8fafc",
                  color: filterMode === tab.key ? "#ffffff" : "#334155",
                  fontSize: 12.5,
                  fontWeight: 700,
                  cursor: "pointer",
                }}
              >
                {tab.label}
              </button>
            ))}
          </div>

          {/* Rapor İndirme Seçenekleri */}
          <div style={{ display: "flex", alignItems: "center", gap: 10, flexWrap: "wrap" }}>
            <label style={{ display: "flex", alignItems: "center", gap: 5, fontSize: 12, color: "#334155", cursor: "pointer" }}>
              <input
                type="checkbox"
                checked={includeImagesInReport}
                onChange={(e) => setIncludeImagesInReport(e.target.checked)}
              />
              Görselleri Rapora Ekle
            </label>
            <label style={{ display: "flex", alignItems: "center", gap: 5, fontSize: 12, color: "#b91c1c", fontWeight: 600, cursor: "pointer" }}>
              <input
                type="checkbox"
                checked={onlyHitsInReport}
                onChange={(e) => setOnlyHitsInReport(e.target.checked)}
              />
              Sadece Kriter Eşleşenleri Aktar
            </label>

            <button
              type="button"
              disabled={Boolean(exportBusy)}
              onClick={handleExportWord}
              style={{
                padding: "7px 13px",
                borderRadius: 8,
                border: "none",
                background: "#1d4ed8",
                color: "#ffffff",
                fontSize: 12.5,
                fontWeight: 700,
                cursor: "pointer",
              }}
            >
              {exportBusy === "word" ? "Hazırlanıyor..." : "📘 Word (.docx) Rapor İndir"}
            </button>
            <button
              type="button"
              disabled={Boolean(exportBusy)}
              onClick={handleExportExcel}
              style={{
                padding: "7px 13px",
                borderRadius: 8,
                border: "none",
                background: "#15803d",
                color: "#ffffff",
                fontSize: 12.5,
                fontWeight: 700,
                cursor: "pointer",
              }}
            >
              {exportBusy === "excel" ? "Hazırlanıyor..." : "📗 Excel (.xlsx) Tablo İndir"}
            </button>
            <button
              type="button"
              disabled={Boolean(exportBusy)}
              onClick={handleExportPdf}
              style={{
                padding: "7px 13px",
                borderRadius: 8,
                border: "none",
                background: "#b91c1c",
                color: "#ffffff",
                fontSize: 12.5,
                fontWeight: 700,
                cursor: "pointer",
              }}
            >
              {exportBusy === "pdf" ? "Hazırlanıyor..." : "📕 PDF Rapor İndir"}
            </button>
          </div>
        </section>
      )}

      {/* BELGE İÇİ METİN BULGULARI (VARSA) */}
      {evaluatedNotes.length > 0 && (
        <section
          className="kart"
          style={{
            background: "#ffffff",
            borderRadius: 12,
            padding: 16,
            border: "1px solid #e2e8f0",
          }}
        >
          <h4 style={{ margin: "0 0 10px", fontSize: 14, color: "#0f172a" }}>
            📝 Rapor İçi Metin ve SMS Açıklama Bulguları ({evaluatedNotes.length})
          </h4>
          <div style={{ display: "flex", flexDirection: "column", gap: 8 }}>
            {evaluatedNotes
              .filter((n) => (filterMode === "hits" ? n.ev.hasHit : true))
              .map((n, idx) => (
                <div
                  key={idx}
                  style={{
                    padding: "8px 12px",
                    borderRadius: 8,
                    background: n.ev.hasHit ? "#fef2f2" : "#f8fafc",
                    border: n.ev.hasHit ? "1px solid #fca5a5" : "1px solid #e2e8f0",
                    fontSize: 13,
                    lineHeight: 1.5,
                  }}
                >
                  <div style={{ fontSize: 11, color: "#64748b", marginBottom: 2 }}>{n.sourceFile}</div>
                  <HighlightedText segments={n.ev.segments} />
                </div>
              ))}
          </div>
        </section>
      )}

      {/* SOHBET KAYDI TESPİT EDİLEN RESİMLER LİSTESİ */}
      {items.length > 0 && (
        <section
          className="kart"
          style={{
            background: "#ffffff",
            borderRadius: 12,
            padding: 16,
            border: "1px solid #cbd5e1",
          }}
        >
          <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", flexWrap: "wrap", gap: 8, marginBottom: 10 }}>
            <h4 style={{ margin: 0, fontSize: 14.5, fontWeight: 700, color: "#0f172a" }}>
              💬 Sohbet Kaydı Tespit Edilen Resimler ({stats.chatScreens})
            </h4>
            <button
              type="button"
              onClick={() => setFilterMode(filterMode === "chats" ? "all" : "chats")}
              style={{
                padding: "5px 11px",
                borderRadius: 7,
                border: "1px solid #2563eb",
                background: filterMode === "chats" ? "#2563eb" : "#eff6ff",
                color: filterMode === "chats" ? "#ffffff" : "#1d4ed8",
                fontSize: 12,
                fontWeight: 700,
                cursor: "pointer",
              }}
            >
              {filterMode === "chats" ? "Tüm Görselleri Göster" : "Aşağıda Sadece Sohbet Resimlerini Listele"}
            </button>
          </div>

          {stats.chatScreens === 0 ? (
            <div style={{ fontSize: 12.5, color: "#64748b" }}>
              {isProcessing ? "Görseller taranıyor, sohbet kaydı tespit edilen resimler burada listelenecektir..." : "Henüz sohbet kaydı içeren resim tespit edilmedi."}
            </div>
          ) : (
            <div style={{ overflowX: "auto" }}>
              <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 12.5 }}>
                <thead>
                  <tr style={{ background: "#f1f5f9", textAlign: "left" }}>
                    <th style={{ padding: "6px 8px", borderBottom: "1px solid #cbd5e1" }}>Görsel</th>
                    <th style={{ padding: "6px 8px", borderBottom: "1px solid #cbd5e1" }}>Dosya Adı / Sayfa</th>
                    <th style={{ padding: "6px 8px", borderBottom: "1px solid #cbd5e1" }}>Karşı Taraf</th>
                    <th style={{ padding: "6px 8px", borderBottom: "1px solid #cbd5e1" }}>Mesaj</th>
                    <th style={{ padding: "6px 8px", borderBottom: "1px solid #cbd5e1" }}>Tespit Edilen Kriterler</th>
                    <th style={{ padding: "6px 8px", borderBottom: "1px solid #cbd5e1", width: 100 }}>İşlem</th>
                  </tr>
                </thead>
                <tbody>
                  {evaluatedItems
                    .filter((e) => e.item.screenType === "telegram_chat")
                    .map(({ item, hasHit, hitLabels, msgResults }) => (
                      <tr
                        key={`chat_row_${item.id}`}
                        style={{
                          background: hasHit ? "#fef2f2" : "#ffffff",
                          borderBottom: "1px solid #e2e8f0",
                        }}
                      >
                        <td style={{ padding: "6px 8px" }}>
                          <img
                            src={item.imageDataUrl}
                            alt={item.mediaName}
                            onClick={() => setZoomImage({ url: item.imageDataUrl, title: `#${item.index} ${item.mediaName}` })}
                            style={{ width: 42, height: 42, objectFit: "cover", borderRadius: 6, cursor: "zoom-in", border: "1px solid #cbd5e1" }}
                          />
                        </td>
                        <td style={{ padding: "6px 8px", fontWeight: 600 }}>
                          #{item.index} — {item.mediaName}
                          {item.pageNumber ? ` (Sayfa ${item.pageNumber})` : ""}
                        </td>
                        <td style={{ padding: "6px 8px" }}>
                          {item.peerName || "—"} {item.peerUsername ? `(${item.peerUsername})` : ""}
                        </td>
                        <td style={{ padding: "6px 8px" }}>{msgResults.length} satır</td>
                        <td style={{ padding: "6px 8px", color: hasHit ? "#dc2626" : "#16a34a", fontWeight: 700 }}>
                          {hasHit ? `🔴 ${hitLabels.join(", ")}` : "Temiz"}
                        </td>
                        <td style={{ padding: "6px 8px" }}>
                          <button
                            type="button"
                            onClick={() => {
                              setFilterMode("all");
                              setTimeout(() => {
                                document.getElementById(`evidence-card-${item.id}`)?.scrollIntoView({ behavior: "smooth", block: "start" });
                              }, 50);
                            }}
                            style={{
                              padding: "4px 10px",
                              borderRadius: 6,
                              border: "1px solid #cbd5e1",
                              background: "#f8fafc",
                              fontSize: 11.5,
                              fontWeight: 600,
                              cursor: "pointer",
                            }}
                          >
                            İncele ↓
                          </button>
                        </td>
                      </tr>
                    ))}
                </tbody>
              </table>
            </div>
          )}
        </section>
      )}

      {/* 4. PANEL: YAN YANA GÖRSEL + DÜZENLENEBİLİR SOHBET / PROFİL KARTLARI */}
      <div style={{ display: "flex", flexDirection: "column", gap: 14 }}>
        {filteredEvaluatedItems.map(({ item, hasHit, hitLabels, msgResults, profileBioEv, profileGroupEvs, rawEv }) => (
          <section
            id={`evidence-card-${item.id}`}
            key={item.id}
            className="kart"
            style={{
              background: "#ffffff",
              borderRadius: 12,
              padding: 16,
              border: hasHit ? "2px solid #ef4444" : "1px solid #e2e8f0",
              boxShadow: hasHit ? "0 4px 12px rgba(239,68,68,0.10)" : "0 1px 3px rgba(15,23,42,0.04)",
            }}
          >
            {/* Kart Üst Başlığı */}
            <div
              style={{
                display: "flex",
                flexWrap: "wrap",
                justifyContent: "space-between",
                alignItems: "center",
                gap: 8,
                paddingBottom: 10,
                marginBottom: 12,
                borderBottom: "1px solid #f1f5f9",
              }}
            >
              <div style={{ display: "flex", alignItems: "center", gap: 8, flexWrap: "wrap" }}>
                <span
                  style={{
                    background: hasHit ? "#dc2626" : "#1e293b",
                    color: "#ffffff",
                    fontWeight: 700,
                    fontSize: 12,
                    padding: "3px 9px",
                    borderRadius: 6,
                  }}
                >
                  #{item.index} — {item.mediaName}
                </span>

                <select
                  value={item.screenType}
                  onChange={(e) => updateItemField(item.id, { screenType: e.target.value })}
                  style={{
                    padding: "4px 8px",
                    borderRadius: 6,
                    border: "1px solid #cbd5e1",
                    fontSize: 12,
                    fontWeight: 600,
                    background: "#f8fafc",
                  }}
                >
                  <option value="telegram_chat">💬 Telegram Sohbet Kaydı</option>
                  <option value="telegram_profile">👤 Telegram Profil Kartı</option>
                  <option value="telegram_own_account">📱 Cihaz Sahibi Telegram Hesabı</option>
                  <option value="device_info">ℹ️ Cihaz Hakkında / IMEI</option>
                  <option value="general_text">📄 Genel Görsel / Ekran Kaydı</option>
                </select>

                {hasHit &&
                  hitLabels.map((lbl) => (
                    <span
                      key={lbl}
                      style={{
                        background: "#fee2e2",
                        border: "1px solid #f87171",
                        color: "#b91c1c",
                        fontSize: 11.5,
                        fontWeight: 800,
                        padding: "2px 8px",
                        borderRadius: 999,
                      }}
                    >
                      🔴 {lbl}
                    </span>
                  ))}
              </div>

              <div style={{ display: "flex", gap: 6 }}>
                <button
                  type="button"
                  onClick={() => setItems((prev) => prev.filter((x) => x.id !== item.id))}
                  style={{
                    padding: "4px 9px",
                    borderRadius: 6,
                    border: "1px solid #fecaca",
                    background: "#fff1f2",
                    color: "#be123c",
                    fontSize: 11.5,
                    cursor: "pointer",
                  }}
                >
                  Kaldır
                </button>
              </div>
            </div>

            {/* Yan Yana Gövde: Sol = Telefon Fotoğrafı, Sağ = Sohbet / Profil Analizi */}
            <div style={{ display: "grid", gridTemplateColumns: "minmax(230px, 310px) 1fr", gap: 18, alignItems: "start" }}>
              {/* SOL: GÖRSEL VE ADLİ BİLİŞİM HASH BİLGİSİ */}
              <div style={{ display: "flex", flexDirection: "column", gap: 8 }}>
                <div
                  onClick={() => setZoomImage({ url: item.imageDataUrl, title: `#${item.index} ${item.mediaName}` })}
                  title="Büyütmek için tıklayın"
                  style={{
                    borderRadius: 10,
                    overflow: "hidden",
                    border: "1px solid #cbd5e1",
                    background: "#0f172a",
                    cursor: "zoom-in",
                    maxHeight: 430,
                    display: "flex",
                    justifyContent: "center",
                    alignItems: "center",
                  }}
                >
                  <img
                    src={item.imageDataUrl}
                    alt={item.mediaName}
                    style={{ maxWidth: "100%", maxHeight: 425, objectFit: "contain", display: "block" }}
                  />
                </div>
                <div style={{ display: "flex", justifyContent: "flex-end" }}>
                  <button
                    type="button"
                    onClick={async () => {
                      const res = await rotateImageDataUrl(item.imageDataUrl, 90);
                      if (!res) return;
                      setItems((prev) =>
                        prev.map((x) =>
                          x.id === item.id
                            ? { ...x, imageDataUrl: res.dataUrl, width: res.width, height: res.height }
                            : x
                        )
                      );
                    }}
                    title="Fotoğrafı saat yönünde 90° döndür (rapor çıktısına da yansır)"
                    style={{
                      padding: "3px 9px",
                      borderRadius: 6,
                      border: "1px solid #cbd5e1",
                      background: "#ffffff",
                      color: "#334155",
                      fontSize: 11.5,
                      fontWeight: 600,
                      cursor: "pointer",
                    }}
                  >
                    ↻ 90° Döndür
                  </button>
                </div>
                {item.forensicMeta && (
                  <div
                    style={{
                      background: "#f8fafc",
                      border: "1px solid #e2e8f0",
                      borderRadius: 8,
                      padding: "6px 10px",
                      fontSize: 11,
                      color: "#475569",
                      lineHeight: 1.45,
                    }}
                  >
                    {item.forensicMeta.fileName && (
                      <div>
                        <strong>Dosya:</strong> {item.forensicMeta.fileName}
                      </div>
                    )}
                    {item.forensicMeta.modifiedAt && (
                      <div>
                        <strong>Tarih:</strong> {item.forensicMeta.modifiedAt}
                      </div>
                    )}
                    {item.forensicMeta.md5 && (
                      <div style={{ wordBreak: "break-all" }}>
                        <strong>MD5:</strong> {item.forensicMeta.md5}
                      </div>
                    )}
                  </div>
                )}
              </div>

              {/* SAĞ: ÇIKARILAN SOHBET DÖKÜMÜ VEYA PROFİL BİLGİLERİ */}
              <div style={{ display: "flex", flexDirection: "column", gap: 10 }}>
                {/* Karşı Kişi & Kullanıcı Adı Başlığı */}
                {(item.screenType === "telegram_chat" || item.screenType === "telegram_profile") && (
                  <div style={{ display: "flex", gap: 8, flexWrap: "wrap" }}>
                    <div style={{ flex: 1, minWidth: 160 }}>
                      <label style={{ display: "block", fontSize: 11, fontWeight: 700, color: "#64748b", marginBottom: 2 }}>
                        Karşı Taraf Görünen Adı (Sol Balonlar)
                      </label>
                      <input
                        type="text"
                        value={item.peerName || ""}
                        onChange={(e) =>
                          updateItemField(item.id, {
                            peerName: e.target.value,
                            profile: item.profile ? { ...item.profile, displayName: e.target.value } : item.profile,
                          })
                        }
                        placeholder="Örn: Poyraz Efe Yalçın / Bayo Alex"
                        style={{ width: "100%", padding: "6px 10px", borderRadius: 7, border: "1px solid #cbd5e1", fontSize: 12.5, fontWeight: 600 }}
                      />
                    </div>
                    <div style={{ flex: 1, minWidth: 160 }}>
                      <label style={{ display: "block", fontSize: 11, fontWeight: 700, color: "#64748b", marginBottom: 2 }}>
                        Karşı Taraf Kullanıcı Adı
                      </label>
                      <input
                        type="text"
                        value={item.peerUsername || ""}
                        onChange={(e) =>
                          updateItemField(item.id, {
                            peerUsername: e.target.value,
                            profile: item.profile ? { ...item.profile, username: e.target.value } : item.profile,
                          })
                        }
                        placeholder="Örn: @poyraz2267"
                        style={{ width: "100%", padding: "6px 10px", borderRadius: 7, border: "1px solid #cbd5e1", fontSize: 12.5 }}
                      />
                    </div>
                  </div>
                )}

                {/* A) PROFİL KARTI GÖRÜNÜMÜ */}
                {item.screenType === "telegram_profile" && (
                  <div
                    style={{
                      background: "#f8fafc",
                      border: "1px solid #e2e8f0",
                      borderRadius: 10,
                      padding: 12,
                      display: "flex",
                      flexDirection: "column",
                      gap: 8,
                    }}
                  >
                    <div>
                      <div style={{ fontSize: 11.5, fontWeight: 700, color: "#475569" }}>Hakkında / Biyografi:</div>
                      <input
                        type="text"
                        value={item.profile?.bio || ""}
                        onChange={(e) =>
                          updateItemField(item.id, {
                            profile: { ...(item.profile || {}), bio: e.target.value },
                          })
                        }
                        placeholder="Profil hakkında bilgisi..."
                        style={{ width: "100%", padding: "6px 9px", borderRadius: 6, border: "1px solid #cbd5e1", fontSize: 12.5, marginTop: 3 }}
                      />
                      {profileBioEv?.hasHit && (
                        <div style={{ marginTop: 4, fontSize: 13 }}>
                          Önizleme: <HighlightedText segments={profileBioEv.segments} />
                        </div>
                      )}
                    </div>

                    <div>
                      <div style={{ fontSize: 11.5, fontWeight: 700, color: "#475569" }}>Ortak Gruplar:</div>
                      <input
                        type="text"
                        value={(item.profile?.groups || []).join(", ")}
                        onChange={(e) =>
                          updateItemField(item.id, {
                            profile: {
                              ...(item.profile || {}),
                              groups: e.target.value
                                .split(",")
                                .map((s) => s.trim())
                                .filter(Boolean),
                            },
                          })
                        }
                        placeholder="Grup adları (virgülle ayırın)"
                        style={{ width: "100%", padding: "6px 9px", borderRadius: 6, border: "1px solid #cbd5e1", fontSize: 12.5, marginTop: 3 }}
                      />
                      {profileGroupEvs.length > 0 && (
                        <div style={{ marginTop: 6, display: "flex", gap: 8, flexWrap: "wrap", fontSize: 13 }}>
                          {profileGroupEvs.map((g, gi) => (
                            <span key={gi} style={{ padding: "3px 8px", background: "#ffffff", borderRadius: 6, border: "1px solid #cbd5e1" }}>
                              👥 <HighlightedText segments={g.ev.segments} />
                            </span>
                          ))}
                        </div>
                      )}
                    </div>
                  </div>
                )}

                {/* B) CİHAZDA KURULU KENDİ TELEGRAM HESABI */}
                {item.screenType === "telegram_own_account" && (
                  <div style={{ background: "#ecfdf5", border: "1px solid #6ee7b7", borderRadius: 10, padding: 12 }}>
                    <div style={{ fontSize: 12.5, fontWeight: 700, color: "#065f46", marginBottom: 6 }}>
                      📱 İncelenen Cihazda Kurulu Telegram Hesabı Tespit Edildi
                    </div>
                    <div style={{ fontSize: 13, color: "#1e293b" }}>
                      <strong>Hesap Bilgisi:</strong>{" "}
                      {[item.ownAccount?.displayName, item.ownAccount?.phone, item.ownAccount?.username]
                        .filter(Boolean)
                        .join(" • ") || item.rawText}
                    </div>
                  </div>
                )}

                {/* C) TELEGRAM SOHBET BALONLARI VE DÜZENLENEBİLİR DÖKÜM */}
                {(item.screenType === "telegram_chat" || msgResults.length > 0) && (
                  <div
                    style={{
                      background: "#eef2eb",
                      borderRadius: 10,
                      padding: 12,
                      border: "1px solid #cbd5e1",
                      display: "flex",
                      flexDirection: "column",
                      gap: 7,
                    }}
                  >
                    {msgResults.length === 0 && (
                      <div style={{ fontSize: 12.5, color: "#64748b", textAlign: "center", padding: 12 }}>
                        {item.ocrStatus === "pending"
                          ? "OCR analizi sırada bekliyor..."
                          : "Bu ekranda otomatik sohbet balonu ayrıştırılamadı; aşağıdan manuel satır ekleyebilirsiniz."}
                      </div>
                    )}

                    {msgResults.map(({ msg, ev }) => {
                      const isRight = msg.side === "right";
                      const isSystem = msg.side === "system";
                      const isEditing = editingMsgKey === msg.id;
                      const speakerName = isRight
                        ? rightSpeakerLabel
                        : isSystem
                        ? "Sistem / Medya Notu"
                        : [item.peerName || "Karşı Taraf", item.peerUsername ? `(${item.peerUsername})` : ""]
                            .filter(Boolean)
                            .join(" ");

                      return (
                        <div
                          key={msg.id}
                          style={{
                            display: "flex",
                            justifyContent: isSystem ? "center" : isRight ? "flex-end" : "flex-start",
                          }}
                        >
                          <div
                            style={{
                              maxWidth: isSystem ? "85%" : "78%",
                              minWidth: 190,
                              background: ev.hasHit
                                ? "#fff1f2"
                                : isSystem
                                ? "#dbe4d8"
                                : isRight
                                ? "#dcfce7"
                                : "#ffffff",
                              border: ev.hasHit
                                ? "2px solid #ef4444"
                                : isRight
                                ? "1px solid #86efac"
                                : "1px solid #cbd5e1",
                              borderRadius: 10,
                              padding: "7px 10px",
                              boxShadow: "0 1px 2px rgba(0,0,0,0.04)",
                            }}
                          >
                            {/* Konuşmacı + Yön Değiştir + Saat + Sil */}
                            <div
                              style={{
                                display: "flex",
                                justifyContent: "space-between",
                                alignItems: "center",
                                gap: 8,
                                marginBottom: 3,
                                fontSize: 11,
                              }}
                            >
                              <div style={{ display: "flex", alignItems: "center", gap: 5 }}>
                                <button
                                  type="button"
                                  title="Konuşmacı yönünü değiştir (Sol / Sağ / Sistem)"
                                  onClick={() => updateMessage(item.id, msg.id, { side: cycleMessageSide(msg.side) })}
                                  style={{
                                    border: "1px solid #cbd5e1",
                                    background: "#f8fafc",
                                    borderRadius: 4,
                                    fontSize: 10,
                                    padding: "1px 5px",
                                    cursor: "pointer",
                                  }}
                                >
                                  {isSystem ? "⏺" : isRight ? "➡️ Sağ" : "⬅️ Sol"}
                                </button>
                                <strong style={{ color: ev.hasHit ? "#b91c1c" : isRight ? "#166534" : "#1e3a8a" }}>
                                  {speakerName}
                                </strong>
                              </div>

                              <div style={{ display: "flex", alignItems: "center", gap: 4 }}>
                                <input
                                  type="text"
                                  value={msg.time || ""}
                                  onChange={(e) => updateMessage(item.id, msg.id, { time: e.target.value })}
                                  placeholder="Saat"
                                  style={{
                                    width: 46,
                                    fontSize: 10.5,
                                    padding: "1px 4px",
                                    border: "1px solid #e2e8f0",
                                    borderRadius: 4,
                                    textAlign: "center",
                                    color: "#64748b",
                                  }}
                                />
                                <button
                                  type="button"
                                  onClick={() => deleteMessage(item.id, msg.id)}
                                  title="Bu mesaj satırını sil"
                                  style={{
                                    border: "none",
                                    background: "transparent",
                                    color: "#94a3b8",
                                    cursor: "pointer",
                                    fontSize: 13,
                                    lineHeight: 1,
                                  }}
                                >
                                  ×
                                </button>
                              </div>
                            </div>

                            {/* Mesaj Metni (Tıklayınca Düzenle, Normalde Kırmızı Kriter Vurgulu) */}
                            {isEditing ? (
                              <div style={{ display: "flex", gap: 4 }}>
                                <input
                                  type="text"
                                  autoFocus
                                  value={msg.text}
                                  onChange={(e) => updateMessage(item.id, msg.id, { text: e.target.value })}
                                  onBlur={() => setEditingMsgKey(null)}
                                  onKeyDown={(e) => {
                                    if (e.key === "Enter" || e.key === "Escape") setEditingMsgKey(null);
                                  }}
                                  style={{
                                    flex: 1,
                                    padding: "4px 7px",
                                    borderRadius: 5,
                                    border: "1px solid #3b82f6",
                                    fontSize: 13,
                                  }}
                                />
                              </div>
                            ) : (
                              <div
                                onClick={() => setEditingMsgKey(msg.id)}
                                title="Metni düzenlemek için tıklayın"
                                style={{
                                  fontSize: 13.5,
                                  color: "#0f172a",
                                  cursor: "text",
                                  lineHeight: 1.45,
                                }}
                              >
                                <HighlightedText segments={ev.segments} />
                              </div>
                            )}

                            {ev.hasHit && (
                              <div style={{ marginTop: 4, fontSize: 10.5, fontWeight: 700, color: "#dc2626" }}>
                                🔴 Kriter: {ev.matchedLabels.join(", ")}
                              </div>
                            )}
                          </div>
                        </div>
                      );
                    })}

                    {/* Yeni Sohbet Satırı Ekleme Butonları */}
                    <div style={{ display: "flex", gap: 8, marginTop: 4, justifyContent: "space-between" }}>
                      <button
                        type="button"
                        onClick={() => addNewMessage(item.id, "left")}
                        style={{
                          padding: "4px 10px",
                          borderRadius: 6,
                          border: "1px solid #cbd5e1",
                          background: "#ffffff",
                          fontSize: 11.5,
                          fontWeight: 600,
                          cursor: "pointer",
                        }}
                      >
                        + Sol Mesaj Ekle (Karşı)
                      </button>
                      <button
                        type="button"
                        onClick={() => addNewMessage(item.id, "right")}
                        style={{
                          padding: "4px 10px",
                          borderRadius: 6,
                          border: "1px solid #86efac",
                          background: "#dcfce7",
                          color: "#166534",
                          fontSize: 11.5,
                          fontWeight: 600,
                          cursor: "pointer",
                        }}
                      >
                        + Sağ Mesaj Ekle (Cihaz)
                      </button>
                    </div>
                  </div>
                )}

                {/* D) CİHAZ HAKKINDA VEYA GENEL METİN */}
                {(item.screenType === "device_info" || item.screenType === "general_text") && msgResults.length === 0 && (
                  <div style={{ background: "#f8fafc", borderRadius: 8, padding: 10, border: "1px solid #e2e8f0" }}>
                    <textarea
                      rows={4}
                      value={item.rawText || ""}
                      onChange={(e) => updateItemField(item.id, { rawText: e.target.value })}
                      placeholder="Ekran OCR metni..."
                      style={{ width: "100%", border: "1px solid #cbd5e1", borderRadius: 6, padding: 8, fontSize: 12.5 }}
                    />
                    {rawEv?.hasHit && (
                      <div style={{ marginTop: 6, fontSize: 13 }}>
                        <HighlightedText segments={rawEv.segments} />
                      </div>
                    )}
                  </div>
                )}
              </div>
            </div>
          </section>
        ))}
      </div>

      {/* EKRANI KARARTMAYAN SÜRÜKLENEBİLİR YAN PANEL GÖRSEL BÜYÜTÜCÜ (BODY PORTAL) */}
      {zoomImage &&
        createPortal(
          <div
            style={{
              position: "fixed",
              left: viewerPos.x,
              top: viewerPos.y,
              height: "calc(100vh - 84px)",
              width: "min(38vw, 500px)",
              background: "#ffffff",
              border: "2px solid #2563eb",
              borderRadius: 12,
              boxShadow: "0 14px 40px rgba(15,23,42,0.28)",
              zIndex: 2000,
              display: "flex",
              flexDirection: "column",
              overflow: "hidden",
              fontFamily: "system-ui, -apple-system, sans-serif",
            }}
          >
            <div
              onMouseDown={(ev) => {
                if (ev.target.closest("button")) return;
                dragStateRef.current = {
                  startX: ev.clientX,
                  startY: ev.clientY,
                  origX: viewerPos.x,
                  origY: viewerPos.y,
                };
              }}
              title="Pencereyi sağa sola taşımak için buradan tutarak sürükleyin"
              style={{
                display: "flex",
                alignItems: "center",
                justifyContent: "space-between",
                gap: 8,
                padding: "9px 12px",
                background: "#0f172a",
                color: "#ffffff",
                fontSize: 12.5,
                fontWeight: 700,
                flexShrink: 0,
                cursor: "grab",
                userSelect: "none",
              }}
            >
              <span style={{ overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>
                ✥ {zoomImage.title}
              </span>
              <div style={{ display: "flex", alignItems: "center", gap: 4, flexShrink: 0 }}>
                <button
                  type="button"
                  onClick={() =>
                    setViewerPos((p) => ({
                      x: p.x > window.innerWidth / 2 - 200 ? 248 : Math.max(248, window.innerWidth - 520),
                      y: p.y,
                    }))
                  }
                  title="Sağa / Sola Kaydır"
                  style={{
                    padding: "2px 7px",
                    borderRadius: 5,
                    border: "1px solid #475569",
                    background: "#1e293b",
                    color: "#93c5fd",
                    cursor: "pointer",
                    fontSize: 11.5,
                    fontWeight: 700,
                  }}
                >
                  ⇄
                </button>
                <button
                  type="button"
                  onClick={() => setZoomScale((s) => Math.max(0.75, +(s - 0.25).toFixed(2)))}
                  title="Küçült"
                  style={{
                    padding: "2px 8px",
                    borderRadius: 5,
                    border: "1px solid #475569",
                    background: "#1e293b",
                    color: "#ffffff",
                    cursor: "pointer",
                    fontWeight: 700,
                  }}
                >
                  −
                </button>
                <button
                  type="button"
                  onClick={() => setZoomScale(1)}
                  title="Sığdır"
                  style={{
                    padding: "2px 7px",
                    borderRadius: 5,
                    border: "1px solid #475569",
                    background: "#1e293b",
                    color: "#e2e8f0",
                    cursor: "pointer",
                    fontSize: 11,
                  }}
                >
                  {Math.round(zoomScale * 100)}%
                </button>
                <button
                  type="button"
                  onClick={() => setZoomScale((s) => Math.min(3, +(s + 0.25).toFixed(2)))}
                  title="Yakınlaştır"
                  style={{
                    padding: "2px 8px",
                    borderRadius: 5,
                    border: "1px solid #475569",
                    background: "#1e293b",
                    color: "#ffffff",
                    cursor: "pointer",
                    fontWeight: 700,
                  }}
                >
                  +
                </button>
                <button
                  type="button"
                  onClick={() => setZoomRotate((r) => (r + 90) % 360)}
                  title="90° Döndür"
                  style={{
                    padding: "2px 7px",
                    borderRadius: 5,
                    border: "1px solid #475569",
                    background: "#1e293b",
                    color: "#ffffff",
                    cursor: "pointer",
                    fontSize: 11.5,
                  }}
                >
                  ↻
                </button>
                <button
                  type="button"
                  onClick={() => setZoomImage(null)}
                  title="Kapat (ESC)"
                  style={{
                    padding: "2px 8px",
                    borderRadius: 5,
                    border: "none",
                    background: "#dc2626",
                    color: "#ffffff",
                    cursor: "pointer",
                    fontWeight: 700,
                    marginLeft: 4,
                  }}
                >
                  ✕
                </button>
              </div>
            </div>

            <div
              style={{
                flex: 1,
                minHeight: 0,
                overflow: "auto",
                background: "#1e293b",
                display: "flex",
                justifyContent: zoomScale > 1 ? "flex-start" : "center",
                alignItems: zoomScale > 1 ? "flex-start" : "center",
                padding: 10,
              }}
            >
              <img
                src={zoomImage.url}
                alt={zoomImage.title}
                style={{
                  width: zoomScale > 1 ? `${zoomScale * 100}%` : "100%",
                  height: zoomScale <= 1 ? "100%" : "auto",
                  objectFit: "contain",
                  borderRadius: 6,
                  transform: zoomRotate ? `rotate(${zoomRotate}deg)` : undefined,
                  transition: "transform 0.15s ease",
                }}
              />
            </div>

            <div
              style={{
                padding: "6px 12px",
                background: "#f8fafc",
                borderTop: "1px solid #e2e8f0",
                fontSize: 11.5,
                color: "#475569",
                display: "flex",
                justifyContent: "space-between",
                flexShrink: 0,
              }}
            >
              <span>Sağ taraftaki sohbet metinlerini tıklayıp düzenleyebilirsiniz.</span>
              <span>ESC ile kapanır</span>
            </div>
          </div>,
          document.body
        )}

      {/* PDF RAPORU İÇİN ARKA PLAN KURUMSAL BASKI GÖRÜNÜMÜ */}
      <div style={{ position: "fixed", left: -99999, top: 0, width: 794, background: "#ffffff", color: "#0f172a", padding: 32 }} ref={pdfPrintRef}>
        <div style={{ textAlign: "center", fontWeight: 700, fontSize: 14, lineHeight: 1.4 }}>
          <div>T.C.</div>
          <div>TOKAT VALİLİĞİ</div>
          <div>İl Emniyet Müdürlüğü — Siber Suçlarla Mücadele Şube Müdürlüğü</div>
          <div>S3 Büro Amirliği</div>
          <div style={{ fontSize: 17, marginTop: 10, marginBottom: 14 }}>İMAJ İNCELEME RAPORU</div>
        </div>

        <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 12, marginBottom: 16 }}>
          <tbody>
            {[
              ["Talep Eden Makam", reportMeta.requestingAuthority || "—"],
              ["Kararı Veren Makam", reportMeta.decisionAuthority || "—"],
              ["Materyal Sahibi / Şüpheli", reportMeta.suspectName || rightSpeakerLabel || "—"],
              ["Cihazda Kurulu Hesap", reportMeta.suspectAccount || "—"],
            ].map(([k, v]) => (
              <tr key={k}>
                <td style={{ border: "1px solid #94a3b8", padding: "5px 8px", fontWeight: 700, background: "#f1f5f9", width: "30%" }}>
                  {k}
                </td>
                <td style={{ border: "1px solid #94a3b8", padding: "5px 8px" }}>{v}</td>
              </tr>
            ))}
          </tbody>
        </table>

        {evaluatedItems
          .filter((e) => (onlyHitsInReport ? e.hasHit : true))
          .map(({ item, hasHit, msgResults, profileBioEv, profileGroupEvs, rawEv }) => (
            <div key={item.id} style={{ marginBottom: 18, paddingBottom: 12, borderBottom: "1px solid #cbd5e1" }}>
              <div style={{ fontWeight: 700, fontSize: 13, color: hasHit ? "#b91c1c" : "#0f172a", marginBottom: 6 }}>
                #{item.index} — {item.mediaName} ({ekranTuruEtiketi(item.screenType)})
                {item.peerName ? ` — ${item.peerName} ${item.peerUsername || ""}` : ""}
              </div>

              {includeImagesInReport && item.imageDataUrl && (
                <div style={{ textAlign: "center", marginBottom: 8 }}>
                  <img src={item.imageDataUrl} alt={item.mediaName} style={{ maxHeight: 260, maxWidth: 240, objectFit: "contain" }} />
                </div>
              )}

              {item.screenType === "telegram_profile" && item.profile && (
                <div style={{ fontSize: 12, lineHeight: 1.5 }}>
                  <div>
                    <strong>Görünen Ad:</strong> {item.profile.displayName || "—"} | <strong>Kullanıcı Adı:</strong> {item.profile.username || "—"}
                  </div>
                  {profileBioEv && (
                    <div>
                      <strong>Hakkında:</strong> <HighlightedText segments={profileBioEv.segments} />
                    </div>
                  )}
                  {profileGroupEvs.map((g, gi) => (
                    <div key={gi}>
                      <strong>Grup:</strong> <HighlightedText segments={g.ev.segments} />
                    </div>
                  ))}
                </div>
              )}

              {msgResults.length > 0 && (
                <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 11.5, marginTop: 6 }}>
                  <thead>
                    <tr style={{ background: "#f1f5f9" }}>
                      <th style={{ border: "1px solid #cbd5e1", padding: 4, width: "10%" }}>Saat</th>
                      <th style={{ border: "1px solid #cbd5e1", padding: 4, width: "25%" }}>Konuşmacı</th>
                      <th style={{ border: "1px solid #cbd5e1", padding: 4, width: "45%" }}>Mesaj</th>
                      <th style={{ border: "1px solid #cbd5e1", padding: 4, width: "20%" }}>Kriter</th>
                    </tr>
                  </thead>
                  <tbody>
                    {msgResults.map(({ msg, ev }) => (
                      <tr key={msg.id} style={{ background: ev.hasHit ? "#fef2f2" : "#ffffff" }}>
                        <td style={{ border: "1px solid #cbd5e1", padding: 4 }}>{msg.time || "—"}</td>
                        <td style={{ border: "1px solid #cbd5e1", padding: 4, fontWeight: 700 }}>
                          {msg.side === "right" ? rightSpeakerLabel : msg.side === "left" ? item.peerName || "Karşı Taraf" : "Sistem"}
                        </td>
                        <td style={{ border: "1px solid #cbd5e1", padding: 4 }}>
                          <HighlightedText segments={ev.segments} />
                        </td>
                        <td style={{ border: "1px solid #cbd5e1", padding: 4, color: "#dc2626", fontWeight: 700 }}>
                          {ev.hasHit ? ev.matchedLabels.join(", ") : ""}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              )}

              {msgResults.length === 0 && rawEv && item.screenType !== "telegram_profile" && (
                <div style={{ fontSize: 11.5 }}>
                  <HighlightedText segments={rawEv.segments} />
                </div>
              )}
            </div>
          ))}
      </div>
    </div>
  );
}
