import React, { useState, useRef, useEffect, useMemo } from "react";
import * as XLSX from "xlsx";

/**
 * OtelBirliktelikAnalizi - Çoklu/Tekli Excel üzerinden otel konaklama örtüşmelerini analiz eder.
 * Force-directed graph ve detay tablosu sunar.
 */
export function OtelBirliktelikAnalizi() {
  const [dosyalar, setDosyalar] = useState([]);
  const [isleniyor, setIsleniyor] = useState(false);
  const [analizSonucu, setAnalizSonucu] = useState(null);
  const [seciliKisi, setSeciliKisi] = useState(null);
  const [aramaMetni, setAramaMetni] = useState("");

  const canvasRef = useRef(null);
  const animasyonRef = useRef(null);
  const dugumlerRef = useRef([]);
  const kenarlarRef = useRef([]);
  const transformRef = useRef({ x: 0, y: 0, scale: 1 });
  const suruklemeRef = useRef({ aktif: false, startX: 0, startY: 0, node: null });

  // 1. DOSYA YÜKLEME VE EXCEL OKUMA
  const handleDosyaSecimi = async (e) => {
    const secilenDosyalar = Array.from(e.target.files);
    if (secilenDosyalar.length === 0) return;
    
    setIsleniyor(true);
    setDosyalar(secilenDosyalar);
    
    try {
      const tumKayitlar = [];
      for (const dosya of secilenDosyalar) {
        const buffer = await dosya.arrayBuffer();
        const workbook = XLSX.read(buffer, { type: "array" });
        const worksheet = workbook.Sheets[workbook.SheetNames[0]];
        const jsonRows = XLSX.utils.sheet_to_json(worksheet, { defval: "", raw: false });
        
        // Sütun eşleştirme
        jsonRows.forEach(row => {
          // Object key'lerini normalize edip arayalım (Türkçe karakterleri İngilizce karşılıklarıyla değiştir ve boşlukları sil)
          const normalizeKey = (k) => {
             let str = String(k)
               .replace(/i/g, 'i').replace(/İ/g, 'i').replace(/ı/g, 'i').replace(/I/g, 'i')
               .replace(/ş/g, 's').replace(/Ş/g, 's')
               .replace(/ğ/g, 'g').replace(/Ğ/g, 'g')
               .replace(/ü/g, 'u').replace(/Ü/g, 'u')
               .replace(/ö/g, 'o').replace(/Ö/g, 'o')
               .replace(/ç/g, 'c').replace(/Ç/g, 'c');
             return str.replace(/[^a-z0-9]/gi, "").toLowerCase();
          };
          
          const rowNormalized = {};
          Object.keys(row).forEach(k => {
            rowNormalized[normalizeKey(k)] = row[k];
          });
          
          // Beklenen değerler
          const tc = rowNormalized["kimlikno"] || rowNormalized["tc"] || rowNormalized["tckimlikno"] || rowNormalized["kimlik"] || "";
          const ad = rowNormalized["ad"] || rowNormalized["adi"] || "";
          const soyad = rowNormalized["soyad"] || rowNormalized["soyadi"] || "";
          const otelAdi = rowNormalized["tesisadi"] || rowNormalized["otel"] || rowNormalized["oteladi"] || rowNormalized["konaklamayeri"] || "";
          
          let giris = rowNormalized["gelistarihi"] || rowNormalized["giris"] || rowNormalized["giristarihi"] || "";
          let cikis = rowNormalized["oteldenayrilmatarihi"] || rowNormalized["cikis"] || rowNormalized["cikistarihi"] || "";
          let oda = rowNormalized["verilenoda"] || rowNormalized["oda"] || rowNormalized["odano"] || "";
          
          if (tc && (ad || soyad) && otelAdi && giris) {
            tumKayitlar.push({
              tc: String(tc).trim(),
              adSoyad: `${String(ad).trim()} ${String(soyad).trim()}`.trim(),
              otelAdi: String(otelAdi).trim(),
              oda: String(oda).trim() || "Bilinmiyor",
              giris: parseTarih(giris),
              cikis: cikis ? parseTarih(cikis) : parseTarih(giris) // Çıkış yoksa giriş ile aynı say
            });
          }
        });
      }
      
      analizEt(tumKayitlar);
    } catch (err) {
      console.error("Excel okuma hatası:", err);
      alert("Excel dosyaları okunurken bir hata oluştu.");
    } finally {
      setIsleniyor(false);
    }
  };

  // Tarih stringini (GG.AA.YYYY veya YYYY-AA-GG vb) timestamp'e çevirir
  const parseTarih = (tarihStr) => {
    if (!tarihStr) return 0;
    // Eğer Excel serial geldiyse (bazen formatlamadan dolayı sayı gelebilir)
    if (!isNaN(tarihStr) && typeof tarihStr === "number") {
      return new Date((tarihStr - (25567 + 1)) * 86400 * 1000).getTime();
    }
    
    // "12.05.2023 15:30" veya "2023-05-12T15:30:00Z" gibi formatların saat kısımlarını temizleyelim
    let str = String(tarihStr).trim();
    str = str.split("T")[0].split(" ")[0]; // Önce T'den böl (ISO formatı), sonra Boşluktan böl
    
    // Klasik GG.AA.YYYY veya GG/AA/YYYY
    const parcalar = str.split(/[./-]/);
    if (parcalar.length >= 3) {
      // Yıl başta mı sonda mı?
      if (parcalar[2].length === 4) { // GG.AA.YYYY
        return new Date(`${parcalar[2]}-${parcalar[1]}-${parcalar[0]}`).getTime();
      } else if (parcalar[0].length >= 4) { // YYYY.AA.GG (4 haneden büyük de olabilir bazen pis veri gelir)
        return new Date(`${parcalar[0].substring(0,4)}-${parcalar[1]}-${parcalar[2]}`).getTime();
      }
    }
    
    const d = new Date(str);
    return isNaN(d.getTime()) ? 0 : d.getTime();
  };

  // 2. BİRLİKTELİK ANALİZİ
  const analizEt = (kayitlar) => {
    // 1. Aynı kişilerin kayıtlarını tc'ye göre grupla
    const kisilerMap = new Map(); // tc -> { tc, adSoyad, konaklamalar: [] }
    
    kayitlar.forEach(k => {
      if (!kisilerMap.has(k.tc)) {
        kisilerMap.set(k.tc, { tc: k.tc, adSoyad: k.adSoyad, konaklamalar: [] });
      }
      kisilerMap.get(k.tc).konaklamalar.push(k);
    });
    
    const kisilerArr = Array.from(kisilerMap.values());
    const birliktelikler = [];
    const kenarMap = new Map(); // "tc1|tc2" -> { k1, k2, oteller: Set, gunSayisi, detay: [] }
    
    // 2. Herkesi birbiriyle kıyasla (O(N^2) ama genellikle çok büyük değil, büyükse optimize edilebilir)
    for (let i = 0; i < kisilerArr.length; i++) {
      for (let j = i + 1; j < kisilerArr.length; j++) {
        const k1 = kisilerArr[i];
        const k2 = kisilerArr[j];
        
        // K1 ve K2'nin tüm konaklamalarını karşılaştır
        k1.konaklamalar.forEach(kon1 => {
          k2.konaklamalar.forEach(kon2 => {
            // Aynı otel mi? (Büyük/küçük harf duyarsız)
            if (kon1.otelAdi.toLowerCase() === kon2.otelAdi.toLowerCase()) {
              // Tarihler örtüşüyor mu?
              // Örtüşme: max(giris1, giris2) <= min(cikis1, cikis2)
              const maxGiris = Math.max(kon1.giris, kon2.giris);
              const minCikis = Math.min(kon1.cikis, kon2.cikis);
              
              if (maxGiris <= minCikis) {
                // Birlikte konaklamışlar!
                const gunFarki = Math.max(1, Math.ceil((minCikis - maxGiris) / (1000 * 60 * 60 * 24)));
                
                const kenarKey = [k1.tc, k2.tc].sort().join("|");
                if (!kenarMap.has(kenarKey)) {
                  kenarMap.set(kenarKey, {
                    k1: k1.tc,
                    k2: k2.tc,
                    ad1: k1.adSoyad,
                    ad2: k2.adSoyad,
                    oteller: new Set(),
                    gunSayisi: 0,
                    detay: []
                  });
                }
                
                const kenar = kenarMap.get(kenarKey);
                kenar.oteller.add(kon1.otelAdi);
                kenar.gunSayisi += gunFarki;
                kenar.detay.push({
                  otel: kon1.otelAdi,
                  oda1: kon1.oda,
                  oda2: kon2.oda,
                  gun: gunFarki,
                  tarih1: `${new Date(kon1.giris).toLocaleDateString("tr-TR")} - ${new Date(kon1.cikis).toLocaleDateString("tr-TR")}`,
                  tarih2: `${new Date(kon2.giris).toLocaleDateString("tr-TR")} - ${new Date(kon2.cikis).toLocaleDateString("tr-TR")}`
                });
              }
            }
          });
        });
      }
    }
    
    // Graf verilerini oluştur
    // Sadece bağlantısı olan düğümleri alalım
    const aktifTcler = new Set();
    const finalKenarlar = [];
    
    kenarMap.forEach(v => {
      aktifTcler.add(v.k1);
      aktifTcler.add(v.k2);
      finalKenarlar.push({
        source: v.k1,
        target: v.k2,
        value: v.gunSayisi,
        oteller: Array.from(v.oteller).join(", "),
        ad1: v.ad1,
        ad2: v.ad2,
        detay: v.detay
      });
    });
    
    const finalDugumler = [];
    kisilerArr.forEach(k => {
      if (aktifTcler.has(k.tc)) {
        finalDugumler.push({
          id: k.tc,
          label: k.adSoyad,
          konaklamaSayisi: k.konaklamalar.length,
          // Fizik motoru için başlangıç değerleri
          x: Math.random() * 800,
          y: Math.random() * 600,
          vx: 0,
          vy: 0
        });
      }
    });
    
    setAnalizSonucu({
      dugumler: finalDugumler,
      kenarlar: finalKenarlar.sort((a, b) => b.value - a.value) // En çok birlikte olanlar üstte
    });
  };

  // 3. GRAFİK (CANVAS) YÖNETİMİ
  useEffect(() => {
    if (!analizSonucu || !canvasRef.current) return;
    
    const canvas = canvasRef.current;
    const ctx = canvas.getContext("2d");
    
    // Ekran çözünürlüğüne göre ayarla (Retina ekranlar için)
    const dpr = window.devicePixelRatio || 1;
    const rect = canvas.getBoundingClientRect();
    canvas.width = rect.width * dpr;
    canvas.height = rect.height * dpr;
    ctx.scale(dpr, dpr);
    
    // Canvas ortası
    const width = rect.width;
    const height = rect.height;
    
    // Ref'lere aktar (animasyon döngüsünde state kullanmak sorun yaratır)
    dugumlerRef.current = [...analizSonucu.dugumler];
    
    // Kenarları source/target id'lerinden düğüm referanslarına çevir
    kenarlarRef.current = analizSonucu.kenarlar.map(k => ({
      ...k,
      sourceObj: dugumlerRef.current.find(d => d.id === k.source),
      targetObj: dugumlerRef.current.find(d => d.id === k.target)
    }));
    
    // Tüm düğümleri merkeze yakın başlat
    dugumlerRef.current.forEach(d => {
      d.x = width / 2 + (Math.random() - 0.5) * 100;
      d.y = height / 2 + (Math.random() - 0.5) * 100;
      d.vx = 0;
      d.vy = 0;
      // Düğümün toplam bağlantı sayısını bul (büyüklük için)
      d.baglantiSayisi = kenarlarRef.current.filter(k => k.source === d.id || k.target === d.id).length;
      d.radius = 8 + Math.min(12, d.baglantiSayisi * 1.5);
    });
    
    // İlk görünümü ortalamak için transform ayarla
    transformRef.current = { x: 0, y: 0, scale: 1 };
    
    let isRunning = true;
    
    const forceDirectedLayout = () => {
      const nodes = dugumlerRef.current;
      const links = kenarlarRef.current;
      
      const REPULSION = 10000; // Düğümler birbirini çok daha güçlü itecek (ferahlık)
      const ATTRACTION = 0.008;
      const DAMPING = 0.5;
      const CENTER_GRAVITY = 0.03; // Merkeze çok sıkışmasınlar
      
      // 1. İtme kuvveti (Tüm düğümler birbirini iter)
      for (let i = 0; i < nodes.length; i++) {
        for (let j = i + 1; j < nodes.length; j++) {
          const n1 = nodes[i];
          const n2 = nodes[j];
          
          const dx = n1.x - n2.x;
          const dy = n1.y - n2.y;
          const distSq = dx * dx + dy * dy;
          
          if (distSq > 0 && distSq < 400000) { 
            const dist = Math.sqrt(distSq);
            const force = REPULSION / distSq;
            const fx = (dx / dist) * force;
            const fy = (dy / dist) * force;
            
            n1.vx += fx;
            n1.vy += fy;
            n2.vx -= fx;
            n2.vy -= fy;
          }
        }
      }
      
      // 2. Çekme kuvveti (Bağlı düğümler birbirini çeker)
      links.forEach(link => {
        if (!link.sourceObj || !link.targetObj) return;
        const n1 = link.sourceObj;
        const n2 = link.targetObj;
        
        const dx = n2.x - n1.x;
        const dy = n2.y - n1.y;
        const dist = Math.sqrt(dx * dx + dy * dy);
        
        const idealDist = 180; // Düğümler arası ideal mesafeyi açtık
        
        if (dist > 0) {
          const linkStrength = ATTRACTION * (1 + Math.min(10, link.value) * 0.1);
          const displacement = dist - idealDist;
          const force = displacement * linkStrength;
          
          const fx = (dx / dist) * force;
          const fy = (dy / dist) * force;
          
          n1.vx += fx;
          n1.vy += fy;
          n2.vx -= fx;
          n2.vy -= fy;
        }
      });
      
      // 3. Merkeze çekim ve Pozisyon güncelleme
      nodes.forEach(n => {
        if (suruklemeRef.current.node === n) {
          n.vx = 0;
          n.vy = 0;
          return;
        }
        
        const dx = width / 2 - n.x;
        const dy = height / 2 - n.y;
        n.vx += dx * CENTER_GRAVITY;
        n.vy += dy * CENTER_GRAVITY;
        
        n.vx *= DAMPING;
        n.vy *= DAMPING;
        
        const speed = Math.sqrt(n.vx * n.vx + n.vy * n.vy);
        if (speed > 25) {
          n.vx = (n.vx / speed) * 25;
          n.vy = (n.vy / speed) * 25;
        }
        
        n.x += n.vx;
        n.y += n.vy;
      });
    };
    
    // Avatar Harfleri İçin Yardımcı
    const getInitials = (name) => {
      if (!name) return "?";
      const parts = name.trim().split(" ");
      if (parts.length === 1) return parts[0].substring(0, 2).toUpperCase();
      return (parts[0][0] + parts[parts.length - 1][0]).toUpperCase();
    };

    const draw = () => {
      ctx.clearRect(0, 0, width, height);
      
      ctx.save();
      ctx.translate(transformRef.current.x, transformRef.current.y);
      ctx.scale(transformRef.current.scale, transformRef.current.scale);
      
      // Kenarları çiz (Kavisli Bezier Curve)
      kenarlarRef.current.forEach(link => {
        if (!link.sourceObj || !link.targetObj) return;
        
        const isHighlight = seciliKisi ? (link.source === seciliKisi.id || link.target === seciliKisi.id) : true;
        
        ctx.beginPath();
        const startX = link.sourceObj.x;
        const startY = link.sourceObj.y;
        const endX = link.targetObj.x;
        const endY = link.targetObj.y;
        
        // Kavis için kontrol noktası (ortanın biraz dışı)
        const midX = (startX + endX) / 2;
        const midY = (startY + endY) / 2;
        // Normal vektör
        const dx = endX - startX;
        const dy = endY - startY;
        const dist = Math.sqrt(dx*dx + dy*dy);
        const normalX = -dy / dist;
        const normalY = dx / dist;
        
        // Kavis miktarı
        const curveOffset = dist * 0.15; 
        const cpX = midX + normalX * curveOffset;
        const cpY = midY + normalY * curveOffset;
        
        ctx.moveTo(startX, startY);
        ctx.quadraticCurveTo(cpX, cpY, endX, endY);
        
        ctx.lineWidth = Math.min(10, 1.5 + link.value * 0.5);
        
        if (isHighlight) {
          if (link.value >= 10) {
            ctx.strokeStyle = "rgba(225, 29, 72, 0.9)"; // Neon Kırmızı
            ctx.shadowColor = "rgba(225, 29, 72, 0.6)";
            ctx.shadowBlur = 10;
          } else if (link.value >= 4) {
            ctx.strokeStyle = "rgba(245, 158, 11, 0.8)"; // Neon Turuncu
            ctx.shadowColor = "rgba(245, 158, 11, 0.5)";
            ctx.shadowBlur = 8;
          } else {
            ctx.strokeStyle = "rgba(14, 165, 233, 0.6)"; // Neon Mavi
            ctx.shadowColor = "rgba(14, 165, 233, 0.3)";
            ctx.shadowBlur = 4;
          }
        } else {
          ctx.strokeStyle = "rgba(226, 232, 240, 0.2)";
          ctx.shadowBlur = 0;
        }
        
        ctx.stroke();
        ctx.shadowBlur = 0; // reset
      });
      
      // Düğümleri çiz (Avatar Tarzı)
      dugumlerRef.current.forEach(node => {
        const isHighlight = seciliKisi ? 
          (node.id === seciliKisi.id || kenarlarRef.current.some(k => (k.source === seciliKisi.id && k.target === node.id) || (k.target === seciliKisi.id && k.source === node.id))) 
          : true;
          
        const isMuted = seciliKisi && !isHighlight;
        
        const r = node.radius + 6; // Avatarlar biraz daha büyük
        
        ctx.beginPath();
        ctx.arc(node.x, node.y, r, 0, Math.PI * 2);
        
        if (seciliKisi && node.id === seciliKisi.id) {
          ctx.fillStyle = "#1e293b"; // Koyu Lacivert
          ctx.strokeStyle = "#38bdf8"; // Neon mavi çerçeve
          ctx.lineWidth = 3;
          ctx.shadowColor = "rgba(56, 189, 248, 0.6)";
          ctx.shadowBlur = 15;
        } else if (isHighlight) {
          ctx.fillStyle = "#334155";
          ctx.strokeStyle = "#ffffff";
          ctx.lineWidth = 2;
          ctx.shadowColor = "rgba(0,0,0,0.3)";
          ctx.shadowBlur = 8;
          ctx.shadowOffsetY = 4;
        } else {
          ctx.fillStyle = "#f1f5f9";
          ctx.strokeStyle = "#cbd5e1";
          ctx.lineWidth = 1;
        }
        
        ctx.fill();
        ctx.stroke();
        ctx.shadowBlur = 0;
        
        // Avatar Harfleri
        if (!isMuted || !seciliKisi) {
           const initials = getInitials(node.label);
           ctx.font = "600 13px Inter, sans-serif";
           ctx.fillStyle = isMuted ? "#94a3b8" : "#ffffff";
           ctx.textAlign = "center";
           ctx.textBaseline = "middle";
           ctx.fillText(initials, node.x, node.y + 1);
        }
      });

      // İsim Etiketleri (Avatarın Altında)
      dugumlerRef.current.forEach(node => {
        const isHighlight = seciliKisi ? 
          (node.id === seciliKisi.id || kenarlarRef.current.some(k => (k.source === seciliKisi.id && k.target === node.id) || (k.target === seciliKisi.id && k.source === node.id))) 
          : true;
          
        const isMuted = seciliKisi && !isHighlight;

        if (isHighlight) {
          ctx.font = seciliKisi && node.id === seciliKisi.id ? "700 13px Inter, sans-serif" : "600 11.5px Inter, sans-serif";
          const textWidth = ctx.measureText(node.label).width;
          const textHeight = 14;
          const paddingX = 8;
          const paddingY = 4;
          const boxY = node.y + node.radius + 12; // Avatardan biraz aşağı
          
          ctx.fillStyle = isMuted ? "rgba(255,255,255,0.4)" : "rgba(255,255,255,0.92)";
          ctx.beginPath();
          ctx.roundRect(node.x - textWidth/2 - paddingX, boxY, textWidth + paddingX*2, textHeight + paddingY*2, 6);
          
          ctx.shadowColor = "rgba(0,0,0,0.08)";
          ctx.shadowBlur = 4;
          ctx.shadowOffsetY = 2;
          ctx.fill();
          
          ctx.shadowColor = "transparent";
          ctx.strokeStyle = isMuted ? "rgba(226, 232, 240, 0.5)" : "rgba(203, 213, 225, 0.8)";
          ctx.lineWidth = 1;
          ctx.stroke();

          ctx.fillStyle = isMuted ? "#94a3b8" : "#0f172a";
          ctx.textAlign = "center";
          ctx.textBaseline = "top";
          ctx.fillText(node.label, node.x, boxY + paddingY + 1);
        }
      });
      
      ctx.restore();
    };
    
    const loop = () => {
      if (!isRunning) return;
      forceDirectedLayout();
      draw();
      animasyonRef.current = requestAnimationFrame(loop);
    };
    
    // Animasyonu başlat
    loop();
    
    return () => {
      isRunning = false;
      if (animasyonRef.current) cancelAnimationFrame(animasyonRef.current);
    };
  }, [analizSonucu, seciliKisi]);

  // Fare etkileşimleri (Pan, Zoom, Sürükle)
  const handleWheel = (e) => {
    e.preventDefault(); // Sayfa kaymasını engelle
    const scaleAdjust = e.deltaY > 0 ? 0.9 : 1.1;
    
    const rect = canvasRef.current.getBoundingClientRect();
    const mouseX = e.clientX - rect.left;
    const mouseY = e.clientY - rect.top;
    
    // Zoom noktasını fareye göre ayarla
    const t = transformRef.current;
    
    // Farenin transformsuz koordinatları
    const dataX = (mouseX - t.x) / t.scale;
    const dataY = (mouseY - t.y) / t.scale;
    
    t.scale *= scaleAdjust;
    
    // Yeni transform ile t.x, t.y ayarla
    t.x = mouseX - dataX * t.scale;
    t.y = mouseY - dataY * t.scale;
  };

  const handleMouseDown = (e) => {
    const rect = canvasRef.current.getBoundingClientRect();
    const mouseX = e.clientX - rect.left;
    const mouseY = e.clientY - rect.top;
    
    const t = transformRef.current;
    const dataX = (mouseX - t.x) / t.scale;
    const dataY = (mouseY - t.y) / t.scale;
    
    // Düğüm tıklandı mı kontrol et (tersten ki üsttekini tutsun)
    let clickedNode = null;
    for (let i = dugumlerRef.current.length - 1; i >= 0; i--) {
      const n = dugumlerRef.current[i];
      const dx = n.x - dataX;
      const dy = n.y - dataY;
      if (dx * dx + dy * dy < (n.radius + 5) * (n.radius + 5)) {
        clickedNode = n;
        break;
      }
    }
    
    if (clickedNode) {
      suruklemeRef.current = { aktif: true, startX: dataX, startY: dataY, node: clickedNode };
      // State güncelle ki highlight olsun
      setSeciliKisi({ id: clickedNode.id, label: clickedNode.label });
    } else {
      // Pan modu (Boşluğa tıklandı)
      suruklemeRef.current = { aktif: true, startX: mouseX - t.x, startY: mouseY - t.y, node: null };
      setSeciliKisi(null);
    }
  };

  const handleMouseMove = (e) => {
    if (!suruklemeRef.current.aktif) return;
    
    const rect = canvasRef.current.getBoundingClientRect();
    const mouseX = e.clientX - rect.left;
    const mouseY = e.clientY - rect.top;
    
    if (suruklemeRef.current.node) {
      // Düğüm sürüklüyorsak
      const t = transformRef.current;
      const dataX = (mouseX - t.x) / t.scale;
      const dataY = (mouseY - t.y) / t.scale;
      
      suruklemeRef.current.node.x = dataX;
      suruklemeRef.current.node.y = dataY;
      // Hızını sıfırla ki fizik motoru sapıtmasın
      suruklemeRef.current.node.vx = 0;
      suruklemeRef.current.node.vy = 0;
    } else {
      // Pan yapıyorsak
      transformRef.current.x = mouseX - suruklemeRef.current.startX;
      transformRef.current.y = mouseY - suruklemeRef.current.startY;
    }
  };

  const handleMouseUp = () => {
    suruklemeRef.current.aktif = false;
    suruklemeRef.current.node = null;
  };

  // 4. TABLO VE FİLTRELEME
  const [genisletilmisSatirlar, setGenisletilmisSatirlar] = useState({});

  const toggleSatir = (idx) => {
    setGenisletilmisSatirlar(prev => ({
      ...prev,
      [idx]: !prev[idx]
    }));
  };

  const filtrelenmisKenarlar = useMemo(() => {
    if (!analizSonucu) return [];
    let liste = analizSonucu.kenarlar;
    
    if (seciliKisi) {
      liste = liste.filter(k => k.source === seciliKisi.id || k.target === seciliKisi.id);
    }
    
    if (aramaMetni) {
      const lower = aramaMetni.toLowerCase();
      liste = liste.filter(k => 
        k.ad1.toLowerCase().includes(lower) || 
        k.ad2.toLowerCase().includes(lower) || 
        k.oteller.toLowerCase().includes(lower)
      );
    }
    
    return liste;
  }, [analizSonucu, seciliKisi, aramaMetni]);

  // Grafiği PNG Olarak İndir
  const grafigiIndir = () => {
    if (!canvasRef.current) return;
    const dataUrl = canvasRef.current.toDataURL("image/png");
    const a = document.createElement("a");
    a.href = dataUrl;
    a.download = `Otel_Birliktelik_Analizi_${new Date().getTime()}.png`;
    a.click();
  };

  return (
    <div className="otelAnalizAnaKapsayici">
      <div className="kart otelAnalizUstAlan">
        <h2>Otel Birlikteliği Analizi</h2>
        <p className="bilgi">
          Operasyon şüphelilerinin konaklama (otel) kayıtlarını içeren Excel dosyasını yükleyin. 
          Sistem aynı otelde, tarihler örtüşecek şekilde konaklayan kişileri tespit edip görselleştirir.
        </p>
        
        <div className="dosyaYuklemeAlani">
          <label className="dosyaLabel">
            <input 
              type="file" 
              accept=".xlsx, .xls" 
              multiple 
              onChange={handleDosyaSecimi} 
              style={{ display: "none" }} 
            />
            <div className="dosyaYuklemeButonu">
              <svg viewBox="0 0 24 24" width="20" height="20" stroke="currentColor" strokeWidth="2" fill="none">
                <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"></path>
                <polyline points="17 8 12 3 7 8"></polyline>
                <line x1="12" y1="3" x2="12" y2="15"></line>
              </svg>
              <span>Excel Seç veya Sürükle (Çoklu Seçim Açık)</span>
            </div>
          </label>
          {dosyalar.length > 0 && (
            <div className="yuklenenDosyalarBilgi">
              {dosyalar.length} dosya yüklendi, {analizSonucu ? analizSonucu.dugumler.length : "0"} eşleşen kişi bulundu.
            </div>
          )}
        </div>
      </div>

      {isleniyor && <div className="yukleniyorGostergesi">Analiz yapılıyor, lütfen bekleyin...</div>}

      {analizSonucu && !isleniyor && analizSonucu.dugumler.length === 0 && (
        <div className="uyariMesaji">
          Yüklenen Excel dosyasında ortak konaklama yapan kişi bulunamadı. Lütfen kolon başlıklarının doğruluğunu (TesisAdi, KimlikNo, Adı vb.) kontrol edin.
        </div>
      )}

      {analizSonucu && !isleniyor && analizSonucu.dugumler.length > 0 && (
        <div className="otelAnalizIcerikGrid">
          {/* Üst Taraf: Grafik */}
          <div className="grafikKarti">
            <div className="grafikUstBilgi">
              <div style={{ display: 'flex', alignItems: 'center', gap: '16px' }}>
                <h3>İlişki Ağı Haritası</h3>
                {seciliKisi ? (
                  <div className="seciliKisiBilgi">
                    <span>Odaklanılan: <strong>{seciliKisi.label}</strong></span>
                    <button onClick={() => setSeciliKisi(null)} className="temizleBtn">Temizle</button>
                  </div>
                ) : (
                  <span className="grafikİpucu">Yakınlaştırmak için kaydır (scroll), düğümleri sürükle.</span>
                )}
              </div>
              <button className="indirBtn" onClick={grafigiIndir} title="Raporlar için PNG olarak kaydet">
                <svg viewBox="0 0 24 24" width="16" height="16" stroke="currentColor" strokeWidth="2" fill="none">
                  <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"></path>
                  <polyline points="7 10 12 15 17 10"></polyline>
                  <line x1="12" y1="15" x2="12" y2="3"></line>
                </svg>
                Resim Olarak İndir
              </button>
            </div>
            <div className="canvasKapsayici">
              <canvas 
                ref={canvasRef}
                onWheel={handleWheel}
                onMouseDown={handleMouseDown}
                onMouseMove={handleMouseMove}
                onMouseUp={handleMouseUp}
                onMouseLeave={handleMouseUp}
                className="birliktelikCanvas"
              />
            </div>
          </div>

          {/* Alt Taraf: Tablo */}
          <div className="tabloKarti">
            <div className="tabloUstBilgi">
              <h3>Ortak Konaklama Detayları</h3>
              <input 
                type="text" 
                placeholder="Kişi veya Otel ara..." 
                className="aramaKutusu"
                value={aramaMetni}
                onChange={e => setAramaMetni(e.target.value)}
              />
            </div>
            
            <div className="tabloSarmalayici" style={{ padding: '0 8px' }}>
              <table className="istihbaratTablosu">
                <thead>
                  <tr>
                    <th>Şahıs 1</th>
                    <th>Şahıs 2</th>
                    <th>Ortak Oteller</th>
                    <th>Örtüşme Özeti</th>
                  </tr>
                </thead>
                <tbody>
                  {filtrelenmisKenarlar.map((kenar, idx) => {
                    const k1Initials = kenar.ad1.split(" ").map((n, i, arr) => i === 0 || i === arr.length - 1 ? n[0] : "").join("").toUpperCase();
                    const k2Initials = kenar.ad2.split(" ").map((n, i, arr) => i === 0 || i === arr.length - 1 ? n[0] : "").join("").toUpperCase();
                    
                    return (
                    <React.Fragment key={idx}>
                      <tr className={`anaSatir ${seciliKisi && (seciliKisi.id === kenar.source || seciliKisi.id === kenar.target) ? "seciliSatir" : ""}`}>
                        <td onClick={() => setSeciliKisi({ id: kenar.source, label: kenar.ad1 })} className="tiklanabilir">
                          <div className="kisiEtiket">
                            <div className="kisiAvatar">{k1Initials}</div>
                            <span>{kenar.ad1}</span>
                          </div>
                        </td>
                        <td onClick={() => setSeciliKisi({ id: kenar.target, label: kenar.ad2 })} className="tiklanabilir">
                          <div className="kisiEtiket">
                            <div className="kisiAvatar">{k2Initials}</div>
                            <span>{kenar.ad2}</span>
                          </div>
                        </td>
                        <td className="otelHucre">
                          <div style={{ display: 'flex', flexDirection: 'column', gap: '8px' }}>
                            <span style={{ fontWeight: 600, color: '#334155', fontSize: '13.5px' }}>{kenar.oteller}</span>
                            <button 
                              onClick={() => toggleSatir(idx)}
                              style={{
                                background: 'transparent', border: 'none', color: '#2563eb', fontWeight: 700, 
                                fontSize: '12.5px', cursor: 'pointer', textAlign: 'left', display: 'inline-flex', alignItems: 'center', gap: '4px', padding: 0
                              }}
                            >
                              <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="3" style={{ transform: genisletilmisSatirlar[idx] ? 'rotate(90deg)' : 'rotate(0deg)', transition: '0.2s' }}>
                                <polyline points="9 18 15 12 9 6"></polyline>
                              </svg>
                              {kenar.detay.length} BİRLİKTELİK İNCELE
                            </button>
                          </div>
                        </td>
                        <td className="gunHucre">
                          <span className="ortusmeRozet">
                            <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2.5">
                              <path d="M13 2L3 14h9l-1 8 10-12h-9l1-8z"></path>
                            </svg>
                            {kenar.value} GÜN ORTAK
                          </span>
                        </td>
                      </tr>
                      {/* Genişletilmiş Görsel Zaman Çizelgesi (Timeline) */}
                      {genisletilmisSatirlar[idx] && (
                        <tr>
                          <td colSpan="4" style={{ padding: '0', background: 'transparent' }}>
                            <div style={{ padding: '0 16px 16px 16px' }}>
                              <div style={{ background: '#ffffff', borderRadius: '0 0 8px 8px', padding: '24px', border: '1px solid #e2e8f0', borderTop: 'none', boxShadow: '0 4px 6px -1px rgba(0,0,0,0.05)' }}>
                                <h4 style={{ margin: '0 0 20px 0', fontSize: '14px', color: '#1e293b', textTransform: 'uppercase', letterSpacing: '0.05em', borderBottom: '2px solid #f1f5f9', paddingBottom: '8px' }}>
                                  Birliktelik Zaman Çizelgesi
                                </h4>
                                
                                {kenar.detay.map((d, i) => (
                                  <div key={i} className="timelineCard">
                                    <div className="timelineOtel">
                                      <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="#475569" strokeWidth="2">
                                        <path d="M3 9l9-7 9 7v11a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z"></path>
                                      </svg>
                                      {d.otel}
                                      <span style={{ marginLeft: 'auto', background: '#f1f5f9', color: '#475569', fontSize: '11px', padding: '2px 8px', borderRadius: '12px' }}>Kayıt #{i+1}</span>
                                    </div>
                                    
                                    <div className="timelineRowItem">
                                      <div className="timelineKisi">
                                        <span>{kenar.ad1}</span>
                                        <span className="timelineOda">Oda: {d.oda1}</span>
                                      </div>
                                      <div className="timelineBarKapsayici">
                                        <div className="timelineBar kisi1">{d.tarih1}</div>
                                      </div>
                                    </div>
                                    
                                    <div className="timelineRowItem">
                                      <div className="timelineKisi">
                                        <span>{kenar.ad2}</span>
                                        <span className="timelineOda">Oda: {d.oda2}</span>
                                      </div>
                                      <div className="timelineBarKapsayici">
                                        <div className="timelineBar kisi2">{d.tarih2}</div>
                                      </div>
                                    </div>
                                    
                                    <div style={{ textAlign: 'center', marginTop: '12px' }}>
                                      <span className="ortusmeBand">⚡ {d.gun} GÜN BİRLİKTE</span>
                                    </div>
                                  </div>
                                ))}
                                
                              </div>
                            </div>
                          </td>
                        </tr>
                      )}
                    </React.Fragment>
                    );
                  })}
                  {filtrelenmisKenarlar.length === 0 && (
                    <tr>
                      <td colSpan="4" className="bosTablo">Sonuç bulunamadı.</td>
                    </tr>
                  )}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
