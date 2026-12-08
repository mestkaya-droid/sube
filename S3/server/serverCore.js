import { WebSocketServer, WebSocket } from "ws";
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import * as db from "./db.js";

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const PROJE_KOK = path.resolve(__dirname, "..");

let wss = null;
const bagliKullanicilar = new Map(); // ws -> { id, kullaniciAdi, baglantiZamani, ip }

function surumuOku() {
  try {
    const pkg = JSON.parse(fs.readFileSync(path.join(PROJE_KOK, "package.json"), "utf8"));
    return pkg.version || "1.0.0";
  } catch {
    return "1.0.0";
  }
}

// Tum istemcilere yayin yap (opsiyonel haric tutulan ile)
export function yayinla(mesajObjesi, haricTutWs = null) {
  if (!wss) return;
  const jsonStr = JSON.stringify(mesajObjesi);
  wss.clients.forEach((client) => {
    if (client !== haricTutWs && client.readyState === WebSocket.OPEN) {
      try {
        client.send(jsonStr);
      } catch (err) {
        console.warn("[WS] Yayın hatası:", err.message);
      }
    }
  });
}

// Kullanici listesini herkese duyur
function kullaniciListesiniDuyur() {
  const liste = Array.from(bagliKullanicilar.values());
  yayinla({
    tur: "kullanici_listesi",
    bagliKullanicilar: liste
  });
}

// HTTP sunucusuna WebSocket ekle
export function webSocketSunucusunuBaslat(httpServer) {
  if (wss) return wss;

  db.veritabaniniBaslat();

  wss = new WebSocketServer({ server: httpServer, path: "/sync-ws" });

  wss.on("connection", (ws, req) => {
    const ip = req.socket.remoteAddress || "Bilinmiyor";
    const kullaniciId = `user_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`;
    bagliKullanicilar.set(ws, {
      id: kullaniciId,
      kullaniciAdi: "İsimsiz",
      baglantiZamani: new Date().toISOString(),
      ip
    });

    console.log(`[WS] Yeni bağlantı: ${ip} (Toplam: ${bagliKullanicilar.size})`);

    // 1. Ilk baglanan istemciye tum disk verilerini gonder
    try {
      ws.send(
        JSON.stringify({
          tur: "baslangic",
          state: db.tumAnahtarlariAl(),
          bagliKullanicilar: Array.from(bagliKullanicilar.values())
        })
      );
    } catch (err) {
      console.error("[WS] Başlangıç verisi gönderilemedi:", err.message);
    }

    // 2. Mesajlari isle
    ws.on("message", (hamVeri) => {
      try {
        const mesaj = JSON.parse(hamVeri.toString());
        mesajiIsle(ws, mesaj);
      } catch (err) {
        console.warn("[WS] Hatalı mesaj formatı:", err.message);
      }
    });

    // 3. Baglanti koptugunda
    ws.on("close", () => {
      bagliKullanicilar.delete(ws);
      console.log(`[WS] Bağlantı kapandı: ${ip} (Kalan: ${bagliKullanicilar.size})`);
      kullaniciListesiniDuyur();
    });

    ws.on("error", (err) => {
      console.warn(`[WS] Soket hatası (${ip}):`, err.message);
    });
  });

  console.log("[WS] Senkronizasyon WebSocket sunucusu aktif: /sync-ws");
  return wss;
}

// Gelen WebSocket mesajlarini yonet
function mesajiIsle(ws, mesaj) {
  switch (mesaj.tur) {
    case "kullanici_giris": {
      const k = bagliKullanicilar.get(ws);
      if (k) {
        k.kullaniciAdi = mesaj.kullaniciAdi || "İsimsiz";
        kullaniciListesiniDuyur();
      }
      break;
    }

    case "surum_sorgula": {
      ws.send(
        JSON.stringify({
          tur: "surum_bilgisi",
          surum: surumuOku()
        })
      );
      break;
    }

    case "guncelle":
    case "zorla_yaz": {
      const zorlaYaz = mesaj.tur === "zorla_yaz";
      const { anahtar, deger, kullaniciAdi, istemciVersiyon } = mesaj;

      if (!anahtar) break;

      const sonuc = db.anahtarKaydet(anahtar, deger, kullaniciAdi, zorlaYaz, istemciVersiyon);

      if (sonuc.cakisma) {
        ws.send(
          JSON.stringify({
            tur: "cakisma",
            anahtar,
            sunucuKayit: sonuc.mevcutKayit
          })
        );
      } else {
        // Gonderene onay
        ws.send(
          JSON.stringify({
            tur: "onay",
            anahtar,
            versiyon: sonuc.versiyon
          })
        );
        // Diger tum istemcilere guncelleme yayini
        yayinla(
          {
            tur: "guncelleme",
            anahtar,
            kayit: sonuc.kayit
          },
          ws
        );
      }
      break;
    }

    case "genel_istatistik_tetikle": {
      yayinla({
        tur: "genel_istatistik_guncellendi"
      });
      break;
    }

    default:
      break;
  }
}

// REST API isteklerini Connect/Express formatinda karsilayan middleware
export function apiMiddleware(req, res, next) {
  const url = req.url ? req.url.split("?")[0] : "";

  // 0. POST /api/browser-log (İstemci tarafı hata ve kilitlenme loglayıcı)
  if (req.method === "POST" && url === "/api/browser-log") {
    let govde = "";
    req.on("data", (chunk) => { govde += chunk; });
    req.on("end", () => {
      try {
        console.error("\x1b[31m[TARAYICI İSTEMCİ HATASI]\x1b[0m", govde);
        const logsDir = path.join(PROJE_KOK, "data", "logs");
        if (!fs.existsSync(logsDir)) fs.mkdirSync(logsDir, { recursive: true });
        const zaman = new Date().toISOString();
        fs.appendFileSync(path.join(logsDir, "client-errors.log"), `[${zaman}] ${govde}\n`, "utf8");
      } catch (err) {
        console.error("Log kaydetme hatası:", err);
      }
      res.setHeader("Content-Type", "application/json");
      res.writeHead(200);
      res.end(JSON.stringify({ ok: true }));
    });
    return;
  }

  // 1. GET /api/genel-istatistik
  if (req.method === "GET" && url === "/api/genel-istatistik") {
    try {
      const satirlar = db.genelIstatistikAl();
      res.setHeader("Content-Type", "application/json; charset=utf-8");
      res.writeHead(200);
      res.end(JSON.stringify({ satirlar }));
    } catch (err) {
      res.writeHead(500, { "Content-Type": "application/json" });
      res.end(JSON.stringify({ error: err.message }));
    }
    return;
  }

  // 2. POST /api/genel-istatistik
  if (req.method === "POST" && url === "/api/genel-istatistik") {
    let govde = "";
    req.on("data", (chunk) => { govde += chunk; });
    req.on("end", () => {
      try {
        const parsed = JSON.parse(govde || "{}");
        const satirlar = parsed.satirlar || [];
        db.genelIstatistikKaydet(satirlar, "Web API");
        // WebSocket istemcilerini bilgilendir
        yayinla({ tur: "genel_istatistik_guncellendi" });

        res.setHeader("Content-Type", "application/json; charset=utf-8");
        res.writeHead(200);
        res.end(JSON.stringify({ success: true, count: satirlar.length }));
      } catch (err) {
        res.writeHead(400, { "Content-Type": "application/json" });
        res.end(JSON.stringify({ success: false, error: err.message }));
      }
    });
    return;
  }

  // 3. POST /genel-istatistik-yedek-kaydet (Binary Excel dosyasi)
  if (req.method === "POST" && url === "/genel-istatistik-yedek-kaydet") {
    const chunks = [];
    req.on("data", (chunk) => chunks.push(chunk));
    req.on("end", () => {
      try {
        const buffer = Buffer.concat(chunks);
        db.genelIstatistikExcelKaydet(buffer);
        res.setHeader("Content-Type", "application/json; charset=utf-8");
        res.writeHead(200);
        res.end(JSON.stringify({ success: true, message: "Excel yedeği başarıyla kaydedildi." }));
      } catch (err) {
        res.writeHead(500, { "Content-Type": "application/json" });
        res.end(JSON.stringify({ success: false, error: err.message }));
      }
    });
    return;
  }

  // 4. GET /api/depo-durum (Disk durumu ve yedek istatistikleri)
  if (req.method === "GET" && url === "/api/depo-durum") {
    try {
      const rapor = db.durumRaporuAl();
      res.setHeader("Content-Type", "application/json; charset=utf-8");
      res.writeHead(200);
      res.end(JSON.stringify(rapor));
    } catch (err) {
      res.writeHead(500, { "Content-Type": "application/json" });
      res.end(JSON.stringify({ error: err.message }));
    }
    return;
  }

  // 5. GET /api/yedek-indir (Tam disk veritabanını JSON olarak indir)
  if (req.method === "GET" && url === "/api/yedek-indir") {
    try {
      const simdi = new Date().toISOString().replace(/[:.]/g, "-");
      const dosyaAdi = `Tokat_S3_Buro_Yedek_${simdi}.json`;
      const tumVeri = {
        aktarimTarihi: new Date().toISOString(),
        uygulamaSurumu: surumuOku(),
        veritabani: db.tumAnahtarlariAl(),
        genelIstatistik: db.genelIstatistikAl()
      };
      const jsonBuffer = Buffer.from(JSON.stringify(tumVeri, null, 2), "utf8");

      res.setHeader("Content-Type", "application/json; charset=utf-8");
      res.setHeader("Content-Disposition", `attachment; filename="${dosyaAdi}"`);
      res.setHeader("Content-Length", jsonBuffer.length);
      res.writeHead(200);
      res.end(jsonBuffer);
    } catch (err) {
      res.writeHead(500, { "Content-Type": "text/plain; charset=utf-8" });
      res.end("Yedek indirme hatası: " + err.message);
    }
    return;
  }

  // 6. POST /api/yedek-yukle (Yüklenen yedekten geri yükle)
  if (req.method === "POST" && url === "/api/yedek-yukle") {
    let govde = "";
    req.on("data", (chunk) => { govde += chunk; });
    req.on("end", () => {
      try {
        const parsed = JSON.parse(govde);
        const kaynakVeri = parsed.veritabani ? { anahtarlar: parsed.veritabani } : parsed;
        const sonuc = db.yedektenGeriYukle(kaynakVeri);

        // Tum bagli istemcilere yeni durumu gonder
        yayinla({
          tur: "baslangic",
          state: db.tumAnahtarlariAl(),
          bagliKullanicilar: Array.from(bagliKullanicilar.values())
        });
        yayinla({ tur: "genel_istatistik_guncellendi" });

        res.setHeader("Content-Type", "application/json; charset=utf-8");
        res.writeHead(200);
        res.end(JSON.stringify({ success: true, message: "Yedek başarıyla geri yüklendi.", sonuc }));
      } catch (err) {
        res.writeHead(400, { "Content-Type": "application/json" });
        res.end(JSON.stringify({ success: false, error: err.message }));
      }
    });
    return;
  }

  next();
}
