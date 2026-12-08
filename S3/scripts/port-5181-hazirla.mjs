/**
 * Programi-Baslat.bat — 5121 portu kontrolü.
 * Çıkış: 0 = Vite başlatılabilir, 2 = uygulama zaten çalışıyor
 */
import net from "node:net";

const port = Number(process.env.TOKAT_APP_PORT || 5121);
const url = `http://localhost:${port}/`;
const connectHost = "127.0.0.1";

function portAcikMi() {
  return new Promise((resolve) => {
    const socket = net.createConnection({ host: connectHost, port });
    socket.once("connect", () => {
      socket.end();
      resolve(true);
    });
    socket.once("error", () => {
      socket.destroy();
      resolve(false);
    });
    socket.setTimeout(800, () => {
      socket.destroy();
      resolve(false);
    });
  });
}

async function viteCalisiyorMu() {
  try {
    const ctrl = new AbortController();
    const t = setTimeout(() => ctrl.abort(), 2500);
    const yanit = await fetch(url, { signal: ctrl.signal });
    clearTimeout(t);
    if (!yanit.ok) return false;
    const metin = await yanit.text();
    return metin.includes("<!DOCTYPE html") || metin.includes("<!doctype html");
  } catch {
    return false;
  }
}

const acik = await portAcikMi();
if (!acik) {
  process.exit(0);
}

const viteHazir = await viteCalisiyorMu();
if (viteHazir) {
  console.log("");
  console.log("[Bilgi] Uygulama zaten çalışıyor:", url);
  console.log("        İkinci sunucu açılmadı. Tarayıcıda Ctrl+F5 ile yenileyin.");
  console.log("");
  process.exit(2);
}

console.log("");
console.log("[Uyarı] Port", port, "meşgul ama Vite yanıtı yok.");
console.log("        Eski Node/Vite sürecini Görev Yöneticisi'nden sonlandırın");
console.log("        veya: netstat -ano | findstr :5121");
console.log("");
process.exit(1);
