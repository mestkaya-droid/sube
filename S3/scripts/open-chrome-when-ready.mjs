import net from "node:net";
import { spawn } from "node:child_process";
import fs from "node:fs";
import path from "node:path";

const port = 5121;

// Komut satırından URL al; yoksa localhost kullan
const targetUrl = process.argv[2] || `http://localhost:${port}/`;

// Port kontrolü için her zaman 127.0.0.1 üzerinden bağlan
const connectHost = "127.0.0.1";
const maxWaitMs = 120_000;

function resolveChrome() {
  const fromEnv = process.env.TOKAT_CHROME_PATH;
  if (fromEnv && fs.existsSync(fromEnv)) return fromEnv;
  const roots = [
    process.env.PROGRAMFILES,
    process.env["PROGRAMFILES(X86)"],
    process.env.LOCALAPPDATA,
  ].filter(Boolean);
  for (const root of roots) {
    const p = path.join(root, "Google", "Chrome", "Application", "chrome.exe");
    if (fs.existsSync(p)) return p;
  }
  return null;
}

function waitForPort() {
  const deadline = Date.now() + maxWaitMs;
  return new Promise((resolve, reject) => {
    const poll = () => {
      if (Date.now() > deadline) {
        reject(new Error("timeout"));
        return;
      }
      const socket = net.createConnection({ host: connectHost, port });
      socket.once("connect", () => {
        socket.end();
        resolve();
      });
      socket.once("error", () => {
        socket.destroy();
        setTimeout(poll, 350);
      });
    };
    poll();
  });
}

const chrome = resolveChrome();
if (!chrome) {
  console.log("[UYARI] Google Chrome bulunamadı, varsayılan tarayıcı açılacak.");
  // Varsayılan tarayıcıya düş
  try {
    await waitForPort();
    spawn("cmd", ["/c", "start", "", targetUrl], { shell: false, detached: true, stdio: "ignore" }).unref();
  } catch {
    // sessiz çık
  }
  process.exit(0);
}

try {
  await waitForPort();
  console.log(`[BİLGİ] Chrome açılıyor: ${targetUrl}`);
  const child = spawn(chrome, [targetUrl], {
    detached: true,
    stdio: "ignore",
    windowsHide: true,
  });
  child.unref();
} catch {
  // Vite acilmadi veya zaman asimi; sessiz cik
}
process.exit(0);
