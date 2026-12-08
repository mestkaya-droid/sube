/**
 * Tokat S3 Büro Analiz ve Raporlama — Tam Başlatıcı
 *
 * Hem senkronizasyon sunucusunu (server/index.js → port 5122)
 * hem de Vite geliştirme sunucusunu (port 5121) aynı anda başlatır.
 *
 * Kullanım:
 *   npm run tam-baslat
 *   node scripts/tam-baslat.mjs
 */

import { spawn } from "node:child_process";
import path from "node:path";
import { fileURLToPath } from "node:url";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const kOk = path.join(__dirname, "..");

function surec(komut, argümanlar, etiket, renk) {
  const alt = spawn(komut, argümanlar, {
    cwd: kOk,
    shell: true,
    stdio: "pipe"
  });

  alt.stdout.on("data", (veri) => {
    const satirlar = String(veri).split("\n").filter((s) => s.trim());
    satirlar.forEach((satir) => console.log(`${renk}[${etiket}]\x1b[0m ${satir}`));
  });

  alt.stderr.on("data", (veri) => {
    const satirlar = String(veri).split("\n").filter((s) => s.trim());
    satirlar.forEach((satir) => console.error(`${renk}[${etiket}]\x1b[0m ${satir}`));
  });

  alt.on("close", (kod) => {
    console.log(`${renk}[${etiket}]\x1b[0m Süreç sonlandı (kod: ${kod})`);
  });

  return alt;
}

console.log("\x1b[36m━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━\x1b[0m");
console.log("\x1b[1mTokat S3 Büro Analiz ve Raporlama — Tam Başlatıcı\x1b[0m");
console.log("\x1b[36m━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━\x1b[0m");

// 1) Senkronizasyon sunucusu
const syncSurec = surec("node", ["server/index.js"], "SYNC", "\x1b[33m");

// 2) Vite geliştirme sunucusu (kısa gecikme ile)
setTimeout(() => {
  surec("npm", ["run", "baslat"], "VİTE", "\x1b[32m");
}, 800);

// Ana süreç Ctrl+C ile sonlandırılırsa alt süreçleri de kapat
process.on("SIGINT", () => {
  console.log("\n\x1b[31m[Kapatılıyor...]\x1b[0m");
  syncSurec.kill();
  process.exit(0);
});
