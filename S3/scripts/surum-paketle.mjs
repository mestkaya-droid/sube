import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import JSZip from "jszip";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const ROOT_DIR = path.join(__dirname, "..");
const PKG_FILE = path.join(ROOT_DIR, "package.json");

// Sürüm bilgisini oku
const pkg = JSON.parse(fs.readFileSync(PKG_FILE, "utf8"));
const surum = pkg.version || "0.0.0";
const zipAdi = `TokatTEKOP-Guncelleme-v${surum}.zip`;
const cikisYolu = path.join(ROOT_DIR, zipAdi);

console.log(`\n================================================================`);
console.log(`   Tokat TEKOP — Güncelleme Paketi Oluşturucu`);
console.log(`   Sürüm: ${surum}`);
console.log(`================================================================\n`);

// recursive zip ekleme fonksiyonu
function zipEkleRecursive(zip, dizinYolu, goreceliYolu = "") {
  const elemanlar = fs.readdirSync(dizinYolu, { withFileTypes: true });
  for (const eleman of elemanlar) {
    const tamYol = path.join(dizinYolu, eleman.name);
    const goreceliYol = goreceliYolu ? `${goreceliYolu}/${eleman.name}` : eleman.name;

    // Yoksayılacak klasörler/dosyalar
    if (eleman.isDirectory()) {
      if (
        eleman.name === "node_modules" ||
        eleman.name === "data" ||
        eleman.name === ".git" ||
        eleman.name === ".vscode" ||
        eleman.name === ".cursor" ||
        eleman.name === "brain" ||
        eleman.name === "scratch" ||
        eleman.name === ".system_generated" ||
        eleman.name === "dist" && !fs.existsSync(path.join(ROOT_DIR, "dist"))
      ) {
        continue;
      }
      zipEkleRecursive(zip, tamYol, goreceliYol);
    } else {
      // Oluşturulan zip dosyasını kendi içine ekleme
      if (eleman.name === zipAdi || eleman.name.endsWith(".zip") && eleman.name.startsWith("TokatTEKOP-Guncelleme-")) {
        continue;
      }
      const icerik = fs.readFileSync(tamYol);
      zip.file(goreceliYol, icerik);
    }
  }
}

async function calistir() {
  try {
    console.log("[1/2] Dosyalar taranıyor ve sıkıştırılıyor...");
    const zip = new JSZip();
    zipEkleRecursive(zip, ROOT_DIR);

    console.log("[2/2] ZIP dosyası yazılıyor...");
    const veri = await zip.generateAsync({
      type: "nodebuffer",
      compression: "DEFLATE",
      compressionOptions: { level: 6 }
    });

    fs.writeFileSync(cikisYolu, veri);
    const boyutMB = (veri.length / (1024 * 1024)).toFixed(2);
    
    console.log(`\n================================================================`);
    console.log(`   BAŞARILI: ${zipAdi} oluşturuldu.`);
    console.log(`   Dosya Boyutu: ${boyutMB} MB`);
    console.log(`   Yol: ${cikisYolu}`);
    console.log(`   Bu ZIP dosyasını Ana PC'deki klasöre çıkartarak güncelleyebilirsiniz.`);
    console.log(`================================================================\n`);
  } catch (err) {
    console.error("Paketleme sırasında HATA oluştu:", err);
    process.exit(1);
  }
}

calistir();
