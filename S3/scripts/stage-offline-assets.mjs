import fs from "node:fs/promises";
import path from "node:path";
import { fileURLToPath } from "node:url";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const vendorRoot = path.join(root, "public", "vendor", "tesseract");
const coreOut = path.join(vendorRoot, "core");
const langOut = path.join(vendorRoot, "lang");

async function kopyala(kaynak, hedef) {
  await fs.mkdir(path.dirname(hedef), { recursive: true });
  await fs.copyFile(kaynak, hedef);
}

async function main() {
  const ocrAktif = process.env.SFORMU_PDF_OCR === "1";
  if (!ocrAktif) {
    console.log("[offline] PDF OCR kapalı; Tesseract varlıkları atlandı.");
    return;
  }

  const kopyalar = [
    [
      path.join(root, "node_modules", "tesseract.js", "dist", "worker.min.js"),
      path.join(vendorRoot, "worker.min.js")
    ],
    [
      path.join(root, "node_modules", "@tesseract.js-data", "tur", "4.0.0", "tur.traineddata.gz"),
      path.join(langOut, "tur.traineddata.gz")
    ]
  ];

  const coreSrc = path.join(root, "node_modules", "tesseract.js-core");
  const coreDosyalar = await fs.readdir(coreSrc);
  for (const dosya of coreDosyalar) {
    if (dosya.startsWith("tesseract-core") && dosya.endsWith(".wasm.js")) {
      kopyalar.push([path.join(coreSrc, dosya), path.join(coreOut, dosya)]);
    }
  }

  for (const [kaynak, hedef] of kopyalar) {
    try {
      await fs.access(kaynak);
    } catch {
      throw new Error(`Çevrimdışı varlık bulunamadı: ${kaynak}`);
    }
    await kopyala(kaynak, hedef);
  }

  console.log("[offline] Tesseract varlıkları public/vendor altına hazırlandı.");
}

main().catch((err) => {
  console.error(err?.message || err);
  process.exit(1);
});
