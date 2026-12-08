import { defineConfig } from "vite";
import react from "@vitejs/plugin-react";
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import JSZip from "jszip";

const __dirname = path.dirname(fileURLToPath(import.meta.url));

async function guncellemePaketiOlustur() {
  const zip = new JSZip();
  const rootDir = __dirname;
  function zipEkle(zipObj, dizinYolu, goreceliYolu = "") {
    const elemanlar = fs.readdirSync(dizinYolu, { withFileTypes: true });
    for (const eleman of elemanlar) {
      const tamYol = path.join(dizinYolu, eleman.name);
      const goreceliYol = goreceliYolu ? `${goreceliYolu}/${eleman.name}` : eleman.name;
      if (eleman.isDirectory()) {
        if (["node_modules", "data", ".git", ".vscode", ".cursor", "brain", "scratch", ".system_generated", "dist"].includes(eleman.name)) continue;
        zipEkle(zipObj, tamYol, goreceliYol);
      } else {
        if (eleman.name.endsWith(".zip") && (eleman.name.startsWith("S3BURO-Guncelleme-") || eleman.name.startsWith("S3BURO-KaynakKod-"))) continue;
        const icerik = fs.readFileSync(tamYol);
        zipObj.file(goreceliYol, icerik);
      }
    }
  }
  zipEkle(zip, rootDir);
  return zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE", compressionOptions: { level: 1 } });
}

async function kaynaKoduPaketiOlustur() {
  const zip = new JSZip();
  const rootDir = __dirname;
  const KAYNAK_KLASORLER = ["src", "public", "scripts"];
  const KAYNAK_KOK_DOSYALAR = ["package.json", "vite.config.js", "index.html", ".editorconfig", ".gitattributes", "BAŞLAT.bat", "GELİŞTİRİCİ-BAŞLAT.bat", "AGENTS.md"];
  
  function zipEkleRekursif(dizinYolu, goreceliOnek) {
    const elemanlar = fs.readdirSync(dizinYolu, { withFileTypes: true });
    for (const eleman of elemanlar) {
      const tamYol = path.join(dizinYolu, eleman.name);
      const goreceliYol = `${goreceliOnek}/${eleman.name}`;
      if (eleman.isDirectory()) {
        zipEkleRekursif(tamYol, goreceliYol);
      } else {
        const icerik = fs.readFileSync(tamYol);
        zip.file(goreceliYol, icerik);
      }
    }
  }

  for (const klasor of KAYNAK_KLASORLER) {
    const klasorYolu = path.join(rootDir, klasor);
    if (fs.existsSync(klasorYolu)) zipEkleRekursif(klasorYolu, klasor);
  }
  for (const dosyaAdi of KAYNAK_KOK_DOSYALAR) {
    const dosyaYolu = path.join(rootDir, dosyaAdi);
    if (fs.existsSync(dosyaYolu)) zip.file(dosyaAdi, fs.readFileSync(dosyaYolu));
  }
  return zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE", compressionOptions: { level: 6 } });
}

function guncellemePaketiPlugin() {
  return {
    name: "guncelleme-paketi",
    configureServer(server) {
      server.middlewares.use(async (req, res, next) => {
        const pkg = JSON.parse(fs.readFileSync(path.join(__dirname, "package.json"), "utf8"));
        const surum = pkg.version || "0.0.0";

        if (req.url === "/guncelleme-paketi") {
          try {
            const buffer = await guncellemePaketiOlustur();
            res.setHeader("Content-Type", "application/zip");
            res.setHeader("Content-Disposition", `attachment; filename="S3BURO-Guncelleme-v${surum}.zip"`);
            res.setHeader("Content-Length", buffer.length);
            res.writeHead(200);
            res.end(buffer);
          } catch (err) {
            res.writeHead(500, { "Content-Type": "text/plain; charset=utf-8" });
            res.end("Hata: " + err.message);
          }
          return;
        }

        if (req.url === "/kaynak-kodu-paketi") {
          try {
            const buffer = await kaynaKoduPaketiOlustur();
            res.setHeader("Content-Type", "application/zip");
            res.setHeader("Content-Disposition", `attachment; filename="S3BURO-KaynakKod-v${surum}.zip"`);
            res.setHeader("Content-Length", buffer.length);
            res.writeHead(200);
            res.end(buffer);
          } catch (err) {
            res.writeHead(500, { "Content-Type": "text/plain; charset=utf-8" });
            res.end("Hata: " + err.message);
          }
          return;
        }
        next();
      });
    }
  };
}

import { webSocketSunucusunuBaslat, apiMiddleware } from "./server/serverCore.js";

function diskVeritabaniPlugin() {
  return {
    name: "disk-veritabani-ve-sync",
    configureServer(server) {
      server.middlewares.use(apiMiddleware);
      if (server.httpServer) {
        webSocketSunucusunuBaslat(server.httpServer);
      } else {
        server.httpServerReady?.then?.((httpServer) => {
          webSocketSunucusunuBaslat(httpServer);
        });
      }
    },
    configurePreviewServer(server) {
      server.middlewares.use(apiMiddleware);
      if (server.httpServer) {
        webSocketSunucusunuBaslat(server.httpServer);
      }
    }
  };
}

export default defineConfig({
  plugins: [react(), guncellemePaketiPlugin(), diskVeritabaniPlugin()],
  server: {
    host: "0.0.0.0",
    port: 5121,
    strictPort: true,
    open: "http://localhost:5121",
    watch: {
      ignored: [
        "**/data/**",
        "**/logs/**",
        "**/*.log",
        "**/brain/**",
        "**/scratch/**",
        "**/.system_generated/**"
      ]
    }
  },
  preview: {
    host: "0.0.0.0",
    port: 5121,
    strictPort: true
  },
  worker: {
    format: "es"
  },
  build: {
    chunkSizeWarningLimit: 1500,
    rollupOptions: {
      output: {
        manualChunks(id) {
          if (id.includes("node_modules")) {
            if (id.includes("react") || id.includes("react-dom") || id.includes("scheduler")) {
              return "vendor-react";
            }
            if (id.includes("docx") || id.includes("exceljs") || id.includes("pptxgenjs") || id.includes("mammoth")) {
              return "vendor-office";
            }
            if (id.includes("pdfjs-dist") || id.includes("jspdf") || id.includes("html2canvas")) {
              return "vendor-pdf";
            }
            if (id.includes("xlsx")) {
              return "vendor-xlsx";
            }
            if (id.includes("jszip")) {
              return "vendor-zip";
            }
          }
        }
      }
    }
  }
});
