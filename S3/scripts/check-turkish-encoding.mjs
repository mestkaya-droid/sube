#!/usr/bin/env node
/**
 * Türkçe karakter koruma muhafızı.
 *
 * Sıkı kontroller:
 *  1) Geçerli UTF-8 baytları (Latin-1/CP1252 kabul edilmez).
 *  2) BOM yasak.
 *  3) Mojibake kalıntıları (Ã, Ä, Å, �).
 *  4) Bilinen bozuk Türkçe kelime sözlüğü (Doum, ahıs, Olduu, ...).
 *  5) Baseline snapshot: her dosyanın Türkçe karakter sayısı baseline'a
 *     göre düştüyse uyarır (kasıtsız regresyonu yakalar).
 *
 * Yardımcı argümanlar:
 *   --update-baseline   Mevcut sayımları baseline olarak kaydeder.
 *   --strict            Baseline yoksa hata verir (CI için).
 *
 * `encoding-guard:ignore-start` / `encoding-guard:ignore-end` markörleri
 * arasındaki bölgeler sözlük kontrolünden muaftır (Excel başlık alias'ları).
 */

import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";

const ROOT = process.cwd();
const __dirname = path.dirname(fileURLToPath(import.meta.url));
const BASELINE_FILE = path.join(__dirname, "..", ".turkish-encoding-baseline.json");
const TARGET_DIRS = ["src"];
const TEXT_EXT = new Set([".js", ".jsx", ".ts", ".tsx", ".css", ".html", ".json", ".md"]);

const argv = new Set(process.argv.slice(2));
const UPDATE_BASELINE = argv.has("--update-baseline");
const STRICT = argv.has("--strict");

const TR_CHARS = /[çğıİöşüÇĞÖŞÜ]/g;
const BOM = "\uFEFF";

const MOJIBAKE_PATTERNS = [/Ã[\x80-\xBF]/g, /Ä[\x80-\xBF]/g, /Å[\x80-\xBF]/g, /\uFFFD/g];

// "Kelime gibi" görünen tipik bozuk Türkçe formları. Tam kelime sınırıyla.
// (Sözlük: yalnızca büyük olasılıkla bozulma sonucu oluşan kelimeler.)
const BAD_WORDS = [
  // İsim / sıfat / fiil türevleri
  "Doum", "doum", "Dogum",
  "Olduu", "olduu",
  "Eitim", "eitim",
  "Yönetmeliin", "yönetmeliin",
  "Hakimliin", "hakimliin",
  "Gereince", "gereince",
  "Tutanaı", "tutanaı", "tutanaın",
  "Verildii", "verildii",
  "Geldii", "geldii",
  "Olduunu", "olduunu",
  "Kimliinizle", "kimliinizle",
  "Kimlii", "kimlii",
  "Bavur", "bavur",
  "Basavc", "basavc",
  "Cumhuriyet Basavcı",
  "Soruturma", "soruturma",
  "Müdafii ile görüme",
  // "şahıs" türevleri (Ş kaybı)
  "ahıs", "ahısın", "ahsa", "ahsın", "ahsın kimlik",
  // "şüpheli/sanık" kayıpları
  "üpheli", "üphelinin", "ŞPHEL", "ŞPHELİ",
  // Yakalama / üst arama bozulmaları
  "HAZIRUN", "GREVLİ", "GZALT", "YNETMEL", "ELKOYMA",
  "ST ARAMA", "ST ARAMASINI", "ST ARANAN",
  // Cümle içi fiil kayıpları
  "gelinmi,", "çalınmı,", "verilmi,", "gösterilmi ",
  "balanmı", "anlaıldı", "anlaıldıktan",
  "doruluu", "doru cevap", "doru olmak", "tekil edecektir",
  "hazırunlar refakatinde",
  "okutturulup",
  "ilemine veya", "ilikin Cumhuriyet",
  "kararı kendisine gösterilmi arama",
  // UI metinleri (kasıtsız ASCII dönüşüm)
  "Once Excel yukle", "yukle", "yukleyin", "secin",
  "Hazirlaniyor", "Arsiv Hazirlaniyor", "Ariv Olarak",
  "Onizleme", "deiir",
  "Manuel Eletirme", "Gelimi Eletirme", "Akıllı Eletirme",
  "Dier tarayıcılarda",
  "snde bir",
  "Edgede Dosyayı",
  "Suç maddesi seçilmemitir",
];

// Dosyada bozuk kelime aramak için tek regex (whole-word).
function makeBadWordRegex(words) {
  const escaped = words
    .map((w) => w.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"))
    .sort((a, b) => b.length - a.length);
  return new RegExp("(?<![A-Za-zçğıİöşüÇĞÖŞÜ])(" + escaped.join("|") + ")(?![A-Za-zçğıİöşüÇĞÖŞÜ])", "g");
}
const BAD_WORD_RX = makeBadWordRegex(BAD_WORDS);

function walk(dir, out = []) {
  if (!fs.existsSync(dir)) return out;
  for (const e of fs.readdirSync(dir, { withFileTypes: true })) {
    const full = path.join(dir, e.name);
    if (e.isDirectory()) {
      if (e.name === "node_modules" || e.name === "dist" || e.name === ".git" || e.name.startsWith(".")) continue;
      walk(full, out);
    } else if (TEXT_EXT.has(path.extname(e.name).toLowerCase())) {
      out.push(full);
    }
  }
  return out;
}

/** Geçerli UTF-8 mi? (TextDecoder fatal moduyla) */
function isValidUtf8(buf) {
  try {
    new TextDecoder("utf-8", { fatal: true }).decode(buf);
    return true;
  } catch {
    return false;
  }
}

/** Ignore bloklarını çıkar (encoding-guard:ignore-start ... ignore-end). */
function stripIgnoreBlocks(text) {
  return text.replace(
    /encoding-guard:ignore-start[\s\S]*?encoding-guard:ignore-end/g,
    ""
  );
}

function countTurkish(text) {
  return (text.match(TR_CHARS) || []).length;
}

function loadBaseline() {
  if (!fs.existsSync(BASELINE_FILE)) return null;
  try {
    return JSON.parse(fs.readFileSync(BASELINE_FILE, "utf8"));
  } catch {
    return null;
  }
}

function saveBaseline(map) {
  fs.writeFileSync(BASELINE_FILE, JSON.stringify(map, null, 2) + "\n", "utf8");
}

const files = TARGET_DIRS.flatMap((d) => walk(path.join(ROOT, d)));
const problems = [];
const currentCounts = {};

for (const file of files) {
  const rel = path.relative(ROOT, file).replace(/\\/g, "/");
  const buf = fs.readFileSync(file);

  if (!isValidUtf8(buf)) {
    problems.push({ file: rel, kind: "invalid-utf8", info: "Dosya geçerli UTF-8 değil." });
    continue;
  }

  const text = buf.toString("utf8");

  if (text.startsWith(BOM)) {
    problems.push({ file: rel, kind: "bom", info: "UTF-8 BOM bulundu. BOM olmadan kaydedin." });
  }

  const scanned = stripIgnoreBlocks(text);

  // Mojibake
  for (const rx of MOJIBAKE_PATTERNS) {
    const m = scanned.match(rx);
    if (m && m.length) {
      problems.push({
        file: rel,
        kind: "mojibake",
        info: `${m.length} adet mojibake izi (örn. ${JSON.stringify(m[0])}).`,
      });
      break;
    }
  }

  // Bozuk kelime sözlüğü
  const wordHits = [...scanned.matchAll(BAD_WORD_RX)];
  if (wordHits.length > 0) {
    const samples = [...new Set(wordHits.map((m) => m[1]))].slice(0, 5);
    problems.push({
      file: rel,
      kind: "bad-word",
      info: `${wordHits.length} bozuk Türkçe örneği: ${samples.map((s) => JSON.stringify(s)).join(", ")}`,
    });
  }

  currentCounts[rel] = countTurkish(text);
}

// Baseline kıyaslama
const baseline = loadBaseline();
if (UPDATE_BASELINE) {
  saveBaseline(currentCounts);
  console.log(`[encoding-guard] Baseline güncellendi: ${path.relative(ROOT, BASELINE_FILE)}`);
} else if (!baseline) {
  if (STRICT) {
    console.error("[encoding-guard] Baseline bulunamadı. Önce: npm run check:encoding -- --update-baseline");
    process.exit(2);
  } else {
    saveBaseline(currentCounts);
    console.log(`[encoding-guard] Baseline yoktu; oluşturuldu (${Object.keys(currentCounts).length} dosya).`);
  }
} else {
  for (const [rel, now] of Object.entries(currentCounts)) {
    const before = baseline[rel];
    if (before == null) continue;
    if (now < before) {
      const lost = before - now;
      // 1 karakterlik düşüş bile şüpheli — UI metinde kayıp olduğunu gösterir.
      problems.push({
        file: rel,
        kind: "tr-char-drop",
        info: `Türkçe karakter sayısı ${before} → ${now} (${lost} adet kayıp). Bilinçliyse: npm run check:encoding -- --update-baseline`,
      });
    }
  }
}

if (problems.length > 0) {
  console.error("\n[encoding-guard] Türkçe karakter koruma kontrolü BAŞARISIZ:\n");
  for (const p of problems) {
    console.error(`  • [${p.kind}] ${p.file}`);
    console.error(`      → ${p.info}`);
  }
  console.error(
    "\nDüzeltmeden devam edilmedi. Dosyaları UTF-8 (BOM'suz) kaydedin ve bozuk Türkçe kelimeleri onarın."
  );
  console.error("Detay: bkz. AGENTS.md ve .cursor/rules/turkish-encoding.mdc\n");
  process.exit(1);
}

console.log(`[encoding-guard] OK — ${files.length} dosya temiz (baseline: ${baseline ? "var" : "yok"}).`);
