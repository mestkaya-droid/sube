import {
  Document,
  Packer,
  Paragraph,
  TextRun,
  AlignmentType,
  Header,
  Footer,
  PageNumber,
  Table,
  TableRow,
  TableCell,
  TableLayoutType,
  WidthType,
  BorderStyle,
  VerticalAlign,
  PageOrientation,
  ShadingType,
} from "docx";
import { ESLESME_ALANLARI } from "./ncmecArsivHelper.js";

const FONT = "Calibri";

const THIN_BORDER = {
  style: BorderStyle.SINGLE,
  size: 4,
  color: "CBD5E1",
};

const HEADER_BORDER = {
  style: BorderStyle.SINGLE,
  size: 6,
  color: "1E3A8A",
};

const ALL_CELL_BORDERS = {
  top: THIN_BORDER,
  bottom: THIN_BORDER,
  left: THIN_BORDER,
  right: THIN_BORDER,
};

function metinRun(text, opts = {}) {
  return new TextRun({
    text: String(text ?? ""),
    font: FONT,
    size: opts.size || 19, // 9.5 pt
    bold: !!opts.bold,
    italics: !!opts.italics,
    color: opts.color || "1E293B",
  });
}

function hucre(children, opts = {}) {
  return new TableCell({
    width: opts.widthPct ? { size: opts.widthPct, type: WidthType.PERCENTAGE } : undefined,
    columnSpan: opts.colSpan,
    verticalAlign: opts.vAlign || VerticalAlign.CENTER,
    shading: opts.fill
      ? { type: ShadingType.CLEAR, color: "auto", fill: opts.fill }
      : undefined,
    margins: {
      top: opts.padY ?? 75,
      bottom: opts.padY ?? 75,
      left: opts.padX ?? 100,
      right: opts.padX ?? 100,
    },
    borders: opts.borders || ALL_CELL_BORDERS,
    children: Array.isArray(children) ? children : [children],
  });
}

function baslikParagraf(text, opts = {}) {
  return new Paragraph({
    spacing: { before: opts.before ?? 220, after: opts.after ?? 90 },
    alignment: opts.align || AlignmentType.LEFT,
    keepNext: true,
    children: [
      metinRun(text, {
        size: opts.size || 24, // 12 pt
        bold: true,
        color: opts.color || "1E3A8A",
      }),
    ],
  });
}

function bilgiSatiri(etiket, deger) {
  return new Paragraph({
    spacing: { before: 20, after: 20 },
    children: [
      metinRun(`${etiket}: `, { bold: true, size: 18, color: "334155" }),
      metinRun(deger || "—", { size: 18, color: "0F172A" }),
    ],
  });
}

function formatAlanSatirlari(r, ortakAnahtarSeti = new Set()) {
  const paras = [];
  for (const alan of ESLESME_ALANLARI) {
    const val = r.alanGorunen?.[alan.key];
    if (!val) continue;
    const keys = r.alanAnahtar?.[alan.key] || [];
    const eslestiMi = keys.some((k) => ortakAnahtarSeti.has(`${alan.key}::${k}`));
    paras.push(
      new Paragraph({
        spacing: { before: 15, after: 15 },
        children: [
          metinRun(`${alan.etiket}: `, {
            bold: true,
            size: 17,
            color: eslestiMi ? "B91C1C" : "475569",
          }),
          metinRun(val, {
            bold: eslestiMi,
            size: 17,
            color: eslestiMi ? "991B1B" : "1E293B",
          }),
        ],
      })
    );
  }
  if (paras.length === 0) {
    paras.push(
      new Paragraph({
        children: [metinRun("—", { size: 17, color: "94A3B8" })],
      })
    );
  }
  return paras;
}

/**
 * NCMEC Paket Bazlı Profesyonel Word (.docx) Analiz Raporu oluşturur ve indirir.
 */
export async function ncmecPaketWordRaporuIndir({
  kurumBaslik = "T.C.\nİL EMNİYET MÜDÜRLÜĞÜ\nSiber Suçlarla Mücadele Şube Müdürlüğü",
  raporBaslik = "NCMEC PAKET DEĞERLENDİRME VE ÇAPRAZ EŞLEŞME ANALİZ RAPORU",
  paketEtiketi = "Seçili Paketler",
  paketTarihAraligi = "",
  kumeler = [],
  tumPakettekiKayitlar = [],
  seciliAlanlar = [],
  sadeceEslesenler = true,
  yataySayfa = true,
  duzenleyenAd = "",
  duzenleyenUnvan = "",
  onaylayanAd = "",
  onaylayanUnvan = "",
  dosyaAdi,
}) {
  const nowStr = new Date().toLocaleDateString("tr-TR", {
    day: "2-digit",
    month: "2-digit",
    year: "numeric",
  });

  // İstatistik hesaplamaları
  const eslesenRaporSet = new Set();
  const yillarArasiGrupSayisi = kumeler.filter((g) => g.yillarArasiMi || g.paketlerArasiMi).length;
  const alanGrupSayilari = new Map();
  const alanRaporSayilari = new Map();

  for (const g of kumeler) {
    for (const r of g.kayitlar || []) {
      eslesenRaporSet.add(r.raporNo);
    }
    for (const a of g.ortakAlanlar || []) {
      alanGrupSayilari.set(a.key, (alanGrupSayilari.get(a.key) || 0) + 1);
      const buGruptaAlanli = (g.kayitlar || []).filter(
        (r) => (r.alanAnahtar?.[a.key] || []).length > 0
      ).length;
      alanRaporSayilari.set(a.key, (alanRaporSayilari.get(a.key) || 0) + buGruptaAlanli);
    }
  }

  const platformSayac = new Map();
  let telVarSayi = 0;
  let telYokSayi = 0;
  for (const r of tumPakettekiKayitlar) {
    const hasTel = (r.alanAnahtar?.telefon || []).length > 0;
    if (hasTel) telVarSayi++;
    else telYokSayi++;
    const plat = (r.platform || "Belirtilmemiş").trim();
    platformSayac.set(plat, (platformSayac.get(plat) || 0) + 1);
  }
  const topPlatformlar = Array.from(platformSayac.entries())
    .sort((a, b) => b[1] - a[1])
    .slice(0, 8);

  const docChildren = [];

  // ── 1. Kurumsal Üst Başlık Bloğu ──────────────────────────────────────────
  const kurumSatirlari = String(kurumBaslik || "")
    .split(/\r?\n/)
    .map((s) => s.trim())
    .filter(Boolean);

  for (const satir of kurumSatirlari) {
    docChildren.push(
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 15, after: 15 },
        children: [metinRun(satir, { bold: true, size: 22, color: "0F172A" })],
      })
    );
  }

  docChildren.push(
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 140, after: 160 },
      border: {
        top: HEADER_BORDER,
        bottom: HEADER_BORDER,
      },
      shading: { type: ShadingType.CLEAR, color: "auto", fill: "EFF6FF" },
      children: [
        metinRun(raporBaslik, { bold: true, size: 25, color: "1E3A8A" }),
      ],
    })
  );

  // ── 2. Paket Künye & Özet Tablosu ─────────────────────────────────────────
  const kunyeTablo = new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    layout: TableLayoutType.FIXED,
    rows: [
      new TableRow({
        children: [
          hucre(bilgiSatiri("Paket / Kapsam", paketEtiketi), { widthPct: 50, fill: "F8FAFC" }),
          hucre(bilgiSatiri("Rapor Tarihi", nowStr), { widthPct: 25, fill: "F8FAFC" }),
          hucre(bilgiSatiri("Paket Tarihi", paketTarihAraligi || "—"), { widthPct: 25, fill: "F8FAFC" }),
        ],
      }),
      new TableRow({
        children: [
          hucre(
            bilgiSatiri(
              "Kapsamdaki Toplam Rapor",
              `${tumPakettekiKayitlar.length} Rapor (Telefonlu: ${telVarSayi} | Telefonsuz: ${telYokSayi})`
            ),
            { widthPct: 50 }
          ),
          hucre(bilgiSatiri("Eşleşen Grup Sayısı", `${kumeler.length} Grup`), { widthPct: 25 }),
          hucre(
            bilgiSatiri("Bağlantılı Rapor / Tekerrür", `${eslesenRaporSet.size} Rapor (${yillarArasiGrupSayisi} Çapraz)`),
            { widthPct: 25 }
          ),
        ],
      }),
    ],
  });
  docChildren.push(kunyeTablo);

  // ── 3. Bölüm 1 — Eşleşme Türü & Platform Dağılım Özeti ───────────────────
  docChildren.push(baslikParagraf("1. YÖNETİCİ ÖZETİ VE EŞLEŞME DAĞILIMI"));

  const ozetSatirlar = [
    new TableRow({
      tableHeader: true,
      children: [
        hucre(new Paragraph({ children: [metinRun("Eşleşme Kriteri", { bold: true, color: "FFFFFF", size: 19 })] }), {
          widthPct: 35,
          fill: "1E3A8A",
        }),
        hucre(
          new Paragraph({
            alignment: AlignmentType.CENTER,
            children: [metinRun("Eşleşen Grup Sayısı", { bold: true, color: "FFFFFF", size: 19 })],
          }),
          { widthPct: 20, fill: "1E3A8A" }
        ),
        hucre(
          new Paragraph({
            alignment: AlignmentType.CENTER,
            children: [metinRun("Bağlantılı Rapor Adedi", { bold: true, color: "FFFFFF", size: 19 })],
          }),
          { widthPct: 20, fill: "1E3A8A" }
        ),
        hucre(new Paragraph({ children: [metinRun("Platform Dağılımı (Özet)", { bold: true, color: "FFFFFF", size: 19 })] }), {
          widthPct: 25,
          fill: "1E3A8A",
        }),
      ],
    }),
  ];

  const alanMetaList = ESLESME_ALANLARI.filter((a) => seciliAlanlar.includes(a.key));
  const maxSatir = Math.max(alanMetaList.length, topPlatformlar.length, 1);

  for (let i = 0; i < maxSatir; i++) {
    const alan = alanMetaList[i];
    const plat = topPlatformlar[i];
    const zebra = i % 2 === 1 ? "F8FAFC" : undefined;

    ozetSatirlar.push(
      new TableRow({
        cantSplit: true,
        children: [
          hucre(
            new Paragraph({
              children: [
                metinRun(alan ? alan.etiket : "", { bold: !!alan, size: 18 }),
              ],
            }),
            { widthPct: 35, fill: zebra }
          ),
          hucre(
            new Paragraph({
              alignment: AlignmentType.CENTER,
              children: [
                metinRun(alan ? String(alanGrupSayilari.get(alan.key) || 0) : "", {
                  bold: (alanGrupSayilari.get(alan?.key) || 0) > 0,
                  size: 18,
                  color: (alanGrupSayilari.get(alan?.key) || 0) > 0 ? "B91C1C" : "64748B",
                }),
              ],
            }),
            { widthPct: 20, fill: zebra }
          ),
          hucre(
            new Paragraph({
              alignment: AlignmentType.CENTER,
              children: [
                metinRun(alan ? String(alanRaporSayilari.get(alan.key) || 0) : "", { size: 18 }),
              ],
            }),
            { widthPct: 20, fill: zebra }
          ),
          hucre(
            new Paragraph({
              children: [
                metinRun(plat ? `${plat[0]}: ${plat[1]} rapor` : "", { size: 18 }),
              ],
            }),
            { widthPct: 25, fill: zebra }
          ),
        ],
      })
    );
  }

  docChildren.push(
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      layout: TableLayoutType.FIXED,
      rows: ozetSatirlar,
    })
  );

  // ── 4. Bölüm 2 — Eşleşen Bağlantılı Gruplar ──────────────────────────────
  docChildren.push(
    baslikParagraf(`2. BAĞLANTILI ŞÜPHELİ GRUPLARI (${kumeler.length} GRUP / ${eslesenRaporSet.size} RAPOR)`)
  );

  if (kumeler.length === 0) {
    docChildren.push(
      new Paragraph({
        spacing: { before: 80, after: 120 },
        children: [
          metinRun(
            "Seçili kapsam ve eşleşme kriterlerine göre ortak telefon, isim, kullanıcı adı, e-posta, ID veya URL içeren bağlantılı grup tespit edilmemiştir.",
            { italics: true, color: "64748B", size: 19 }
          ),
        ],
      })
    );
  } else {
    for (const g of kumeler) {
      const eslesenEtiketleri = (g.ortakAlanlar || [])
        .map((a) => `${a.etiket}: ${(a.degerler || []).slice(0, 4).join(", ")}${(a.degerler || []).length > 4 ? ` (+${a.degerler.length - 4})` : ""}`)
        .join("  |  ");

      const caprazEtiketi = g.yillarArasiMi
        ? `YILLAR ARASI (${(g.yillar || []).join(" ↔ ")})`
        : g.paketlerArasiMi
        ? "PAKETLER ARASI KESİŞİM"
        : "PAKET İÇİ EŞLEŞME";

      // Grup başlık kutusu
      docChildren.push(
        new Paragraph({
          spacing: { before: 180, after: 60 },
          keepNext: true,
          shading: {
            type: ShadingType.CLEAR,
            color: "auto",
            fill: g.yillarArasiMi || g.paketlerArasiMi ? "FEF2F2" : "FFF7ED",
          },
          border: {
            left: {
              style: BorderStyle.SINGLE,
              size: 18,
              color: g.yillarArasiMi || g.paketlerArasiMi ? "DC2626" : "EA580C",
            },
          },
          children: [
            metinRun(` GRUP #${g.grupNo} (${g.toplamRapor} Rapor) — ${caprazEtiketi}`, {
              bold: true,
              size: 20,
              color: g.yillarArasiMi || g.paketlerArasiMi ? "991B1B" : "9A3412",
            }),
            metinRun(eslesenEtiketleri ? `\n ${eslesenEtiketleri}` : "", {
              bold: true,
              size: 18,
              color: "1E293B",
            }),
          ],
        })
      );

      // Ortak anahtar seti (vurgulama için)
      const ortakAnahtarSeti = new Set();
      for (const oa of g.ortakAlanlar || []) {
        for (const dv of oa.degerler || []) {
          const keys = (g.kayitlar || [])
            .flatMap((r) => r.alanAnahtar?.[oa.key] || [])
            .filter(Boolean);
          for (const k of keys) ortakAnahtarSeti.add(`${oa.key}::${k}`);
        }
      }

      const grupRows = [
        new TableRow({
          tableHeader: true,
          children: [
            hucre(new Paragraph({ children: [metinRun("Paket / Yıl", { bold: true, color: "FFFFFF", size: 17 })] }), {
              widthPct: 12,
              fill: "334155",
            }),
            hucre(new Paragraph({ children: [metinRun("Rapor No", { bold: true, color: "FFFFFF", size: 17 })] }), {
              widthPct: 11,
              fill: "334155",
            }),
            hucre(new Paragraph({ children: [metinRun("Sınıf", { bold: true, color: "FFFFFF", size: 17 })] }), {
              widthPct: 7,
              fill: "334155",
            }),
            hucre(new Paragraph({ children: [metinRun("Platform / Olay", { bold: true, color: "FFFFFF", size: 17 })] }), {
              widthPct: 14,
              fill: "334155",
            }),
            hucre(new Paragraph({ children: [metinRun("Şüpheli Bilgileri", { bold: true, color: "FFFFFF", size: 17 })] }), {
              widthPct: 33,
              fill: "334155",
            }),
            hucre(new Paragraph({ children: [metinRun("Adres", { bold: true, color: "FFFFFF", size: 17 })] }), {
              widthPct: 11,
              fill: "334155",
            }),
            hucre(new Paragraph({ children: [metinRun("EBYS / Akıbet", { bold: true, color: "FFFFFF", size: 17 })] }), {
              widthPct: 12,
              fill: "334155",
            }),
          ],
        }),
      ];

      (g.kayitlar || []).forEach((r, idx) => {
        const zebra = idx % 2 === 1 ? "F8FAFC" : undefined;
        const paketBilgi = [r.paketTarihi, r.yil, r.kaynakEtiket].filter(Boolean).slice(0, 2).join("\n");
        const sinifStr = (r.contentRanking || []).join("-") || "—";
        const platStr = [r.platform || "—", r.olayZamani].filter(Boolean).join("\n");
        const ebysStr = [r.ebysNo ? `EBYS: ${r.ebysNo}` : "", r.akibet || ""].filter(Boolean).join("\n") || "—";

        grupRows.push(
          new TableRow({
            cantSplit: true,
            children: [
              hucre(new Paragraph({ children: [metinRun(paketBilgi || "—", { size: 17 })] }), {
                widthPct: 12,
                fill: zebra,
              }),
              hucre(new Paragraph({ children: [metinRun(r.raporNo, { bold: true, size: 18, color: "0F172A" })] }), {
                widthPct: 11,
                fill: zebra,
              }),
              hucre(
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  children: [metinRun(sinifStr, { bold: sinifStr.includes("A"), size: 17, color: sinifStr.includes("A") ? "B91C1C" : "1E293B" })],
                }),
                { widthPct: 7, fill: zebra }
              ),
              hucre(new Paragraph({ children: [metinRun(platStr, { size: 17 })] }), {
                widthPct: 14,
                fill: zebra,
              }),
              hucre(formatAlanSatirlari(r, ortakAnahtarSeti), {
                widthPct: 33,
                fill: zebra,
              }),
              hucre(new Paragraph({ children: [metinRun(r.adres || "—", { bold: !!r.adres, size: 17 })] }), {
                widthPct: 11,
                fill: zebra,
              }),
              hucre(new Paragraph({ children: [metinRun(ebysStr, { size: 17 })] }), {
                widthPct: 12,
                fill: zebra,
              }),
            ],
          })
        );
      });

      docChildren.push(
        new Table({
          width: { size: 100, type: WidthType.PERCENTAGE },
          layout: TableLayoutType.FIXED,
          rows: grupRows,
        })
      );
    }
  }

  // ── 5. İsteğe Bağlı Ek Tablo: Tekil / Eşleşmeyen Raporlar ────────────────
  if (!sadeceEslesenler) {
    const tekiller = tumPakettekiKayitlar.filter((r) => !eslesenRaporSet.has(r.raporNo));
    docChildren.push(
      baslikParagraf(`3. TEKİL (EŞLEŞMEYEN) RAPORLAR LİSTESİ (${tekiller.length} RAPOR)`)
    );

    if (tekiller.length > 0) {
      const tekilRows = [
        new TableRow({
          tableHeader: true,
          children: [
            hucre(new Paragraph({ children: [metinRun("Paket / Yıl", { bold: true, color: "FFFFFF", size: 17 })] }), {
              widthPct: 14,
              fill: "475569",
            }),
            hucre(new Paragraph({ children: [metinRun("Rapor No", { bold: true, color: "FFFFFF", size: 17 })] }), {
              widthPct: 12,
              fill: "475569",
            }),
            hucre(new Paragraph({ children: [metinRun("Platform / Olay", { bold: true, color: "FFFFFF", size: 17 })] }), {
              widthPct: 16,
              fill: "475569",
            }),
            hucre(new Paragraph({ children: [metinRun("Şüpheli Bilgileri", { bold: true, color: "FFFFFF", size: 17 })] }), {
              widthPct: 44,
              fill: "475569",
            }),
            hucre(new Paragraph({ children: [metinRun("Adres", { bold: true, color: "FFFFFF", size: 17 })] }), {
              widthPct: 14,
              fill: "475569",
            }),
          ],
        }),
      ];

      tekiller.forEach((r, idx) => {
        const zebra = idx % 2 === 1 ? "F8FAFC" : undefined;
        tekilRows.push(
          new TableRow({
            cantSplit: true,
            children: [
              hucre(
                new Paragraph({
                  children: [metinRun([r.paketTarihi, r.yil].filter(Boolean).join(" / ") || "—", { size: 17 })],
                }),
                { widthPct: 14, fill: zebra }
              ),
              hucre(new Paragraph({ children: [metinRun(r.raporNo, { bold: true, size: 17 })] }), {
                widthPct: 12,
                fill: zebra,
              }),
              hucre(
                new Paragraph({
                  children: [metinRun([r.platform || "—", r.olayZamani].filter(Boolean).join("\n"), { size: 17 })],
                }),
                { widthPct: 16, fill: zebra }
              ),
              hucre(formatAlanSatirlari(r), { widthPct: 44, fill: zebra }),
              hucre(new Paragraph({ children: [metinRun(r.adres || "—", { size: 17 })] }), {
                widthPct: 14,
                fill: zebra,
              }),
            ],
          })
        );
      });

      docChildren.push(
        new Table({
          width: { size: 100, type: WidthType.PERCENTAGE },
          layout: TableLayoutType.FIXED,
          rows: tekilRows,
        })
      );
    }
  }

  // ── 6. İmza Bloğu (Varsa) ─────────────────────────────────────────────────
  if (duzenleyenAd || onaylayanAd) {
    docChildren.push(
      new Paragraph({
        spacing: { before: 280, after: 40 },
        children: [metinRun("")],
      })
    );
    docChildren.push(
      new Table({
        width: { size: 100, type: WidthType.PERCENTAGE },
        layout: TableLayoutType.FIXED,
        rows: [
          new TableRow({
            cantSplit: true,
            children: [
              hucre(
                [
                  new Paragraph({
                    alignment: AlignmentType.CENTER,
                    children: [metinRun(duzenleyenAd ? "Düzenleyen" : "", { bold: true, size: 19 })],
                  }),
                  new Paragraph({
                    alignment: AlignmentType.CENTER,
                    spacing: { before: 80 },
                    children: [metinRun(duzenleyenAd, { bold: true, size: 19 })],
                  }),
                  new Paragraph({
                    alignment: AlignmentType.CENTER,
                    children: [metinRun(duzenleyenUnvan, { size: 18, color: "475569" })],
                  }),
                ],
                {
                  widthPct: 50,
                  borders: {
                    top: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
                    bottom: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
                    left: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
                    right: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
                  },
                }
              ),
              hucre(
                [
                  new Paragraph({
                    alignment: AlignmentType.CENTER,
                    children: [metinRun(onaylayanAd ? "Onaylayan" : "", { bold: true, size: 19 })],
                  }),
                  new Paragraph({
                    alignment: AlignmentType.CENTER,
                    spacing: { before: 80 },
                    children: [metinRun(onaylayanAd, { bold: true, size: 19 })],
                  }),
                  new Paragraph({
                    alignment: AlignmentType.CENTER,
                    children: [metinRun(onaylayanUnvan, { size: 18, color: "475569" })],
                  }),
                ],
                {
                  widthPct: 50,
                  borders: {
                    top: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
                    bottom: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
                    left: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
                    right: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
                  },
                }
              ),
            ],
          }),
        ],
      })
    );
  }

  const doc = new Document({
    sections: [
      {
        properties: {
          page: {
            size: {
              orientation: yataySayfa ? PageOrientation.LANDSCAPE : PageOrientation.PORTRAIT,
            },
            margin: {
              top: 720,
              bottom: 720,
              left: 720,
              right: 720,
            },
          },
        },
        headers: {
          default: new Header({
            children: [
              new Paragraph({
                alignment: AlignmentType.RIGHT,
                children: [
                  metinRun(`NCMEC Paket Analiz Raporu — ${paketEtiketi} (${nowStr})`, {
                    size: 16,
                    color: "64748B",
                    italics: true,
                  }),
                ],
              }),
            ],
          }),
        },
        footers: {
          default: new Footer({
            children: [
              new Paragraph({
                alignment: AlignmentType.CENTER,
                children: [
                  metinRun("Sayfa ", { size: 16, color: "64748B" }),
                  new TextRun({ children: [PageNumber.CURRENT], font: FONT, size: 16, color: "64748B" }),
                  metinRun(" / ", { size: 16, color: "64748B" }),
                  new TextRun({ children: [PageNumber.TOTAL_PAGES], font: FONT, size: 16, color: "64748B" }),
                ],
              }),
            ],
          }),
        },
        children: docChildren,
      },
    ],
  });

  const blob = await Packer.toBlob(doc);
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download =
    dosyaAdi ||
    `NCMEC_Paket_Raporu_${nowStr.replace(/\./g, "-")}.docx`;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}
