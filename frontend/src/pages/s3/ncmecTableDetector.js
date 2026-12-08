/**
 * NCMEC CyberTipline Raporları — Evrensel Tablo Algılama ve Ayrıştırma Motoru (Universal Table Detector)
 * PDF.js text parçacıklarının (items) fiziksel X/Y koordinatlarını analiz ederek
 * önceden şablonu bilinmeyen her türlü tabloyu (2 kolon, 4 kolon, 9 kolon vb.)
 * otomatik tespit eder, başlıklarını ve hücre değerlerini çıkarır.
 */

import { kolonBaslikTr, tabloBaslikTr } from "./ncmecDictionary.js";

/**
 * Bir sayfadaki veya metin bölgesindeki parçacıklardan (items) tabloları tespit eder.
 * @param {Array} items - PDF.js getTextContent items dizisi [{ str, x, y, width, height }]
 * @param {Object} opts - Opsiyonel ayarlar (minColumns, yTolerance, xTolerance)
 * @returns {Array} Tespit edilen tablo nesneleri dizisi
 */
export function sayfaTablolariniTespitEt(items, opts = {}) {
  const yTol = opts.yTolerance || 4; // Aynı satır sayılma toleransı (px)
  const minCols = opts.minColumns || 2; // En az kaç sütunlu olmalı

  if (!items || items.length === 0) return [];

  // 1) Parçacıkları Y koordinatına göre yukarıdan aşağıya (büyükten küçüğe), sonra X'e göre sırala
  const siraliItems = items
    .filter(it => it.str && it.str.trim().length > 0)
    .map(it => ({
      str: it.str.trim(),
      x: it.x !== undefined ? it.x : (it.transform ? Math.round(it.transform[4]) : 0),
      y: it.y !== undefined ? it.y : (it.transform ? Math.round(it.transform[5]) : 0),
      w: it.width || 0
    }))
    .sort((a, b) => b.y - a.y || a.x - b.x);

  if (siraliItems.length === 0) return [];

  // 2) Y koordinatına göre satırları grupla
  const satirlar = [];
  let curY = null;
  let curRow = [];

  for (const it of siraliItems) {
    if (curY === null || Math.abs(curY - it.y) > yTol) {
      if (curRow.length > 0) {
        curRow.sort((a, b) => a.x - b.x);
        satirlar.push({ y: curY, hucreler: curRow });
      }
      curY = it.y;
      curRow = [it];
    } else {
      curRow.push(it);
    }
  }
  if (curRow.length > 0) {
    curRow.sort((a, b) => a.x - b.x);
    satirlar.push({ y: curY, hucreler: curRow });
  }

  // 3) Çok hücreli (>= minCols) ardışık satırları gruplayarak tablo adaylarını bul
  const tablolar = [];
  let aktifTabloSatirlari = [];

  for (let i = 0; i < satirlar.length; i++) {
    const r = satirlar[i];
    // Satırda en az minCols sayıda farklı X sütunu var mı?
    // Hücreler birbirine çok yakınsa tek bir sütun olabilir, X farkına bakalım
    const belirginSutunlar = [];
    for (const h of r.hucreler) {
      if (belirginSutunlar.length === 0 || (h.x - belirginSutunlar[belirginSutunlar.length - 1].x) > 25) {
        belirginSutunlar.push(h);
      } else {
        // Çok yakın hücreleri birleştir
        belirginSutunlar[belirginSutunlar.length - 1].str += " " + h.str;
      }
    }

    if (belirginSutunlar.length >= minCols) {
      aktifTabloSatirlari.push({
        y: r.y,
        sutunlar: belirginSutunlar
      });
    } else {
      if (aktifTabloSatirlari.length >= 2) {
        // En az 2 satırlı bir tablo adayı tamamlandı
        tablolar.push(tabloyuYapilandir(aktifTabloSatirlari));
      }
      aktifTabloSatirlari = [];
    }
  }

  if (aktifTabloSatirlari.length >= 2) {
    tablolar.push(tabloyuYapilandir(aktifTabloSatirlari));
  }

  return tablolar;
}

/**
 * Ham tablo satırlarını kolon başlıkları, satırlar ve dxa genişliklerine dönüştürür.
 */
function tabloyuYapilandir(hamSatirlar) {
  if (!hamSatirlar || hamSatirlar.length === 0) return null;

  // 1. Satırı kolon başlıkları olarak kabul et
  const baslikSatiri = hamSatirlar[0];
  const veriSatirlari = hamSatirlar.slice(1);

  const kolonBasliklariRaw = baslikSatiri.sutunlar.map(s => s.str);
  const kolonBasliklariTr = kolonBasliklariRaw.map(b => kolonBaslikTr(b));

  // Kolon X koordinat sınırlarını belirle
  const colCount = baslikSatiri.sutunlar.length;
  const colXs = baslikSatiri.sutunlar.map(s => s.x);

  const satirlar = [];
  for (const r of veriSatirlari) {
    const satirHücreleri = new Array(colCount).fill("—");
    for (const h of r.sutunlar) {
      // En yakın sütun X'ini bul
      let enYakinCol = 0;
      let minFark = Math.abs(h.x - colXs[0]);
      for (let c = 1; c < colCount; c++) {
        const fark = Math.abs(h.x - colXs[c]);
        if (fark < minFark) {
          minFark = fark;
          enYakinCol = c;
        }
      }
      satirHücreleri[enYakinCol] = (satirHücreleri[enYakinCol] === "—") ? h.str : (satirHücreleri[enYakinCol] + " " + h.str);
    }
    satirlar.push(satirHücreleri);
  }

  // Genişlik oranlarını hesapla (X aralıklarına göre)
  const TOPLAM_DXA = 9615;
  const colW = [];
  for (let c = 0; c < colCount; c++) {
    if (c === colCount - 1) {
      colW.push(TOPLAM_DXA - colW.reduce((a, b) => a + b, 0));
    } else {
      const wDxa = Math.round(((colXs[c + 1] - colXs[c]) / 550) * TOPLAM_DXA);
      colW.push(Math.max(wDxa, Math.round(TOPLAM_DXA / colCount)));
    }
  }

  return {
    kolonSayisi: colCount,
    kolonBasliklari: kolonBasliklariTr,
    kolonBasliklariEn: kolonBasliklariRaw,
    satirlar,
    kolonGenislikleriDxa: colW,
    yTop: baslikSatiri.y,
    yBottom: hamSatirlar[hamSatirlar.length - 1].y
  };
}
