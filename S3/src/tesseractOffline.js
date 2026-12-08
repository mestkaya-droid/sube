export const SFORMU_PDF_OCR_AKTIF = false;

function tesseractOfflineKokYolu() {
  const taban = String(import.meta.env.BASE_URL || "/").replace(/\/$/, "");
  return `${taban}/vendor/tesseract`;
}

export function sFormuPdfOcrAktifMi() {
  return SFORMU_PDF_OCR_AKTIF;
}

export function tesseractOfflineCevreAyarlar(ek = {}) {
  const kok = tesseractOfflineKokYolu();
  return {
    workerPath: `${kok}/worker.min.js`,
    corePath: `${kok}/core/`,
    langPath: `${kok}/lang/`,
    workerBlobURL: false,
    ...ek
  };
}
