import fs from 'fs';
import tesseract from 'tesseract.js';
import * as pdfjsLib from 'pdfjs-dist/legacy/build/pdf.js';
import canvas from 'canvas';

async function extract() {
  const pdfPath = 'C:/Users/331533/.gemini/antigravity-ide/brain/6a04089c-8ac1-48f2-b16d-f35fea008da7/.user_uploaded/media_1791291553092.pdf';
  const data = new Uint8Array(fs.readFileSync(pdfPath));
  const doc = await pdfjsLib.getDocument(data).promise;
  
  const worker = await tesseract.createWorker('tur', 1, {
    langPath: 'C:/Users/331533/Documents/şube/sube-yonetim/frontend/public/tesseract',
    gzip: false
  });
  
  let fullText = '';
  for (let i = 1; i <= doc.numPages; i++) {
    const page = await doc.getPage(i);
    const viewport = page.getViewport({ scale: 2.0 });
    const c = canvas.createCanvas(viewport.width, viewport.height);
    const ctx = c.getContext('2d');
    
    await page.render({ canvasContext: ctx, viewport }).promise;
    const { data: { text } } = await worker.recognize(c.toBuffer('image/png'));
    fullText += `\n--- PAGE ${i} ---\n` + text;
  }
  
  fs.writeFileSync('C:/Users/331533/Documents/şube/sube-yonetim/ocr_pdf_output.txt', fullText);
  console.log('Done OCR on PDF!');
  await worker.terminate();
}

extract().catch(console.error);
