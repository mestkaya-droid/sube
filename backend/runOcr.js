import { createWorker } from 'tesseract.js';
import * as pdfjsLib from 'pdfjs-dist/legacy/build/pdf.js';
import fs from 'fs';

const pdfPath = 'C:/Users/331533/.gemini/antigravity-ide/brain/6a04089c-8ac1-48f2-b16d-f35fea008da7/.user_uploaded/media_1791291553092.pdf';

async function extract() {
  console.log('Loading PDF...');
  const data = new Uint8Array(fs.readFileSync(pdfPath));
  const doc = await pdfjsLib.getDocument(data).promise;
  console.log('Total pages:', doc.numPages);
  
  const worker = await createWorker('tur', 1, {
    langPath: 'C:/Users/331533/Documents/şube/sube-yonetim/frontend/public/tesseract',
    gzip: false
  });
  
  const { createCanvas } = require('canvas');
  let fullText = '';
  
  for (let i = 1; i <= doc.numPages; i++) {
    console.log(`Processing page ${i}...`);
    const page = await doc.getPage(i);
    const viewport = page.getViewport({ scale: 2.0 });
    const canvas = createCanvas(viewport.width, viewport.height);
    const ctx = canvas.getContext('2d');
    
    await page.render({ canvasContext: ctx, viewport }).promise;
    console.log(`Rendered to canvas, running OCR...`);
    
    const { data: { text } } = await worker.recognize(canvas.toBuffer('image/png'));
    fullText += `\n--- PAGE ${i} ---\n` + text;
  }
  
  fs.writeFileSync('C:/Users/331533/Documents/şube/sube-yonetim/ocr_output.txt', fullText);
  console.log('Done! Wrote to ocr_output.txt');
  await worker.terminate();
}

extract().catch(console.error);
