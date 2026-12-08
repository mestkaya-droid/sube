import tesseract from 'tesseract.js';
const { createWorker } = tesseract;
import fs from 'fs';

async function extract() {
  const worker = await createWorker('tur', 1, {
    langPath: 'C:/Users/331533/Documents/şube/sube-yonetim/frontend/public/tesseract',
    gzip: false
  });
  const p = 'C:/Users/331533/.gemini/antigravity-ide/brain/6a04089c-8ac1-48f2-b16d-f35fea008da7/.user_uploaded/media_1791293901634.png';
  const { data: { text } } = await worker.recognize(p);
  console.log("TEXT START:\n" + text + "\nTEXT END");
  await worker.terminate();
}
extract().catch(console.error);
