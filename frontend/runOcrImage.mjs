import tesseract from 'tesseract.js';
const { createWorker } = tesseract;
import fs from 'fs';


async function extract() {
  const worker = await createWorker('tur', 1, {
    langPath: 'C:/Users/331533/Documents/şube/sube-yonetim/frontend/public/tesseract',
    gzip: false
  });
  
  const imgPaths = [
    'C:/Users/331533/.gemini/antigravity-ide/brain/6a04089c-8ac1-48f2-b16d-f35fea008da7/.user_uploaded/media_1791293901634.png'
  ];
  
  let fullText = '';
  for (const p of imgPaths) {
    if (fs.existsSync(p)) {
      console.log('Running OCR on', p);
      const { data: { text } } = await worker.recognize(p);
      fullText += text + '\n\n';
    }
  }
  
  fs.writeFileSync('C:/Users/331533/Documents/şube/sube-yonetim/ocr_output.txt', fullText);
  console.log('Done!');
  await worker.terminate();
}

extract().catch(console.error);
