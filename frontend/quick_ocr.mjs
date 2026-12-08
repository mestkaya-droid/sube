import { createWorker } from 'tesseract.js';
import process from 'process';

async function testOcr() {
  const worker = await createWorker('tur');
  await worker.setParameters({
    tessedit_pageseg_mode: '6',
  });
  const { data: { text } } = await worker.recognize(process.argv[2]);
  console.log('--- OCR RAW TEXT ---');
  console.log(text);
  await worker.terminate();
}

testOcr();
