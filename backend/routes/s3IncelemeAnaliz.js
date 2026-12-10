/**
 * S3 Büro Amirliği — İnceleme ve Analiz Raporlama API Uç Noktaları
 * - POST /api/s3/inceleme-analiz/ocr-image : Telefon ekranı / belge içi görsel OCR + Telegram sohbet/profil ayrıştırma
 * - POST /api/s3/inceleme-analiz/ai-refine : (İsteğe bağlı) Yerel Ollama ile OCR harf kayması düzeltme
 */
const http = require('http');
const multer = require('multer');
const { analyzeEvidenceImage, diagnoseModernOcr } = require('../services/telegramChatOcr');

const uploadMem = multer({
  storage: multer.memoryStorage(),
  limits: { fileSize: 80 * 1024 * 1024 },
});

function callLocalOllamaJson(prompt, timeoutMs = 18000) {
  return new Promise((resolve) => {
    const payload = JSON.stringify({
      model: 'qwen2.5:3b',
      prompt,
      stream: false,
      options: {
        temperature: 0.1,
        num_predict: 1024,
      },
    });

    const req = http.request(
      {
        hostname: '127.0.0.1',
        port: 11434,
        path: '/api/generate',
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          'Content-Length': Buffer.byteLength(payload),
        },
        timeout: timeoutMs,
      },
      (res) => {
        let raw = '';
        res.on('data', (chunk) => {
          raw += chunk;
        });
        res.on('end', () => {
          try {
            const parsed = JSON.parse(raw);
            resolve({ ok: true, response: String(parsed?.response || '') });
          } catch {
            resolve({ ok: false, response: '' });
          }
        });
      }
    );
    req.on('error', () => resolve({ ok: false, response: '' }));
    req.on('timeout', () => {
      req.destroy();
      resolve({ ok: false, response: '' });
    });
    req.write(payload);
    req.end();
  });
}

module.exports = function registerS3IncelemeAnalizRoutes(app) {
  // OCR motoru teşhisi: tarayıcıdan /api/s3/inceleme-analiz/ocr-teshis açılır
  app.get('/api/s3/inceleme-analiz/ocr-teshis', async (req, res) => {
    try {
      const result = await diagnoseModernOcr();
      res.setHeader('Content-Type', 'application/json; charset=utf-8');
      return res.send(JSON.stringify(result, null, 2));
    } catch (err) {
      return res.status(500).json({ ok: false, error: err?.message || 'Teşhis hatası' });
    }
  });

  app.post('/api/s3/inceleme-analiz/ocr-image', uploadMem.single('image'), async (req, res) => {
    try {
      let buf = null;
      if (req.file && req.file.buffer) {
        buf = req.file.buffer;
      } else if (typeof req.body?.imageBase64 === 'string' && req.body.imageBase64.length > 20) {
        const b64 = req.body.imageBase64.includes(',')
          ? req.body.imageBase64.split(',')[1]
          : req.body.imageBase64;
        buf = Buffer.from(b64, 'base64');
      }

      if (!buf || buf.length === 0) {
        return res.status(400).json({ ok: false, error: 'Geçerli bir görsel verisi gönderilmedi.' });
      }

      const result = await analyzeEvidenceImage(buf);
      return res.json({ ok: true, ...result });
    } catch (err) {
      console.error('[S3 İnceleme OCR Hatası]:', err);
      return res.status(500).json({
        ok: false,
        error: err?.message || 'Görsel OCR analizi sırasında hata oluştu.',
      });
    }
  });

  app.post('/api/s3/inceleme-analiz/ai-refine', async (req, res) => {
    try {
      const messages = Array.isArray(req.body?.messages) ? req.body.messages : [];
      if (messages.length === 0) {
        return res.json({ ok: true, messages: [] });
      }

      const numbered = messages.map((m, idx) => `${idx + 1}. ${String(m.text || '').trim()}`).join('\n');
      const prompt = [
        'Aşağıdaki numaralı satırlar telefon ekranından OCR ile okunmuş Türkçe Telegram sohbet mesajlarıdır.',
        'Her satırdaki bariz OCR harf hatalarını ve satır sonundaki saat/tik kalıntılarını ("ö):5ü", ",, ğ", "KER", "ön. İ", ",, B" gibi anlamsız ekleri) temizle.',
        'Örnek: "Çokazdım" -> "Çok azdım", "Efondim KER" -> "Efendim", "yi göceler | il" -> "İyi geceler", "Biraz izleyim ,, ğ" -> "Biraz izleyim".',
        'Kesinlikle yeni mesaj uydurma, satır sayısını değiştirme, argo/sayı/yaş ifadelerini ("17 sen", "alet", "azdım", "ap mi") silme.',
        'Yanıt olarak SADECE aynı numaralı satırları ver:',
        numbered,
      ].join('\n');

      const ai = await callLocalOllamaJson(prompt);
      if (!ai.ok || !ai.response) {
        return res.json({ ok: false, error: 'Yerel yapay zeka (Ollama) servisine ulaşılamadı.', messages });
      }

      const outLines = ai.response
        .split(/\r?\n/)
        .map((l) => l.replace(/^\s*\d+\s*[.)\-:]\s*/, '').trim())
        .filter(Boolean);

      if (outLines.length !== messages.length) {
        return res.json({ ok: true, refined: false, messages });
      }

      const updated = messages.map((m, i) => ({
        ...m,
        text: outLines[i] || m.text,
      }));
      return res.json({ ok: true, refined: true, messages: updated });
    } catch (err) {
      return res.status(500).json({ ok: false, error: err?.message || 'AI düzeltme hatası.' });
    }
  });
};
