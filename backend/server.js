const express = require('express');
const cors = require('cors');
const fs = require('fs');
const path = require('path');
const multer = require('multer');
const { processPdfOcr } = require('./ocrService');

const app = express();
app.use(cors());
app.use(express.json());

const upload = multer({ storage: multer.memoryStorage() });

const dbPath = path.resolve(__dirname, 'db.json');

const readDb = () => {
    try {
        const data = fs.readFileSync(dbPath, 'utf-8');
        return JSON.parse(data);
    } catch (err) {
        return { users: [] };
    }
};

const writeDb = (data) => {
    try {
        fs.writeFileSync(dbPath, JSON.stringify(data, null, 2), 'utf-8');
    } catch (err) {}
};

app.get('/api/users', (req, res) => {
    const db = readDb();
    res.json(db.users);
});

app.post('/api/users/sync', (req, res) => {
    const users = req.body;
    const db = readDb();
    db.users = users;
    writeDb(db);
    res.json({ success: true });
});

// Yeni OCR Endpoint'i
app.post('/api/ocr', upload.single('pdf'), async (req, res) => {
    if (!req.file) {
        return res.status(400).json({ error: 'Lütfen bir PDF dosyası yükleyin.' });
    }
    
    try {
        console.log(`[OCR] Gelen dosya boyutu: ${req.file.size} bytes`);
        const text = await processPdfOcr(req.file.buffer, (msg) => {
            console.log(`[OCR İlerleme] ${msg}`);
        });
        
        console.log(`[OCR] Tamamlandı. Metin uzunluğu: ${text.length}`);
        res.json({ success: true, text });
    } catch (error) {
        console.error('[OCR Hatası]', error);
        res.status(500).json({ error: 'OCR İşlemi Başarısız: ' + error.message });
    }
});

const PORT = 5000;
app.listen(PORT, () => {
    console.log(`Backend API çalışıyor: http://localhost:${PORT}`);
});
