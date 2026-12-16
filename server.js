const express = require('express');
const fs = require('fs');
const path = require('path');

const app = express();
const PORT = process.env.PORT || 80;

// Folder penyimpanan database permanen di VPS
const DATA_DIR = path.join(__dirname, 'data');
const DB_FILE = path.join(DATA_DIR, 'cfa_db.json');

if (!fs.existsSync(DATA_DIR)) {
    fs.mkdirSync(DATA_DIR, { recursive: true });
}

// Inisialisasi database jika belum ada
function readDB() {
    try {
        if (!fs.existsSync(DB_FILE)) {
            const initial = {
                officials: [
                    { name: 'Admin / Head Coach CFA', phone: '081234567890' },
                    { name: 'Admin CFA', phone: '085624743291' }
                ],
                records: []
            };
            fs.writeFileSync(DB_FILE, JSON.stringify(initial, null, 2));
            return initial;
        }
        return JSON.parse(fs.readFileSync(DB_FILE, 'utf8'));
    } catch (err) {
        return { officials: [], records: [] };
    }
}

function writeDB(data) {
    fs.writeFileSync(DB_FILE, JSON.stringify(data, null, 2));
}

app.use(express.json());
app.use(express.static(__dirname));

// Ambil semua data absensi & daftar official
app.get('/api/data', (req, res) => {
    const db = readDB();
    res.json(db);
});

// Simpan absensi baru dari anggota manapun
app.post('/api/attendance', (req, res) => {
    const db = readDB();
    const record = req.body;
    if (!record || !record.nama || !record.hp) {
        return res.status(400).json({ error: 'Data tidak lengkap' });
    }
    record.id = record.id || Date.now().toString();
    db.records.unshift(record);
    writeDB(db);
    res.json({ success: true, record });
});

// Tambah nomor HP Official
app.post('/api/officials', (req, res) => {
    const db = readDB();
    const { name, phone } = req.body;
    if (!phone) return res.status(400).json({ error: 'Nomor HP wajib diisi' });
    if (db.officials.some(o => o.phone === phone)) {
        return res.status(400).json({ error: 'Nomor HP sudah terdaftar' });
    }
    db.officials.push({ name: name || 'Official CFA', phone });
    writeDB(db);
    res.json({ success: true, officials: db.officials });
});

// Hapus nomor HP Official
app.delete('/api/officials/:phone', (req, res) => {
    const db = readDB();
    if (db.officials.length <= 1) {
        return res.status(400).json({ error: 'Minimal 1 official harus tersisa' });
    }
    db.officials = db.officials.filter(o => o.phone !== req.params.phone);
    writeDB(db);
    res.json({ success: true, officials: db.officials });
});

// Hapus 1 data absensi (khusus Official)
app.delete('/api/attendance/:id', (req, res) => {
    const db = readDB();
    db.records = db.records.filter(r => String(r.id) !== String(req.params.id));
    writeDB(db);
    res.json({ success: true });
});

// Reset semua absensi (khusus Official)
app.delete('/api/attendance', (req, res) => {
    const db = readDB();
    db.records = [];
    writeDB(db);
    res.json({ success: true });
});

app.listen(PORT, () => {
    console.log(`Server Absensi CFA berjalan di port ${PORT}`);
});
