# 📦 StockLedger App

StockLedger App adalah aplikasi berbasis web untuk mengotomasi proses transformasi data stock movement menjadi laporan Buku Besar (General Ledger) dalam format Excel yang terstruktur dan siap digunakan.

---

## ✨ Key Features

- **ETL Pipeline Otomatis**: Proses Extract, Transform, Load data stok dari file Excel/CSV menjadi laporan Excel siap pakai.
- **Multi-Gudang Support**: Mendukung data dari berbagai lokasi gudang dengan agregasi per lokasi.
- **Validasi Data Pintar**: Cek 14 kolom wajib dan normalisasi data (tanggal, numerik, mapping transaksi).
- **Output Excel Profesional**: 13 sheet otomatis (TOTAL + bulanan) dengan formula Excel built-in.
- **User Authentication**: Sistem login/register untuk keamanan data.
- **Dashboard Interaktif**: Upload file, lihat history, download hasil dengan mudah.
- **Testing Lengkap**: 18 unit dan integration test untuk memastikan reliability.

---

## 📸 Screenshot Aplikasi

Berikut adalah tampilan utama aplikasi (jalankan `python app.py` dan buka http://localhost:5000):

### Halaman Login

![Login Page](screenshots/login.png)

### Dashboard Utama

![Dashboard](screenshots/dashboard.png)

### Halaman Upload

![Upload Page](screenshots/upload.png)

### Halaman Riwayat

![Riwayat Page](screenshots/riwayat.png)

### Halaman Result

![Result Page](screenshots/result.png)

---

## 🔄 Alur Kerja Aplikasi

Upload file Excel atau CSV berisi data stok. Aplikasi ini akan:

1. **Load & Validasi** — pastikan ada 14 kolom yang diperlukan
2. **Pembersihan Data** — Tanggal dinormalisasi, angka dibersihkan, status transaksi dipetakan ke IN/OUT
3. **Struktur Kolom** — Logika deteksi IN/OUT per jenis transaksi & lokasi gudang dibangun secara dinamis dari data aktual
4. **Lookup Statis** — ambil harga per SKU (Stock Keeping Unit) dari data
5. **Mengagregasi** — hitung quantity per SKU di setiap lokasi
6. **Generate 13 Sheet** — buat 13 sheet otomatis (TOTAL + 12 bulan)

---

## 🗂️ Struktur Proyek

```
stockledger_app/
├── app.py                      ← Titik masuk utama (gunakan python app.py)
├── extensions.py               # SQLAlchemy + Flask-Login
├── models.py                   # Model User dan UploadLog
├── requirements.txt
├── .env.example
│
├── auth/
│   └── routes.py               # Rute untuk register, login, logout
│
├── dashboard/
│   └── routes.py               # Rute untuk dashboard, upload, download, history
│
├── modules/
│   └── processor.py            # ⚙️  Inti ETL Pipeline (517 baris kode)
│
├── templates/
│   ├── auth/                   # Template login dan register
│   └── dashboard/              # Template dashboard, upload, dll.
│
├── tests/
│   └── test_processor.py       # 18 unit test dan integration test
│
├── uploads/                    # Folder input file dari user (otomatis dibuat)
├── outputs/                    # Folder output file Excel (otomatis dibuat)
├── screenshots/                # Screenshot tampilan aplikasi
└── static/
    └── css                     # Custom styling
```

---

## ⚡ Cara Menjalankan

```bash
# 1. Clone repo dan masuk ke folder
git clone https://github.com/abdikhai/stockledger_app.git
cd stockledger_app

# 2. Buat virtual environment
python -m venv venv
source venv/bin/activate        # Untuk Linux/Mac
# venv\Scripts\activate         # Untuk Windows

# 3. Install dependencies
pip install -r requirements.txt

# 4. Setup environment
cp .env.example .env
# Edit file .env — ubah SECRET_KEY

# 5. Jalankan aplikasi
python app.py  # atau flask run jika FLASK_APP diset
# Buka http://localhost:5000 di browser

# 6. Jalankan test
python -m pytest tests/ -v
```

---

## 📊 Format Data Input

Upload file `.xlsx`, `.xls`, atau `.csv` dengan 14 kolom wajib berikut:

- `kd_cabang`, `nm_cabang`, `nm_klasifikasi`, `nm_divisi`, `nm_lokasi`
- `kd_barang`, `tanggal`, `sumber`, `status_transaksi`, `quantity`
- `harga_dasar`, `persen_diskon`, `persen_ppn`, `harga_satuan_net`

**Mapping transaksi sederhana:**

- **Masuk (IN):** PEMBELIAN, RELOKASI IN
- **Keluar (OUT):** PENJUALAN, PINDAH CABANG, PEMUTIHAN, BARANG RUSAK, BARANG KADALUARSA

---

## 📈 Format Output Buku Besar Excel

Laporan akhir berbentuk tabel Excel dengan kolom-kolom ini:

| Kolom | Label                   | Penjelasan                                      |
| ----- | ----------------------- | ----------------------------------------------- |
| A     | KODE BARANG             | Kode unik barang                                |
| B     | KLASIFIKASI             | Kategori barang                                 |
| C     | HARGA SATUAN            | Harga dasar                                     |
| D     | DISC (%)                | Diskon dalam desimal (misal 25% = 0.25)         |
| E     | PPN (%)                 | PPN dalam desimal (misal 11% = 0.11)            |
| F     | HS - DISC               | Rumus: `=C-(D*C)`                               |
| G     | HS - DISC + PPN         | Rumus: `=F+(E*F)`                               |
| H     | HS + PPN                | Rumus: `=C+(E*C)`                               |
| I     | HARGA JUAL              | Harga jual netto                                |
| J     | SALDO AWAL              | Selalu 0                                        |
| K–S   | QTT IN per lokasi       | Quantity masuk per gudang (PEMBELIAN × lokasi)  |
| T–AB  | QTT OUT per lokasi      | Quantity keluar per gudang (PENJUALAN × lokasi) |
| AC    | SALDO AKHIR             | Rumus: `=J+SUM(IN)-SUM(OUT)`                    |
| —     | **TOTAL** (baris akhir) | Gabung kolom A–I, jumlah J–AC (kosong jika 0)   |

---

## 🛠️ Teknologi yang Digunakan

| Bagian              | Teknologi                              |
| ------------------- | -------------------------------------- |
| **Backend**         | Python 3.11+, Flask 3.0                |
| **Database & Auth** | SQLAlchemy 3.1, Flask-Login, Werkzeug  |
| **ETL / Data**      | Pandas 2.2                             |
| **Output Excel**    | openpyxl 3.1                           |
| **Frontend**        | Tailwind CSS (CDN), Font Awesome       |
| **Database**        | SQLite (untuk development)             |
| **Testing**         | pytest — 18 test unit dan integrasi ✅ |

---
