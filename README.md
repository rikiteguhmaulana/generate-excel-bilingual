# 📑 Penggabung Excel Bilingual — Karakteristik Bahan Baku & Bahan Kemas

Aplikasi web berbasis **Python & Streamlit** untuk menggabungkan dua file Excel karakteristik bahan (**Bahasa Indonesia** dan **Bahasa Inggris**) menjadi satu file Excel bilingual (**Bahasa Indonesia / *English***) dengan tetap mempertahankan seluruh format Excel asli (warna tabel, border, font, merge cells, lebar kolom, tinggi baris, formula, layout, dan print setup).

Aplikasi mendukung pemrosesan untuk:
1. **Karakteristik Raw Material (RM)**: Bahan baku, penolong, dan BTP (misal: Kolom NO pada kolom B, data kolom C–P).
2. **Karakteristik Bahan Kemas (Packaging)**: Kantong plastik, tray, karton, dsb. (misal: Kolom NO pada kolom A, data kolom B–N).

---

## 🚀 Fitur Utama

- **Deteksi Header & Kolom Dinamis:**
  - Posisi kolom `NO` dan baris header dideteksi secara otomatis tanpa hardcoding (fleksibel untuk kolom A, B, atau kolom lainnya).
  - Penyesuaian rentang kolom data otomatis berdasarkan pemetaan header file Indonesia dan Inggris.
- **Teks Bahasa Inggris Otomatis Miring (*Italic*):**
  - Menggunakan Excel Rich Text (`CellRichText`), di mana teks Bahasa Indonesia tetap tegak normal dan teks Bahasa Inggris berformat miring (*italic*).
- **Format Deskripsi Terstruktur (Per Baris / Per Ukuran):**
  - Teks deskripsi kemasan yang memuat rincian ukuran/spesifikasi (seperti `Uk. 400x550 mm` / `Size 400x550 mm`) otomatis dipasangkan langsung per baris dan per seksi warna/dimensi.
- **Karakteristik Keamanan Pangan (Food Safety) Terstruktur:**
  - Pemisahan dan penggabungan bilingual langsung per seksi (`Fisik / Physical`, `Biologi / Biological`, `Kimia / Chemical`, `Allergen`, `Radiology`).
  - Pemetaan otomatis untuk butir poin uji kimia bahan kemas (batas migrasi total, logam berat Pb/Cd/Cr, fraksi kloroform).
  - Nilai angka, satuan (`ppm`, `kol/g`, `APM/g`), simbol (`<`, `>`, `≤`, `≥`), dan format multi-baris dipertahankan utuh.
- **Penanganan Kolom Regulasi Cerdas:**
  - Regulasi tunggal otomatis dilengkapi terjemahan bilingual (`Perka BPOM No. 20 Tahun 2019 / BPOM Regulation No. 20 of 2019`).
  - Sel yang sudah bilingual (seperti `SNI Surimi Beku ... / SNI Frozen Surimi ...`) atau sel yang memuat multi-regulasi otomatis dipertahankan agar tidak terjadi duplikasi ganda.
- **Penamaan File Unduh Otomatis:**
  - Nama file hasil unduhan otomatis menyesuaikan nama file Indonesia yang diunggah (misal: `3. Karakteristik bahan kemas indo_BILINGUAL.xlsx`).
- **Deteksi File Terbalik Otomatis:**
  - Jika file Bahasa Indonesia dan Bahasa Inggris tidak sengaja tertukar saat diunggah, sistem otomatis mendeteksi dan memposisikannya dengan benar agar template Indonesia tetap menjadi acuan utama.
- **Preservasi Format Excel 100%:**
  - Format dimodifikasi langsung pada file template Indonesia menggunakan OpenPyXL tanpa re-ekspor pandas, sehingga seluruh styling, conditional formatting, print titles, dan layout visual tetap utuh.

---

## 🛠️ Instalasi & Menjalankan Aplikasi

### 1. Prasyarat
Pastikan Python 3.10 atau versi lebih baru sudah terpasang.

### 2. Instalasi Dependensi
Buka terminal / PowerShell pada folder proyek, lalu jalankan:
```bash
pip install -r requirements.txt
```

### 3. Menjalankan Aplikasi Lokal
Jalankan perintah berikut:
```bash
streamlit run app.py
```
Aplikasi akan otomatis terbuka pada browser di alamat:
`http://localhost:8501`

### 4. Menjalankan untuk Rekan Sekantor (Jaringan Lokal / Wi-Fi)
Agar aplikasi dapat diakses oleh komputer rekan kerja dalam satu jaringan lokal / Wi-Fi:
```bash
streamlit run app.py --server.address 0.0.0.0
```
Rekan kerja dapat mengakses aplikasi melalui browser dengan mengetikkan IP komputer host, contoh:
`http://192.168.1.50:8501`
*(Gunakan `ipconfig` pada command prompt untuk melihat IPv4 Address komputer host).*

---

## 📖 Cara Penggunaan

1. **Bagian 1 — Upload File:**
   - Unggah File Excel Bahasa Indonesia (misal: `3. Karakteristik RM bahan baku, penolong dan BTP.xlsx` atau `3. Karakteristik bahan kemas indo.xlsx`).
   - Unggah File Excel Bahasa Inggris (misal: `3. Karakteristik RM bahan baku, penolong dan BTP.id.en.xlsx` atau `4. Karakteristik bahan kemas.id.en.xlsx`).
2. **Bagian 2 — Proses Penggabungan:**
   - Klik tombol merah **PROSES PENGGABUNGAN EXCEL**.
   - Tunggu hingga progress bar mencapai 100%.
3. **Bagian 3 — Ringkasan Hasil:**
   - Tinjau ringkasan statistik (sheet diproses, item diperiksa, sel dilengkapi, sel dilewati).
   - Buka tab *Detail per sheet*, *Pratinjau perubahan*, dan *Verifikasi format*.
4. **Bagian 4 — Download Hasil:**
   - Klik tombol **DOWNLOAD HASIL EXCEL (...)** untuk mengunduh file `.xlsx` bilingual siap pakai.

---

## 📐 Aturan Penggabungan Bahasa (Kondisi 1–7)

| Kondisi | Skenario | Tindakan | Contoh Hasil |
|---|---|---|---|
| **K1** | Kedua file memiliki data | Gabungkan `ID / EN` (*EN italic*) | `Lokal dan Import / `*`Local and Imported`* |
| **K2** | File ID sudah bilingual | Pertahankan data ID asli (dilewati) | `Surimi / Surimi` |
| **K3** | File ID bilingual + EN ada tambahan | Pertahankan data ID asli | *(Tidak menduplikasi teks)* |
| **K4** | File ID ada, File EN kosong | Gunakan data ID | `Lokal` |
| **K5** | File ID kosong, File EN ada | Gunakan data EN (*italic*) | *`Local`* |
| **K6** | Kedua file kosong | Biarkan kosong | `None` / Kosong |
| **K7** | Data kedua file sama persis | Tuliskan satu kali saja | `N/A`, `Block`, `PE` |

---

## 📁 Struktur Direktori Proyek

```text
generate-excel-multibahasa/
├── app.py                   # Antarmuka web Streamlit (Upload, UI, Progress, Preview, Download)
├── bilingual_merger.py      # Core engine penggabungan, parser regex, rich text italic, openpyxl logic
├── test_bilingual_merger.py # Test suite Pytest (27 automated tests)
├── requirements.txt         # Daftar pustaka Python yang dibutuhkan
└── README.md                # Dokumentasi lengkap proyek
```

---

## 🧪 Menjalankan Pengujian Otomatis (Testing)

Untuk memverifikasi seluruh fungsi, aturan penggabungan, deteksi kolom dinamis, dan integrasi file asli:

```bash
python -m pytest -q
```
*Output yang diharapkan: `27 passed` (100% lolos uji).*
