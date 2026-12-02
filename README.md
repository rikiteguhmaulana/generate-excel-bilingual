# 📑 Intelligent Excel Bilingual Merger (Multi-Format Excel Analysis)

[![Repository](https://img.shields.io/badge/GitHub-rikiteguhmaulana%2Fgenerate--excel--bilingual-181717?logo=github)](https://github.com/rikiteguhmaulana/generate-excel-bilingual)
[![Python](https://img.shields.io/badge/Python-3.10%2B-3776AB?logo=python&logoColor=white)](https://www.python.org/)
[![Streamlit](https://img.shields.io/badge/Streamlit-1.30%2B-FF4B4B?logo=streamlit&logoColor=white)](https://streamlit.io/)
[![Tests](https://img.shields.io/badge/Tests-38%20Passed-2EA44F)](#pengujian-sistem-automated-tests)

Aplikasi web cerdas berbasis **Python & Streamlit** untuk menganalisis struktur, memetakan kolom secara semantik, dan menggabungkan dua file Excel (**Bahasa Indonesia** dan **Bahasa Inggris**) menjadi satu file Excel dwibahasa (**Bahasa Indonesia / *English***).

Bagian teks Bahasa Inggris otomatis diformat *miring (italic)* menggunakan Excel Rich Text (`CellRichText`) dengan tetap mempertahankan **100% format visual Excel asli** (font, warna sel, border, merge cells, formula, lebar kolom, tinggi baris, gambar, dan print setup).

🔗 **Repositori GitHub:** [https://github.com/rikiteguhmaulana/generate-excel-bilingual](https://github.com/rikiteguhmaulana/generate-excel-bilingual)

---

## 🏆 Dokumen & Format yang Didukung Penuh

Sistem dirancang adaptif (*multi-format analysis*) tanpa bergantung pada satu template tetap, serta telah teruji penuh pada 5 kategori dokumen industri pangan & HACCP:

| Dokumen Referensi | Karakteristik Struktur | Hasil Pengujian |
|---|---|---|
| **1. Karakteristik Raw Material (RM / Penolong / BTP)** | Header merge vertikal baris 9–10, nomor bahan baku formula (`=B11+1`), kolom keamanan pangan & regulasi | 2/2 sheet cocok (**99.9%**), 83 baris, 599 sel dilengkapi, 0 error |
| **2. Karakteristik Bahan Kemas (Packaging)** | Rincian ukuran per baris (`Uk.` / `Size`), uji migrasi kimia bullet points, kolom informasi label | 2/2 sheet cocok (**99.9%**), 22 baris, 198 sel dilengkapi, 0 error |
| **3. CCP dan OPRP Plan (HACCP)** | Banner judul (`MONITORING CCP`/`OPRP`), header baris 3, sheet *Seasoned SUrimi* vs *Seasoned Surimi*, 5W1H pemantauan, baris lanjutan | 3/3 sheet cocok (**99.9%**), 9 baris (3 lanjutan), 74 sel dilengkapi, 0 error |
| **4. Verification Planning HACCP** | Header bertingkat 2 level baris 7 & 8 dengan subheader 5W1H (*What, Where, Why, How, When, Who*) | 1/1 sheet cocok (**100.0%**), 15 baris, 84 sel dilengkapi, 0 error |
| **5. Analisa Bahaya Bahan dan Proses (23 Sheet)** | 23 sheet bertahap (*RMPM, Boiling, Frying, Steam I–III, Pasteurisasi, Repack Produk I–II, WTP, Kompresor, Boiler, Appendix 2–3*), header bertingkat *Q1/Q4/Q5*, penomoran berulang antar seksi *RM & PM* | 23/23 sheet diproses (**99.5%**), 3.449 baris (2.794 lanjutan), 8.365 sel dilengkapi, 0 error |

---

## 🚀 Fitur Unggulan

- **🧠 Deteksi Profil Dokumen & Bahasa Otomatis (Auto-Swap):**
  - Mengenali jenis dokumen secara otomatis saat diunggah.
  - Otomatis mendeteksi jika file Bahasa Indonesia dan Bahasa Inggris tertukar — baik dari nama file maupun analisis konten bahasa — agar template Bahasa Indonesia tetap menjadi acuan utama.
- **🔍 Intelligent Multi-Level Header & Banner Detection:**
  - Mendeteksi header tunggal, header merge vertikal (`B9:B10`), maupun header bertingkat (`Parent > Child` dan `Parent (Sub)`).
  - Otomatis mengenali dan menggabungkan banner judul tepat di atas tabel (`MONITORING CCP / CCP MONITORING`, `MONITORING OPRP / OPRP MONITORING`).
- **🎯 Semantic Header Matching & Strict Disambiguation:**
  - Mencocokkan kolom berdasarkan makna dan kamus kanonikal industri pangan secara independen antara **Parent** dan **Child**, sehingga mencegah salah jodoh antar grup kolom (*Hazard Assessment Q1* vs *Failure Assessment Q4* vs *Control Measures*).
  - Normalisasi typo otomatis pada header berbahasa sama (`Assessement` ↔ `Assessment`, `Cate-gory` ↔ `Category-gory`) agar tidak terjadi penggandaan yang berantakan.
  - Memisahkan tegas istilah yang mirip namun berbeda makna (`Koreksi Langsung` ≠ `Tindakan Korektif`, `Informasi pada Label` ≠ `Karakteristik Keamanan Pangan`).
  - Validasi **profil tipe data** kolom (angka/kode vs teks panjang) untuk mencegah pasangan kolom yang tidak kompatibel.
- **📑 Intelligent Sheet Matching & Mode Lampiran (Non-Tabel):**
  - Toleran terhadap perbedaan spasi & kapitalisasi (*Seasoned SUrimi* ↔ *Seasoned Surimi*, *Sheet1* ↔ *Sheet 1*) serta kamus translasi sheet teknis (*Pasteurisasi* ↔ *Pasteurization*, *Penerimaan Minyak* ↔ *Oil Receipts*, *Kompresor* ↔ *Compressor*, *Repack Produk I* ↔ *Repack Product I*).
  - Mendukung sheet **Non-Tabel / Lampiran** (*Appendix 2*, *Appendix 3*) dengan penggabungan teks berbasis koordinat tanpa merusak diagram/gambar.
- **🔗 Occurrence-Indexed Row & Continuation Row Matching:**
  - Mendukung penomoran berbasis formula (`=B11+1`), penomoran berulang antar seksi dalam satu sheet (seksi *RM* `1..N` dan seksi *PM* `1..M`), baris judul seksi (*section banner*), dan pengelompokan baris lanjutan (*continuation rows*).
- **🔤 Formatter Bilingual Terstruktur & Rich Text *Italic*:**
  - **Umum (Kondisi K1–K7):** `Bahasa Indonesia / `*`English`* (bagian Inggris otomatis *italic*).
  - **Pemantauan 5W1H (CCP/OPRP):** Penggabungan rapi per poin (`Apa / What`, `Dimana / Where`, `Kapan / When`, `Siapa / Who`, `Bagaimana / How`).
  - **Deskripsi Kemasan Terstruktur:** Penggabungan per baris ukuran (`Uk. 400x550 mm` / `Size 400x550 mm`) khusus pada kolom berpola dimensi/ukuran.
  - **Keamanan Pangan & Regulasi:** Penggabungan terstruktur per seksi (`Fisik / Physical`, `Biologi / Biological`, `Kimia / Chemical`) tanpa mengubah angka, satuan, atau simbol (`<`, `>`, `≤`, `≥`).
- **🛠️ Pratinjau Analisis Struktur & Override Pemetaan Manual:**
  - Pengguna dapat meninjau hasil analisis sheet, posisi header, estimasi baris cocok, skor keyakinan, serta mengubah pemetaan kolom secara manual melalui dropdown interaktif sebelum proses penggabungan dijalankan.
- **📊 Laporan Audit Kualitas (`<NAME>_AUDIT.xlsx`):**
  - Otomatis menghasilkan file laporan audit terformat dengan 4 lembar kerja: `Sheet Matching`, `Header Mapping`, `Merge Statistics`, dan `Flagged Items`.

---

## 🛠️ Instalasi & Menjalankan Aplikasi

### 1. Prasyarat
Pastikan **Python 3.10** atau versi lebih baru sudah terpasang.

### 2. Clone Repositori & Instalasi Dependensi
```bash
git clone https://github.com/rikiteguhmaulana/generate-excel-bilingual.git
cd generate-excel-bilingual
pip install -r requirements.txt
```

### 3. Menjalankan Aplikasi Lokal
```bash
streamlit run app.py
```
Aplikasi akan terbuka otomatis di browser pada alamat: `http://localhost:8501`

### 4. Akses Komputer Sekantor (Jaringan Lokal / Wi-Fi)
```bash
streamlit run app.py --server.address 0.0.0.0
```
Rekan kerja dalam satu jaringan dapat mengakses melalui alamat IP komputer host, contoh: `http://192.168.1.50:8501`

---

## 📖 Alur Kerja Aplikasi (Workflow)

1. **1️⃣ Upload File Excel:**
   - Unggah file Excel **Bahasa Indonesia** (template acuan utama) dan file **Bahasa Inggris** (sumber terjemahan).
2. **2️⃣ Analisis Struktur & Pemetaan Kolom (Pra-Merge):**
   - Sistem menampilkan **Profil Dokumen Terdeteksi**, metrik sheet cocok, rata-rata keyakinan, estimasi baris data & baris lanjutan.
   - Periksa tabel pencocokan sheet dan pemetaan kolom per sheet.
   - Opsional: gunakan menu **Sesuaikan Pemetaan Kolom Manual** jika ingin mengubah pasangan kolom tertentu.
3. **3️⃣ Eksekusi Penggabungan Excel:**
   - Klik tombol **PROSES PENGGABUNGAN EXCEL** dan pantau progress bar hingga selesai.
4. **4️⃣ Ringkasan Hasil & Pratinjau:**
   - Tinjau statistik penggabungan, tab *Detail per sheet*, *Pratinjau perubahan*, dan *Verifikasi format asli*.
5. **5️⃣ Download Hasil & Laporan Audit:**
   - `📥 DOWNLOAD HASIL EXCEL (<NAME>_BILINGUAL.xlsx)`
   - `📊 DOWNLOAD LAPORAN AUDIT (<NAME>_AUDIT.xlsx)`

---

## 📁 Arsitektur Proyek

```text
generate-excel-multibahasa/
├── app.py                         # Antarmuka web Streamlit interaktif (Upload, Analisis, Override, Download)
├── bilingual_merger.py            # Core engine penggabungan bilingual, Rich Text, 5W1H, & non-tabel
├── requirements.txt               # Daftar dependensi pustaka Python
├── README.md                      # Dokumentasi teknis dan panduan penggunaan
├── test_bilingual_merger.py       # Test suite unit & integrasi (38 tests)
├── config/
│   ├── header_dictionary.py       # Kamus kanonikal header, peta normalisasi typo, & translasi sheet
│   └── matching_config.py         # Konfigurasi bobot scoring & ambang batas keyakinan
└── modules/
    ├── header_detector.py         # Deteksi header single, multi-level, vertical merge, & banner judul
    ├── semantic_matcher.py        # Pemetaan semantik Parent-Child, disambiguasi, & profil tipe data
    ├── sheet_detector.py          # Pencocokan nama sheet cerdas & translasi teknis
    ├── row_matcher.py             # Pencocokan baris berindeks kemunculan, formula, section banner, & lanjutan
    ├── audit_logger.py            # Generator workbook laporan audit kualitas 4-sheet
    └── workbook_analyzer.py       # Mesin analisis pra-merge & deteksi profil dokumen
```

---

## 🧪 Pengujian Sistem (Automated Tests)

Jalankan seluruh rangkaian pengujian otomatis dengan perintah:
```bash
python -m pytest -q
```

Status pengujian: **38 passed (100% lulus)** mencakup:
- Aturan penggabungan K1–K7, pemformatan teks miring (*italic*), dan preservasi simbol/angka/formula.
- Deteksi header single-level, multi-level (*Verification Planning*, *Analisa Bahaya*), dan merge vertikal (*RM/Kemas*).
- Pencegahan salah jodoh kolom (`Koreksi Langsung` vs `Tindakan Korektif`, `Control Measures` vs `Failure Assessment Q4`, `Informasi pada Label` vs `Keamanan Pangan`).
- Pencocokan baris duplikat antar seksi (*RM* & *PM* pada `RMPM`) dan penanganan baris lanjutan (*continuation rows*).
- Pemformatan banner judul tabel, 5W1H pemantauan CCP, dan rincian ukuran bahan kemas.
- Deteksi otomatis file tertukar berdasarkan konten bahasa meski dengan nama file generik.
- Pembentukan workbook laporan audit kualitas 4-sheet dan *custom header mapping override*.
