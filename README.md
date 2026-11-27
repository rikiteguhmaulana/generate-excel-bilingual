# Penggabung Excel Bilingual — Karakteristik RM

Aplikasi Streamlit untuk menggabungkan file Excel **Bahasa Indonesia** dan **Bahasa Inggris**
menjadi satu file bilingual (`Bahasa Indonesia / English`) dengan tetap mempertahankan format
asli file Indonesia (warna, border, font, merge cells, lebar kolom, tinggi baris, gambar/logo).

## Instalasi & Menjalankan

```bash
pip install -r requirements.txt
streamlit run app.py
```

Buka http://localhost:8501, unggah kedua file, klik **PROSES PENGGABUNGAN EXCEL**, lalu
**DOWNLOAD HASIL EXCEL (.XLSX)**.

## Struktur

| File | Isi |
|---|---|
| `app.py` | Antarmuka Streamlit (upload, proses + progress bar, ringkasan, pratinjau, download) |
| `bilingual_merger.py` | Engine: `load_excel_files`, `normalize_sheet_name`, `match_sheets`, `normalize_text`, `merge_bilingual_text`, `match_material_rows`, `process_excel`, `preserve_excel_format`, `generate_output` |
| `test_bilingual_merger.py` | Uji aturan + uji integrasi dengan file asli (`python -m pytest -q`) |

## Cara kerja singkat

- Sheet dicocokkan berdasarkan nama yang dinormalisasi (`Sheet1` = `Sheet 1`).
- Baris dicocokkan berdasarkan **nomor kolom B** (formula seperti `=B11+1` dievaluasi).
  Nomor ganda dicocokkan per urutan kemunculan dan diberi peringatan.
- Kolom C–P diproses dengan aturan Kondisi 1–7. Teks multi-baris (mis. kolom F) digabung
  dengan pemisah `/` pada baris tersendiri agar struktur paragraf tetap utuh.
- **Teks Bahasa Inggris diformat miring (*italic*)**: Bagian teks Bahasa Inggris diformat
  menggunakan Excel Rich Text (`CellRichText`), di mana teks Bahasa Indonesia tetap normal
  dan teks Bahasa Inggris berformat miring (*italic*).
- Sel yang sudah bilingual dideteksi dengan heuristik (bukan hanya keberadaan `/`, karena
  `/` juga dipakai pada satuan seperti `kol/g` dan nomor regulasi).
- Workbook Indonesia dimodifikasi langsung dengan OpenPyXL; hanya nilai sel yang diubah.

## Catatan

- Kolom NO berisi formula; file hasil diset agar Excel menghitung ulang saat dibuka.
- OpenPyXL tidak menyimpan `printerSettings*.bin` (pengaturan driver printer); area cetak,
  orientasi, dan margin tetap dipertahankan.
