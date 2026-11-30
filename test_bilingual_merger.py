"""Pengujian aturan bilingual + pengujian integrasi dengan file asli.

Jalankan:  python -m pytest -q
File asli dapat diatur via env var RM_ID_FILE dan RM_EN_FILE.
"""
import io
import os
import zipfile

import openpyxl
import pytest

import bilingual_merger as bm

ID_FILE = os.environ.get("RM_ID_FILE", r"C:\MAGANGHUB\HELVA\3. Karakteristik  RM bahan baku, penolong dan BTP.xlsx")
EN_FILE = os.environ.get("RM_EN_FILE", r"C:\MAGANGHUB\HELVA\3. Karakteristik  RM bahan baku, penolong dan BTP.id.en.xlsx")
HAVE_FILES = os.path.exists(ID_FILE) and os.path.exists(EN_FILE)


# ------------------------------------------------------------------ aturan (unit)
@pytest.mark.parametrize("id_v,en_v,expected,status", [
    ("Lokal dan Import", "Local and Imported", "Lokal dan Import / Local and Imported", bm.FILLED),      # K1
    ("Surimi / Surimi", "Surimi", "Surimi / Surimi", bm.BILINGUAL_SKIP),                                  # K2
    ("Mengacu pada list supplier aktif / Refer to the active supplier list",
     "Refer to the active supplier list", None, bm.BILINGUAL_SKIP),
    ("Lokal", None, "Lokal", bm.ID_ONLY),                                                                 # K4
    (None, "Local", "Local", bm.EN_ONLY),                                                                 # K5
    (None, None, None, bm.EMPTY),                                                                         # K6
    ("N/A", "N/A", "N/A", bm.SAME),                                                                       # K7
    ("Import ", "Import", "Import ", bm.SAME),
    ("Import/ lokal", "Import/local", "Import/ lokal / Import/local", bm.FILLED),
])
def test_rules(id_v, en_v, expected, status):
    r = bm.merge_bilingual_text(id_v, en_v)
    assert r.status == status
    if expected is not None:
        assert r.value == expected


def test_condition3_extra_english_kept():
    id_v = ("Perka BPOM No 13 tahun 2023 tentang Cemaran / BPOM Regulation No. 13 of 2023 concerning Micro\n\n"
            "Perka BPOM No 9 tahun 2022 / BPOM Regulation No. 9 of 2022")
    en_v = "BPOM Regulation No. 13 of 2023 concerning Micro BPOM Regulation No. 9 of 2022 SNI 2696:2013 - Fish Fillets"
    r = bm.merge_bilingual_text(id_v, en_v)
    assert r.status == bm.BILINGUAL_SKIP and r.value == id_v


def test_slash_in_units_is_not_bilingual():
    id_v = "Fisik : Negatif\n\nBiologi :\nALT : ≤ 10^3 Kol/g\nSalmonella : Negatif/25g\n\nKimia :\nPb : maks 0,1 ppm"
    en_v = "Physical : Negative Biology : ALT :≤ 10^3 Col/g Salmonella : Negative/25g Chemistry : Pb : max 0.1 ppm"
    r = bm.merge_bilingual_text(id_v, en_v)
    assert r.status == bm.FILLED
    assert r.value.startswith(id_v)                 # ID utuh, struktur baris terjaga
    assert r.value.endswith(en_v)
    assert "≤ 10^3 Kol/g" in r.value and "Negatif/25g" in r.value


def test_regulation_number_slash_is_not_bilingual():
    r = bm.merge_bilingual_text("PERMENTAN, Nomor 53/PERMENTAN/KR,040/12/2018 Tentang Keamanan",
                                "Regulation of the Minister of Agriculture, Number 53/PERMENTAN/KR,040/12/2018 Concerning Safety")
    assert r.status == bm.FILLED


def test_formula_untouched():
    assert bm.merge_bilingual_text("=B11+1", "x").status == bm.NON_TEXT


def test_normalize_sheet_name():
    assert bm.normalize_sheet_name("Sheet1") == bm.normalize_sheet_name(" sheet 1 ")
    assert bm.normalize_sheet_name("Seasoned Surimi") == bm.normalize_sheet_name("Seasoned  surimi")


def test_invalid_file_rejected():
    with pytest.raises(bm.ValidationError):
        bm.load_excel_files(b"not an excel", b"x", "a.xlsx", "b.xlsx")
    with pytest.raises(bm.ValidationError):
        bm.load_excel_files(b"x", b"x", "a.xls", "b.xlsx")


def test_number_matching_not_position():
    """Baris EN diacak: hasil tetap mengikuti nomor, bukan posisi."""
    def make(rows, title):
        wb = openpyxl.Workbook(); ws = wb.active; ws.title = title
        ws["B1"] = "NO"; ws["C1"] = "Nama"
        for i, (no, name) in enumerate(rows, start=2):
            ws.cell(i, 2, no); ws.cell(i, 3, name)
        buf = io.BytesIO(); wb.save(buf); return buf.getvalue()
    id_b = make([(1, "Garam"), (2, "Gula"), (3, "Jahe")], "Sheet1")
    en_b = make([(2, "Sugar"), (3, "Ginger"), (1, "Salt"), (4, "Extra")], "Sheet 1")
    res = bm.process_excel(id_b, en_b, id_name="a.xlsx", en_name="b.xlsx", include_header=False)
    ws = openpyxl.load_workbook(io.BytesIO(res.output_bytes))["Sheet1"]
    assert [ws.cell(r, 3).value for r in (2, 3, 4)] == ["Garam / Salt", "Gula / Sugar", "Jahe / Ginger"]
    assert res.stats["unmatched_rows"] == 1 and any("Nomor 4" in w for w in res.warnings)


# ------------------------------------------------------------------ integrasi (file asli)
@pytest.fixture(scope="module")
def real():
    if not HAVE_FILES:
        pytest.skip("File Excel asli tidak tersedia")
    res = bm.process_excel(ID_FILE, EN_FILE)
    return res, openpyxl.load_workbook(ID_FILE), openpyxl.load_workbook(io.BytesIO(res.output_bytes))


def test_real_sheets_matched(real):
    res, _, out = real
    assert res.sheet_pairs == [("Sheet1", "Sheet 1"), ("Seasoned Surimi", "Seasoned Surimi")]
    assert out.sheetnames == ["Sheet1", "Seasoned Surimi"]
    assert not res.errors


def test_real_expected_examples(real):
    _, _, out = real
    ws = out["Sheet1"]
    assert ws["C11"].value == "Surimi / Surimi"
    assert ws["D11"].value == "Bahan makanan yang bersumber dari ikan yang dilumatkan / Food ingredients derived from crushed fish"
    assert ws["H11"].value == "Lokal dan Import / Local and Imported"
    assert ws["C36"].value == "Seledri / Celery"
    assert out["Seasoned Surimi"]["C18"].value == "Seledri / Celery"
    assert out["Seasoned Surimi"]["C22"].value == "Monosodium Glutamat / Monosodium Glutamate"


def test_real_no_data_lost_and_untouched_outside(real):
    _, src, out = real
    for name in src.sheetnames:
        a, b = src[name], out[name]
        assert sorted(map(str, a.merged_cells.ranges)) == sorted(map(str, b.merged_cells.ranges))
        for row in a.iter_rows():
            for c in row:
                o = b[c.coordinate]
                if 3 <= c.column <= 16 and isinstance(c.value, str) and c.value.strip():
                    if c.column in (6, 7):
                        # Kolom F & G digabung terstruktur per baris/seksi: periksa bahwa data Indonesia tetap ada
                        for line in c.value.split("\n"):
                            l = line.strip().rstrip(":")
                            if l and len(l) > 2 and ":" in l:
                                k = l.split(":", 1)[0].strip()
                                assert k.lower() in str(o.value).lower(), f"{c.coordinate}: {k}"
                    else:
                        assert bm.normalize_text(o.value).startswith(bm.normalize_text(c.value)), c.coordinate
                elif not (3 <= c.column <= 16):
                    assert o.value == c.value, c.coordinate          # di luar C..P tidak berubah
                assert o.style_id == c.style_id or not c.has_style, c.coordinate


def test_real_no_triple_duplicates(real):
    _, _, out = real
    for ws in out.worksheets:
        for row in ws.iter_rows(min_col=3, max_col=16):
            for c in row:
                if isinstance(c.value, str):
                    parts = [p.strip().casefold() for p in c.value.split(" / ")]
                    assert not (len(parts) >= 3 and len(set(parts)) == 1), c.coordinate


def test_real_column_f_preserved(real):
    _, src, out = real
    for name in src.sheetnames:
        for r in range(11, src[name].max_row + 1):
            a, b = src[name].cell(r, 6).value, out[name].cell(r, 6).value
            if isinstance(a, str) and a.strip():
                # Pastikan seluruh simbol dan angka pengukuran tetap utuh
                for sym in ("<", ">", "≤", "≥"):
                    assert str(b).count(sym) >= a.count(sym), f"Row {r} symbol {sym}"
                for line in a.split("\n"):
                    l = line.strip()
                    if ":" in l:
                        param = l.split(":", 1)[0].strip()
                        assert param.lower() in str(b).lower(), f"Row {r} param {param}"


def test_real_image_kept(real):
    res, _, _ = real
    names = zipfile.ZipFile(io.BytesIO(res.output_bytes)).namelist()
    assert sum(n.startswith("xl/media/") for n in names) >= 1


def test_real_english_is_italic(real):
    res, _, _ = real
    wb = openpyxl.load_workbook(io.BytesIO(res.output_bytes), rich_text=True)
    # C36 di Sheet1: Seledri / Celery
    c36 = wb["Sheet1"]["C36"].value
    assert isinstance(c36, bm.CellRichText)
    assert c36[0].font.i is False or c36[0].font.i is None
    assert c36[1].font.i is True
    assert "Celery" in str(c36[1])

    # C18 di Seasoned Surimi: Seledri / Celery
    c18 = wb["Seasoned Surimi"]["C18"].value
    assert isinstance(c18, bm.CellRichText)
    assert c18[0].font.i is False or c18[0].font.i is None
    assert c18[1].font.i is True
    assert "Celery" in str(c18[1])


def test_user_requested_food_safety_surimi_format():
    id_text = """Fisik : Negatif

Biologi :
Alt : 10^5 kol/g 
E.Coli : 1 APM/g
Salmonella : Negatif/25g

Kimia
Cd : Maks 0,30 ppm
Hg : Maks 0,50 ppm
Pb : Maks 0,30 ppm

Allergen : Fish, Egg 
Radiology : N/A"""

    en_text = (
        "Physical : Negative Biology : Alt : 10^5 kol/g E.Coli : 1 APM/g "
        "Salmonella : Negative/25g Chemistry Cd : Max 0.30 ppm Hg : Max 0.50 ppm "
        "Pb : Max 0.30 ppm Allergen : Fish, Egg Radiology : N/A"
    )

    merged = bm.merge_food_safety_text(id_text, en_text)
    assert "Fisik / Physical: Negatif / Negative" in merged
    assert "Biologi / Biological:" in merged
    assert "Alt : 10^5 kol/g" in merged
    assert "E.Coli : 1 APM/g" in merged
    assert "Salmonella : Negatif/25g / Negative/25g" in merged
    assert "Kimia / Chemical:" in merged
    assert "Cd : Maks 0,30 ppm / Max 0.30 ppm" in merged
    assert "Hg : Maks 0,50 ppm / Max 0.50 ppm" in merged
    assert "Pb : Maks 0,30 ppm / Max 0.30 ppm" in merged
    assert "Allergen : Fish, Egg" in merged
    assert "Radiology : N/A" in merged

    rt = bm.text_to_food_safety_rich_text(merged)
    # Verifikasi ada text block ber-italic (EN) dan non-italic (ID)
    italics = [b.text for b in rt if getattr(b.font, "i", False)]
    non_italics = [b.text for b in rt if not getattr(b.font, "i", False)]
    assert any("Physical" in t for t in italics)
    assert any("Negative" in t for t in italics)
    assert any("Max 0.30 ppm" in t for t in italics)
    assert any("Fisik / " in t for t in non_italics)
    assert any("Maks 0,30 ppm" in t for t in non_italics)


def test_auto_swap_when_files_inverted():
    if not HAVE_FILES:
        pytest.skip("File asli tidak tersedia")
    with open(ID_FILE, "rb") as f1, open(EN_FILE, "rb") as f2:
        id_bytes, en_bytes = f1.read(), f2.read()

    # Unggah terbalik: file EN sebagai argumen pertama, file ID sebagai kedua
    res = bm.process_excel(en_bytes, id_bytes, id_name="3. Karakteristik  RM bahan baku, penolong dan BTP.id.en.xlsx",
                           en_name="3. Karakteristik  RM bahan baku, penolong dan BTP.xlsx")
    assert any("terbalik" in w.lower() for w in res.warnings)
    out_wb = bm.openpyxl.load_workbook(bm.io.BytesIO(res.output_bytes))
    # Sheet1 (ID) tetap menjadi template, bukan Sheet 1
    assert "Sheet1" in out_wb.sheetnames
    # Surimi tidak menjadi triple
    assert out_wb["Sheet1"]["C11"].value == "Surimi / Surimi"
    # Deskripsi Indonesia tetap di depan
    assert str(out_wb["Sheet1"]["D11"].value).startswith("Bahan makanan")


def test_column_g_skipped_if_already_filled(real):
    _, src, out = real
    # Baris 60 (Saus Sukiyaki) dan baris 49 (Kulit Tahu) harus tetap sama persis seperti file asli ID
    assert out["Sheet1"]["G60"].value == src["Sheet1"]["G60"].value
    assert out["Sheet1"]["G49"].value == src["Sheet1"]["G49"].value
    # Baris 11 (Surimi) yang sudah bilingual tetap sama
    assert out["Sheet1"]["G11"].value == src["Sheet1"]["G11"].value


KEMAS_ID = r"c:\MAGANGHUB\HELVA\3. Karakteristik bahan kemas indo.xlsx"
KEMAS_EN = r"c:\MAGANGHUB\HELVA\4. Karakteristik bahan kemas.id.en.xlsx"
HAVE_KEMAS = os.path.exists(KEMAS_ID) and os.path.exists(KEMAS_EN)


def test_packaging_files_merge():
    if not HAVE_KEMAS:
        pytest.skip("File kemas asli tidak tersedia")
    with open(KEMAS_ID, "rb") as f1, open(KEMAS_EN, "rb") as f2:
        id_bytes, en_bytes = f1.read(), f2.read()

    res = bm.process_excel(id_bytes, en_bytes, id_name="3. Karakteristik bahan kemas indo.xlsx")
    assert res.stats["sheets_processed"] == 2
    assert res.stats["materials_checked"] > 0
    assert res.stats["cells_completed"] > 0

    wb = openpyxl.load_workbook(io.BytesIO(res.output_bytes), data_only=False)
    assert "Packaging " in wb.sheetnames
    ws = wb["Packaging "]

    # Header baris 9 terdeteksi dan digabung bilingual
    assert ws.cell(9, 1).value == "NO"
    assert "Nama bahan kemas / Name of packaging material" in str(ws.cell(9, 2).value)
    assert "Deskripsi bahan kemas / Description of packaging materials" in str(ws.cell(9, 3).value)
    assert "Bahan penyusun / Ingredients" in str(ws.cell(9, 4).value)

    # Baris 11 (No 1) terisi bilingual
    assert str(ws.cell(11, 1).value) == "1"
    assert "Kantong PET / LLDPE / PET / LLDPE bags" in str(ws.cell(11, 2).value)
    # Origin & Umur Simpan terisi bilingual
    assert "Lokal / Local" in str(ws.cell(11, 7).value)
    assert "12 Bulan / 12 Months" in str(ws.cell(11, 9).value)
    # Regulasi tunggal digabung bilingual
    assert ws.cell(11, 6).value == "Perka BPOM No. 20 Tahun 2019 / BPOM Regulation No. 20 of 2019"

    # Food safety memiliki bullet points kimia bilingual
    fs_val = str(ws.cell(11, 5).value)
    assert "- Batas Maksimum Migrasi Total 60 bpj atau 10mg/ dm2 / Maximum Total Migration Limit 60 ppm or 10mg/ dm2" in fs_val

    # Deskripsi terstruktur baris 16 terformat per seksi & per ukuran bilingual
    desc_val = str(ws.cell(16, 3).value)
    assert "Kantong yang berbahan HDPE berwarna cokelat untuk proses repacking tepung dengan ukuran :/" in desc_val
    assert "Brown HDPE bags for flour repacking process with dimensions:" in desc_val
    assert "Uk. 400x550 mm/\n Size 400x550 mm" in desc_val or "Uk. 400x550 mm/" in desc_val




