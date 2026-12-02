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


# ------------------------------------------------------------------ Intelligent Merger Tests

def test_intelligent_header_detection_single_and_multilevel():
    from modules.header_detector import detect_table_headers
    # 1. Single level header (CCP Plan)
    ccp_file = r"C:\MAGANGHUB\HELVA\7. CCP dan OPRP Plan Cedea R01 indo.xlsx"
    if os.path.exists(ccp_file):
        wb = openpyxl.load_workbook(ccp_file)
        tables = detect_table_headers(wb["Table 1"])
        assert len(tables) >= 1
        t = tables[0]
        assert t.header_start_row == 3
        col_names = [c.text for c in t.columns]
        assert "CCP" in col_names
        assert "Bahaya yang dikendalikan" in col_names
        assert "Tindakan Pengendalian" in col_names

    # 2. Multi-level header (Verification Planning)
    vp_file = r"C:\MAGANGHUB\HELVA\8. Verification Planning HACCP indo.xlsx"
    if os.path.exists(vp_file):
        wb_vp = openpyxl.load_workbook(vp_file)
        tables_vp = detect_table_headers(wb_vp["Verification Planning"])
        assert len(tables_vp) >= 1
        t_vp = tables_vp[0]
        assert t_vp.header_start_row == 7
        assert t_vp.header_end_row == 8
        vp_cols = [c.text for c in t_vp.columns]
        assert "Aktifitas (Apa)" in vp_cols or "Aktifitas" in vp_cols
        assert "Departemen (Dimana)" in vp_cols or "Departemen" in vp_cols
        assert "Tujuan (Kenapa)" in vp_cols or "Tujuan" in vp_cols


def test_semantic_matcher_canonical_and_disambiguation():
    from modules.semantic_matcher import calculate_semantic_similarity
    from modules.header_detector import ColumnHeader

    # Disambiguation: Koreksi Langsung vs Tindakan Korektif
    c_live_id = ColumnHeader(1, "A", "Koreksi Langsung")
    c_live_en = ColumnHeader(1, "A", "Live Correction")
    c_corr_en = ColumnHeader(2, "B", "Corrective Action")

    score_live, _ = calculate_semantic_similarity(c_live_id, c_live_en)
    score_wrong, _ = calculate_semantic_similarity(c_live_id, c_corr_en)
    assert score_live == 100.0
    assert score_wrong == 0.0  # Wajib ditolak!

    # Paired terms
    c_haz_id = ColumnHeader(1, "A", "Bahaya yang dikendalikan")
    c_haz_en = ColumnHeader(1, "A", "Controlled hazards")
    score_haz, _ = calculate_semantic_similarity(c_haz_id, c_haz_en)
    assert score_haz == 100.0

    # Multi-level composite terms
    c_act_id = ColumnHeader(1, "A", "Aktifitas (Apa)")
    c_act_en = ColumnHeader(1, "A", "Activities (What)")
    score_act, _ = calculate_semantic_similarity(c_act_id, c_act_en)
    assert score_act == 100.0


def test_sheet_detector_intelligent():
    from modules.sheet_detector import match_sheets_intelligent

    id_sheets = ["Seasoned SUrimi", "Pasteurisasi", "Repack Produk I", "Table 1", "Sheet Tak Ada"]
    en_sheets = ["Seasoned Surimi", "Pasteurization", "Repack Product I", "Table 1", "Extra EN"]

    matches, unmatched_id, unmatched_en = match_sheets_intelligent(id_sheets, en_sheets)
    match_dict = {m.id_sheet: m.en_sheet for m in matches if m.id_sheet}

    assert match_dict["Seasoned SUrimi"] == "Seasoned Surimi"
    assert match_dict["Pasteurisasi"] == "Pasteurization"
    assert match_dict["Repack Produk I"] == "Repack Product I"
    assert match_dict["Table 1"] == "Table 1"
    assert "Sheet Tak Ada" in unmatched_id
    assert "Extra EN" in unmatched_en


def test_process_excel_ccp_plan():
    ccp_id = r"C:\MAGANGHUB\HELVA\7. CCP dan OPRP Plan Cedea R01 indo.xlsx"
    ccp_en = r"C:\MAGANGHUB\HELVA\7. CCP dan OPRP Plan Cedea R01.id.en.xlsx"
    if not (os.path.exists(ccp_id) and os.path.exists(ccp_en)):
        pytest.skip("File CCP Plan tidak tersedia")

    res = bm.process_excel(ccp_id, ccp_en)
    assert res.stats["sheets_processed"] == 3
    assert res.stats["continuation_rows"] > 0
    assert res.audit_bytes is not None and len(res.audit_bytes) > 0

    wb_out = openpyxl.load_workbook(io.BytesIO(res.output_bytes))
    assert "Table 1" in wb_out.sheetnames
    # Header baris 3 terisi bilingual
    assert "Bahaya yang dikendalikan / Controlled hazards" in str(wb_out["Table 1"].cell(3, 2).value)


def test_process_excel_verification_planning():
    vp_id = r"C:\MAGANGHUB\HELVA\8. Verification Planning HACCP indo.xlsx"
    vp_en = r"C:\MAGANGHUB\HELVA\8. Verification Planning HACCP.id.en.xlsx"
    if not (os.path.exists(vp_id) and os.path.exists(vp_en)):
        pytest.skip("File Verification Planning tidak tersedia")

    res = bm.process_excel(vp_id, vp_en)
    assert res.stats["sheets_processed"] == 1
    assert res.stats["materials_checked"] == 15
    wb_out = openpyxl.load_workbook(io.BytesIO(res.output_bytes))
    ws = wb_out["Verification Planning"]
    assert "Aktifitas / Activities" in str(ws.cell(7, 3).value)
    assert "Verifikasi Implementasi PRP / Verification of PRP Implementation" in str(ws.cell(9, 3).value)


def test_audit_workbook_generation():
    ccp_id = r"C:\MAGANGHUB\HELVA\7. CCP dan OPRP Plan Cedea R01 indo.xlsx"
    ccp_en = r"C:\MAGANGHUB\HELVA\7. CCP dan OPRP Plan Cedea R01.id.en.xlsx"
    if not (os.path.exists(ccp_id) and os.path.exists(ccp_en)):
        pytest.skip("File CCP Plan tidak tersedia")

    res = bm.process_excel(ccp_id, ccp_en)
    wb_audit = openpyxl.load_workbook(io.BytesIO(res.audit_bytes))
    expected_sheets = ["Sheet Matching", "Header Mapping", "Merge Statistics", "Flagged Items"]
    for s in expected_sheets:
        assert s in wb_audit.sheetnames
        ws = wb_audit[s]
        assert ws.max_row >= 2  # Header + minimal 1 data row


def test_custom_header_mapping_override():
    # Buat workbook sederhana 2 kolom
    wb_id = openpyxl.Workbook()
    ws_id = wb_id.active
    ws_id.title = "TestSheet"
    ws_id["B1"] = "NO"; ws_id["C1"] = "Nama"; ws_id["D1"] = "Deskripsi"
    ws_id["B2"] = 1; ws_id["C2"] = "Apel"; ws_id["D2"] = "Buah segar"

    wb_en = openpyxl.Workbook()
    ws_en = wb_en.active
    ws_en.title = "TestSheet"
    ws_en["B1"] = "NO"; ws_en["C1"] = "Description"; ws_en["D1"] = "Name"
    ws_en["B2"] = 1; ws_en["C2"] = "Fresh fruit"; ws_en["D2"] = "Apple"

    buf_id = io.BytesIO(); wb_id.save(buf_id); id_bytes = buf_id.getvalue()
    buf_en = io.BytesIO(); wb_en.save(buf_en); en_bytes = buf_en.getvalue()

    # Override manual: Kolom C (Nama) dipetakan ke Kolom D (Name = idx 4), Kolom D (Deskripsi) dipetakan ke Kolom C (Description = idx 3)
    custom_map = {
        "TestSheet": {
            3: 4,  # C -> D
            4: 3,  # D -> C
        }
    }

    res = bm.process_excel(id_bytes, en_bytes, id_name="test.xlsx", en_name="test.en.xlsx",
                           custom_header_mappings=custom_map, include_header=False)
    wb_out = openpyxl.load_workbook(io.BytesIO(res.output_bytes))
    ws_out = wb_out["TestSheet"]

    # Pastikan hasil mengikuti pemetaan manual
    assert ws_out["C2"].value == "Apel / Apple"
    assert ws_out["D2"].value == "Buah segar / Fresh fruit"


def test_ccp_banner_5w1h_and_clean_hazard():
    ccp_id = r"C:\MAGANGHUB\HELVA\7. CCP dan OPRP Plan Cedea R01 indo.xlsx"
    ccp_en = r"C:\MAGANGHUB\HELVA\7. CCP dan OPRP Plan Cedea R01.id.en.xlsx"
    if not (os.path.exists(ccp_id) and os.path.exists(ccp_en)):
        pytest.skip("File CCP Plan tidak tersedia")

    res = bm.process_excel(ccp_id, ccp_en)
    assert not res.errors
    assert not res.warnings
    wb_out = openpyxl.load_workbook(io.BytesIO(res.output_bytes))
    ws1 = wb_out["Table 1"]
    # Banner judul tabel digabung bilingual
    assert ws1.cell(2, 1).value == "MONITORING CCP / CCP MONITORING"
    assert wb_out["Table 2"].cell(2, 1).value == "MONITORING OPRP / OPRP MONITORING"
    # Bahaya tidak terpotong dengan format kemasan yang berantakan
    haz = str(ws1.cell(4, 2).value)
    assert "Fisik:/" not in haz
    assert "Serpihan logam (Metal Fragment)" in haz and "Physical: Metal Fragment" in haz
    # Pemantauan 5W1H terformat rapi per poin
    mon = str(ws1.cell(4, 5).value)
    assert "Apa / What" in mon
    assert "Dimana / Where" in mon
    assert "Kapan / When" in mon
    assert "Siapa / Who" in mon
    assert "Bagaimana / How" in mon


def test_kemas_label_column_bilingual_and_not_food_safety():
    if not HAVE_KEMAS:
        pytest.skip("File kemas asli tidak tersedia")
    res = bm.process_excel(KEMAS_ID, KEMAS_EN)
    assert not res.errors
    wb_out = openpyxl.load_workbook(io.BytesIO(res.output_bytes))
    ws = wb_out["Packaging "]
    assert "Information on the label" in str(ws.cell(9, 12).value)
    assert "Composition, Serving Suggestion" in str(ws.cell(11, 12).value)


def test_analisa_bahaya_multilevel_headers_and_duplicate_sections():
    ab_id = r"C:\MAGANGHUB\HELVA\6. Analisa Bahaya Bahan dan Proses indo.xlsx"
    ab_en = r"C:\MAGANGHUB\HELVA\6. Analisa Bahaya Bahan dan Proses.id.en.xlsx"
    if not (os.path.exists(ab_id) and os.path.exists(ab_en)):
        pytest.skip("File Analisa Bahaya tidak tersedia")

    from modules.header_detector import detect_table_headers
    from modules.semantic_matcher import match_table_headers
    from modules.row_matcher import match_table_rows

    wb_i = openpyxl.load_workbook(ab_id, data_only=True)
    wb_e = openpyxl.load_workbook(ab_en, data_only=True)
    t_i = detect_table_headers(wb_i["RMPM"])[0]
    t_e = detect_table_headers(wb_e["RMPM"])[0]

    # Seluruh 23 kolom multi-level harus cocok 1-ke-1 tanpa salah jodoh (termasuk Col J..P & Col W)
    hm = match_table_headers(t_i.columns, t_e.columns, ws_id=wb_i["RMPM"], ws_en=wb_e["RMPM"])
    assert len(hm.mappings) == 23
    assert len(hm.unmatched_id_cols) == 0
    for m in hm.mappings:
        assert m.en_col is not None and m.id_col.col_idx == m.en_col.col_idx, (
            f"Misaligned {m.id_col_letter}:{m.id_header_text} -> {m.en_col_letter}:{m.en_header_text}"
        )

    # Baris berulang antar seksi RM & PM harus cocok 100% tanpa drift
    rm = match_table_rows(wb_i["RMPM"], t_i, wb_e["RMPM"], t_e)
    assert len(rm.unmatched_id_rows) == 0
    assert len(rm.unmatched_en_rows) == 0
    assert all(p.id_row == p.en_row for p in rm.matched_pairs)


def test_auto_swap_arbitrary_filenames_via_language_content():
    ccp_id = r"C:\MAGANGHUB\HELVA\7. CCP dan OPRP Plan Cedea R01 indo.xlsx"
    ccp_en = r"C:\MAGANGHUB\HELVA\7. CCP dan OPRP Plan Cedea R01.id.en.xlsx"
    if not (os.path.exists(ccp_id) and os.path.exists(ccp_en)):
        pytest.skip("File CCP Plan tidak tersedia")

    with open(ccp_id, "rb") as f1, open(ccp_en, "rb") as f2:
        b_id, b_en = f1.read(), f2.read()

    # Unggah terbalik dengan nama file generik (tanpa '.id.en' / 'indo')
    rep = bm.analyze_uploaded_files(b_en, b_id, id_name="dokumen_A.xlsx", en_name="dokumen_B.xlsx")
    assert rep.was_swapped is True
    assert "CCP & OPRP" in rep.document_profile






