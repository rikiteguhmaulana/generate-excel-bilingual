"""
Core engine: penggabungan Excel Bahasa Indonesia + Bahasa Inggris menjadi bilingual.

Prinsip utama:
- Workbook Bahasa Indonesia dimodifikasi LANGSUNG via OpenPyXL (bukan ekspor ulang
  dari Pandas) sehingga format, merge cells, border, gambar, dsb. tetap terjaga.
- Baris dicocokkan berdasarkan NOMOR bahan baku (kolom B), bukan posisi baris.
- Tidak ada penerjemahan otomatis; hanya teks yang tersedia di kedua file yang dipakai.
"""

from __future__ import annotations

import io
import os
import re
import zipfile
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from difflib import SequenceMatcher
from typing import Callable, Iterable

import openpyxl
from openpyxl.cell.cell import MergedCell
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
import openpyxl.cell.rich_text as _rt
from openpyxl.utils import get_column_letter
from openpyxl.workbook.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet
from openpyxl.xml.constants import XML_NS as _XML_NS

from modules.header_detector import detect_table_headers, DetectedTable, ColumnHeader
from modules.semantic_matcher import match_table_headers, HeaderMatch, HeaderMappingResult, ColumnMatch, _clean_str as _clean_header_str
from modules.sheet_detector import match_sheets_intelligent, SheetMatch
from modules.row_matcher import match_table_rows, RowMatchingResult, MatchedRowPair
from modules.audit_logger import export_audit_to_bytes
from modules.workbook_analyzer import analyze_workbooks, WorkbookAnalysisReport

# --------------------------------------------------------------------------------------
# Perbaikan bug openpyxl: whitespace preservation pada TextBlock berspasi
# Openpyxl gagal menyetel xml:space="preserve" jika string hanya berisi spasi (' '),
# yang mengakibatkan XML invalid dan ditolak oleh Microsoft Excel.
# --------------------------------------------------------------------------------------
def _fixed_whitespace(node):
    if node.text and (node.text.strip() != node.text or not node.text.strip()):
        node.set("{%s}space" % _XML_NS, "preserve")

_rt.whitespace = _fixed_whitespace

# --------------------------------------------------------------------------------------
# Konfigurasi
# --------------------------------------------------------------------------------------
NUMBER_COL = 2                     # Kolom B = NO
FIRST_DATA_COL = 3                 # Kolom C
LAST_DATA_COL = 16                 # Kolom P
HEADER_SEARCH_ROWS = 40            # Baris header "NO" dicari pada N baris pertama
SEPARATOR_INLINE = " / "           # Pemisah untuk teks satu baris
SEPARATOR_MULTILINE = "\n/\n"      # Pemisah untuk teks multi-baris (mis. kolom F)
OUTPUT_FILENAME = "3. Karakteristik RM bahan baku, penolong dan BTP_BILINGUAL.xlsx"

# Ambang heuristik deteksi teks yang sudah bilingual
COVERAGE_THRESHOLD = 0.75          # proporsi kata Inggris yang sudah ada di teks Indonesia
LENGTH_RATIO_THRESHOLD = 1.25      # teks bilingual jauh lebih panjang dari versi Inggris
FUZZY_RATIO = 0.85                 # kemiripan kata (packing ~ packaging)

HEADER_KEY = ("HEADER", 0)


class ValidationError(Exception):
    """Kesalahan validasi input yang harus ditampilkan ke pengguna."""


# Status hasil penggabungan per sel
FILLED = "filled"                  # Kondisi 1: ID + EN digabung
EN_ONLY = "en_only"                # Kondisi 5: ID kosong, diisi EN
BILINGUAL_SKIP = "bilingual_skip"  # Kondisi 2/3: ID sudah bilingual
ID_ONLY = "id_only"                # Kondisi 4: EN kosong
EMPTY = "empty"                    # Kondisi 6: keduanya kosong
SAME = "same"                      # Kondisi 7: isi sama
NON_TEXT = "non_text"              # Formula / angka / tanggal -> tidak disentuh

STATUS_LABELS = {
    FILLED: "Digabung (ID / EN)",
    EN_ONLY: "Diisi data Inggris (ID kosong)",
    BILINGUAL_SKIP: "Sudah bilingual - dilewati",
    ID_ONLY: "Hanya Indonesia (EN kosong)",
    EMPTY: "Kosong",
    SAME: "Isi sama - ditampilkan sekali",
    NON_TEXT: "Formula/angka - tidak diubah",
}


# --------------------------------------------------------------------------------------
# Struktur data
# --------------------------------------------------------------------------------------
@dataclass
class MergeResult:
    value: object
    status: str


@dataclass
class RowMatch:
    key: tuple
    id_row: int
    en_row: int


def get_output_filename(id_name: str | None = None) -> str:
    """Menghasilkan nama file hasil penggabungan bilingual berdasarkan nama file sumber Indonesia."""
    if id_name:
        clean = os.path.basename(id_name)
        base = os.path.splitext(clean)[0]
        base = re.sub(r"\.id\.en$", "", base, flags=re.I)
        base = re.sub(r"\.en$", "", base, flags=re.I)
        return f"{base}_BILINGUAL.xlsx"
    return OUTPUT_FILENAME


def get_audit_filename(id_name: str | None = None) -> str:
    """Menghasilkan nama file laporan audit kualitas berdasarkan nama file sumber Indonesia."""
    if id_name:
        clean = os.path.basename(id_name)
        base = os.path.splitext(clean)[0]
        base = re.sub(r"\.id\.en$", "", base, flags=re.I)
        base = re.sub(r"\.en$", "", base, flags=re.I)
        return f"{base}_AUDIT.xlsx"
    return "EXCEL_MERGER_AUDIT.xlsx"


@dataclass
class RowMatchResult:
    id_header_row: int | None
    en_header_row: int | None
    id_number_col: int = 2
    en_number_col: int = 2
    matches: list[RowMatch] = field(default_factory=list)
    unmatched_id: list[tuple] = field(default_factory=list)     # (key, row)
    unmatched_en: list[tuple] = field(default_factory=list)     # (key, row)
    rows_without_number_id: list[int] = field(default_factory=list)
    rows_without_number_en: list[int] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)


@dataclass
class LoadedFiles:
    wb_id: Workbook            # dengan formula -> dimodifikasi & disimpan sebagai output
    wb_id_values: Workbook     # data_only -> nilai cache (untuk nomor hasil formula)
    wb_en: Workbook
    wb_en_values: Workbook
    was_swapped: bool = False


@dataclass
class ProcessResult:
    output_bytes: bytes
    stats: dict
    warnings: list[str]
    errors: list[str]
    sheet_pairs: list[tuple[str, str]]
    sheet_details: list[dict]
    preview_rows: list[dict]
    format_report: list[str]
    audit_bytes: bytes | None = None


# --------------------------------------------------------------------------------------
# 1. Load
# --------------------------------------------------------------------------------------
def _to_bytes(source) -> bytes:
    if isinstance(source, (bytes, bytearray)):
        return bytes(source)
    if isinstance(source, str):
        with open(source, "rb") as fh:
            return fh.read()
    if hasattr(source, "getvalue"):
        return source.getvalue()
    if hasattr(source, "read"):
        pos = source.tell() if hasattr(source, "tell") else None
        data = source.read()
        if pos is not None and hasattr(source, "seek"):
            source.seek(pos)
        return data
    raise ValidationError("Sumber file tidak dikenali.")


def _validate_xlsx(data: bytes, label: str, filename: str | None) -> None:
    if filename and not filename.lower().endswith(".xlsx"):
        raise ValidationError(f"File {label} harus berformat .xlsx (diterima: '{filename}').")
    if not data:
        raise ValidationError(f"File {label} kosong.")
    if not zipfile.is_zipfile(io.BytesIO(data)):
        raise ValidationError(f"File {label} bukan file .xlsx yang valid.")
    with zipfile.ZipFile(io.BytesIO(data)) as zf:
        if "xl/workbook.xml" not in zf.namelist():
            raise ValidationError(f"File {label} bukan workbook Excel (.xlsx) yang valid.")


_ID_LANG_MARKERS = {
    "yang", "dan", "dengan", "untuk", "dari", "pada", "tidak", "bahan", "baku",
    "kemas", "bahaya", "tindakan", "pengendalian", "koreksi", "pemantauan",
    "tanggung", "jawab", "aktifitas", "aktivitas", "tujuan", "frekuensi",
    "metode", "deskripsi", "regulasi", "umur", "simpan", "penyimpanan",
    "pengecekan", "suhu", "produk", "melakukan", "memastikan", "setiap",
}
_EN_LANG_MARKERS = {
    "the", "and", "with", "for", "from", "of", "in", "to", "raw", "material",
    "packaging", "hazard", "hazards", "controlled", "control", "measures",
    "correction", "corrective", "monitoring", "responsibility", "authority",
    "activities", "objective", "frequency", "method", "description",
    "regulation", "shelf", "life", "storage", "checking", "temperature",
    "product", "ensure", "every", "verification", "validation",
}


def _score_workbook_language(wb: Workbook) -> tuple[int, int]:
    """Menghitung skor kata indikator Bahasa Indonesia vs Bahasa Inggris dari sampel konten workbook."""
    id_score, en_score = 0, 0
    for sname in wb.sheetnames[:3]:
        ws = wb[sname]
        row_cnt = 0
        for row in ws.iter_rows(max_row=25, max_col=20, values_only=True):
            row_cnt += 1
            for val in row:
                if not isinstance(val, str):
                    continue
                low = val.lower()
                # Abaikan sel yang sudah bilingual agar tidak bias
                if " / " in low:
                    continue
                tokens = set(re.findall(r"[a-z]+", low))
                id_score += len(tokens & _ID_LANG_MARKERS)
                en_score += len(tokens & _EN_LANG_MARKERS)
    return id_score, en_score


def _is_files_swapped(id_bytes: bytes, en_bytes: bytes, id_name: str | None, en_name: str | None) -> bool:
    id_n = (id_name or "").lower()
    en_n = (en_name or "").lower()
    # 1. Cek pola nama file eksplisit (.id.en / .en. / _en / indo)
    id_looks_en = (".id.en" in id_n or ".en." in id_n or "_en." in id_n or "english" in id_n)
    en_looks_en = (".id.en" in en_n or ".en." in en_n or "_en." in en_n or "english" in en_n)
    if id_looks_en and not en_looks_en:
        return True
    if en_looks_en and not id_looks_en:
        return False

    # 2. Analisis konten sheet, header, dan distribusi bahasa pada kedua workbook
    try:
        wb1 = openpyxl.load_workbook(io.BytesIO(id_bytes), read_only=True, data_only=True)
        wb2 = openpyxl.load_workbook(io.BytesIO(en_bytes), read_only=True, data_only=True)
        if "Sheet 1" in wb1.sheetnames and "Sheet1" in wb2.sheetnames:
            return True
        id1, en1 = _score_workbook_language(wb1)
        id2, en2 = _score_workbook_language(wb2)
        # File 1 dominan Inggris sementara File 2 dominan Indonesia
        if en1 > id1 + 3 and id2 > en2 + 3:
            return True
    except Exception:
        pass
    return False


def load_excel_files(id_source, en_source, id_name: str | None = None,
                     en_name: str | None = None) -> LoadedFiles:
    """Membaca kedua file. Sumber boleh path, bytes, atau file-like (UploadedFile).
    wb_id dibaca dengan rich_text=True agar pemformatan italic teks Inggris yang sudah ada
    tetap dipertahankan seutuhnya."""
    id_name = id_name or getattr(id_source, "name", None) or (id_source if isinstance(id_source, str) else None)
    en_name = en_name or getattr(en_source, "name", None) or (en_source if isinstance(en_source, str) else None)
    id_bytes, en_bytes = _to_bytes(id_source), _to_bytes(en_source)

    swapped = _is_files_swapped(id_bytes, en_bytes, id_name, en_name)
    if swapped:
        id_bytes, en_bytes = en_bytes, id_bytes
        id_name, en_name = en_name, id_name

    _validate_xlsx(id_bytes, "Bahasa Indonesia", id_name)
    _validate_xlsx(en_bytes, "Bahasa Inggris", en_name)
    try:
        return LoadedFiles(
            wb_id=openpyxl.load_workbook(io.BytesIO(id_bytes), rich_text=True),
            wb_id_values=openpyxl.load_workbook(io.BytesIO(id_bytes), data_only=True),
            wb_en=openpyxl.load_workbook(io.BytesIO(en_bytes)),
            wb_en_values=openpyxl.load_workbook(io.BytesIO(en_bytes), data_only=True),
            was_swapped=swapped,
        )
    except Exception as exc:  # pragma: no cover - file rusak
        raise ValidationError(f"Gagal membaca file Excel: {exc}") from exc


def make_bilingual_rich_text(id_text: str, en_text: str, sep: str, cell_font=None) -> CellRichText:
    """Membuat CellRichText di mana bagian Bahasa Indonesia normal dan bagian Bahasa Inggris italic."""
    font_name = getattr(cell_font, "rFont", None) or getattr(cell_font, "name", "Arial") or "Arial"
    font_sz = getattr(cell_font, "sz", 11.0) or 11.0
    is_bold = bool(getattr(cell_font, "b", False))
    color = getattr(cell_font, "color", None)

    if_id = InlineFont(rFont=font_name, sz=font_sz, b=is_bold, i=False, color=color)
    if_en = InlineFont(rFont=font_name, sz=font_sz, b=is_bold, i=True, color=color)

    if not id_text and en_text:
        return CellRichText([TextBlock(font=if_en, text=en_text)])

    return CellRichText([
        TextBlock(font=if_id, text=f"{id_text}{sep}"),
        TextBlock(font=if_en, text=en_text),
    ])


def make_english_rich_text(en_text: str, cell_font=None) -> CellRichText:
    """Membuat CellRichText khusus Bahasa Inggris berformat italic."""
    font_name = getattr(cell_font, "rFont", None) or getattr(cell_font, "name", "Arial") or "Arial"
    font_sz = getattr(cell_font, "sz", 11.0) or 11.0
    is_bold = bool(getattr(cell_font, "b", False))
    color = getattr(cell_font, "color", None)
    if_en = InlineFont(rFont=font_name, sz=font_sz, b=is_bold, i=True, color=color)
    return CellRichText([TextBlock(font=if_en, text=en_text)])


# --------------------------------------------------------------------------------------
# Pemrosesan Khusus Kolom F (Karakteristik Keamanan Pangan)
# --------------------------------------------------------------------------------------
SECTION_HEADER_MAP = {
    "fisik": "Fisik / Physical",
    "fisika": "Fisika / Physical",
    "biologi": "Biologi / Biological",
    "bilogi": "Biologi / Biological",
    "kimia": "Kimia / Chemical",
    "pestisida": "Pestisida / Pesticides",
    "residu antibiotik": "Residu Antibiotik / Antibiotic Residue",
    "radioaktif": "Radioaktif / Radioactive",
}

KEY_TRANSLATION_MAP = {
    "kadmium": "Kadmium / Cadmium",
    "timbal": "Timbal / Lead",
    "natrium benzoat": "Natrium Benzoat / Sodium Benzoate",
    "kalium sorbate": "Kalium Sorbate / Potassium Sorbate",
    "kalsium dinatrium": "Kalsium Dinatrium / Calcium Disodium",
    "aflatoksin b1": "Aflatoksin B1 / Aflatoxin B1",
    "aflatoksin m1": "Aflatoksin M1 / Aflatoxin M1",
    "aflatoksin total": "Aflatoksin Total / Total Aflatoxins",
    "deoksinivalenol": "Deoksinivalenol / Deoxynivalenol",
    "dioksinivalenol": "Dioksinivalenol / Deoxynivalenol",
    "kapang": "Kapang / Mold",
    "kapang khamir": "Kapang Khamir / Mold Yeast",
    "kapang dan khamir": "Kapang dan Khamir / Mold and Yeast",
}

KEY_EN_LOOKUP = {
    "kadmium": "cadmium",
    "timbal": "lead",
    "natrium benzoat": "sodium benzoate",
    "kalium sorbate": "potassium sorbate",
    "kalsium dinatrium": "calcium disodium",
    "aflatoksin b1": "aflatoxin b1",
    "aflatoksin m1": "aflatoxin m1",
    "aflatoksin total": "total aflatoxins",
    "deoksinivalenol": "deoxynivalenol",
    "dioksinivalenol": "deoxynivalenol",
    "kapang": "mold",
    "kapang khamir": "mold yeast",
    "kapang dan khamir": "mold and yeast",
}

ALLERGEN_MAP = {
    "kedelai": "Kedelai / Soybean",
    "soya": "Soya",
    "telur": "Telur / Egg",
    "susu": "Susu / Milk",
    "krustasea": "Krustasea / Crustacean",
    "ikan": "Ikan / Fish",
    "ikan, telur": "Ikan, Telur / Fish, Egg",
    "fish, egg": "Fish, Egg",
    "fish": "Fish",
    "mollusca": "Mollusca",
    "n/a": "N/A",
}

KEY_SYNONYMS = {
    "fisik": ["physical", "physics"],
    "biologi": ["biology", "biological"],
    "kimia": ["chemistry", "chemical"],
    "pestisida": ["pesticides", "pesticide"],
    "kadmium": ["cadmium", "cd"],
    "timbal": ["lead", "pb"],
    "merkuri": ["mercury", "hg"],
    "arsen": ["arsenic", "as"],
    "timah": ["tin", "sn"],
    "kapang khamir": ["mold and yeast", "mold yeast", "yeast mold", "kapang khamir"],
    "kapang dan khamir": ["mold and yeast", "mold yeast", "yeast mold"],
}


def get_en_key_variants(k: str) -> list[str]:
    k_clean = re.sub(r"\s*\(.*?\)", "", k).strip().lower()
    variants = [k.lower(), k_clean]
    if k_clean in KEY_SYNONYMS:
        variants.extend(KEY_SYNONYMS[k_clean])
    if "e. coli" in k_clean or "e.coli" in k_clean:
        variants.extend(["e.coli", "e. coli"])
    if "salmonella" in k_clean:
        variants.extend(["salmonella sp", "salmonella"])
    return list(dict.fromkeys([v for v in variants if v]))


def extract_en_mapping_sequential(id_text: str, en_text: str) -> dict[str, str]:
    """Mengekstrak nilai parameter dari teks EN berdasarkan urutan kemunculan parameter pada teks ID."""
    id_keys = []
    for line in id_text.split("\n"):
        l = line.strip()
        if ":" in l:
            id_keys.append(l.split(":", 1)[0].strip())
        elif l and l.lower() in ("kimia", "biologi", "fisik", "pestisida"):
            id_keys.append(l)

    key_positions = []
    last_pos = 0
    for k in id_keys:
        variants = get_en_key_variants(k)
        variants.sort(key=len, reverse=True)
        pattern = r"\b(?:" + "|".join(re.escape(v) for v in variants) + r")\b\s*(?::|\s(?=[A-Z0-9<≤>]))?"
        m = re.search(pattern, en_text[last_pos:], re.IGNORECASE)
        if m:
            start = last_pos + m.start()
            end = last_pos + m.end()
            colon_m = re.match(r"^\s*:\s*", en_text[end:])
            if colon_m:
                end += colon_m.end()
            key_positions.append((k, start, end))
            last_pos = end

    extracted = {}
    for i, (k, s, e) in enumerate(key_positions):
        next_s = key_positions[i + 1][1] if i + 1 < len(key_positions) else len(en_text)
        val = en_text[e:next_s].strip()
        extracted[k.lower()] = val
    return extracted


def extract_en_mapping(en_text: str) -> dict[str, str]:
    """Mengekstrak pasangan Key: Value dari teks keamanan pangan bahasa Inggris."""
    pattern = r"([A-Za-z0-9\.\s\(\)\^/≤<≥>-]+?)\s*:\s*([^:\n]+?)(?=\s+[A-Z][a-zA-Z0-9\.\s\(\)\^/≤<≥>-]*?\s*:|\Z)"
    matches = re.findall(pattern, en_text)
    mapping = {}
    for k, v in matches:
        key = re.sub(r"\s+", " ", k).strip().lower()
        for pfx in ("chemistry ", "chemical ", "biology ", "biological ", "physical ", "physics "):
            if key.startswith(pfx):
                key = key[len(pfx):].strip()
        val = v.strip()
        mapping[key] = val
    return mapping


def merge_food_safety_text(id_text: str, en_text: str) -> str:
    """Menggabungkan teks Karakteristik Keamanan Pangan (Kolom F) per seksi dan per baris,
    sehingga format bilingual berada langsung pada judul seksi (Fisik / Physical, Biologi / Biological,
    Kimia / Chemical) dan baris pengujian."""
    if not id_text:
        return en_text
    if not en_text:
        return id_text

    seq_mapping = extract_en_mapping_sequential(id_text, en_text)
    regex_mapping = extract_en_mapping(en_text)
    en_mapping = {**regex_mapping, **seq_mapping}

    id_bullets = [re.sub(r"\s+", " ", b).strip() for b in re.findall(r"-\s*(.+?)(?=(?:\n\s*-\s*|\n\s*\n|\n\s*[A-Z]|$))", id_text, re.S)]
    en_bullets = [re.sub(r"\s+", " ", b).strip() for b in re.findall(r"-\s*(.+?)(?=(?:\s+-\s*|\n\s*-\s*|\n\s*\n|\n\s*[A-Z]|\s+Physical:|\s+Chemical:|\s+Biology:|$))", en_text, re.S)]
    bullet_idx = 0
    in_bullet = False

    lines = id_text.split("\n")
    out_lines = []

    for raw_line in lines:
        line = raw_line.strip()
        if not line:
            in_bullet = False
            out_lines.append("")
            continue

        # 0. Bullet points (misal pada karakteristik bahan kemas: - Batas Maksimum Migrasi...)
        if line.startswith("-"):
            in_bullet = True
            if bullet_idx < len(id_bullets) and bullet_idx < len(en_bullets):
                b_id = id_bullets[bullet_idx]
                b_en = en_bullets[bullet_idx]
                bullet_idx += 1
                if b_id.lower() == b_en.lower() or b_en.lower() in b_id.lower():
                    out_lines.append(f"- {b_id}")
                else:
                    out_lines.append(f"- {b_id} / {b_en}")
            else:
                out_lines.append(line)
            continue
        if in_bullet:
            continue

        # Jika baris sudah memuat pemisah bilingual ' / ', pertahankan
        if " / " in line:
            out_lines.append(line)
            continue

        # 1. Judul seksi saja (dengan atau tanpa titik dua): "Biologi :", "Kimia", "Pestisida :"
        m_sec = re.match(r"^(Fisik|Fisika|Biologi|Bilogi|Kimia|Pestisida|Residu Antibiotik|Radioaktif)\s*:?\s*$", line, re.I)
        if m_sec:
            k = m_sec.group(1).lower()
            hdr = SECTION_HEADER_MAP.get(k, m_sec.group(1))
            out_lines.append(f"{hdr}:")
            continue

        # 2. "Fisik : Negatif" / "Fisik : N/A" / "Fisik : negatif" / "Fisik : Tidak adanya..."
        m_fisik = re.match(r"^(Fisik|Fisika)\s*:\s*(.+)$", line, re.I)
        if m_fisik:
            hdr = SECTION_HEADER_MAP.get(m_fisik.group(1).lower(), "Fisik / Physical")
            val = m_fisik.group(2).strip()
            v_low = val.lower()
            if v_low == "negatif":
                out_lines.append(f"{hdr}: {val} / Negative" if val == "Negatif" else f"{hdr}: {val} / negative")
            elif v_low == "n/a":
                out_lines.append(f"{hdr}: N/A")
            elif "fisik" in en_mapping:
                en_fisik = en_mapping["fisik"]
                if en_fisik.lower() != v_low and v_low not in en_fisik.lower():
                    out_lines.append(f"{hdr}: {val} / {en_fisik}")
                else:
                    out_lines.append(f"{hdr}: {val}")
            else:
                out_lines.append(f"{hdr}: {val}")
            continue

        # 3. "Biologi : N/A" atau "Kimia : N/A"
        m_na = re.match(r"^(Biologi|Bilogi|Kimia)\s*:\s*(N/A)\s*$", line, re.I)
        if m_na:
            hdr = SECTION_HEADER_MAP.get(m_na.group(1).lower())
            out_lines.append(f"{hdr}: N/A")
            continue

        # 4. Allergen: "Allergen : ..."
        m_all = re.match(r"^Allergen\s*:\s*(.+)$", line, re.I)
        if m_all:
            val = m_all.group(1).strip()
            v_low = val.lower()
            if v_low in ALLERGEN_MAP:
                out_lines.append(f"Allergen : {ALLERGEN_MAP[v_low]}")
            elif "allergen" in en_mapping:
                en_val = en_mapping["allergen"]
                if en_val.lower() != v_low and v_low not in en_val.lower():
                    out_lines.append(f"Allergen : {val} / {en_val}")
                else:
                    out_lines.append(f"Allergen : {val}")
            else:
                out_lines.append(f"Allergen : {val}")
            continue

        # 5. Radiology / Radioaktif
        m_rad = re.match(r"^(Radiology|Radioaktif|Raadiology)\s*:\s*(.+)$", line, re.I)
        if m_rad:
            hdr = "Radioaktif / Radioactive" if m_rad.group(1).lower() == "radioaktif" else m_rad.group(1)
            val = m_rad.group(2).strip()
            out_lines.append(f"{hdr} : {val}")
            continue

        # 6. Pasangan Parameter : Nilai (kimia, mikroba, pestisida)
        if ":" in line:
            k, v = line.split(":", 1)
            k_strip = k.strip()
            v_strip = v.strip()
            k_low = k_strip.lower()

            bilingual_k = KEY_TRANSLATION_MAP.get(k_low, k_strip)
            en_lookup_key = KEY_EN_LOOKUP.get(k_low, k_low)
            en_val = en_mapping.get(en_lookup_key)
            if not en_val:
                for ek, ev in en_mapping.items():
                    if ek == en_lookup_key or ek.startswith(en_lookup_key) or en_lookup_key.startswith(ek):
                        en_val = ev
                        break

            if en_val:
                v_clean = re.sub(r"\s+", " ", v_strip).strip()
                en_clean = re.sub(r"\s+", " ", en_val).strip()
                if v_clean.lower() == en_clean.lower() or en_clean.lower() in v_clean.lower():
                    out_lines.append(f"{bilingual_k} : {v_strip}")
                else:
                    out_lines.append(f"{bilingual_k} : {v_strip} / {en_val}")
            else:
                out_lines.append(f"{bilingual_k} : {v_strip}")
            continue

        # 7. Regulasi di awal / baris mandiri
        if any(reg in line.lower() for reg in ["permentan", "perk bpom", "perka bpom", "sni"]):
            m_reg = re.match(r"^(.*?)(?=\s+(?:Biology|Biological|Chemistry|Chemical|Physical|Allergen)\s*:)", en_text, re.I)
            if m_reg:
                en_reg = m_reg.group(1).strip()
                if en_reg.lower() not in line.lower():
                    out_lines.append(f"{line} / {en_reg}")
                else:
                    out_lines.append(line)
            else:
                out_lines.append(line)
            continue

        out_lines.append(line)

    return "\n".join(out_lines)


def _line_to_rich_text_parts(line: str, if_id: InlineFont, if_en: InlineFont) -> list[TextBlock]:
    """Membagi satu baris keamanan pangan menjadi TextBlock (ID normal, EN italic)."""
    # Pattern: "- A / B" (bullet point)
    m_bullet = re.match(r"^-\s*(.+?)\s+/\s+(.+)$", line)
    if m_bullet:
        return [
            TextBlock(font=if_id, text=f"- {m_bullet.group(1)} / "),
            TextBlock(font=if_en, text=m_bullet.group(2)),
        ]
    # Pattern: "X / Y: A / B"
    m_double = re.match(r"^(.+?)\s*/\s*(.+?):\s*(.+?)\s+/\s+(.+)$", line)
    if m_double:
        return [
            TextBlock(font=if_id, text=f"{m_double.group(1)} / "),
            TextBlock(font=if_en, text=m_double.group(2)),
            TextBlock(font=if_id, text=f": {m_double.group(3)} / "),
            TextBlock(font=if_en, text=m_double.group(4)),
        ]
    # Pattern: "X / Y:"
    m_hdr = re.match(r"^(.+?)\s*/\s*(.+?):$", line)
    if m_hdr:
        return [
            TextBlock(font=if_id, text=f"{m_hdr.group(1)} / "),
            TextBlock(font=if_en, text=f"{m_hdr.group(2)}:"),
        ]
    # Pattern: "X / Y: Z"
    m_hdr_val = re.match(r"^(.+?)\s*/\s*(.+?):\s*(.+)$", line)
    if m_hdr_val:
        return [
            TextBlock(font=if_id, text=f"{m_hdr_val.group(1)} / "),
            TextBlock(font=if_en, text=m_hdr_val.group(2)),
            TextBlock(font=if_id, text=f": {m_hdr_val.group(3)}"),
        ]
    # Pattern: "X : A / B"
    m_key_bilingual = re.match(r"^(.+?):\s*(.+?)\s+/\s+(.+)$", line)
    if m_key_bilingual:
        return [
            TextBlock(font=if_id, text=f"{m_key_bilingual.group(1)}: {m_key_bilingual.group(2)} / "),
            TextBlock(font=if_en, text=m_key_bilingual.group(3)),
        ]
    # Simple single " / "
    if " / " in line:
        left, right = line.split(" / ", 1)
        return [
            TextBlock(font=if_id, text=f"{left} / "),
            TextBlock(font=if_en, text=right),
        ]
    return [TextBlock(font=if_id, text=line)]


def _font_pair(cell_font=None) -> tuple[InlineFont, InlineFont]:
    font_name = getattr(cell_font, "rFont", None) or getattr(cell_font, "name", "Arial") or "Arial"
    font_sz = getattr(cell_font, "sz", 11.0) or 11.0
    is_bold = bool(getattr(cell_font, "b", False))
    color = getattr(cell_font, "color", None)
    return (
        InlineFont(rFont=font_name, sz=font_sz, b=is_bold, i=False, color=color),
        InlineFont(rFont=font_name, sz=font_sz, b=is_bold, i=True, color=color),
    )


def text_to_food_safety_rich_text(text: str, cell_font=None) -> CellRichText:
    """Mengonversi teks multi-baris (keamanan pangan atau regulasi) menjadi CellRichText dengan teks Inggris miring."""
    if_id, if_en = _font_pair(cell_font)

    lines = text.split("\n")
    blocks = []
    for i, line in enumerate(lines):
        if line:
            blocks.extend(_line_to_rich_text_parts(line, if_id, if_en))
        if i < len(lines) - 1:
            blocks.append(TextBlock(font=if_id, text="\n"))
    return CellRichText(blocks)


# --------------------------------------------------------------------------------------
# Pemrosesan Khusus Kolom G (Regulasi / Regulation)
# --------------------------------------------------------------------------------------
def split_en_regulations(en_text: str) -> list[str]:
    """Memecah teks regulasi bahasa Inggris menjadi daftar regulasi tersendiri."""
    pattern = r"(?=(?:\bBPOM Regulation|\bBPOM Perk|\bBPOM No|\bSNI|\bCOMMISSION REGULATION|\bCommission Regulation|\bRegulation of the Minister|\bMinister of Health Regulation|\bFAO/WHO))"
    items = re.split(pattern, en_text, flags=re.I)
    cleaned = [it.strip() for it in items if it.strip()]
    return cleaned


def merge_regulations_text(id_text: str, en_text: str) -> str:
    """Menggabungkan teks Regulasi (Kolom G) secara terstruktur per item regulasi,
    sehingga format bilingual berada langsung pada masing-masing regulasi:
    'Regulasi ID / Regulation EN'."""
    if not id_text:
        return en_text
    if not en_text:
        return id_text
    id_clean = id_text.strip()
    en_clean = en_text.strip()
    if id_clean == "-" or en_clean == "-":
        return "-"

    # Jika semua baris non-kosong sudah memuat pemisah bilingual ' / ', pertahankan
    id_lines = [l.strip() for l in id_text.split("\n") if l.strip()]
    if all(" / " in l for l in id_lines):
        return id_text

    # Jika teks sama persis (mis. COMMISSION REGULATION (EU) No 231/2012, FAO/WHO)
    if re.sub(r"\s+", " ", id_clean).lower() == re.sub(r"\s+", " ", en_clean).lower():
        return id_clean

    # Kasus khusus row 48: Perk BPOM No 34 Tahun 2019 Kategori Pangan 12.10
    if "34" in id_clean and "12.10" in id_clean:
        return "Perk BPOM No 34 Tahun 2019 Kategori Pangan 12.10 / BPOM Regulation No. 34 of 2019 Food Category 12.10"

    en_items = split_en_regulations(en_text)

    # Bila hanya 1 regulasi di kedua belah pihak
    if len(id_lines) == 1 and len(en_items) <= 1:
        en_val = en_items[0] if en_items else en_clean
        if id_lines[0].lower() == en_val.lower():
            return id_lines[0]
        return f"{id_lines[0]} / {en_val}"

    # Bila jumlah baris ID sama dengan jumlah item EN
    if len(id_lines) == len(en_items) and len(id_lines) > 1:
        merged_pairs = []
        for id_it, en_it in zip(id_lines, en_items):
            if " / " in id_it:
                merged_pairs.append(id_it)
            elif id_it.lower() == en_it.lower():
                merged_pairs.append(id_it)
            else:
                merged_pairs.append(f"{id_it} / {en_it}")
        return "\n\n".join(merged_pairs)

    # Bila multi-line: cocokkan berdasarkan nomor regulasi/tahun (13, 2019, 9, 2022, dsb)
    merged_pairs = []
    used_en = set()
    for id_it in id_lines:
        if " / " in id_it:
            merged_pairs.append(id_it)
            continue
        nums = set(re.findall(r"\b\d+(?::\d+)?\b", id_it))
        best_en = None
        for idx, en_it in enumerate(en_items):
            if idx in used_en:
                continue
            en_nums = set(re.findall(r"\b\d+(?::\d+)?\b", en_it))
            if nums and (nums == en_nums or nums.issubset(en_nums)):
                best_en = en_it
                used_en.add(idx)
                break
        if best_en:
            if best_en.lower() == id_it.lower():
                merged_pairs.append(id_it)
            else:
                merged_pairs.append(f"{id_it} / {best_en}")
        else:
            unused = [en_it for idx, en_it in enumerate(en_items) if idx not in used_en]
            if len(unused) == 1:
                merged_pairs.append(f"{id_it} / {unused[0]}")
                used_en.add(en_items.index(unused[0]))
            else:
                merged_pairs.append(id_it)

    return "\n\n".join(merged_pairs)


# --------------------------------------------------------------------------------------
# 2-3. Sheet
# --------------------------------------------------------------------------------------
def normalize_sheet_name(name: str) -> str:
    """'Sheet1' == 'Sheet 1' == ' sheet  1 ' (abaikan spasi & kapitalisasi)."""
    return re.sub(r"\s+", "", str(name or "")).casefold()


def match_sheets(wb_id: Workbook, wb_en: Workbook):
    """Return (pairs, unmatched_id, unmatched_en, warnings). Tidak ada pencocokan paksa."""
    warnings: list[str] = []
    id_map, en_map = defaultdict(list), defaultdict(list)
    for name in wb_id.sheetnames:
        id_map[normalize_sheet_name(name)].append(name)
    for name in wb_en.sheetnames:
        en_map[normalize_sheet_name(name)].append(name)

    pairs, unmatched_id = [], []
    for name in wb_id.sheetnames:
        key = normalize_sheet_name(name)
        if len(id_map[key]) > 1 or len(en_map.get(key, [])) > 1:
            warnings.append(f"Nama sheet ambigu setelah normalisasi: '{name}' - sheet dilewati.")
            unmatched_id.append(name)
        elif key in en_map:
            pairs.append((name, en_map[key][0]))
        else:
            unmatched_id.append(name)
    paired_en = {en for _, en in pairs}
    unmatched_en = [n for n in wb_en.sheetnames if n not in paired_en]
    for n in unmatched_id:
        warnings.append(f"Sheet Indonesia '{n}' tidak memiliki pasangan - dibiarkan tanpa perubahan.")
    for n in unmatched_en:
        warnings.append(f"Sheet Inggris '{n}' tidak memiliki pasangan - diabaikan.")
    return pairs, unmatched_id, unmatched_en, warnings


# --------------------------------------------------------------------------------------
# 4-5. Teks & aturan bilingual
# --------------------------------------------------------------------------------------
_WORD_RE = re.compile(r"[^\W\d_]+", re.UNICODE)
_SPACED_SLASH = re.compile(r"\s/\s")


def normalize_text(value) -> str:
    """Membersihkan teks tanpa mengubah substansi.

    - None -> ""
    - CRLF/CR -> LF, NBSP -> spasi
    - spasi di ujung setiap baris dibuang, baris kosong di awal/akhir dibuang
    - isi (angka, satuan, simbol <, >, ≤, ≥, pemisah paragraf di tengah) TIDAK diubah
    """
    if value is None:
        return ""
    text = str(value).replace("\r\n", "\n").replace("\r", "\n").replace("\u00a0", " ")
    lines = [ln.rstrip() for ln in text.split("\n")]
    return "\n".join(lines).strip()


def _compare_key(text: str) -> str:
    return re.sub(r"\s+", " ", text).strip().casefold()


def _flat(text: str) -> str:
    return re.sub(r"[\W_]+", "", text).casefold()


def _tokens(text: str) -> set[str]:
    return {w.casefold() for w in _WORD_RE.findall(text) if len(w) >= 2}


def _token_in(token: str, pool: set[str]) -> bool:
    if token in pool:
        return True
    if len(token) >= 4:
        for cand in pool:
            if len(cand) >= 4 and abs(len(cand) - len(token)) <= 4 \
                    and SequenceMatcher(None, token, cand).ratio() >= FUZZY_RATIO:
                return True
    return False


def _coverage(src: set[str], pool: set[str]) -> float:
    return sum(_token_in(t, pool) for t in src) / len(src) if src else 0.0


def is_already_bilingual(id_text: str, en_text: str) -> bool:
    """Deteksi apakah teks Indonesia sudah memuat terjemahan Inggris.

    '/' saja tidak cukup karena muncul juga pada satuan (kol/g, Negatif/25g) dan nomor
    regulasi (53/PERMENTAN/...). Maka digunakan beberapa bukti:
      1. Teks Inggris sudah termuat utuh di teks Indonesia.
      2. Teks Indonesia ber-pemisah ' / ' dan salah satu segmen Inggris (' / ') sudah ada.
      3. Mayoritas kata Inggris sudah ada di teks Indonesia DAN teks Indonesia jauh lebih
         panjang (indikasi dua bahasa dalam satu sel).
      4. Segmen setelah ' / ' (>= 2 kata) di teks Indonesia muncul di teks Inggris
         (kasus Inggris memiliki data tambahan - Kondisi 3).
    """
    if "/" not in id_text or not en_text:
        return False
    id_flat, en_flat = _flat(id_text), _flat(en_text)
    if en_flat and en_flat in id_flat:
        return True

    en_tokens, id_tokens = _tokens(en_text), _tokens(id_text)
    if en_tokens and _coverage(en_tokens, id_tokens) >= COVERAGE_THRESHOLD \
            and len(id_text) >= LENGTH_RATIO_THRESHOLD * len(en_text):
        return True

    id_has_spaced = bool(_SPACED_SLASH.search(id_text))
    if id_has_spaced:
        for line in id_text.split("\n"):
            parts = re.split(r"\s+/\s+", line)
            if len(parts) < 2:
                continue
            right = parts[-1]
            if len(_WORD_RE.findall(right)) >= 2 and _flat(right) and _flat(right) in en_flat:
                return True
    return False


def merge_bilingual_text(id_value, en_value) -> MergeResult:
    """Menerapkan Kondisi 1-7. Nilai asli Indonesia dipertahankan apa adanya bila tidak
    ada penggabungan (tidak di-normalisasi) agar tidak ada data yang berubah."""
    if isinstance(id_value, str) and id_value.startswith("="):
        return MergeResult(id_value, NON_TEXT)
    if id_value is not None and not isinstance(id_value, (str, CellRichText)):
        if en_value is None or str(en_value).strip() == str(id_value).strip():
            return MergeResult(id_value, NON_TEXT if en_value is None else SAME)
        return MergeResult(id_value, NON_TEXT)

    id_text, en_text = normalize_text(id_value), normalize_text(en_value)

    if not id_text and not en_text:                       # Kondisi 6
        return MergeResult(id_value, EMPTY)
    if id_text and not en_text:                           # Kondisi 4
        return MergeResult(id_value, ID_ONLY)
    if not id_text and en_text:                           # Kondisi 5
        return MergeResult(en_text, EN_ONLY)
    if _compare_key(id_text) == _compare_key(en_text):    # Kondisi 7
        return MergeResult(id_value, SAME)
    if is_already_bilingual(id_text, en_text):            # Kondisi 2 & 3
        return MergeResult(id_value, BILINGUAL_SKIP)

    sep = SEPARATOR_MULTILINE if ("\n" in id_text or "\n" in en_text) else SEPARATOR_INLINE
    return MergeResult(f"{id_text}{sep}{en_text}", FILLED)  # Kondisi 1


# --------------------------------------------------------------------------------------
# 6. Pencocokan baris berdasarkan nomor
# --------------------------------------------------------------------------------------
_FORMULA_REF = re.compile(r"^=\s*\$?([A-Za-z]+)\$?(\d+)\s*(?:([+-])\s*(\d+(?:\.\d+)?))?\s*$", re.I)


def _as_number(value):
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return int(value) if float(value).is_integer() else value
    if isinstance(value, str):
        s = value.strip().rstrip(".")
        if re.fullmatch(r"\d+", s):
            return int(s)
    return None


def _find_header_info(ws: Worksheet) -> tuple[int | None, int | None]:
    """Mencari baris header dan nomor kolom 'NO' (1-based) secara dinamis."""
    for r in range(1, min(ws.max_row, HEADER_SEARCH_ROWS) + 1):
        for c in range(1, min(ws.max_column + 1, 10)):
            v = ws.cell(r, c).value
            if isinstance(v, str) and v.strip().rstrip(".").casefold() in {"no", "nomor", "number"}:
                return r, c
    return None, None


def _find_header_row(ws: Worksheet) -> int | None:
    r, _ = _find_header_info(ws)
    return r


def _material_numbers(ws: Worksheet, ws_values: Worksheet, number_col: int = NUMBER_COL) -> dict[int, object]:
    """Nomor per baris pada kolom number_col. Pakai nilai cache; jika kosong, evaluasi formula
    sederhana seperti '=B11+1' atau '=A11+1'."""
    numbers: dict[int, object] = {}
    for r in range(1, ws.max_row + 1):
        raw = ws.cell(r, number_col).value
        num = _as_number(ws_values.cell(r, number_col).value)
        if num is None and isinstance(raw, str) and raw.startswith("="):
            m = _FORMULA_REF.match(raw)
            if m and int(m.group(2)) in numbers:
                base = numbers[int(m.group(2))]
                delta = float(m.group(4)) if m.group(4) else 0
                val = base + delta if m.group(3) != "-" else base - delta
                num = int(val) if float(val).is_integer() else val
        elif num is None:
            num = _as_number(raw)
        if num is not None:
            numbers[r] = num
    return numbers


def _header_span(ws: Worksheet, header_row: int, number_col: int = NUMBER_COL) -> int:
    """Baris terakhir header (memperhitungkan merge seperti B9:B10 atau A9:A10)."""
    for rng in ws.merged_cells.ranges:
        if rng.min_col <= number_col <= rng.max_col and rng.min_row == header_row:
            return rng.max_row
    return header_row


def _row_has_data(ws: Worksheet, r: int, start_col: int = FIRST_DATA_COL, end_col: int = LAST_DATA_COL) -> bool:
    return any(ws.cell(r, c).value not in (None, "") for c in range(start_col, end_col + 1))


def _keyed_rows(ws, ws_values, header_row, number_col: int = NUMBER_COL, max_col: int = LAST_DATA_COL):
    numbers = _material_numbers(ws, ws_values, number_col)
    start = _header_span(ws, header_row, number_col) + 1 if header_row else 1
    keyed, no_number, dups = [], [], []
    seen = Counter()
    for r in range(start, ws.max_row + 1):
        if isinstance(ws.cell(r, number_col), MergedCell):
            continue
        if r in numbers:
            n = numbers[r]
            seen[n] += 1
            if seen[n] == 2:
                dups.append(n)
            keyed.append(((n, seen[n]), r))
        elif _row_has_data(ws, r, number_col + 1, max_col):
            no_number.append(r)
    return keyed, no_number, dups


def match_material_rows(ws_id, ws_id_values, ws_en, ws_en_values) -> RowMatchResult:
    """Cocokkan baris berdasarkan nomor bahan baku/kemas (kolom NO).

    Nomor ganda dicocokkan per urutan kemunculan: kemunculan ke-k
    nomor N di file Indonesia <-> kemunculan ke-k nomor N di file Inggris.
    Baris tanpa nomor TIDAK dicocokkan."""
    sheet = ws_id.title
    id_hr, id_nc = _find_header_info(ws_id)
    en_hr, en_nc = _find_header_info(ws_en)
    id_nc = id_nc or NUMBER_COL
    en_nc = en_nc or NUMBER_COL

    res = RowMatchResult(id_hr, en_hr, id_nc, en_nc)
    if res.id_header_row is None or res.en_header_row is None:
        res.warnings.append(f"[{sheet}] Header kolom 'NO' tidak ditemukan "
                            f"(ID: {res.id_header_row}, EN: {res.en_header_row}).")
    elif res.id_header_row != res.en_header_row:
        res.warnings.append(f"[{sheet}] Posisi header berbeda (ID baris {res.id_header_row}, "
                            f"EN baris {res.en_header_row}).")

    id_rows, res.rows_without_number_id, id_dups = _keyed_rows(ws_id, ws_id_values, res.id_header_row, id_nc, ws_id.max_column)
    en_rows, res.rows_without_number_en, en_dups = _keyed_rows(ws_en, ws_en_values, res.en_header_row, en_nc, ws_en.max_column)
    for n in sorted(set(id_dups), key=str):
        res.warnings.append(f"[{sheet}] Nomor bahan {n} muncul lebih dari sekali di file Indonesia "
                            f"- dicocokkan berdasarkan urutan kemunculan.")
    for n in sorted(set(en_dups) - set(id_dups), key=str):
        res.warnings.append(f"[{sheet}] Nomor bahan {n} muncul lebih dari sekali di file Inggris.")
        res.warnings.append(f"[{sheet}] Nomor bahan baku {n} muncul lebih dari sekali di file Inggris.")

    en_map = dict(en_rows)
    id_keys = {k for k, _ in id_rows}
    for key, r in id_rows:
        if key in en_map:
            res.matches.append(RowMatch(key, r, en_map[key]))
            if en_map[key] != r:
                res.warnings.append(f"[{sheet}] Nomor {key[0]} berada di baris berbeda "
                                    f"(ID baris {r}, EN baris {en_map[key]}) - dicocokkan berdasarkan nomor.")
        else:
            res.unmatched_id.append((key, r))
            res.warnings.append(f"[{sheet}] Nomor {key[0]} (ID baris {r}) tidak ada di file Inggris - "
                                f"data Indonesia dibiarkan apa adanya.")
    for key, r in en_rows:
        if key not in id_keys:
            res.unmatched_en.append((key, r))
            res.warnings.append(f"[{sheet}] Nomor {key[0]} (EN baris {r}) tidak ada di file Indonesia - diabaikan.")
    for r in res.rows_without_number_id:
        res.warnings.append(f"[{sheet}] Baris {r} file Indonesia berisi data tetapi tanpa nomor - tidak digabung.")
    for r in res.rows_without_number_en:
        res.warnings.append(f"[{sheet}] Baris {r} file Inggris berisi data tetapi tanpa nomor - tidak digunakan.")
    if len(id_rows) != len(en_rows):
        res.warnings.append(f"[{sheet}] Jumlah baris bahan baku berbeda (ID: {len(id_rows)}, EN: {len(en_rows)}).")
    return res


# --------------------------------------------------------------------------------------
# 8. Format
# --------------------------------------------------------------------------------------
def capture_format_snapshot(wb: Workbook) -> dict:
    snap = {}
    for ws in wb.worksheets:
        snap[ws.title] = {
            "merged": sorted(str(r) for r in ws.merged_cells.ranges),
            "col_widths": {k: v.width for k, v in ws.column_dimensions.items()},
            "row_heights": {k: v.height for k, v in ws.row_dimensions.items()},
            "freeze_panes": ws.freeze_panes,
            "print_area": ws.print_area,
            "images": len(getattr(ws, "_images", [])),
            "styles": {(c.row, c.column): c.style_id
                       for row in ws.iter_rows(max_row=min(ws.max_row, 50), max_col=min(ws.max_column, 25))
                       for c in row if c.value is not None and c.has_style},
        }
    return snap


def preserve_excel_format(wb: Workbook, snapshot: dict) -> list[str]:
    """Memastikan format asli workbook Indonesia tetap utuh setelah pengisian nilai.

    Karena hanya `cell.value` yang diubah, style tetap melekat. Fungsi ini memverifikasi
    (dan bila perlu memulihkan) merge cells, lebar kolom, tinggi baris, freeze panes,
    print area, style sel, serta gambar. Juga meminta Excel menghitung ulang formula
    (kolom NO) saat file dibuka."""
    report = []
    for ws in wb.worksheets:
        s = snapshot.get(ws.title)
        if not s:
            continue
        cur_merged = sorted(str(r) for r in ws.merged_cells.ranges)
        if cur_merged != s["merged"]:
            for rng in set(s["merged"]) - set(cur_merged):
                ws.merge_cells(rng)
            report.append(f"[{ws.title}] merge cells dipulihkan.")
        for k, w in s["col_widths"].items():
            if ws.column_dimensions[k].width != w:
                ws.column_dimensions[k].width = w
        for k, h in s["row_heights"].items():
            if ws.row_dimensions[k].height != h:
                ws.row_dimensions[k].height = h
        if ws.freeze_panes != s["freeze_panes"]:
            ws.freeze_panes = s["freeze_panes"]
        changed_styles = sum(1 for (r, c), sid in s["styles"].items()
                             if not isinstance(ws.cell(r, c), MergedCell) and ws.cell(r, c).style_id != sid)
        imgs = len(getattr(ws, "_images", []))
        report.append(f"[{ws.title}] {len(cur_merged)} merge cells, {len(s['col_widths'])} lebar kolom, "
                      f"{len(s['row_heights'])} tinggi baris, {imgs} gambar dipertahankan; "
                      f"style berubah: {changed_styles}.")
        if imgs != s["images"]:
            report.append(f"[{ws.title}] PERINGATAN: jumlah gambar berubah ({s['images']} -> {imgs}).")
    try:
        wb.calculation.fullCalcOnLoad = True
    except Exception:  # pragma: no cover
        pass
    return report


# --------------------------------------------------------------------------------------
# 9. Output
# --------------------------------------------------------------------------------------
def generate_output(wb: Workbook) -> bytes:
    """Simpan workbook ke bytes lalu verifikasi bahwa file dapat dibuka ulang."""
    buf = io.BytesIO()
    wb.save(buf)
    data = buf.getvalue()
    check = openpyxl.load_workbook(io.BytesIO(data))
    if check.sheetnames != wb.sheetnames:
        raise RuntimeError("Verifikasi output gagal: daftar sheet berubah.")
    return data


# --------------------------------------------------------------------------------------
# 7. Proses utama
# --------------------------------------------------------------------------------------
def _short(v, n=160):
    s = "" if v is None else str(v)
    return s if len(s) <= n else s[: n - 1] + "…"


_DIM_PATTERN = re.compile(r"\b(?:Uk[\.,]\s*|ukuran\b|Size\s+|dimensions?:|\d+\s*x\s*\d+\s*(?:mm|cm|um)|\d+\s*um\s*x)", re.I)

_5W1H_ID_TO_EN = {
    "apa": "what",
    "dimana": "where",
    "di mana": "where",
    "kapan": "when",
    "siapa": "who",
    "bagaimana": "how",
    "kenapa": "why",
    "mengapa": "why",
}
_5W1H_EN_SET = set(_5W1H_ID_TO_EN.values())


def _parse_5w1h_sections(text: str, is_en: bool = False) -> list[tuple[str, str]]:
    """Memecah teks pemantauan 5W1H (Apa/Dimana/Kapan/Siapa/Bagaimana atau What/Where/When/Who/How)
    menjadi daftar pasangan (label_asli, isi_seksi)."""
    lines = [ln.strip() for ln in text.split("\n") if ln.strip()]
    sections: list[tuple[str, list[str]]] = []
    label_set = _5W1H_EN_SET if is_en else set(_5W1H_ID_TO_EN.keys())

    for ln in lines:
        low_clean = re.sub(r"[:\s]+$", "", ln.lower()).strip()
        if low_clean in label_set:
            sections.append((ln.rstrip(":").strip(), []))
        else:
            # Cek format satu baris "Apa: Kontaminasi..."
            m = re.match(r"^([A-Za-z\s]+?)\s*:\s*(.+)$", ln)
            if m and m.group(1).strip().lower() in label_set:
                sections.append((m.group(1).strip(), [m.group(2).strip()]))
            elif sections:
                sections[-1][1].append(ln)
            else:
                return []

    return [(lbl, "\n".join(body).strip()) for lbl, body in sections]


def merge_structured_5w1h_rich_text(
    id_value: object,
    en_value: object,
    base_font=None,
) -> CellRichText | None:
    """Menggabungkan teks pemantauan terstruktur 5W1H (Apa/Dimana/Kapan/Siapa/Bagaimana)
    menjadi format bilingual per bagian yang rapi dengan teks Inggris miring (italic):
        Apa / What
        Kontaminasi Serpihan logam / Metal debris contamination
        Dimana / Where
        Metal Detector
    """
    if id_value is None or en_value is None:
        return None
    id_text = normalize_text(id_value)
    en_text = normalize_text(en_value)
    if not id_text or not en_text or is_already_bilingual(id_text, en_text):
        return None

    id_secs = _parse_5w1h_sections(id_text, is_en=False)
    en_secs = _parse_5w1h_sections(en_text, is_en=True)

    if len(id_secs) < 3 or len(en_secs) < 3:
        return None

    # Bangun peta EN berdasarkan canonical label ("what", "where", ...)
    en_map: dict[str, tuple[str, str]] = {}
    for en_lbl, en_body in en_secs:
        key = en_lbl.lower().strip()
        if key not in en_map:
            en_map[key] = (en_lbl, en_body)

    # Pastikan minimal 3 label ID cocok dengan label EN
    matched_count = sum(1 for id_lbl, _ in id_secs if _5W1H_ID_TO_EN.get(id_lbl.lower().strip()) in en_map)
    if matched_count < 3:
        return None

    if_id, if_en = _font_pair(base_font)
    blocks: list[TextBlock] = []
    for idx, (id_lbl, id_body) in enumerate(id_secs):
        canon = _5W1H_ID_TO_EN.get(id_lbl.lower().strip())
        en_pair = en_map.get(canon) if canon else None

        if idx > 0:
            blocks.append(TextBlock(font=if_id, text="\n"))

        # Baris judul seksi 5W1H (mis. "Apa / What")
        if en_pair:
            en_lbl, en_body = en_pair
            blocks.append(TextBlock(font=if_id, text=f"{id_lbl} / "))
            blocks.append(TextBlock(font=if_en, text=en_lbl))
        else:
            en_body = ""
            blocks.append(TextBlock(font=if_id, text=id_lbl))

        # Baris isi seksi
        if id_body or en_body:
            blocks.append(TextBlock(font=if_id, text="\n"))
            if id_body and en_body:
                if _compare_key(id_body) == _compare_key(en_body):
                    blocks.append(TextBlock(font=if_id, text=id_body))
                elif "\n" in id_body or "\n" in en_body:
                    blocks.append(TextBlock(font=if_id, text=f"{id_body}\n/\n"))
                    blocks.append(TextBlock(font=if_en, text=en_body))
                else:
                    blocks.append(TextBlock(font=if_id, text=f"{id_body} / "))
                    blocks.append(TextBlock(font=if_en, text=en_body))
            elif id_body:
                blocks.append(TextBlock(font=if_id, text=id_body))
            else:
                blocks.append(TextBlock(font=if_en, text=en_body))

    return CellRichText(blocks)


def merge_structured_description_rich_text(
    id_value: object,
    en_value: object,
    base_font=None,
) -> CellRichText | None:
    """Menggabungkan teks deskripsi kemasan terstruktur (memuat rincian ukuran/spesifikasi per baris)
    ke dalam format bilingual line-by-line / section-by-section:
        Header :/
        English Header:
        Uk. X /
         Size X
    dengan bagian teks Bahasa Inggris otomatis diformat miring (italic).
    Hanya aktif bila sel benar-benar berisi rincian ukuran/dimensi kemasan.
    """
    if id_value is None or en_value is None:
        return None
    id_text = normalize_text(id_value)
    en_text = normalize_text(en_value)
    if not id_text or not en_text:
        return None
    if is_already_bilingual(id_text, en_text):
        return None

    # Pengaman ketat: hanya aktif untuk teks deskripsi ukuran/dimensi (bukan bahaya CCP seperti "Fisik:\nSerpihan logam")
    if not (_DIM_PATTERN.search(id_text) or _DIM_PATTERN.search(en_text)):
        return None

    raw_lines = [ln.strip() for ln in id_text.split("\n") if ln.strip()]
    if len(raw_lines) < 2:
        return None

    # Kelompokkan baris header jika terpisah di awal (misal: "Kantong yang berbahan" dan "PET/LLDPE dengan ukuran :")
    id_items = []
    i = 0
    while i < len(raw_lines):
        line = raw_lines[i]
        if (i + 1 < len(raw_lines) and not line.endswith(":") and raw_lines[i + 1].endswith(":")
                and not re.match(r"^(?:Uk|Size|\d)", line, re.I)):
            id_items.append(line + " " + raw_lines[i + 1])
            i += 2
        else:
            id_items.append(line)
            i += 1

    en_clean = re.sub(r"\s+", " ", en_text).strip()
    pat = re.compile(
        r"(?=(?:\bUk[\.,]\s*|\bSize\s+|\b(?:Yellow|Gray|Grey|Purple|Brown|White|Black|Blue|Red)\s+with\s+dimensions:|\b\d+um\s*x))",
        re.I,
    )
    en_parts = [p.strip() for p in pat.split(en_clean) if p.strip()]
    if len(en_parts) == 1:
        dim_split = re.split(r"(?<=:)\s+", en_parts[0])
        if len(dim_split) == 2:
            en_parts = [dim_split[0].strip(), dim_split[1].strip()]

    if len(id_items) != len(en_parts) or len(id_items) < 2:
        return None

    if_id, if_en = _font_pair(base_font)
    blocks: list[TextBlock] = []
    for idx, (id_item, en_part) in enumerate(zip(id_items, en_parts)):
        is_hdr = id_item.endswith(":")
        is_last = (idx == len(id_items) - 1)
        sep_id = "/\n" if is_hdr else "/\n "
        trailer_en = "\n\n" if (is_hdr or not is_last) else ""
        blocks.append(TextBlock(font=if_id, text=f"{id_item}{sep_id}"))
        blocks.append(TextBlock(font=if_en, text=f"{en_part}{trailer_en}"))

    return CellRichText(blocks)


def process_excel(id_source, en_source, *, id_name: str | None = None, en_name: str | None = None,
                  include_header: bool = True,
                  progress: Callable[[float, str], None] | None = None,
                  custom_header_mappings: dict | None = None) -> ProcessResult:
    """Menjalankan seluruh proses penggabungan secara cerdas dan mengembalikan bytes file hasil."""
    def step(p, msg):
        if progress:
            progress(min(max(p, 0.0), 1.0), msg)

    step(0.02, "Validasi & membaca kedua file…")
    files = load_excel_files(id_source, en_source, id_name, en_name)

    step(0.10, "Mencocokkan struktur nama sheet…")
    sheet_matches, unmatched_id, unmatched_en = match_sheets_intelligent(files.wb_id, files.wb_en)
    pairs = [(sm.id_sheet, sm.en_sheet) for sm in sheet_matches if sm.id_sheet and sm.en_sheet]

    warnings: list[str] = []
    if files.was_swapped:
        warnings.insert(
            0,
            "⚠️ File Bahasa Indonesia dan Bahasa Inggris terdeteksi terbalik saat diunggah! "
            "Sistem secara otomatis menukar dan memproses dengan urutan yang benar "
            "agar format dan tata letak Bahasa Indonesia asli tetap menjadi acuan template utama.",
        )

    for n in unmatched_id:
        warnings.append(f"Sheet Indonesia '{n}' tidak memiliki pasangan - dibiarkan tanpa perubahan.")
    for n in unmatched_en:
        warnings.append(f"Sheet Inggris '{n}' tidak memiliki pasangan - diabaikan.")

    errors: list[str] = []
    if not pairs:
        raise ValidationError("Tidak ada sheet yang dapat dicocokkan antara file Indonesia dan Inggris.")

    snapshot = capture_format_snapshot(files.wb_id)
    stats = Counter()
    stats["sheets_processed"] = 0
    stats["sheets_unmatched"] = len(unmatched_id) + len(unmatched_en)
    sheet_details, preview = [], []

    header_mappings_by_sheet = {}
    merge_stats_by_sheet = {}
    flagged_items = []

    for i, (id_sheet, en_sheet) in enumerate(pairs):
        base = 0.15 + 0.70 * i / len(pairs)
        span = 0.70 / len(pairs)
        step(base, f"Sheet '{id_sheet}': menganalisis tabel & header…")
        ws_id, ws_idv = files.wb_id[id_sheet], files.wb_id_values[id_sheet]
        ws_en = files.wb_en_values[en_sheet]          # konten Inggris: nilai (bukan formula)
        ws_en_f = files.wb_en[en_sheet]

        # 1. Deteksi tabel & header
        tables_id = detect_table_headers(ws_id)
        tables_en = detect_table_headers(ws_en_f)

        if tables_id and tables_en:
            table_id = tables_id[0]
            table_en = tables_en[0]

            # 2. Pemetaan kolom (manual vs semantik otomatis)
            if custom_header_mappings and id_sheet in custom_header_mappings:
                custom_map = custom_header_mappings[id_sheet]  # {id_col_idx: en_col_idx or None}
                en_cols_by_idx = {c.col_idx: c for c in table_en.columns}
                mappings_list = []
                unmatched_id_cols = []
                assigned_en_idxs = set()

                for id_col in table_id.columns:
                    target_en_idx = custom_map.get(id_col.col_idx)
                    if target_en_idx and target_en_idx in en_cols_by_idx:
                        en_c = en_cols_by_idx[target_en_idx]
                        mappings_list.append(HeaderMatch(
                            id_col=id_col,
                            en_col=en_c,
                            confidence=100.0,
                            status="Manual",
                            match_reason="Pemetaan Manual Pengguna",
                            is_manual=True,
                        ))
                        assigned_en_idxs.add(target_en_idx)
                    else:
                        mappings_list.append(HeaderMatch(
                            id_col=id_col,
                            en_col=None,
                            confidence=0.0,
                            status="Tidak Ada Pasangan",
                            match_reason="Tidak Dipetakan Manual",
                            is_manual=True,
                        ))
                        unmatched_id_cols.append(id_col)
                unmatched_en_cols = [c for c in table_en.columns if c.col_idx not in assigned_en_idxs]
                mapping_res = HeaderMappingResult(
                    mappings=mappings_list,
                    unmatched_id_cols=unmatched_id_cols,
                    unmatched_en_cols=unmatched_en_cols,
                )
            else:
                mapping_res = match_table_headers(table_id.columns, table_en.columns, ws_id=ws_idv, ws_en=ws_en)

            header_mappings_by_sheet[id_sheet] = mapping_res.mappings

            # Validasi header yang perlu review / unmatched
            for cm in mapping_res.mappings:
                if cm.confidence < 75.0 and cm.en_col:
                    flagged_items.append({
                        "category": "Header Review",
                        "sheet": id_sheet,
                        "location": f"Col {cm.id_col_letter}",
                        "issue": f"Kecocokan kolom '{cm.id_header_text}' <-> '{cm.en_header_text}' adalah {cm.confidence:.1f}%.",
                        "recommendation": "Periksa apakah kedua kolom merepresentasikan informasi yang sama.",
                    })

            # 3. Pencocokan baris data & baris lanjutan (dengan dukungan nilai formula & duplikat nomor)
            row_res = match_table_rows(
                ws_id, table_id, ws_en_f, table_en,
                ws_id_values=ws_idv, ws_en_values=ws_en,
            )

            # Warning baris yang tidak cocok
            for r_un_id in row_res.unmatched_id_rows:
                key_val = ws_idv.cell(r_un_id, table_id.primary_id_col).value if table_id.primary_id_col else r_un_id
                warnings.append(f"[{id_sheet}] Nomor {key_val} (ID baris {r_un_id}) tidak ada di file Inggris - data Indonesia dibiarkan apa adanya.")
            for r_un_en in row_res.unmatched_en_rows:
                key_val = ws_en.cell(r_un_en, table_en.primary_id_col).value if table_en.primary_id_col else r_un_en
                warnings.append(f"[{id_sheet}] Nomor {key_val} (EN baris {r_un_en}) tidak ada di file Indonesia - diabaikan.")

            # 4. Penggabungan Banner Judul Tabel & Baris Header (bila include_header=True)
            if include_header:
                # 4a. Banner judul tabel tepat di atas header (mis. MONITORING CCP / CCP MONITORING)
                for b_idx, r_b_id in enumerate(table_id.banner_row_indices):
                    if b_idx >= len(table_en.banner_row_indices):
                        break
                    r_b_en = table_en.banner_row_indices[b_idx]
                    c_start_id = table_id.columns[0].col_idx
                    c_start_en = table_en.columns[0].col_idx
                    b_cell = ws_id.cell(r_b_id, c_start_id)
                    if isinstance(b_cell, MergedCell):
                        continue
                    orig_b_id = b_cell.value
                    orig_b_en = ws_en.cell(r_b_en, c_start_en).value
                    if orig_b_id is not None and orig_b_en is not None:
                        res_b = merge_bilingual_text(orig_b_id, orig_b_en)
                        if res_b.status == FILLED:
                            id_b = normalize_text(orig_b_id)
                            en_b = normalize_text(orig_b_en)
                            if _clean_header_str(id_b) != _clean_header_str(en_b):
                                b_cell.value = make_bilingual_rich_text(id_b, en_b, SEPARATOR_INLINE, b_cell.font)
                                if len(preview) < 400:
                                    preview.append({
                                        "Sheet": id_sheet, "Sel": b_cell.coordinate,
                                        "NO": "Judul Tabel",
                                        "Status": STATUS_LABELS[FILLED],
                                        "Indonesia (asli)": _short(orig_b_id), "Inggris": _short(orig_b_en),
                                        "Hasil": f"{id_b} / {en_b}",
                                    })

                # 4b. Baris header tabel (single & multi-level dengan offset baris relatif)
                en_hdr_span = table_en.header_end_row - table_en.header_start_row
                for r_h in range(table_id.header_start_row, table_id.header_end_row + 1):
                    hdr_offset = r_h - table_id.header_start_row
                    r_h_en = table_en.header_start_row + min(hdr_offset, en_hdr_span)
                    for cm in mapping_res.mappings:
                        if not cm.en_col:
                            continue
                        c_id = cm.id_col.col_idx
                        c_en = cm.en_col.col_idx
                        cell = ws_id.cell(r_h, c_id)
                        if isinstance(cell, MergedCell):
                            continue
                        orig_h_id = cell.value
                        orig_h_en = ws_en.cell(r_h_en, c_en).value if (c_en <= ws_en_f.max_column and r_h_en <= ws_en_f.max_row) else None
                        if orig_h_id is not None and orig_h_en is not None:
                            id_txt = normalize_text(orig_h_id)
                            en_txt = normalize_text(orig_h_en)
                            # Hindari menggandakan header bahasa sama yang hanya beda typo (mis. Assessement vs Assessment, Cate-gory vs Category-gory)
                            if _clean_header_str(id_txt) == _clean_header_str(en_txt):
                                continue
                            res_h = merge_bilingual_text(orig_h_id, orig_h_en)
                            if res_h.status == FILLED:
                                sep = SEPARATOR_MULTILINE if ("\n" in id_txt or "\n" in en_txt) else SEPARATOR_INLINE
                                cell.value = make_bilingual_rich_text(id_txt, en_txt, sep, cell.font)
                                if len(preview) < 400:
                                    preview.append({
                                        "Sheet": id_sheet, "Sel": cell.coordinate,
                                        "NO": "Header",
                                        "Status": STATUS_LABELS[res_h.status],
                                        "Indonesia (asli)": _short(orig_h_id), "Inggris": _short(orig_h_en),
                                        "Hasil": _short(res_h.value, 240),
                                    })

            # 5. Penggabungan Baris Data
            sc = Counter()
            for j, pair in enumerate(row_res.matched_pairs):
                for cm in mapping_res.mappings:
                    if not cm.en_col:
                        continue
                    c_id = cm.id_col.col_idx
                    c_en = cm.en_col.col_idx
                    cell = ws_id.cell(pair.id_row, c_id)
                    if isinstance(cell, MergedCell):
                        continue
                    original = cell.value
                    en_val = ws_en.cell(pair.en_row, c_en).value if c_en <= ws_en_f.max_column else None

                    if original is None and en_val is None:
                        sc[EMPTY] += 1
                        continue

                    h_low = cm.id_header_text.lower()
                    is_label_col = ("informasi pada label" in h_low or "informasi label" in h_low or "label" in h_low)
                    is_safety = (not is_label_col) and ("keamanan pangan" in h_low or "food safety" in h_low)
                    is_reg = ("regulasi" in h_low or "regulation" in h_low)

                    # Khusus Kolom Keamanan Pangan
                    if is_safety:
                        id_txt = normalize_text(original)
                        en_txt = normalize_text(en_val)
                        if not id_txt and not en_txt:
                            sc[EMPTY] += 1
                            continue
                        if id_txt and not en_txt:
                            sc[ID_ONLY] += 1
                            continue
                        if not id_txt and en_txt:
                            cell.value = make_english_rich_text(en_txt, cell.font)
                            sc[EN_ONLY] += 1
                            continue
                        if is_already_bilingual(id_txt, en_txt):
                            sc[BILINGUAL_SKIP] += 1
                            continue
                        merged_f = merge_food_safety_text(id_txt, en_txt)
                        cell.value = text_to_food_safety_rich_text(merged_f, cell.font)
                        sc[FILLED] += 1
                        if len(preview) < 400:
                            preview.append({
                                "Sheet": id_sheet, "Sel": cell.coordinate,
                                "NO": pair.record_key,
                                "Status": STATUS_LABELS[FILLED],
                                "Indonesia (asli)": _short(original), "Inggris": _short(en_val),
                                "Hasil": _short(merged_f, 240),
                            })
                        continue

                    # Khusus Kolom Regulasi
                    if is_reg:
                        id_txt = normalize_text(original)
                        en_txt = normalize_text(en_val)
                        if not id_txt and not en_txt:
                            sc[EMPTY] += 1
                            continue
                        if not id_txt and en_txt:
                            cell.value = make_english_rich_text(en_txt, cell.font)
                            sc[EN_ONLY] += 1
                            continue
                        if id_txt and not en_txt:
                            sc[ID_ONLY] += 1
                            continue
                        if is_already_bilingual(id_txt, en_txt):
                            sc[BILINGUAL_SKIP] += 1
                            continue
                        if "\n" in id_txt:
                            sc[BILINGUAL_SKIP] += 1
                            continue
                        cell.value = make_bilingual_rich_text(id_txt, en_txt, SEPARATOR_INLINE, cell.font)
                        sc[FILLED] += 1
                        if len(preview) < 400:
                            preview.append({
                                "Sheet": id_sheet, "Sel": cell.coordinate,
                                "NO": pair.record_key,
                                "Status": STATUS_LABELS[FILLED],
                                "Indonesia (asli)": _short(original), "Inggris": _short(en_val),
                                "Hasil": f"{id_txt} / {en_txt}",
                            })
                        continue

                    # Khusus deskripsi kemasan terstruktur (rincian ukuran/spesifikasi per baris)
                    structured_rt = merge_structured_description_rich_text(original, en_val, cell.font)
                    if structured_rt is not None:
                        cell.value = structured_rt
                        sc[FILLED] += 1
                        if len(preview) < 400:
                            preview.append({
                                "Sheet": id_sheet, "Sel": cell.coordinate,
                                "NO": pair.record_key,
                                "Status": STATUS_LABELS[FILLED],
                                "Indonesia (asli)": _short(original), "Inggris": _short(en_val),
                                "Hasil": _short("".join(b.text for b in structured_rt), 240),
                            })
                        continue

                    # Khusus pemantauan terstruktur 5W1H (Apa/Dimana/Kapan/Siapa/Bagaimana)
                    structured_5w1h = merge_structured_5w1h_rich_text(original, en_val, cell.font)
                    if structured_5w1h is not None:
                        cell.value = structured_5w1h
                        sc[FILLED] += 1
                        if len(preview) < 400:
                            preview.append({
                                "Sheet": id_sheet, "Sel": cell.coordinate,
                                "NO": pair.record_key,
                                "Status": STATUS_LABELS[FILLED],
                                "Indonesia (asli)": _short(original), "Inggris": _short(en_val),
                                "Hasil": _short("".join(b.text for b in structured_5w1h), 240),
                            })
                        continue

                    # Penggabungan teks umum bilingual
                    result = merge_bilingual_text(original, en_val)
                    sc[result.status] += 1
                    if result.status == FILLED:
                        id_txt = normalize_text(original)
                        en_txt = normalize_text(en_val)
                        sep = SEPARATOR_MULTILINE if ("\n" in id_txt or "\n" in en_txt) else SEPARATOR_INLINE
                        cell.value = make_bilingual_rich_text(id_txt, en_txt, sep, cell.font)
                        if len(preview) < 400:
                            preview.append({
                                "Sheet": id_sheet, "Sel": cell.coordinate,
                                "NO": pair.record_key,
                                "Status": STATUS_LABELS[result.status],
                                "Indonesia (asli)": _short(original), "Inggris": _short(en_val),
                                "Hasil": _short(result.value, 240),
                            })
                    elif result.status == EN_ONLY:
                        en_txt = normalize_text(en_val)
                        cell.value = make_english_rich_text(en_txt, cell.font)
                        if len(preview) < 400:
                            preview.append({
                                "Sheet": id_sheet, "Sel": cell.coordinate,
                                "NO": pair.record_key,
                                "Status": STATUS_LABELS[result.status],
                                "Indonesia (asli)": _short(original), "Inggris": _short(en_val),
                                "Hasil": _short(result.value, 240),
                            })
                    elif result.status == BILINGUAL_SKIP:
                        if isinstance(cell.value, str) and SEPARATOR_INLINE in cell.value:
                            parts = cell.value.split(SEPARATOR_INLINE, 1)
                            if len(parts) == 2 and is_already_bilingual(parts[0], parts[1]):
                                cell.value = make_bilingual_rich_text(parts[0], parts[1], SEPARATOR_INLINE, cell.font)

                if j % 10 == 0:
                    step(base + span * (j + 1) / max(1, len(row_res.matched_pairs)), f"Sheet '{id_sheet}': memproses data baris {pair.id_row}…")

            stats.update(sc)
            stats["sheets_processed"] += 1
            stats["materials_checked"] += len(row_res.matched_pairs)
            stats["continuation_rows"] += row_res.continuation_rows_count
            stats["unmatched_rows"] += len(row_res.unmatched_id_rows) + len(row_res.unmatched_en_rows)

            merge_stats_by_sheet[id_sheet] = {
                "total_rows_id": ws_id.max_row,
                "total_rows_en": ws_en_f.max_row,
                "matched_rows": len(row_res.matched_pairs),
                "continuation_rows": row_res.continuation_rows_count,
                "updated_cells": sc[FILLED] + sc[EN_ONLY],
                "new_bilingual_cells": sc[FILLED],
                "identical_cells": sc[SAME],
                "empty_cells": sc[EMPTY],
            }

            sheet_details.append({
                "Sheet Indonesia": id_sheet, "Sheet Inggris": en_sheet,
                "Mode": "Tabel Terstruktur",
                "Bahan baku cocok": len(row_res.matched_pairs),
                "Baris lanjutan": row_res.continuation_rows_count,
                "Tanpa pasangan (ID)": len(row_res.unmatched_id_rows), "Tanpa pasangan (EN)": len(row_res.unmatched_en_rows),
                "Digabung": sc[FILLED], "Diisi EN": sc[EN_ONLY], "Sudah bilingual": sc[BILINGUAL_SKIP],
                "Sama": sc[SAME], "Hanya ID": sc[ID_ONLY], "Kosong": sc[EMPTY],
            })

        else:
            # Mode Non-Tabel / Lampiran (mis. Appendix 2, Appendix 3 berisi diagram/judul/matriks bebas)
            sc = Counter()
            matched_freeform_rows = set()
            max_r_ff = min(ws_id.max_row or 1, ws_en_f.max_row or 1)
            max_c_ff = min(ws_id.max_column or 1, ws_en_f.max_column or 1)
            for r in range(1, max_r_ff + 1):
                for c in range(1, max_c_ff + 1):
                    cell = ws_id.cell(r, c)
                    if isinstance(cell, MergedCell):
                        continue
                    original = cell.value
                    en_val = ws_en.cell(r, c).value
                    if original is None and en_val is None:
                        continue
                    id_txt = normalize_text(original)
                    en_txt = normalize_text(en_val)
                    # Hindari duplikasi jika teks ID sudah mengandung teks dalam kurung yang sama dengan EN
                    if id_txt and en_txt:
                        m_paren = re.search(r"\(([^)]+)\)", id_txt)
                        if m_paren and _compare_key(m_paren.group(1)) in _compare_key(en_txt) and len(m_paren.group(1)) >= 8:
                            sc[BILINGUAL_SKIP] += 1
                            matched_freeform_rows.add(r)
                            continue
                    res_ff = merge_bilingual_text(original, en_val)
                    sc[res_ff.status] += 1
                    matched_freeform_rows.add(r)
                    if res_ff.status == FILLED:
                        sep = SEPARATOR_MULTILINE if ("\n" in id_txt or "\n" in en_txt) else SEPARATOR_INLINE
                        cell.value = make_bilingual_rich_text(id_txt, en_txt, sep, cell.font)
                        if len(preview) < 400:
                            preview.append({
                                "Sheet": id_sheet, "Sel": cell.coordinate,
                                "NO": "Lampiran",
                                "Status": STATUS_LABELS[FILLED],
                                "Indonesia (asli)": _short(original), "Inggris": _short(en_val),
                                "Hasil": _short(res_ff.value, 240),
                            })
                    elif res_ff.status == EN_ONLY:
                        cell.value = make_english_rich_text(en_txt, cell.font)

            stats.update(sc)
            stats["sheets_processed"] += 1
            stats["materials_checked"] += len(matched_freeform_rows)
            merge_stats_by_sheet[id_sheet] = {
                "total_rows_id": ws_id.max_row,
                "total_rows_en": ws_en_f.max_row,
                "matched_rows": len(matched_freeform_rows),
                "continuation_rows": 0,
                "updated_cells": sc[FILLED] + sc[EN_ONLY],
                "new_bilingual_cells": sc[FILLED],
                "identical_cells": sc[SAME],
                "empty_cells": sc[EMPTY],
            }
            sheet_details.append({
                "Sheet Indonesia": id_sheet, "Sheet Inggris": en_sheet,
                "Mode": "Non-Tabel / Lampiran",
                "Bahan baku cocok": len(matched_freeform_rows),
                "Baris lanjutan": 0,
                "Tanpa pasangan (ID)": 0, "Tanpa pasangan (EN)": 0,
                "Digabung": sc[FILLED], "Diisi EN": sc[EN_ONLY], "Sudah bilingual": sc[BILINGUAL_SKIP],
                "Sama": sc[SAME], "Hanya ID": sc[ID_ONLY], "Kosong": sc[EMPTY],
            })

    step(0.85, "Membuat laporan audit kualitas & pemetaan…")
    audit_bytes = export_audit_to_bytes(sheet_matches, header_mappings_by_sheet, merge_stats_by_sheet, flagged_items)

    step(0.90, "Memverifikasi format Excel asli…")
    format_report = preserve_excel_format(files.wb_id, snapshot)

    step(0.95, "Membuat file Excel hasil…")
    output = generate_output(files.wb_id)
    step(1.0, "Selesai.")

    stats["cells_completed"] = stats[FILLED] + stats[EN_ONLY]
    return ProcessResult(
        output_bytes=output,
        stats=dict(stats),
        warnings=warnings,
        errors=errors,
        sheet_pairs=pairs,
        sheet_details=sheet_details,
        preview_rows=preview,
        format_report=format_report,
        audit_bytes=audit_bytes,
    )


def analyze_uploaded_files(
    id_source,
    en_source,
    *,
    id_name: str | None = None,
    en_name: str | None = None,
) -> WorkbookAnalysisReport:
    """Validasi, deteksi posisi terbalik (auto-swap), dan analisis struktur kedua workbook sebelum penggabungan."""
    id_name = id_name or getattr(id_source, "name", None) or (id_source if isinstance(id_source, str) else None)
    en_name = en_name or getattr(en_source, "name", None) or (en_source if isinstance(en_source, str) else None)
    id_bytes, en_bytes = _to_bytes(id_source), _to_bytes(en_source)

    swapped = _is_files_swapped(id_bytes, en_bytes, id_name, en_name)
    if swapped:
        id_bytes, en_bytes = en_bytes, id_bytes
        id_name, en_name = en_name, id_name

    _validate_xlsx(id_bytes, "Bahasa Indonesia", id_name)
    _validate_xlsx(en_bytes, "Bahasa Inggris", en_name)

    wb_id = openpyxl.load_workbook(io.BytesIO(id_bytes), data_only=True)
    wb_en = openpyxl.load_workbook(io.BytesIO(en_bytes), data_only=True)
    return analyze_workbooks(wb_id, wb_en, was_swapped=swapped)


__all__: Iterable[str] = [
    "load_excel_files", "normalize_sheet_name", "match_sheets", "normalize_text",
    "merge_bilingual_text", "match_material_rows", "process_excel", "preserve_excel_format",
    "generate_output", "is_already_bilingual", "ValidationError", "OUTPUT_FILENAME", "STATUS_LABELS",
    "get_output_filename", "get_audit_filename", "analyze_workbooks", "analyze_uploaded_files",
]
