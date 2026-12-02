"""
Modul Intelligent Header Detector.
Mendeteksi baris header secara otomatis, termasuk:
- Header 1 baris
- Header multi-level / bertingkat (parent header + subheader)
- Header dengan merged cells horizontal dan vertikal (mis. B9:B10 dengan subheader P10)
- Baris banner judul tabel tepat di atas header (mis. MONITORING CCP, MONITORING OPRP)
- Rekonstruksi konteks gabungan (composite header context) tanpa mengubah file asli.
"""

from dataclasses import dataclass, field
from typing import List, Optional, Tuple, Dict, Any
import openpyxl
from openpyxl.worksheet.worksheet import Worksheet
import re
from config.header_dictionary import HEADER_CANONICAL_DICT

# Kumpulkan seluruh frasa header yang dikenal dari kamus
_KNOWN_HEADER_PHRASES = set()
for _canon, _lang_dict in HEADER_CANONICAL_DICT.items():
    for _lang, _syns in _lang_dict.items():
        for _s in _syns:
            _KNOWN_HEADER_PHRASES.add(_s.lower().strip())


@dataclass
class ColumnHeader:
    col_idx: int                       # 1-based column index
    col_letter: str                    # e.g. "A", "B", "C"
    raw_text: str                      # Teks asli di baris subheader/header terbawah
    parent_text: str = ""              # Teks grup/parent (jika multi-level)
    composite_text: str = ""           # Gabungan konteks: "Parent > Child" atau "Parent (Sub)"
    start_row: int = 1
    end_row: int = 1
    is_primary_id: bool = False        # Menandakan kolom identifikasi/nomor (NO, CCP, OPRP)

    @property
    def text(self) -> str:
        return self.composite_text or self.raw_text

    @property
    def sub_text(self) -> str:
        return self.raw_text


@dataclass
class DetectedTable:
    sheet_name: str
    header_start_row: int
    header_end_row: int
    data_start_row: int
    data_end_row: int
    columns: List[ColumnHeader] = field(default_factory=list)
    primary_id_col: Optional[int] = None
    title_banner: str = ""             # Judul dokumen/tabel di atas header jika ada (misal: "MONITORING CCP")
    banner_row_indices: List[int] = field(default_factory=list)  # Indeks baris banner langsung di atas tabel


def _normalize_cell_val(val: Any) -> str:
    if val is None:
        return ""
    text = str(val).replace("\r\n", "\n").replace("\r", "\n").replace("\u00a0", " ")
    lines = [ln.strip() for ln in text.split("\n")]
    return "\n".join(lines).strip()


def _get_merged_cell_value(ws: Worksheet, row: int, col: int) -> Tuple[Any, Optional[Any]]:
    """Mengembalikan (cell_value, merge_range) jika sel berada dalam area merged."""
    for mr in ws.merged_cells.ranges:
        if mr.min_row <= row <= mr.max_row and mr.min_col <= col <= mr.max_col:
            top_val = ws.cell(mr.min_row, mr.min_col).value
            return top_val, mr
    return ws.cell(row, col).value, None


def _score_row_header(ws: Worksheet, r: int, max_c: int) -> Tuple[float, int]:
    """Menghitung skor kecocokan baris dengan kamus header."""
    matches = 0.0
    non_empty = 0
    for c in range(1, max_c + 1):
        val = ws.cell(r, c).value
        if val is None:
            continue
        s = str(val).strip().lower()
        if not s:
            continue
        non_empty += 1
        s_clean = re.sub(r"[\W_]+", " ", s).strip()
        # Kecocokan langsung dengan kamus frasa header
        if s in _KNOWN_HEADER_PHRASES or s_clean in _KNOWN_HEADER_PHRASES:
            matches += 1.0
        elif any(phrase in s or phrase in s_clean for phrase in _KNOWN_HEADER_PHRASES if len(phrase) >= 4):
            matches += 0.5
        elif len(s_clean) > 0 and len(s_clean) <= 30:
            matches += 0.1
        elif len(s) > 80:
            matches -= 0.5
    return matches, non_empty


def detect_table_headers(ws: Worksheet, max_scan_row: int = 40) -> List[DetectedTable]:
    """Menganalisis worksheet dan menemukan tabel-tabel berserta struktur headernya."""
    max_r = min(ws.max_row or 1, max_scan_row)
    max_c = min(ws.max_column or 1, 60)

    # 1. Identifikasi baris banner (sel yang di-merge horizontal lebar >= 4 kolom dengan <= 2 sel terisi)
    banner_rows = set()
    for mr in ws.merged_cells.ranges:
        if (mr.max_col - mr.min_col + 1) >= 4 and mr.min_row <= max_r:
            for r in range(mr.min_row, min(mr.max_row + 1, max_r + 1)):
                non_empty = sum(1 for c in range(1, max_c + 1) if ws.cell(r, c).value is not None)
                if non_empty <= 2:
                    banner_rows.add(r)

    # 2. Skor setiap baris kandidat header
    row_stats = {}
    for r in range(1, max_r + 1):
        if r in banner_rows:
            continue
        m, ne = _score_row_header(ws, r, max_c)
        if ne >= 2 and m >= 1.0:
            ratio = m / ne if ne else 0
            # Pembobotan: kecocokan kamus tinggi + rasio tinggi
            score = (m * 2.0) + (ratio * 10.0) + (ne ** 0.5)
            row_stats[r] = (score, m, ne, ratio)

    if not row_stats:
        for r in range(1, min(max_r + 1, 20)):
            if r in banner_rows:
                continue
            ne = sum(1 for c in range(1, max_c + 1) if ws.cell(r, c).value is not None)
            if ne >= 2:
                row_stats[r] = (ne, 1, ne, 0.5)

    if not row_stats:
        return []

    # Ambil baris dengan skor tertinggi sebagai kandidat header utama
    best_row = max(row_stats.keys(), key=lambda r: row_stats[r][0])

    # 3. Tentukan header_start_row dan header_end_row (multi-level header)
    header_start_row = best_row
    header_end_row = best_row

    # 3a. Cek vertical merges yang dimulai di best_row (mis. B9:B10, C9:C10 ... O9:O10 di RM)
    vmerge_max_rows = [
        mr.max_row for mr in ws.merged_cells.ranges
        if mr.min_row == best_row and mr.max_row > best_row and (mr.max_row - mr.min_row) <= 2
    ]
    if len(vmerge_max_rows) >= 2:
        # Mayoritas kolom header di-merge vertikal ke bawah (mis. baris 9-10)
        header_end_row = max(header_end_row, max(vmerge_max_rows))

    # 3b. Cek baris berikutnya apakah subheader (mis. Verification Planning baris 7-8, Analisa Bahaya baris 10-11)
    if header_end_row == best_row and best_row + 1 <= max_r and (best_row + 1) in row_stats:
        next_stats = row_stats[best_row + 1]
        has_long_data = any(
            len(str(ws.cell(best_row + 1, c).value or "").strip()) > 50
            for c in range(1, max_c + 1)
        )
        if not has_long_data and (next_stats[1] >= 2.0 or next_stats[3] >= 0.4):
            header_end_row = best_row + 1

    # 3c. Cek baris sebelumnya apakah parent header grup (mis. Analisa Bahaya baris 10 di atas baris 11)
    if best_row - 1 >= 1 and (best_row - 1) in row_stats:
        prev_stats = row_stats[best_row - 1]
        has_vmerge_prev = any(
            mr.min_row <= best_row - 1 and mr.max_row >= best_row
            for mr in ws.merged_cells.ranges
        )
        has_hmerge_prev = any(
            mr.min_row == best_row - 1 and (mr.max_col - mr.min_col) >= 1
            for mr in ws.merged_cells.ranges
        )
        if (has_vmerge_prev or has_hmerge_prev) and prev_stats[1] >= 2.0:
            header_start_row = best_row - 1

    # 4. Ekstraksi batas kolom tabel aktif
    min_col = 999
    max_active_col = 1
    for r in range(header_start_row, header_end_row + 1):
        for c in range(1, max_c + 1):
            val, _ = _get_merged_cell_value(ws, r, c)
            if val is not None and str(val).strip():
                if c < min_col:
                    min_col = c
                if c > max_active_col:
                    max_active_col = c

    if min_col > max_active_col:
        min_col = 1
        max_active_col = max_c

    # Filter kolom sampah/indeks di sebelah kiri kolom NO (mis. A9="1" di samping B9="NO" tanpa data di kolom A)
    if min_col < max_active_col:
        first_val, _ = _get_merged_cell_value(ws, header_start_row, min_col)
        next_val, _ = _get_merged_cell_value(ws, header_start_row, min_col + 1)
        first_str = _normalize_cell_val(first_val)
        next_clean = re.sub(r"[\W_]+", "", _normalize_cell_val(next_val).lower())
        if re.fullmatch(r"\d+", first_str) and next_clean in ("no", "nomor", "number", "id"):
            # Cek apakah kolom min_col kosong di baris data
            has_below = any(
                ws.cell(r, min_col).value not in (None, "")
                for r in range(header_end_row + 1, min(header_end_row + 15, (ws.max_row or 1) + 1))
            )
            if not has_below:
                min_col += 1

    # Deteksi banner judul tepat di atas tabel (mis. Row 2 "MONITORING CCP" di atas Row 3 header)
    title_banner = ""
    banner_row_indices: List[int] = []
    # Hanya cek baris banner yang tepat berada 1 baris di atas header_start_row dan span selebar tabel
    if header_start_row > 1 and (header_start_row - 1) in banner_rows:
        r_b = header_start_row - 1
        for mr in ws.merged_cells.ranges:
            if mr.min_row == r_b and mr.min_col >= min_col and mr.max_col <= max_active_col and (mr.max_col - mr.min_col + 1) >= 4:
                val = ws.cell(mr.min_row, mr.min_col).value
                if val is not None and str(val).strip():
                    title_banner = _normalize_cell_val(val)
                    banner_row_indices.append(r_b)
                    break

    if not title_banner:
        for r in range(1, header_start_row):
            for c in range(min_col, max_active_col + 1):
                v = ws.cell(r, c).value
                if v is not None and str(v).strip():
                    title_banner = _normalize_cell_val(v)
                    break
            if title_banner:
                break

    # 5. Bangun daftar ColumnHeader
    columns: List[ColumnHeader] = []
    primary_id_col = None

    for c in range(min_col, max_active_col + 1):
        col_letter = openpyxl.utils.get_column_letter(c)
        parent_text = ""
        raw_text = ""

        if header_start_row == header_end_row:
            val, _ = _get_merged_cell_value(ws, header_start_row, c)
            raw_text = _normalize_cell_val(val)
        else:
            top_val, _ = _get_merged_cell_value(ws, header_start_row, c)
            bot_val, _ = _get_merged_cell_value(ws, header_end_row, c)

            top_txt = _normalize_cell_val(top_val)
            bot_txt = _normalize_cell_val(bot_val)

            is_vertically_merged = any(
                mr.min_row <= header_start_row and mr.max_row >= header_end_row and mr.min_col <= c <= mr.max_col
                for mr in ws.merged_cells.ranges
            )

            if is_vertically_merged or not bot_txt:
                raw_text = top_txt or bot_txt
                parent_text = ""
            elif not top_txt:
                raw_text = bot_txt
                parent_text = ""
            elif top_txt == bot_txt:
                raw_text = top_txt
                parent_text = ""
            else:
                parent_text = top_txt
                raw_text = bot_txt

        # Bangun composite text
        if parent_text and raw_text and parent_text.lower() != raw_text.lower():
            if raw_text.startswith("(") and raw_text.endswith(")"):
                composite_text = f"{parent_text} {raw_text}"
            else:
                composite_text = f"{parent_text} > {raw_text}"
        else:
            composite_text = raw_text or parent_text

        # Identifikasi kolom primary id
        clean_name = re.sub(r"[\W_]+", " ", (raw_text or composite_text).lower()).strip()
        is_id = False
        if clean_name in ("no", "no.", "nomor", "number", "id", "ccp", "oprp"):
            is_id = True
            if primary_id_col is None:
                primary_id_col = c

        columns.append(ColumnHeader(
            col_idx=c,
            col_letter=col_letter,
            raw_text=raw_text,
            parent_text=parent_text,
            composite_text=composite_text,
            start_row=header_start_row,
            end_row=header_end_row,
            is_primary_id=is_id,
        ))

    data_start_row = header_end_row + 1
    data_end_row = ws.max_row or data_start_row
    while data_end_row >= data_start_row:
        if any(ws.cell(data_end_row, col.col_idx).value is not None for col in columns):
            break
        data_end_row -= 1
    data_end_row = max(data_start_row, data_end_row)

    table = DetectedTable(
        sheet_name=ws.title,
        header_start_row=header_start_row,
        header_end_row=header_end_row,
        data_start_row=data_start_row,
        data_end_row=data_end_row,
        columns=columns,
        primary_id_col=primary_id_col,
        title_banner=title_banner,
        banner_row_indices=banner_row_indices,
    )
    return [table]
