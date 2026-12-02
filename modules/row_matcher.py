"""
Modul Intelligent Row Matching & Penanganan Baris Lanjutan (Continuation Rows).
Mencocokkan baris data antara tabel Indonesia dan Inggris berdasarkan:
- Primary key / Kode identitas terindeks kemunculan (Nomor urut, CCP 1, OPRP 1, dll)
  termasuk dukungan nilai hasil formula (=B11+1) dan penomoran berulang antar seksi
- Deteksi otomatis baris judul seksi (section banner, mis. 'RM DAN PM' <-> 'RM AND PM')
- Pengelompokan baris lanjutan (continuation rows yang merupakan bagian dari satu data record)
- Fallback urutan baris data terstruktur bila tidak ada kolom identitas primer
"""

from collections import Counter
from dataclasses import dataclass, field
from typing import List, Optional, Tuple, Dict, Any
import re
from openpyxl.cell.cell import MergedCell
from openpyxl.worksheet.worksheet import Worksheet

from modules.header_detector import DetectedTable

_FORMULA_REF = re.compile(r"^=\s*\$?([A-Za-z]+)\$?(\d+)\s*(?:([+-])\s*(\d+(?:\.\d+)?))?\s*$", re.I)


@dataclass
class MatchedRowPair:
    id_row: int
    en_row: int
    record_key: str                   # e.g. "1", "CCP 1", "SECTION 1", "Row 4"
    is_continuation: bool = False      # True jika merupakan baris lanjutan dari record sebelumnya
    is_section_banner: bool = False    # True jika merupakan baris sub-judul/seksi di dalam tabel
    confidence: float = 100.0


@dataclass
class RowMatchingResult:
    matched_pairs: List[MatchedRowPair] = field(default_factory=list)
    unmatched_id_rows: List[int] = field(default_factory=list)
    unmatched_en_rows: List[int] = field(default_factory=list)
    continuation_rows_count: int = 0


def _evaluate_primary_keys(
    ws: Worksheet,
    ws_values: Optional[Worksheet],
    primary_col: int,
    start_row: int,
    end_row: int,
) -> Dict[int, Any]:
    """Mengevaluasi nilai kolom primary key (termasuk formula seperti =B11+1)."""
    ws_val = ws_values if ws_values is not None else ws
    evaluated: Dict[int, Any] = {}
    numeric_cache: Dict[int, float] = {}

    for r in range(start_row, end_row + 1):
        cell_f = ws.cell(r, primary_col)
        if isinstance(cell_f, MergedCell):
            continue
        raw_val = ws_val.cell(r, primary_col).value
        raw_f = cell_f.value

        # Jika nilai cache kosong namun ada formula sederhana =B11+1
        if raw_val is None and isinstance(raw_f, str) and raw_f.startswith("="):
            m = _FORMULA_REF.match(raw_f)
            if m:
                ref_row = int(m.group(2))
                if ref_row in numeric_cache:
                    delta = float(m.group(4)) if m.group(4) else 0.0
                    val = numeric_cache[ref_row] + delta if m.group(3) != "-" else numeric_cache[ref_row] - delta
                    raw_val = int(val) if float(val).is_integer() else val
        elif raw_val is None:
            raw_val = raw_f

        if raw_val is not None:
            evaluated[r] = raw_val
            if isinstance(raw_val, (int, float)) and not isinstance(raw_val, bool):
                numeric_cache[r] = float(raw_val)
            elif isinstance(raw_val, str) and re.fullmatch(r"\d+(?:\.\d+)?", raw_val.strip().rstrip(".")):
                numeric_cache[r] = float(raw_val.strip().rstrip("."))

    return evaluated


def _extract_key_from_cell(val: Any) -> Optional[str]:
    """Ekstraksi kode identitas/nomor dari nilai sel."""
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        return str(int(val)) if float(val).is_integer() else str(val)
    s = str(val).strip()
    if not s:
        return None
    # Abaikan formula mentah yang gagal dievaluasi
    if s.startswith("="):
        return None
    # Nomor angka: "1", "1.", "2.0"
    m_num = re.match(r"^(\d+(?:\.\d+)?)\.?$", s)
    if m_num:
        num_f = float(m_num.group(1))
        return str(int(num_f)) if num_f.is_integer() else m_num.group(1)
    # Format CCP / OPRP: "CCP 1 (Metal Detector)" -> "CCP 1"
    m_ccp = re.match(r"^(CCP\s*\d+|OPRP\s*\d+)", s, re.I)
    if m_ccp:
        return re.sub(r"\s+", " ", m_ccp.group(1).upper()).strip()
    return s


def _is_structured_id_key(key: Optional[str]) -> bool:
    """True jika key berbentuk nomor/kode identitas (angka, CCP N, OPRP N)."""
    if not key:
        return False
    if re.fullmatch(r"\d+(?:\.\d+)?", key):
        return True
    if re.fullmatch(r"(?:CCP|OPRP)\s*\d+", key, re.I):
        return True
    return False


def _is_section_banner_row(
    ws: Worksheet,
    r: int,
    table: DetectedTable,
    primary_col: int,
    key: Optional[str],
) -> bool:
    """Mendeteksi apakah baris r merupakan judul seksi di dalam tabel (mis. 'RM DAN PM', 'BOILING PRODUCT')."""
    if _is_structured_id_key(key):
        return False
    # Cek apakah ada horizontal merge lebar >= 3 kolom pada baris ini
    for mr in ws.merged_cells.ranges:
        if mr.min_row <= r <= mr.max_row and (mr.max_col - mr.min_col + 1) >= 3:
            non_empty = sum(1 for c in table.columns if ws.cell(r, c.col_idx).value not in (None, ""))
            if non_empty <= 2:
                return True
    # Atau teks non-nomor di primary_col sementara seluruh kolom lain pada baris ini kosong
    if key is not None:
        other_data = any(
            ws.cell(r, c.col_idx).value not in (None, "")
            for c in table.columns
            if c.col_idx != primary_col
        )
        if not other_data:
            return True
    return False


def _build_record_blocks(
    ws: Worksheet,
    ws_values: Optional[Worksheet],
    table: DetectedTable,
    primary_col: int,
) -> List[Tuple[Tuple[str, int], int, List[int], bool]]:
    """Mengelompokkan baris data menjadi daftar block:
    ((base_key, occurrence_idx), anchor_row, [continuation_rows], is_section_banner)
    """
    key_map = _evaluate_primary_keys(ws, ws_values, primary_col, table.data_start_row, table.data_end_row)
    blocks: List[Tuple[Tuple[str, int], int, List[int], bool]] = []
    seen_counts: Counter = Counter()
    section_count = 0

    current_key: Optional[Tuple[str, int]] = None
    current_anchor: Optional[int] = None
    current_conts: List[int] = []
    current_is_sec = False

    def flush():
        nonlocal current_key, current_anchor, current_conts, current_is_sec
        if current_anchor is not None and current_key is not None:
            blocks.append((current_key, current_anchor, current_conts, current_is_sec))
        current_key = None
        current_anchor = None
        current_conts = []
        current_is_sec = False

    for r in range(table.data_start_row, table.data_end_row + 1):
        has_data = any(ws.cell(r, c.col_idx).value not in (None, "") for c in table.columns)
        if not has_data:
            continue

        raw_key = _extract_key_from_cell(key_map.get(r))

        # 1. Cek apakah baris adalah section banner di tengah/awal tabel
        if _is_section_banner_row(ws, r, table, primary_col, raw_key):
            flush()
            section_count += 1
            blocks.append((("__SECTION__", section_count), r, [], True))
            continue

        # 2. Baris record baru (memiliki key identitas pada primary_col)
        if raw_key is not None:
            # Jika key sama persis dengan current_key yang bukan angka (mis. label berulang), anggap baru jika angka/kode
            flush()
            seen_counts[raw_key] += 1
            current_key = (raw_key, seen_counts[raw_key])
            current_anchor = r
            current_conts = []
            current_is_sec = False
        else:
            # 3. Baris lanjutan (continuation row) dari record aktif
            if current_anchor is not None:
                current_conts.append(r)
            else:
                # Baris data sebelum ada key pertama
                section_count += 1
                blocks.append((("__PRE__", section_count), r, [], False))

    flush()
    return blocks


def match_table_rows(
    ws_id: Worksheet,
    table_id: DetectedTable,
    ws_en: Worksheet,
    table_en: DetectedTable,
    ws_id_values: Optional[Worksheet] = None,
    ws_en_values: Optional[Worksheet] = None,
) -> RowMatchingResult:
    """Mencocokkan baris data antara tabel ID dan EN, termasuk penanganan baris lanjutan,
    penomoran berulang antar seksi, formula nomor urut, dan baris judul seksi."""
    result = RowMatchingResult()

    id_id_col = table_id.primary_id_col
    en_id_col = table_en.primary_id_col

    if id_id_col and en_id_col:
        id_blocks = _build_record_blocks(ws_id, ws_id_values, table_id, id_id_col)
        en_blocks = _build_record_blocks(ws_en, ws_en_values, table_en, en_id_col)

        en_block_by_key = {b[0]: b for b in en_blocks}
        en_used_anchors = set()

        for occ_key, id_anchor, id_conts, is_sec in id_blocks:
            matching_en_block = None

            if occ_key in en_block_by_key and en_block_by_key[occ_key][1] not in en_used_anchors:
                matching_en_block = en_block_by_key[occ_key]

            if matching_en_block:
                en_occ_key, en_anchor, en_conts, en_is_sec = matching_en_block
                en_used_anchors.add(en_anchor)

                display_key = f"Section {occ_key[1]}" if is_sec else str(occ_key[0])
                result.matched_pairs.append(MatchedRowPair(
                    id_row=id_anchor,
                    en_row=en_anchor,
                    record_key=display_key,
                    is_continuation=False,
                    is_section_banner=is_sec,
                    confidence=100.0,
                ))

                # Pasangkan continuation rows di dalam block secara terurut
                min_conts = min(len(id_conts), len(en_conts))
                for c_idx in range(min_conts):
                    result.matched_pairs.append(MatchedRowPair(
                        id_row=id_conts[c_idx],
                        en_row=en_conts[c_idx],
                        record_key=f"{display_key} (cont-{c_idx + 1})",
                        is_continuation=True,
                        is_section_banner=False,
                        confidence=98.0,
                    ))
                    result.continuation_rows_count += 1

                if len(id_conts) > min_conts:
                    result.unmatched_id_rows.extend(id_conts[min_conts:])
                elif len(en_conts) > min_conts:
                    result.unmatched_en_rows.extend(en_conts[min_conts:])
            else:
                result.unmatched_id_rows.append(id_anchor)
                result.unmatched_id_rows.extend(id_conts)

        for _, en_anchor, en_conts, _ in en_blocks:
            if en_anchor not in en_used_anchors:
                result.unmatched_en_rows.append(en_anchor)
                result.unmatched_en_rows.extend(en_conts)

        return result

    # Fallback: Jika tidak ada kolom identitas primer yang jelas, cocokkan secara baris berurutan
    id_rows = [
        r for r in range(table_id.data_start_row, table_id.data_end_row + 1)
        if any(ws_id.cell(r, c.col_idx).value not in (None, "") for c in table_id.columns)
    ]
    en_rows = [
        r for r in range(table_en.data_start_row, table_en.data_end_row + 1)
        if any(ws_en.cell(r, c.col_idx).value not in (None, "") for c in table_en.columns)
    ]

    min_len = min(len(id_rows), len(en_rows))
    for i in range(min_len):
        result.matched_pairs.append(MatchedRowPair(
            id_row=id_rows[i],
            en_row=en_rows[i],
            record_key=f"Row {id_rows[i]}",
            is_continuation=False,
            confidence=90.0,
        ))

    if len(id_rows) > min_len:
        result.unmatched_id_rows.extend(id_rows[min_len:])
    elif len(en_rows) > min_len:
        result.unmatched_en_rows.extend(en_rows[min_len:])

    return result
