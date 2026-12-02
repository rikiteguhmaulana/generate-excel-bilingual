"""
Modul Intelligent Semantic Header Matching & Confidence Scoring.
Mencocokkan kolom Indonesia dan Inggris berdasarkan arti/makna, kamus sinonim,
konteks multi-level (Parent > Child), normalisasi typo, dan kompatibilitas tipe data,
bukan sekadar urutan atau pencocokan substring yang rawan salah jodoh.
"""

from dataclasses import dataclass, field
from typing import List, Optional, Tuple, Dict, Any, Iterator
from difflib import SequenceMatcher
import re

from config.header_dictionary import HEADER_CANONICAL_DICT, KNOWN_TYPO_MAP
from config.matching_config import CONFIG, StatusLabel
from modules.header_detector import ColumnHeader


@dataclass
class HeaderMatch:
    id_col: ColumnHeader
    en_col: Optional[ColumnHeader]
    confidence: float                  # 0.0 s.d. 100.0%
    status: str                        # "Sangat Yakin", "Cukup Yakin", "Perlu Review", "Tidak Ada Pasangan"
    match_reason: str                  # Penjelasan matching (misal: "Kamus Istilah (live_correction)")
    is_manual: bool = False            # True jika hasil modifikasi manual dari pengguna

    @property
    def id_col_idx(self) -> int:
        return self.id_col.col_idx

    @property
    def id_col_letter(self) -> str:
        return self.id_col.col_letter

    @property
    def id_header_text(self) -> str:
        return self.id_col.text

    @property
    def en_col_idx(self) -> Optional[int]:
        return self.en_col.col_idx if self.en_col else None

    @property
    def en_col_letter(self) -> Optional[str]:
        return self.en_col.col_letter if self.en_col else None

    @property
    def en_header_text(self) -> Optional[str]:
        return self.en_col.text if self.en_col else None

    @property
    def mapping_type(self) -> str:
        return "Manual" if self.is_manual else "Otomatis"

    @property
    def reason(self) -> str:
        return self.match_reason


ColumnMatch = HeaderMatch


@dataclass
class HeaderMappingResult:
    mappings: List[HeaderMatch] = field(default_factory=list)
    unmatched_id_cols: List[ColumnHeader] = field(default_factory=list)
    unmatched_en_cols: List[ColumnHeader] = field(default_factory=list)

    def __iter__(self) -> Iterator[HeaderMatch]:
        return iter(self.mappings)

    def __len__(self) -> int:
        return len(self.mappings)

    def __getitem__(self, index):
        return self.mappings[index]


def _clean_str(text: str) -> str:
    """Normalisasi string: lowercase, rapikan whitespace, perbaiki typo umum, buang tanda baca."""
    t = str(text or "").replace("\r\n", " ").replace("\n", " ").replace("\u00a0", " ").lower().strip()
    for typo, fixed in KNOWN_TYPO_MAP.items():
        if typo in t:
            t = t.replace(typo, fixed)
    return re.sub(r"[\W_]+", " ", t).strip()


def _extract_core_variants(text: str) -> List[str]:
    """Mengekstrak variasi inti dari teks header:
    - Teks penuh terbersihkan
    - Teks tanpa penjelasan dalam tanda kurung (...)
    - Masing-masing sisi bila header sudah dwibahasa ('ID / EN')
    """
    raw = str(text or "").replace("\r\n", " ").replace("\n", " ").replace("\u00a0", " ").strip()
    variants: List[str] = []

    def add(s: str):
        c = _clean_str(s)
        if c and c not in variants:
            variants.append(c)

    add(raw)

    # Jika header sudah memuat pemisah bilingual ' / ', evaluasi tiap sisinya
    if " / " in raw:
        for side in raw.split(" / "):
            add(side)
            no_paren = re.sub(r"\([^)]*\)", " ", side)
            add(no_paren)

    # Teks tanpa isi tanda kurung (mis. "Informasi pada label (berkaitan dengan food safety...)" -> "informasi pada label")
    no_paren_full = re.sub(r"\([^)]*\)", " ", raw)
    add(no_paren_full)

    return variants


def find_canonical_key(text: str, lang: Optional[str] = None) -> Optional[str]:
    """Mencari canonical key dalam kamus secara akurat tanpa false-positive substring."""
    variants = _extract_core_variants(text)
    if not variants:
        return None

    # Pass 1: Pencocokan EKSAK pada seluruh variasi inti (prioritas tertinggi)
    for var in variants:
        for canonical_key, data in HEADER_CANONICAL_DICT.items():
            id_terms = data.get("id", []) + data.get("id_terms", [])
            en_terms = data.get("en", []) + data.get("en_terms", [])
            if lang is None or lang == "id":
                for term in id_terms:
                    if _clean_str(term) == var:
                        return canonical_key
            if lang is None or lang == "en":
                for term in en_terms:
                    if _clean_str(term) == var:
                        return canonical_key

    # Pass 2: Pencocokan prefix / head-phrase pada core title (di luar tanda kurung)
    # Hanya mencocokkan jika teks inti DIAWALI term kamus (bukan tersembunyi di tengah kalimat lain)
    best_key = None
    best_len = 0
    for var in variants:
        for canonical_key, data in HEADER_CANONICAL_DICT.items():
            id_terms = data.get("id", []) + data.get("id_terms", [])
            en_terms = data.get("en", []) + data.get("en_terms", [])
            pool = []
            if lang is None or lang == "id":
                pool.extend(id_terms)
            if lang is None or lang == "en":
                pool.extend(en_terms)
            for term in pool:
                c_term = _clean_str(term)
                if len(c_term) >= 6 and (var.startswith(c_term + " ") or c_term.startswith(var + " ")):
                    if len(c_term) > best_len:
                        best_len = len(c_term)
                        best_key = canonical_key

    return best_key


def _score_single_phrase(id_text: str, en_text: str) -> Tuple[float, str]:
    """Menghitung skor kesesuaian semantik antara dua frasa header tunggal."""
    id_raw_low = re.sub(r"\s+", " ", str(id_text or "").replace("\u00a0", " ")).strip().lower()
    en_raw_low = re.sub(r"\s+", " ", str(en_text or "").replace("\u00a0", " ")).strip().lower()

    if not id_raw_low or not en_raw_low:
        return 0.0, "Header Kosong"

    # 1. Teks sama persis
    if id_raw_low == en_raw_low:
        return 100.0, "Teks Sama Persis"

    id_clean = _clean_str(id_text)
    en_clean = _clean_str(en_text)

    if id_clean == en_clean:
        return 99.0, "Teks Sama (Normalisasi Ejaan)"

    # 2. Canonical Dictionary Match
    id_canon = find_canonical_key(id_text, lang="id") or find_canonical_key(id_text)
    en_canon = find_canonical_key(en_text, lang="en") or find_canonical_key(en_text)

    if id_canon and en_canon:
        if id_canon == en_canon:
            return 100.0, f"Kamus Istilah ({id_canon})"
        if {id_canon, en_canon} == {"live_correction", "corrective_action"}:
            return 0.0, "Ditolak: Koreksi Langsung != Tindakan Korektif"
        # Jangan langsung menolak jika keduanya mirip ejaan sangat tinggi (>92%), selain itu tolak beda makna
        fuzzy_raw = SequenceMatcher(None, id_clean, en_clean).ratio()
        if fuzzy_raw < 0.92:
            return 0.0, f"Beda Makna ({id_canon} vs {en_canon})"

    # 3. Kemiripan ejaan sangat tinggi (typo minor pada bahasa sama)
    ratio = SequenceMatcher(None, id_clean, en_clean).ratio()
    if ratio >= 0.88:
        return round(ratio * 100.0, 1), f"Kemiripan Ejaan ({round(ratio * 100)}%)"

    # 4. Token overlap (untuk frasa panjang berbahasa sama / campuran)
    id_tokens = set(id_clean.split())
    en_tokens = set(en_clean.split())
    if id_tokens and en_tokens:
        overlap = id_tokens.intersection(en_tokens)
        if overlap:
            token_ratio = len(overlap) / max(len(id_tokens), len(en_tokens))
            if token_ratio >= 0.55:
                return round(token_ratio * 90.0, 1), f"Kemiripan Kata ({', '.join(sorted(overlap))})"

    # 5. Fuzzy fallback untuk variasi ringan
    if ratio >= 0.78:
        return round(ratio * 100.0, 1), f"Kemiripan Ejaan ({round(ratio * 100)}%)"

    return 0.0, "Tidak Cocok"


def _is_parenthetical_sub(col: ColumnHeader) -> bool:
    """True jika subheader berbentuk keterangan dalam kurung, misal '(Apa)' atau '(What)'."""
    s = (col.raw_text or "").strip()
    return s.startswith("(") and s.endswith(")")


def calculate_semantic_similarity(
    id_col: ColumnHeader,
    en_col: ColumnHeader,
) -> Tuple[float, str]:
    """Menghitung skor kesesuaian semantik antara kolom ID dan EN dengan memperhatikan konteks bertingkat."""
    id_full_clean = _clean_str(id_col.text)
    en_full_clean = _clean_str(en_col.text)

    if not id_full_clean or not en_full_clean:
        return 0.0, "Header Kosong"

    # 1. Exact / Typo-normalized full composite match
    id_raw_norm = re.sub(r"\s+", " ", id_col.text.replace("\u00a0", " ")).strip().lower()
    en_raw_norm = re.sub(r"\s+", " ", en_col.text.replace("\u00a0", " ")).strip().lower()
    if id_raw_norm == en_raw_norm:
        return 100.0, "Teks Sama Persis"
    if id_full_clean == en_full_clean:
        return 99.0, "Teks Sama (Normalisasi Ejaan)"

    # 2. Multi-level Header Matching (Parent > Child)
    # Misal: "Failure of Control Measure Assessment (Q4) > Likelihood of occurrence"
    # atau "Aktifitas (Apa)" <-> "Activities (What)"
    has_id_multi = bool(id_col.parent_text and id_col.raw_text)
    has_en_multi = bool(en_col.parent_text and en_col.raw_text)

    if has_id_multi and has_en_multi:
        p_score, p_reason = _score_single_phrase(id_col.parent_text, en_col.parent_text)
        c_score, c_reason = _score_single_phrase(id_col.raw_text, en_col.raw_text)

        if p_score >= 70.0 and c_score >= 70.0:
            combined = round(0.45 * p_score + 0.55 * c_score, 1)
            if p_score >= 99.0 and c_score >= 99.0:
                combined = 100.0
            return combined, f"Konteks Bertingkat ({p_reason} > {c_reason})"

        # Jika salah satu parent atau child jelas berbeda (mis. Q1 vs Q4, atau Severity vs Likelihood) -> TOLAK!
        if not (_is_parenthetical_sub(id_col) and _is_parenthetical_sub(en_col)):
            return 0.0, f"Beda Grup/Subheader (Parent:{p_score:.0f}%, Child:{c_score:.0f}%)"

    # Jika hanya satu sisi yang punya parent (struktur grup beda), jangan cocokkan kolom grup dengan kolom non-grup berbeda makna
    if has_id_multi != has_en_multi:
        # Kecuali jika ini kasus parenthetical subheader (mis. RM "Supplier (Nama & Lokasi)")
        c_score, c_reason = _score_single_phrase(id_col.text, en_col.text)
        if c_score >= 85.0:
            return c_score, c_reason
        if has_id_multi and not _is_parenthetical_sub(id_col):
            # Cek apakah parent + child cocok dengan single header
            p_c, _ = _score_single_phrase(id_col.parent_text, en_col.text)
            sub_c, _ = _score_single_phrase(id_col.raw_text, en_col.text)
            if max(p_c, sub_c) < 85.0:
                return 0.0, "Struktur Multi-Level Tidak Cocok"

    # 3. Single-level / Composite direct matching
    return _score_single_phrase(id_col.text, en_col.text)


def _infer_column_data_profile(ws: Any, col_idx: int, start_row: int, max_samples: int = 20) -> str:
    """Mengenali profil tipe data kolom: 'empty', 'number', 'code', 'prose'."""
    if ws is None:
        return "unknown"
    samples = []
    max_r = min(ws.max_row or start_row, start_row + 60)
    for r in range(start_row, max_r + 1):
        val = ws.cell(r, col_idx).value
        if val is not None and str(val).strip() not in ("", "-", "N/A", "N/I"):
            samples.append(val)
            if len(samples) >= max_samples:
                break
    if not samples:
        return "empty"
    num_cnt = sum(1 for v in samples if isinstance(v, (int, float)) or re.fullmatch(r"\d+(?:[.,]\d+)?", str(v).strip()))
    if num_cnt / len(samples) >= 0.7:
        return "number"
    code_cnt = sum(1 for v in samples if re.fullmatch(r"[A-Za-z0-9()/\-]{1,6}", str(v).strip()))
    if code_cnt / len(samples) >= 0.7:
        return "code"
    avg_len = sum(len(str(v).strip()) for v in samples) / len(samples)
    return "prose" if avg_len >= 15 else "short_text"


def match_table_headers(
    id_columns: List[ColumnHeader],
    en_columns: List[ColumnHeader],
    ws_id: Any = None,
    ws_en: Any = None,
) -> HeaderMappingResult:
    """Mencocokkan daftar kolom header ID dengan kolom header EN secara optimal.
    Menggunakan skor semantik + kompatibilitas profil data + posisi relatif sebagai tie-breaker.
    """
    mapping_res = HeaderMappingResult()

    # Profil tipe data opsional untuk pencegahan salah jodoh antara kolom kode/angka vs teks panjang
    id_profiles: Dict[int, str] = {}
    en_profiles: Dict[int, str] = {}
    if ws_id is not None and ws_en is not None:
        for col in id_columns:
            id_profiles[col.col_idx] = _infer_column_data_profile(ws_id, col.col_idx, col.end_row + 1)
        for col in en_columns:
            en_profiles[col.col_idx] = _infer_column_data_profile(ws_en, col.col_idx, col.end_row + 1)

    n_id = max(len(id_columns), 1)
    n_en = max(len(en_columns), 1)
    id_pos_map = {col.col_idx: idx / n_id for idx, col in enumerate(id_columns)}
    en_pos_map = {col.col_idx: idx / n_en for idx, col in enumerate(en_columns)}

    score_matrix = []
    for id_col in id_columns:
        for en_col in en_columns:
            conf, reason = calculate_semantic_similarity(id_col, en_col)
            if conf <= 0.0:
                continue

            # Validasi kompatibilitas tipe data (jangan jodohkan kolom kode Y/N/L(1) dengan teks panjang)
            sort_score = conf
            if ws_id is not None and ws_en is not None:
                p_id = id_profiles.get(id_col.col_idx, "unknown")
                p_en = en_profiles.get(en_col.col_idx, "unknown")
                if {p_id, p_en} in ({"code", "prose"}, {"number", "prose"}):
                    if conf < 95.0:
                        conf = max(0.0, conf - 35.0)
                        sort_score = conf
                elif p_id == p_en and p_id != "empty":
                    sort_score += 0.5

            # Tie-breaker posisi relatif (sangat halus: maks 0.4 poin, tidak mengubah urutan skor semantik utama)
            pos_diff = abs(id_pos_map[id_col.col_idx] - en_pos_map[en_col.col_idx])
            sort_score += max(0.0, 0.4 * (1.0 - pos_diff))

            score_matrix.append((sort_score, conf, id_col, en_col, reason))

    # Urutkan dari skor tertinggi
    score_matrix.sort(key=lambda x: x[0], reverse=True)

    assigned_id = set()
    assigned_en = set()
    matched_pairs: Dict[int, Tuple[ColumnHeader, float, str]] = {}

    for _, conf, id_col, en_col, reason in score_matrix:
        if id_col.col_idx in assigned_id or en_col.col_idx in assigned_en:
            continue
        if conf >= CONFIG.CONFIDENCE_LOW:
            assigned_id.add(id_col.col_idx)
            assigned_en.add(en_col.col_idx)
            matched_pairs[id_col.col_idx] = (en_col, conf, reason)

    # Bangun daftar hasil untuk setiap kolom Indonesia
    for id_col in id_columns:
        if id_col.col_idx in matched_pairs:
            en_col, conf, reason = matched_pairs[id_col.col_idx]
            if conf >= CONFIG.CONFIDENCE_VERY_HIGH:
                status = StatusLabel.HIGH
            elif conf >= CONFIG.CONFIDENCE_HIGH:
                status = StatusLabel.MED
            else:
                status = StatusLabel.LOW
            mapping_res.mappings.append(HeaderMatch(
                id_col=id_col,
                en_col=en_col,
                confidence=conf,
                status=status,
                match_reason=reason,
            ))
        else:
            mapping_res.mappings.append(HeaderMatch(
                id_col=id_col,
                en_col=None,
                confidence=0.0,
                status=StatusLabel.NONE,
                match_reason="Tidak ditemukan kolom Inggris yang sesuai",
            ))
            mapping_res.unmatched_id_cols.append(id_col)

    for en_col in en_columns:
        if en_col.col_idx not in assigned_en:
            mapping_res.unmatched_en_cols.append(en_col)

    return mapping_res
