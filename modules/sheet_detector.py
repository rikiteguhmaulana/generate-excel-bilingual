"""
Modul Intelligent Sheet Matching.
Mencocokkan nama sheet antara workbook Indonesia dan Inggris secara cerdas menggunakan:
- Normalisasi teks (mengabaikan spasi, perbedaan huruf besar/kecil seperti Seasoned Surimi vs Seasoned SUrimi)
- Kamus terjemahan nama sheet teknis (Pasteurisasi <-> Pasteurization, Kompresor <-> Compressor, dll)
- Analisis struktur kemiripan header dan data sebagai fallback
"""

from dataclasses import dataclass
from typing import List, Optional, Tuple, Dict, Set, Any, Iterable
from difflib import SequenceMatcher
import re
import openpyxl
from openpyxl.workbook.workbook import Workbook

from config.header_dictionary import SHEET_TRANSLATIONS
from config.matching_config import CONFIG, StatusLabel


@dataclass
class SheetMatch:
    id_sheet: Optional[str]
    en_sheet: Optional[str]
    confidence: float                  # 0.0 s.d. 100.0%
    status: str                        # "Sangat Yakin", "Cukup Yakin", "Perlu Review", "Tidak Ada Pasangan"
    match_reason: str
    is_manual: bool = False            # True jika hasil modifikasi manual dari pengguna

    @property
    def id_name(self) -> Optional[str]:
        return self.id_sheet

    @property
    def en_name(self) -> Optional[str]:
        return self.en_sheet

    @property
    def reason(self) -> str:
        return self.match_reason

    @property
    def match_method(self) -> str:
        return self.match_reason


def normalize_sheet_name(name: str) -> str:
    """Normalisasi nama sheet: lowercase, buang spasi dan karakter non-alfanumerik."""
    return re.sub(r"[\W_]+", "", name.strip().lower())


def match_sheets_intelligent(
    source_id: Any,
    source_en: Any,
) -> Tuple[List[SheetMatch], List[str], List[str]]:
    """Mencocokkan seluruh sheet workbook ID dan EN secara cerdas.
    Menerima Workbook openpyxl atau iterable daftar nama sheet.
    Mengembalikan (matches, unmatched_id, unmatched_en).
    """
    id_sheets: List[str] = list(source_id.sheetnames if hasattr(source_id, "sheetnames") else source_id)
    en_sheets: List[str] = list(source_en.sheetnames if hasattr(source_en, "sheetnames") else source_en)

    results: List[SheetMatch] = []
    assigned_en: Set[str] = set()
    matched_id: Set[str] = set()

    # 1. Tahap 1: Exact / Normalized Match (case & whitespace insensitive)
    # Contoh: 'Seasoned Surimi' <-> 'Seasoned SUrimi', 'Table 1' <-> 'Table 1', 'Packaging ' <-> 'Packaging'
    for s_id in id_sheets:
        norm_id = normalize_sheet_name(s_id)
        for s_en in en_sheets:
            if s_en in assigned_en:
                continue
            norm_en = normalize_sheet_name(s_en)
            if norm_id == norm_en:
                conf = 100.0 if s_id == s_en else 98.0
                reason = "Nama Sama Persis" if s_id == s_en else f"Normalisasi Nama ('{s_id}' ≈ '{s_en}')"
                results.append(SheetMatch(
                    id_sheet=s_id,
                    en_sheet=s_en,
                    confidence=conf,
                    status=StatusLabel.HIGH,
                    match_reason=reason
                ))
                assigned_en.add(s_en)
                matched_id.add(s_id)
                break

    # 2. Tahap 2: Kamus Terjemahan Sheet Teknis (ID -> EN atau EN -> ID)
    # Contoh: 'Pasteurisasi' <-> 'Pasteurization', 'Repack Produk I' <-> 'Repack Product I', 'WTP' <-> 'WTP'
    for s_id in id_sheets:
        if s_id in matched_id:
            continue
        norm_id = normalize_sheet_name(s_id)
        target_en_norms = []

        # Cari di dictionary SHEET_TRANSLATIONS
        for id_term, en_terms in SHEET_TRANSLATIONS.items():
            if normalize_sheet_name(id_term) == norm_id:
                terms_list = en_terms if isinstance(en_terms, list) else [en_terms]
                target_en_norms = [normalize_sheet_name(t) for t in terms_list]
                break

        if target_en_norms:
            for s_en in en_sheets:
                if s_en in assigned_en:
                    continue
                if normalize_sheet_name(s_en) in target_en_norms:
                    results.append(SheetMatch(
                        id_sheet=s_id,
                        en_sheet=s_en,
                        confidence=95.0,
                        status=StatusLabel.HIGH,
                        match_reason=f"Kamus Istilah ('{s_id}' -> '{s_en}')"
                    ))
                    assigned_en.add(s_en)
                    matched_id.add(s_id)
                    break

    # 3. Tahap 3: Substring / Prefix / Roman Numeral Matching
    # Contoh: 'Repack Produk II' vs 'Repack Product II', 'Steam I' vs 'Steam I'
    for s_id in id_sheets:
        if s_id in matched_id:
            continue
        norm_id = normalize_sheet_name(s_id)
        best_en = None
        best_ratio = 0.0

        for s_en in en_sheets:
            if s_en in assigned_en:
                continue
            norm_en = normalize_sheet_name(s_en)
            ratio = SequenceMatcher(None, norm_id, norm_en).ratio() * 100.0
            if ratio > best_ratio:
                best_ratio = ratio
                best_en = s_en

        if best_en and best_ratio >= 70.0:
            status = StatusLabel.HIGH if best_ratio >= 85.0 else StatusLabel.MED
            results.append(SheetMatch(
                id_sheet=s_id,
                en_sheet=best_en,
                confidence=round(best_ratio, 1),
                status=status,
                match_reason=f"Kemiripan Nama ({round(best_ratio)}%)"
            ))
            assigned_en.add(best_en)
            matched_id.add(s_id)
        else:
            # Tidak ada pasangan yang cocok untuk s_id
            results.append(SheetMatch(
                id_sheet=s_id,
                en_sheet=None,
                confidence=0.0,
                status=StatusLabel.NONE,
                match_reason="Tidak ditemukan sheet Bahasa Inggris yang cocok"
            ))

    unmatched_id = [s for s in id_sheets if s not in matched_id]
    unmatched_en = [s for s in en_sheets if s not in assigned_en]

    # Catat juga sheet EN yang tidak memiliki pasangan
    for s_en in unmatched_en:
        results.append(SheetMatch(
            id_sheet=None,
            en_sheet=s_en,
            confidence=0.0,
            status=StatusLabel.NONE,
            match_reason="Sheet Bahasa Inggris tidak memiliki pasangan di file Indonesia"
        ))

    return results, unmatched_id, unmatched_en
