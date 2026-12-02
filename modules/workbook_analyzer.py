"""
Modul Intelligent Workbook Analyzer.
Menganalisis dua workbook Excel secara mendalam sebelum proses penggabungan:
- Deteksi otomatis jenis / profil dokumen (CCP/OPRP, Verification Planning, Analisa Bahaya, RM, Bahan Kemas, Umum)
- Deteksi struktur sheet, pencocokan otomatis, dan klasifikasi mode (Tabel Terstruktur vs Non-Tabel/Lampiran)
- Deteksi tabel dan header (single & multi-level) beserta baris judul banner
- Pemetaan semantik kolom Indonesia <-> Inggris dengan validasi profil tipe data
- Estimasi pencocokan baris data & baris lanjutan (continuation rows)
- Pengecekan potensi anomali dan peringatan pra-merge
"""

from dataclasses import dataclass, field
from typing import List, Dict, Any, Optional
import openpyxl

from modules.sheet_detector import match_sheets_intelligent, SheetMatch
from modules.header_detector import detect_table_headers, DetectedTable
from modules.semantic_matcher import match_table_headers, HeaderMappingResult
from modules.row_matcher import match_table_rows
from config.matching_config import ConfidenceThreshold


@dataclass
class SheetAnalysis:
    sheet_match: SheetMatch
    id_table: Optional[DetectedTable] = None
    en_table: Optional[DetectedTable] = None
    header_mapping: Optional[HeaderMappingResult] = None
    mode: str = "Tabel Terstruktur"     # "Tabel Terstruktur" atau "Non-Tabel / Lampiran"
    total_rows_id: int = 0
    total_rows_en: int = 0
    matched_rows_est: int = 0
    continuation_rows_est: int = 0
    unmatched_rows_est: int = 0
    warnings: List[str] = field(default_factory=list)


@dataclass
class WorkbookAnalysisReport:
    document_profile: str = "Dokumen Excel Multi-Format"
    was_swapped: bool = False
    total_id_sheets: int = 0
    total_en_sheets: int = 0
    matched_sheets_count: int = 0
    unmatched_id_sheets: List[str] = field(default_factory=list)
    unmatched_en_sheets: List[str] = field(default_factory=list)
    sheet_analyses: Dict[str, SheetAnalysis] = field(default_factory=dict)  # key: id_sheet_name
    overall_confidence: float = 0.0
    global_warnings: List[str] = field(default_factory=list)
    flagged_items: List[Dict[str, str]] = field(default_factory=list)


def _infer_document_profile(sheet_analyses: Dict[str, SheetAnalysis], sheetnames: List[str]) -> str:
    """Mengenali karakteristik / profil dokumen secara otomatis dari struktur header dan nama sheet."""
    all_headers = set()
    has_multilevel = False
    for sa in sheet_analyses.values():
        if sa.id_table:
            if sa.id_table.header_end_row > sa.id_table.header_start_row:
                has_multilevel = True
            for c in sa.id_table.columns:
                all_headers.add(c.text.lower())

    joined = " | ".join(all_headers)
    if "decision tree" in joined or "hazard identification" in joined or "acceptable level" in joined:
        return "Analisa Bahaya Bahan & Proses / Hazard Analysis (Multi-Sheet & Header Bertingkat)"
    if "critical limit" in joined or "koreksi langsung" in joined or "action criteria" in joined:
        return "CCP & OPRP Plan HACCP (Multi-Tabel & Baris Lanjutan)"
    if ("aktifitas" in joined or "aktivitas" in joined) and ("frekuensi" in joined or "departemen" in joined):
        return "Verification Planning HACCP (Header Bertingkat 5W1H)"
    if "nama bahan kemas" in joined or "bahan penyusun" in joined:
        return "Karakteristik Bahan Kemas / Packaging Material"
    if "nama bahan baku" in joined or "informasi nut" in joined:
        return "Karakteristik Bahan Baku, Penolong & BTP (Raw Material)"
    if has_multilevel:
        return "Dokumen Excel Terstruktur (Header Bertingkat / Multi-Level)"
    return "Dokumen Excel Multi-Format"


def analyze_workbooks(
    wb_id: openpyxl.Workbook,
    wb_en: openpyxl.Workbook,
    *,
    was_swapped: bool = False,
) -> WorkbookAnalysisReport:
    """Menganalisis dua workbook dan menghasilkan laporan struktur, pemetaan kolom, dan estimasi baris lengkap."""
    report = WorkbookAnalysisReport(was_swapped=was_swapped)
    report.total_id_sheets = len(wb_id.sheetnames)
    report.total_en_sheets = len(wb_en.sheetnames)

    if was_swapped:
        report.global_warnings.append(
            "File Bahasa Indonesia dan Bahasa Inggris terdeteksi terbalik saat diunggah. "
            "Analisis dan penggabungan otomatis menggunakan file Bahasa Indonesia sebagai acuan template utama."
        )

    # 1. Pencocokan sheet
    sheet_matches, _, _ = match_sheets_intelligent(wb_id, wb_en)
    all_confidences: List[float] = []

    for sm in sheet_matches:
        if sm.id_name and not sm.en_name:
            report.unmatched_id_sheets.append(sm.id_name)
            report.flagged_items.append({
                "category": "Sheet Unmatched",
                "sheet": sm.id_name,
                "location": "-",
                "issue": f"Sheet Indonesia '{sm.id_name}' tidak memiliki padanan di file Inggris.",
                "recommendation": "Pastikan sheet terkait ada atau abaikan jika memang hanya ada di Indonesia.",
            })
            continue

        if sm.en_name and not sm.id_name:
            report.unmatched_en_sheets.append(sm.en_name)
            report.flagged_items.append({
                "category": "Sheet Unmatched",
                "sheet": sm.en_name,
                "location": "-",
                "issue": f"Sheet Inggris '{sm.en_name}' tidak memiliki padanan di file Indonesia.",
                "recommendation": "Sheet ini tidak akan digabungkan ke template Indonesia.",
            })
            continue

        # Pasangan sheet valid
        report.matched_sheets_count += 1
        all_confidences.append(sm.confidence)

        ws_id = wb_id[sm.id_name]
        ws_en = wb_en[sm.en_name]

        # 2. Deteksi header tabel
        id_tables = detect_table_headers(ws_id)
        en_tables = detect_table_headers(ws_en)

        id_table = id_tables[0] if id_tables else None
        en_table = en_tables[0] if en_tables else None

        sheet_analysis = SheetAnalysis(
            sheet_match=sm,
            id_table=id_table,
            en_table=en_table,
            total_rows_id=ws_id.max_row or 0,
            total_rows_en=ws_en.max_row or 0,
        )

        if not id_table and not en_table:
            # Non-tabular / Lampiran (mis. Appendix 2, Appendix 3)
            sheet_analysis.mode = "Non-Tabel / Lampiran"
        elif not id_table or not en_table:
            sheet_analysis.mode = "Non-Tabel / Lampiran"
            sheet_analysis.warnings.append(
                "Hanya salah satu sheet yang memiliki struktur tabel standar; akan diproses dengan mode koordinat lampiran."
            )
            report.flagged_items.append({
                "category": "Struktur Sheet",
                "sheet": sm.id_name,
                "location": "Header",
                "issue": "Struktur header tabel hanya terdeteksi di salah satu file.",
                "recommendation": "Periksa apakah sheet merupakan lampiran atau memiliki layout khusus.",
            })
        else:
            # 3. Pencocokan kolom header dengan validasi profil data
            mapping_result = match_table_headers(
                id_table.columns, en_table.columns, ws_id=ws_id, ws_en=ws_en
            )
            sheet_analysis.header_mapping = mapping_result

            # 4. Estimasi pencocokan baris data & baris lanjutan
            row_res = match_table_rows(ws_id, id_table, ws_en, en_table)
            sheet_analysis.matched_rows_est = len(row_res.matched_pairs)
            sheet_analysis.continuation_rows_est = row_res.continuation_rows_count
            sheet_analysis.unmatched_rows_est = len(row_res.unmatched_id_rows) + len(row_res.unmatched_en_rows)

            for cm in mapping_result.mappings:
                all_confidences.append(cm.confidence)
                if cm.confidence < ConfidenceThreshold.HIGH and cm.en_col is not None:
                    report.flagged_items.append({
                        "category": "Header Review",
                        "sheet": sm.id_name,
                        "location": f"Col {cm.id_col_letter} ({cm.id_header_text})",
                        "issue": f"Skor kecocokan kolom dengan '{cm.en_header_text}' adalah {cm.confidence:.1f}% ({cm.status}).",
                        "recommendation": "Tinjau atau lakukan pemetaan manual jika padanan belum tepat.",
                    })

            for un_id in mapping_result.unmatched_id_cols:
                report.flagged_items.append({
                    "category": "Unmatched Header (ID)",
                    "sheet": sm.id_name,
                    "location": f"Col {un_id.col_letter} ({un_id.text})",
                    "issue": "Kolom Indonesia tidak memiliki pasangan di tabel Inggris.",
                    "recommendation": "Gunakan Pemetaan Manual jika kolom pasangan bernama berbeda, atau biarkan dalam bahasa Indonesia asli.",
                })

        report.sheet_analyses[sm.id_name] = sheet_analysis

    report.document_profile = _infer_document_profile(report.sheet_analyses, wb_id.sheetnames)
    report.overall_confidence = (sum(all_confidences) / len(all_confidences)) if all_confidences else 0.0
    return report
