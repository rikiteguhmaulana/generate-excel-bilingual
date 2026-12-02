"""
Modul Audit Logger & Quality Reporting.
Menghasilkan workbook audit komprehensif (<NAME>_AUDIT.xlsx) dengan 4 sheet:
1. Sheet Matching: Status pencocokan sheet Indonesia vs Inggris beserta skor keyakinan
2. Header Mapping: Pemetaan kolom antar sheet beserta metode & confidence
3. Merge Statistics: Statistik sel dan baris yang digabungkan, diupdate, dan diabaikan
4. Flagged Items: Catatan anomali / peringatan yang perlu ditinjau oleh pengguna
"""

import io
from typing import List, Dict, Any, Optional
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from config.matching_config import StatusLabel


def create_audit_workbook(
    sheet_matches: List[Any],
    header_mappings_by_sheet: Dict[str, List[Any]],
    merge_stats_by_sheet: Dict[str, Dict[str, Any]],
    flagged_items: List[Dict[str, str]],
) -> openpyxl.Workbook:
    """Membuat workbook audit Excel terformat lengkap."""
    wb = openpyxl.Workbook()
    # Hapus sheet default pertama
    default_sheet = wb.active

    # Styling constants
    header_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    data_font = Font(name="Calibri", size=10)
    bold_font = Font(name="Calibri", size=10, bold=True)
    center_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left_align = Alignment(horizontal="left", vertical="center", wrap_text=True)
    thin_border = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9"),
    )

    # Status fills
    fill_high = PatternFill(start_color="D4EDDA", end_color="D4EDDA", fill_type="solid")   # Hijau muda
    fill_med = PatternFill(start_color="FFF3CD", end_color="FFF3CD", fill_type="solid")    # Kuning muda
    fill_low = PatternFill(start_color="F8D7DA", end_color="F8D7DA", fill_type="solid")    # Merah muda
    fill_none = PatternFill(start_color="E2E3E5", end_color="E2E3E5", fill_type="solid")   # Abu-abu muda

    def apply_status_style(cell, status_text: str):
        if StatusLabel.HIGH in status_text or "Sangat Yakin" in status_text:
            cell.fill = fill_high
        elif StatusLabel.MED in status_text or "Cukup Yakin" in status_text:
            cell.fill = fill_med
        elif StatusLabel.LOW in status_text or "Perlu Review" in status_text:
            cell.fill = fill_low
        else:
            cell.fill = fill_none

    def auto_fit_columns(ws, max_cols=12):
        for col_idx in range(1, min(ws.max_column + 1, max_cols + 1)):
            col_letter = get_column_letter(col_idx)
            max_len = 0
            for row in range(1, ws.max_row + 1):
                val = ws.cell(row=row, column=col_idx).value
                if val:
                    first_line = str(val).split("\n")[0]
                    max_len = max(max_len, len(first_line))
            ws.column_dimensions[col_letter].width = max(max_len + 4, 12)

    # -------------------------------------------------------------
    # Sheet 1: Sheet Matching
    # -------------------------------------------------------------
    ws_sm = wb.create_sheet(title="Sheet Matching")
    sm_headers = ["Sheet Indonesia", "Sheet Inggris", "Skor Kecocokan (%)", "Status", "Metode Pencocokan", "Catatan"]
    ws_sm.append(sm_headers)

    for col_idx in range(1, len(sm_headers) + 1):
        c = ws_sm.cell(1, col_idx)
        c.fill = header_fill
        c.font = header_font
        c.alignment = center_align

    for sm in sheet_matches:
        row_data = [
            getattr(sm, "id_name", "-") or "-",
            getattr(sm, "en_name", "-") or "-",
            f"{getattr(sm, 'confidence', 0.0):.1f}%",
            getattr(sm, "status", "-"),
            getattr(sm, "match_method", "-"),
            getattr(sm, "reason", "-"),
        ]
        ws_sm.append(row_data)
        curr_row = ws_sm.max_row
        for col_idx in range(1, len(row_data) + 1):
            cell = ws_sm.cell(curr_row, col_idx)
            cell.font = data_font
            cell.border = thin_border
            cell.alignment = center_align if col_idx in [3, 4, 5] else left_align
            if col_idx == 4:
                apply_status_style(cell, row_data[3])

    auto_fit_columns(ws_sm)

    # -------------------------------------------------------------
    # Sheet 2: Header Mapping
    # -------------------------------------------------------------
    ws_hm = wb.create_sheet(title="Header Mapping")
    hm_headers = [
        "Sheet", "Kolom ID", "Header Indonesia", "Kolom EN", "Header Inggris",
        "Skor Kecocokan (%)", "Status", "Tipe Pemetaan", "Alasan"
    ]
    ws_hm.append(hm_headers)

    for col_idx in range(1, len(hm_headers) + 1):
        c = ws_hm.cell(1, col_idx)
        c.fill = header_fill
        c.font = header_font
        c.alignment = center_align

    for sheet_name, mappings in header_mappings_by_sheet.items():
        for m in mappings:
            id_col_str = getattr(m, "id_col_letter", None) or f"Col {getattr(m, 'id_col_idx', '-')}"
            en_col_str = getattr(m, "en_col_letter", None) or (f"Col {getattr(m, 'en_col_idx', '-')}" if getattr(m, "en_col_idx", None) else "-")
            row_data = [
                sheet_name,
                id_col_str,
                getattr(m, "id_header_text", "-"),
                en_col_str,
                getattr(m, "en_header_text", "-") or "-",
                f"{getattr(m, 'confidence', 0.0):.1f}%",
                getattr(m, "status", "-"),
                getattr(m, "mapping_type", "Otomatis"),
                getattr(m, "reason", "-"),
            ]
            ws_hm.append(row_data)
            curr_row = ws_hm.max_row
            for col_idx in range(1, len(row_data) + 1):
                cell = ws_hm.cell(curr_row, col_idx)
                cell.font = data_font
                cell.border = thin_border
                cell.alignment = center_align if col_idx in [2, 4, 6, 7, 8] else left_align
                if col_idx == 7:
                    apply_status_style(cell, row_data[6])

    auto_fit_columns(ws_hm)

    # -------------------------------------------------------------
    # Sheet 3: Merge Statistics
    # -------------------------------------------------------------
    ws_ms = wb.create_sheet(title="Merge Statistics")
    ms_headers = [
        "Sheet", "Total Baris ID", "Total Baris EN", "Baris Tergabung",
        "Baris Lanjutan", "Sel Diperbarui", "Sel Bilingual Baru", "Sel Tetap Sama", "Sel Kosong"
    ]
    ws_ms.append(ms_headers)

    for col_idx in range(1, len(ms_headers) + 1):
        c = ws_ms.cell(1, col_idx)
        c.fill = header_fill
        c.font = header_font
        c.alignment = center_align

    for sheet_name, stats in merge_stats_by_sheet.items():
        row_data = [
            sheet_name,
            stats.get("total_rows_id", 0),
            stats.get("total_rows_en", 0),
            stats.get("matched_rows", 0),
            stats.get("continuation_rows", 0),
            stats.get("updated_cells", 0),
            stats.get("new_bilingual_cells", 0),
            stats.get("identical_cells", 0),
            stats.get("empty_cells", 0),
        ]
        ws_ms.append(row_data)
        curr_row = ws_ms.max_row
        for col_idx in range(1, len(row_data) + 1):
            cell = ws_ms.cell(curr_row, col_idx)
            cell.font = data_font
            cell.border = thin_border
            cell.alignment = center_align if col_idx > 1 else left_align

    auto_fit_columns(ws_ms)

    # -------------------------------------------------------------
    # Sheet 4: Flagged Items
    # -------------------------------------------------------------
    ws_fi = wb.create_sheet(title="Flagged Items")
    fi_headers = ["Kategori", "Sheet", "Lokasi / Kolom", "Deskripsi Masalah", "Rekomendasi Tindakan"]
    ws_fi.append(fi_headers)

    for col_idx in range(1, len(fi_headers) + 1):
        c = ws_fi.cell(1, col_idx)
        c.fill = header_fill
        c.font = header_font
        c.alignment = center_align

    if not flagged_items:
        ws_fi.append(["INFO", "-", "-", "Tidak ada masalah terdeteksi. Semua data berhasil dipetakan dengan keyakinan tinggi.", "Tidak ada tindakan khusus diperlukan."])
        curr_row = ws_fi.max_row
        for col_idx in range(1, len(fi_headers) + 1):
            cell = ws_fi.cell(curr_row, col_idx)
            cell.font = data_font
            cell.border = thin_border
            cell.alignment = left_align
    else:
        for item in flagged_items:
            row_data = [
                item.get("category", "General"),
                item.get("sheet", "-"),
                item.get("location", "-"),
                item.get("issue", "-"),
                item.get("recommendation", "-"),
            ]
            ws_fi.append(row_data)
            curr_row = ws_fi.max_row
            for col_idx in range(1, len(row_data) + 1):
                cell = ws_fi.cell(curr_row, col_idx)
                cell.font = data_font
                cell.border = thin_border
                cell.alignment = center_align if col_idx == 1 else left_align
                if col_idx == 1:
                    cat = row_data[0].upper()
                    if "CRITICAL" in cat or "ERROR" in cat:
                        cell.fill = fill_low
                    elif "WARNING" in cat or "REVIEW" in cat:
                        cell.fill = fill_med
                    else:
                        cell.fill = fill_high

    auto_fit_columns(ws_fi)

    # Hapus default empty sheet
    if default_sheet in wb.worksheets and len(wb.worksheets) > 1:
        wb.remove(default_sheet)

    return wb


def export_audit_to_bytes(
    sheet_matches: List[Any],
    header_mappings_by_sheet: Dict[str, List[Any]],
    merge_stats_by_sheet: Dict[str, Dict[str, Any]],
    flagged_items: List[Dict[str, str]],
) -> bytes:
    """Helper untuk mengekspor workbook audit menjadi bytes buffer (untuk Streamlit download)."""
    wb = create_audit_workbook(sheet_matches, header_mappings_by_sheet, merge_stats_by_sheet, flagged_items)
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()
