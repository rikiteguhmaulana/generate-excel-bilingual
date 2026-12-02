"""
Konfigurasi parameter matching, ambang batas confidence, dan scoring untuk Intelligent Merger.
"""

from dataclasses import dataclass


class StatusLabel:
    HIGH = "Sangat Yakin"
    MED = "Cukup Yakin"
    LOW = "Perlu Review"
    NONE = "Tidak Ada Pasangan"


class ConfidenceThreshold:
    VERY_HIGH: float = 90.0  # >= 90%: Sangat Yakin
    HIGH: float = 75.0       # >= 75%: Cukup Yakin
    LOW: float = 50.0        # < 75%: Perlu Review


@dataclass
class MatchingConfig:
    # Ambang Batas Confidence (%)
    CONFIDENCE_VERY_HIGH: float = ConfidenceThreshold.VERY_HIGH
    CONFIDENCE_HIGH: float = ConfidenceThreshold.HIGH
    CONFIDENCE_LOW: float = ConfidenceThreshold.LOW

    # Bobot Scoring
    WEIGHT_CANONICAL_MATCH: float = 100.0   # Ditemukan pada canonical dictionary yang sama
    WEIGHT_EXACT_MATCH: float = 100.0       # Teks normalisasi sama persis
    WEIGHT_PARENT_CONTEXT: float = 25.0     # Kesesuaian grup header utama (multi-level)
    WEIGHT_DATA_TYPE_COMPAT: float = 15.0   # Kesesuaian jenis data pada kolom sampel

    # Batas pencarian header (baris 1 s.d. MAX_HEADER_SCAN_ROW)
    MAX_HEADER_SCAN_ROW: int = 40

    # Minimal baris sampel untuk validasi tipe data / deteksi kolom
    SAMPLE_ROWS_COUNT: int = 15


CONFIG = MatchingConfig()
