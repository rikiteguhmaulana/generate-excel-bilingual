"""
Kamus Istilah Header Dwibahasa (Indonesian - English) untuk Industri Pangan & HACCP.
Extensible: istilah baru dapat ditambahkan ke dalam kamus ini tanpa merusak kode utama.
"""

from typing import Dict, List

# Peta normalisasi salah ketik umum (typo) pada header dokumen Excel
KNOWN_TYPO_MAP: Dict[str, str] = {
    "assessement": "assessment",
    "category-gory": "category",
    "cate-gory": "category",
    "readiology": "radiology",
    "raadiology": "radiology",
    "nutisi": "nutrisi",
    "aktifitas": "aktivitas",
    "bilogi": "biologi",
    "physique": "physical",
    "sensitifat": "sensitifitas",
}

# Kamus Canonical: key adalah canonical identifier, value memuat sinonim/variasi ID dan EN
HEADER_CANONICAL_DICT: Dict[str, Dict[str, List[str]]] = {
    # Identifikasi Dasar
    "no": {
        "id": ["no", "no.", "nomor", "number", "id"],
        "en": ["no", "no.", "number", "id", "#"],
    },
    "process": {
        "id": ["proses", "process", "tahapan proses", "langkah proses", "nama proses", "aktivitas proses"],
        "en": ["process", "process step", "process name", "processing step", "step"],
    },

    # Karakteristik Bahan / RM & Kemas
    "raw_material_name": {
        "id": ["nama bahan baku", "nama bahan", "nama rm", "nama bahan baku / penolong", "nama produk"],
        "en": ["name of raw material", "raw material name", "name of material", "material name", "product name"],
    },
    "packaging_name": {
        "id": ["nama bahan kemas", "nama kemasan", "jenis kemasan", "bahan kemas"],
        "en": ["name of packaging material", "packaging material name", "packaging name", "type of packaging"],
    },
    "raw_material_desc": {
        "id": ["deskripsi bahan baku", "deskripsi bahan", "deskripsi rm", "uraian bahan"],
        "en": ["description of raw materials", "raw material description", "description of raw material", "material description"],
    },
    "packaging_desc": {
        "id": ["deskripsi bahan kemas", "deskripsi kemasan", "uraian bahan kemas"],
        "en": ["description of packaging materials", "packaging description", "packaging material description"],
    },
    "composition": {
        "id": [
            "informasi nutrisi & komposisi", "informasi nutisi & komposisi",
            "informasi nutrisi* & komposisi", "informasi nutisi)* & komposisi",
            "komposisi", "bahan penyusun", "informasi nutrisi", "ingredients",
        ],
        "en": [
            "nutritional information & composition", "nutritional information* & composition",
            "composition", "ingredients", "nutritional info",
        ],
    },
    "food_safety": {
        "id": ["karakteristik keamanan pangan", "keamanan pangan", "food safety characteristics"],
        "en": ["food safety characteristics", "food safety", "safety characteristics"],
    },
    "regulation": {
        "id": ["regulasi", "peraturan", "acuan regulasi", "dasar regulasi", "standar", "regulation"],
        "en": ["regulation", "regulations", "regulatory reference", "standard"],
    },
    "origin": {
        "id": ["asal", "origin", "negara asal", "sumber asal"],
        "en": ["origin", "country of origin", "source origin"],
    },
    "material_source": {
        "id": ["sumber materi", "material source", "sumber bahan"],
        "en": ["material source", "source of material", "source material"],
    },
    "production_method": {
        "id": ["metode produksi", "cara produksi", "proses produksi"],
        "en": ["production method", "method of production", "manufacturing process"],
    },
    "shelf_life": {
        "id": ["umur simpan", "masa simpan", "shelf life", "daya simpan", "kadaluarsa"],
        "en": ["shelf life", "storage life", "expiry period", "shelf-life"],
    },
    "storage_conditions": {
        "id": ["kondisi penyimpanan", "tempat penyimpanan", "penyimpanan", "suhu penyimpanan"],
        "en": ["storage conditions", "storage condition", "storage temperature", "storage"],
    },
    "packaging": {
        "id": ["kemasan", "packaging", "kemasan / packaging"],
        "en": ["packaging", "packaging type", "package"],
    },
    "label_information": {
        "id": [
            "informasi pada label", "informasi label", "labeling", "keterangan label",
            "informasi pada label (berkaitan dengan food safety, instruksi penanganan, preparasi, kegunaan)",
            "informasi pada label (berkaitan dengan food safety, instruksi, penanganan, preparasi, kegunaan)",
        ],
        "en": [
            "information on the label", "label information", "label info", "information on label",
            "information on the label (related to food safety, handling instructions, preparation, use)",
        ],
    },
    "distribution_method": {
        "id": ["metode distribusi", "cara distribusi", "pengiriman", "distribusi"],
        "en": ["distribution method", "method of distribution", "delivery method", "transportation"],
    },
    "supplier": {
        "id": ["supplier", "pemasok", "vendor", "nama supplier", "supplier (nama & lokasi)"],
        "en": ["supplier", "vendor", "supplier name", "source supplier", "supplier (name & location)"],
    },

    # CCP & OPRP Plan (HACCP)
    "ccp": {
        "id": ["ccp", "titik kendali kritis", "critical control point"],
        "en": ["ccp", "critical control point", "ccp number"],
    },
    "oprp": {
        "id": ["oprp", "prp operasional", "operational prerequisite program"],
        "en": ["oprp", "operational prp", "operational prerequisite programme"],
    },
    "controlled_hazards": {
        "id": ["bahaya yang dikendalikan", "bahaya terkendali", "bahaya dikendalikan"],
        "en": ["controlled hazards", "hazards to be controlled", "controlled hazard", "hazard controlled"],
    },
    "control_measures": {
        "id": ["tindakan pengendalian", "langkah pengendalian", "upaya pengendalian", "control measures"],
        "en": ["control measures", "control measure", "preventive measures", "controls"],
    },
    "critical_limit": {
        "id": ["critical limit", "batas kritis", "limit kritis"],
        "en": ["critical limit", "critical limits", "cl"],
    },
    "action_criteria": {
        "id": ["action criteria", "kriteria tindakan", "kriteria aksi"],
        "en": ["action criteria", "action criterion", "action limits"],
    },
    "monitoring": {
        "id": ["pemantauan", "monitoring", "pengawasan"],
        "en": ["monitoring", "surveillance", "check"],
    },
    "monitoring_what": {
        "id": ["apa", "(apa)", "parameter pemantauan", "apa yang dipantau"],
        "en": ["what", "(what)", "monitoring parameter", "what is monitored"],
    },
    "monitoring_where": {
        "id": ["dimana", "(dimana)", "lokasi pemantauan"],
        "en": ["where", "(where)", "location", "monitoring location"],
    },
    "monitoring_why": {
        "id": ["kenapa", "(kenapa)", "mengapa", "(mengapa)"],
        "en": ["why", "(why)", "reason"],
    },
    "monitoring_how": {
        "id": ["bagaimana", "(bagaimana)", "cara pemantauan", "metode pemantauan"],
        "en": ["how", "(how)", "method", "monitoring method"],
    },
    "monitoring_when": {
        "id": ["kapan", "(kapan)", "frekuensi pemantauan", "waktu pemantauan"],
        "en": ["when", "(when)", "frequency", "monitoring frequency"],
    },
    "monitoring_who": {
        "id": ["siapa", "(siapa)", "petugas pemantauan", "penanggung jawab pemantau"],
        "en": ["who", "(who)", "person in charge", "who monitors"],
    },
    "live_correction": {
        "id": ["koreksi langsung", "koreksi segera", "perbaikan langsung", "tindakan langsung"],
        "en": ["live correction", "immediate correction", "direct correction", "correction"],
    },
    "corrective_action": {
        "id": ["tindakan korektif", "aksi korektif", "tindakan perbaikan"],
        "en": ["corrective action", "corrective actions", "remedial action"],
    },
    "responsibility_authority": {
        "id": [
            "tanggung jawab dan wewenang", "tanggung jawab & wewenang",
            "wewenang dan tanggung jawab", "tanggung jawab", "tanggung jawab (siapa)",
        ],
        "en": [
            "responsibility and authority", "responsibility & authority",
            "responsibility", "authority", "responsibility (who)",
        ],
    },
    "documents_notes": {
        "id": [
            "dokumen / catatan", "dokumen/catatan", "dokumen / catatan / record",
            "dokumen/ catatan/ record", "rekaman", "catatan",
        ],
        "en": [
            "documents / notes", "documents/notes", "documents / notes / records",
            "documents/ notes/ records", "records", "documentation",
        ],
    },
    "validation": {
        "id": ["validasi", "validasi ccp"],
        "en": ["validation", "ccp validation"],
    },
    "verification": {
        "id": ["verifikasi", "verifikasi ccp", "kegiatan verifikasi"],
        "en": ["verification", "ccp verification", "verification activity"],
    },

    # Verification Planning HACCP
    "activities": {
        "id": ["aktifitas", "aktivitas", "kegiatan", "daftar kegiatan", "aktifitas (apa)", "aktivitas (apa)"],
        "en": ["activities", "activity", "verification activity", "activities list", "activities (what)"],
    },
    "department": {
        "id": ["departemen", "bagian", "divisi", "unit kerja", "departemen (dimana)"],
        "en": ["department", "dept", "division", "section", "department (where)"],
    },
    "objective": {
        "id": ["tujuan", "sasaran", "tujuan kegiatan", "tujuan (kenapa)", "tujuan (mengapa)"],
        "en": ["objective", "objectives", "purpose", "goal", "objective (why)"],
    },
    "method": {
        "id": ["metode", "cara", "teknik", "metode verifikasi", "metode (bagaimana)"],
        "en": ["method", "methods", "procedure", "verification method", "method (how)"],
    },
    "frequency": {
        "id": ["frekuensi", "periode", "jadwal", "kala waktu", "frekuensi (kapan)"],
        "en": ["frequency", "period", "schedule", "timing", "frequency (when)"],
    },

    # Analisa Bahaya Bahan & Proses (Hazard Analysis) - Parent Groups & Children
    "hazard_identification": {
        "id": ["hazard identification", "identifikasi bahaya", "bahaya keamanan pangan"],
        "en": ["hazard identification", "identification of hazards", "hazard id"],
    },
    "hazard_category": {
        "id": ["kategori bahaya", "kategori", "cate-gory", "category"],
        "en": ["hazard category", "category", "cate-gory", "category-gory"],
    },
    "hazard": {
        "id": ["bahaya", "hazard", "jenis bahaya", "uraian bahaya"],
        "en": ["hazard", "specific hazard", "hazard description"],
    },
    "hazard_source": {
        "id": ["sumber bahaya", "sumber", "source", "penyebab"],
        "en": ["source", "hazard source", "source of hazard", "origin of hazard"],
    },
    "acceptable_level": {
        "id": ["acceptable level in end product", "tingkat keberterimaan", "kadar yang dapat diterima", "tingkat yang dapat diterima"],
        "en": ["acceptable level in end product", "acceptable level", "acceptable level in the end product"],
    },
    "hazard_assessment": {
        "id": ["hazard assessment", "hazard assessement", "hazard assessment (q1)", "hazard assessement (q1)", "penilaian bahaya"],
        "en": ["hazard assessment", "hazard assessment (q1)", "hazard evaluation"],
    },
    "likelihood": {
        "id": ["likelihood of occurrence", "peluang kejadian", "kemungkinan terjadi", "peluang"],
        "en": ["likelihood of occurrence", "likelihood", "probability of occurrence"],
    },
    "severity": {
        "id": ["severity", "keparahan", "tingkat keparahan", "tingkat bahaya"],
        "en": ["severity", "severity of impact", "consequence"],
    },
    "risk": {
        "id": ["risk", "risk (significance)", "signifikansi", "risiko", "tingkat risiko"],
        "en": ["risk", "risk (significance)", "significance", "risk level"],
    },
    "failure_assessment": {
        "id": [
            "failure of control measure assessment", "failure of control measure assessment (q4)",
            "failure of control measure assessement (q4)", "penilaian kegagalan tindakan pengendalian",
        ],
        "en": [
            "failure of control measure assessment", "failure of control measure assessment (q4)",
            "failure assessment (q4)", "failure assessment (q2)",
        ],
    },
    "feasibility_assessment": {
        "id": [
            "control measure feasibility assessment", "control measure feasibility assessment (q5)",
            "control measure feasibility assessement (q5)", "kelayakan tindakan pengendalian",
        ],
        "en": [
            "control measure feasibility assessment", "control measure feasibility assessment (q5)",
            "feasibility assessment",
        ],
    },
    "control_measure_selection": {
        "id": ["control measure selection & categorization", "pemilihan & kategorisasi tindakan pengendalian"],
        "en": ["control measure selection & categorization", "control measure selection and categorization"],
    },
    "measurable_observable": {
        "id": ["measurable/ observable?", "dapat diukur/diamati?", "measurable / observable"],
        "en": ["measurable/ observable?", "measurable/observable?", "measurable or observable?"],
    },
    "timely_detection": {
        "id": ["timely detection?", "deteksi tepat waktu?", "timely detection"],
        "en": ["timely detection?", "timely detection", "detection on time?"],
    },
    "timely_correction": {
        "id": ["timely correction?", "koreksi tepat waktu?", "timely correction"],
        "en": ["timely correction?", "timely correction", "correction on time?"],
    },
    "oprp_ccp_classification": {
        "id": ["oprp/ccp", "klasifikasi oprp/ccp", "status oprp/ccp"],
        "en": ["oprp/ccp", "oprp / ccp", "classification oprp/ccp"],
    },
    "decision_tree": {
        "id": ["decision tree", "pohon keputusan"],
        "en": ["decision tree", "codex decision tree"],
    },
    "q1": {"id": ["q1"], "en": ["q1"]},
    "q2": {"id": ["q2"], "en": ["q2"]},
    "q3": {"id": ["q3"], "en": ["q3"]},
    "q4": {"id": ["q4"], "en": ["q4"]},
    "q5": {"id": ["q5"], "en": ["q5"]},
}

# Sheet Name Translation Mapping (bidirectional lookup supported)
SHEET_TRANSLATIONS: Dict[str, List[str]] = {
    "pasteurisasi": ["pasteurization", "pasteurize", "pasteurizing"],
    "repack produk i": ["repack product i", "repack product 1", "repacking product i"],
    "repack produk ii": ["repack product ii", "repack product 2", "repacking product ii"],
    "repack tepung": ["repack flour", "repacking flour", "flour repack"],
    "penerimaan minyak": ["oil receipts", "oil receiving", "oil receipt"],
    "kompresor": ["compressor", "air compressor"],
    "boiler": ["boiler", "steam boiler"],
    "wtp": ["wtp", "water treatment plant"],
    "seasoned surimi": ["seasoned surimi", "seasoned surimi process"],
    "boiling": ["boiling", "boil"],
    "frying": ["frying", "fry"],
    "frying odeng": ["frying odeng", "odeng frying"],
    "steam i": ["steam i", "steam 1"],
    "steam ii": ["steam ii", "steam 2"],
    "steam iii": ["steam iii", "steam 3"],
    "grill": ["grill", "grilling"],
    "rte (eomuk)": ["rte (eomuk)", "rte eomuk"],
    "rte (crabstick)": ["rte (crabstick)", "rte crabstick"],
    "rte (chikuwa)": ["rte (chikuwa)", "rte chikuwa"],
    "frozen seasoned surimi": ["frozen seasoned surimi"],
    "table 1": ["table 1", "tabel 1"],
    "table 2": ["table 2", "tabel 2"],
    "verification planning": ["verification planning", "perencanaan verifikasi"],
    "packaging": ["packaging", "packaging material", "bahan kemas"],
    "bahan baku": ["raw material", "raw materials"],
    "lampiran 1": ["appendix 1"],
    "lampiran 2": ["appendix 2"],
    "lampiran 3": ["appendix 3"],
}
