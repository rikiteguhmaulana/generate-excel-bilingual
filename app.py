"""
Aplikasi Streamlit: Intelligent Excel Bilingual Merger (Multi-Format Excel Analysis).
Menganalisis, memetakan secara semantik, dan menggabungkan dokumen Excel dwibahasa
(Indonesia + English) dari berbagai macam struktur, header bertingkat, dan format.

Jalankan:  streamlit run app.py
"""

import pandas as pd
import streamlit as st

from bilingual_merger import (
    ValidationError,
    process_excel,
    get_output_filename,
    get_audit_filename,
    analyze_uploaded_files,
)

st.set_page_config(
    page_title="Intelligent Excel Bilingual Merger",
    page_icon="📑",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown(
    """
    <style>
    .block-container {
        padding-top: 3.5rem !important;
        padding-bottom: 3rem !important;
    }
    .app-title {
        font-size: 2.1rem;
        font-weight: 700;
        margin-top: 0.2rem;
        margin-bottom: 0.2rem;
        line-height: 1.3;
    }
    .app-sub {
        color: #9ca3af;
        font-size: 1.0rem;
        margin-top: 0.2rem;
        margin-bottom: 1.5rem;
        line-height: 1.5;
    }
    div.stButton > button, div.stDownloadButton > button {
        font-weight: 700;
        height: 3rem;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

st.markdown(
    '<p class="app-title">📑 Intelligent Excel Bilingual Merger (Multi-Format Excel Analysis)</p>',
    unsafe_allow_html=True,
)
st.markdown(
    '<p class="app-sub">Sistem otomatis analisis profil dokumen, deteksi header tunggal &amp; bertingkat, '
    'pemetaan semantik kolom Indonesia ↔ Inggris, penanganan baris lanjutan (<i>continuation rows</i>) &amp; '
    'sheet lampiran, serta ekspor dwibahasa dengan format <b>Bahasa Indonesia / <i>English</i></b> '
    '(teks Inggris berformat <i>italic</i>) dan laporan audit kualitas lengkap.</p>',
    unsafe_allow_html=True,
)

# ---------------------------------------------------------------- Sidebar
with st.sidebar:
    st.header("⚙️ Pengaturan & Panduan")
    include_header = st.checkbox(
        "Gabungkan juga judul tabel & baris header",
        value=True,
        help="Judul banner tabel dan baris header (baik single maupun multi-level) akan ikut dibuat dwibahasa.",
    )
    st.divider()
    st.markdown(
        "**Kemampuan Analisis Cerdas:**\n"
        "- 🧠 **Deteksi Bahasa & Profil Otomatis**: Mengenali jenis dokumen (CCP/OPRP, Verification Planning, Analisa Bahaya, RM, Kemasan) dan otomatis memperbaiki jika file ID/EN terbalik.\n"
        "- 📑 **Multi-Sheet & Fuzzy Name**: Mencocokkan nama sheet berbeda kapitalisasi/bahasa (*Seasoned SUrimi* ↔ *Seasoned Surimi*, *Pasteurisasi* ↔ *Pasteurization*).\n"
        "- 🔍 **Multi-Level Headers**: Deteksi parent + subheader (*What/Where/Why/How/When/Who*, *Hazard Assessment Q1/Q4/Q5*) tanpa salah jodoh.\n"
        "- 🔗 **Row & Continuation Rows**: Mendukung penomoran formula (`=B11+1`), penomoran berulang antar seksi (RM & PM), dan baris lanjutan multi-baris.\n"
        "- 🔤 **Format Rich Text Rapi**: Teks Inggris miring (*italic*), format 5W1H per poin, dan format ukuran kemasan per baris.\n"
        "- 📊 **Audit & Reporting**: Menghasilkan file audit `<NAME>_AUDIT.xlsx` 4-sheet."
    )

# ---------------------------------------------------------------- Session State
if "custom_mappings" not in st.session_state:
    st.session_state["custom_mappings"] = {}  # {sheet_name: {id_col_idx: en_col_idx}}
if "analysis_cache" not in st.session_state:
    st.session_state["analysis_cache"] = None
if "cached_file_keys" not in st.session_state:
    st.session_state["cached_file_keys"] = None

# ---------------------------------------------------------------- Bagian 1: Upload File
st.subheader("1️⃣ Upload File Excel")
c1, c2 = st.columns(2)
with c1:
    id_file = st.file_uploader("Upload File Excel Bahasa Indonesia (Template Acuan)", type=["xlsx"], key="id_file")
    if id_file:
        if ".id.en" in id_file.name.lower() or ".en." in id_file.name.lower():
            st.warning(f"⚠️ {id_file.name} (Tampaknya file Bahasa Inggris, sistem akan otomatis menukar posisinya)")
        else:
            st.success(f"✅ {id_file.name} ({id_file.size / 1024:.1f} KB)")
with c2:
    en_file = st.file_uploader("Upload File Excel Bahasa Inggris (Sumber Terjemahan)", type=["xlsx"], key="en_file")
    if en_file:
        st.success(f"✅ {en_file.name} ({en_file.size / 1024:.1f} KB)")

ready = bool(id_file and en_file)

# ---------------------------------------------------------------- Bagian 2: Analisis Struktur & Pemetaan
if ready:
    current_file_keys = (id_file.name, id_file.size, en_file.name, en_file.size)
    if st.session_state["cached_file_keys"] != current_file_keys:
        with st.spinner("Menganalisis profil dokumen, struktur sheet, header bertingkat, dan pencocokan baris..."):
            try:
                report = analyze_uploaded_files(
                    id_file.getvalue(),
                    en_file.getvalue(),
                    id_name=id_file.name,
                    en_name=en_file.name,
                )
                st.session_state["analysis_cache"] = report
                st.session_state["cached_file_keys"] = current_file_keys
                st.session_state["custom_mappings"] = {}
                st.session_state.pop("result", None)
            except Exception as e:
                st.error(f"Gagal menganalisis file Excel: {e}")
                st.session_state["analysis_cache"] = None

report = st.session_state.get("analysis_cache")

if report and ready:
    st.divider()
    st.subheader("2️⃣ Analisis Struktur & Pemetaan Kolom")

    st.info(f"🧠 **Profil Dokumen Terdeteksi:** {report.document_profile}")
    for gw in report.global_warnings:
        st.warning(f"⚠️ {gw}")

    # Metrics Ringkasan Analisis
    total_est_rows = sum(sa.matched_rows_est for sa in report.sheet_analyses.values())
    total_est_cont = sum(sa.continuation_rows_est for sa in report.sheet_analyses.values())
    m_cols = st.columns(5)
    m_cols[0].metric("Sheet Cocok (ID / EN)", f"{report.matched_sheets_count} ({report.total_id_sheets}/{report.total_en_sheets})")
    m_cols[1].metric("Rata-rata Keyakinan", f"{report.overall_confidence:.1f}%")
    m_cols[2].metric("Estimasi Baris Cocok", total_est_rows)
    m_cols[3].metric("Baris Lanjutan", total_est_cont)
    m_cols[4].metric("Item Perlu Ditinjau", len(report.flagged_items))

    # Tinjauan Pencocokan Sheet
    with st.expander("📑 Daftar Pencocokan Sheet & Struktur Tabel", expanded=True):
        sm_rows = []
        for s_id, sa in report.sheet_analyses.items():
            sm = sa.sheet_match
            hdr_id = f"Baris {sa.id_table.header_start_row}–{sa.id_table.header_end_row}" if sa.id_table else "-"
            hdr_en = f"Baris {sa.en_table.header_start_row}–{sa.en_table.header_end_row}" if sa.en_table else "-"
            cols_cnt = len(sa.id_table.columns) if sa.id_table else 0
            sm_rows.append({
                "Sheet Indonesia": sm.id_name,
                "Sheet Inggris": sm.en_name or "(Tidak ada pasangan)",
                "Mode": sa.mode,
                "Header ID": hdr_id,
                "Header EN": hdr_en,
                "Kolom": cols_cnt,
                "Baris Cocok": sa.matched_rows_est,
                "Baris Lanjutan": sa.continuation_rows_est,
                "Keyakinan": f"{sm.confidence:.1f}%",
                "Status": sm.status,
            })
        st.dataframe(pd.DataFrame(sm_rows), use_container_width=True, hide_index=True)

    # Inspektur Pemetaan Kolom per Sheet
    matched_sheets = list(report.sheet_analyses.keys())
    if matched_sheets:
        selected_sheet = st.selectbox("Pilih Sheet untuk Memeriksa Pemetaan Kolom:", matched_sheets)
        sa = report.sheet_analyses[selected_sheet]

        if sa.mode == "Non-Tabel / Lampiran":
            st.success(
                f"ℹ️ Sheet **{selected_sheet}** terdeteksi sebagai **Non-Tabel / Lampiran** "
                f"(diagram/judul/matriks). Sel teks akan digabungkan otomatis berdasarkan kesesuaian koordinat tanpa merusak gambar atau layout."
            )
        elif sa.header_mapping and sa.id_table and sa.en_table:
            hm_rows = []
            for m in sa.header_mapping.mappings:
                custom_en_idx = st.session_state["custom_mappings"].get(selected_sheet, {}).get(m.id_col.col_idx)
                if custom_en_idx is not None:
                    if custom_en_idx == 0:
                        en_hdr_disp = "(Diabaikan Manual)"
                        en_col_disp = "-"
                        status_disp = "Manual"
                        conf_disp = "100.0%"
                        method_disp = "Override Manual"
                    else:
                        target_col = next((c for c in sa.en_table.columns if c.col_idx == custom_en_idx), None)
                        en_hdr_disp = target_col.text if target_col else f"Col {custom_en_idx}"
                        en_col_disp = target_col.col_letter if target_col else str(custom_en_idx)
                        status_disp = "Manual"
                        conf_disp = "100.0%"
                        method_disp = "Override Manual"
                else:
                    en_hdr_disp = m.en_header_text or "(Belum Dipetakan)"
                    en_col_disp = m.en_col_letter or "-"
                    status_disp = m.status
                    conf_disp = f"{m.confidence:.1f}%"
                    method_disp = m.match_reason

                hm_rows.append({
                    "Kolom ID": m.id_col_letter,
                    "Header Indonesia": m.id_header_text,
                    "Kolom EN": en_col_disp,
                    "Header Inggris": en_hdr_disp,
                    "Tingkat Keyakinan": conf_disp,
                    "Status": status_disp,
                    "Metode": method_disp,
                })

            st.dataframe(pd.DataFrame(hm_rows), use_container_width=True, hide_index=True)

            # Manual Mapping Override Controls
            with st.expander(f"🛠️ Sesuaikan Pemetaan Kolom Manual ({selected_sheet})", expanded=False):
                st.caption("Ubah pasangan kolom Inggris jika pemetaan otomatis dirasa kurang sesuai:")
                en_options = [("(Otomatis)", None), ("(Jangan Petakan / Abaikan)", 0)]
                for c_en in sa.en_table.columns:
                    en_options.append((f"Kolom {c_en.col_letter} : {c_en.text}", c_en.col_idx))

                opt_labels = [opt[0] for opt in en_options]
                opt_values = [opt[1] for opt in en_options]

                for id_col in sa.id_table.columns:
                    current_override = st.session_state["custom_mappings"].get(selected_sheet, {}).get(id_col.col_idx)
                    if current_override is None:
                        default_idx = 0
                    elif current_override == 0:
                        default_idx = 1
                    else:
                        try:
                            default_idx = opt_values.index(current_override)
                        except ValueError:
                            default_idx = 0

                    c_label, c_sel = st.columns([2, 3])
                    with c_label:
                        st.markdown(f"**Kolom {id_col.col_letter}** — `{id_col.text}`")
                    with c_sel:
                        picked_idx = st.selectbox(
                            f"Pasangan Inggris untuk Kolom {id_col.col_letter}",
                            range(len(opt_labels)),
                            format_func=lambda i: opt_labels[i],
                            index=default_idx,
                            key=f"map_{selected_sheet}_{id_col.col_idx}",
                            label_visibility="collapsed",
                        )
                        chosen_val = opt_values[picked_idx]
                        if selected_sheet not in st.session_state["custom_mappings"]:
                            st.session_state["custom_mappings"][selected_sheet] = {}
                        if chosen_val is None:
                            st.session_state["custom_mappings"][selected_sheet].pop(id_col.col_idx, None)
                        else:
                            st.session_state["custom_mappings"][selected_sheet][id_col.col_idx] = chosen_val

    if report.flagged_items:
        with st.expander(f"⚠️ Catatan Validasi & Review ({len(report.flagged_items)})", expanded=False):
            st.dataframe(pd.DataFrame(report.flagged_items), use_container_width=True, hide_index=True)

# ---------------------------------------------------------------- Bagian 3: Tombol Proses
st.divider()
st.subheader("3️⃣ Eksekusi Penggabungan Excel")
if not ready:
    st.info("Unggah kedua file Excel terlebih dahulu untuk mengaktifkan proses penggabungan.")

if st.button("PROSES PENGGABUNGAN EXCEL", type="primary", disabled=not ready, use_container_width=True):
    bar = st.progress(0, text="Memulai penggabungan bilingual...")
    try:
        active_custom_maps = {
            k: v for k, v in st.session_state.get("custom_mappings", {}).items() if v
        }
        res = process_excel(
            id_file.getvalue(),
            en_file.getvalue(),
            id_name=id_file.name,
            en_name=en_file.name,
            include_header=include_header,
            progress=lambda p, msg: bar.progress(int(p * 100), text=msg),
            custom_header_mappings=active_custom_maps if active_custom_maps else None,
        )
        st.session_state["result"] = res
        st.session_state["source_names"] = (id_file.name, en_file.name)
        bar.empty()
    except ValidationError as exc:
        bar.empty()
        st.session_state.pop("result", None)
        st.error(f"❌ Validasi gagal: {exc}")
    except Exception as exc:
        bar.empty()
        st.session_state.pop("result", None)
        st.exception(exc)

# ---------------------------------------------------------------- Bagian 4: Ringkasan Hasil & Download
res = st.session_state.get("result")
if res and st.session_state.get("source_names") == ((id_file.name, en_file.name) if ready else None):
    st.divider()
    st.subheader("4️⃣ Ringkasan Hasil Penggabungan")
    s = res.stats
    m = st.columns(6)
    m[0].metric("Sheet Diproses", s.get("sheets_processed", 0))
    m[1].metric("Baris Data", s.get("materials_checked", 0))
    m[2].metric("Baris Lanjutan", s.get("continuation_rows", 0))
    m[3].metric("Sel Dilengkapi", s.get("cells_completed", 0))
    m[4].metric("Sudah Bilingual", s.get("bilingual_skip", 0))
    m[5].metric("Tanpa Pasangan", s.get("unmatched_rows", 0) + s.get("sheets_unmatched", 0))

    if res.errors:
        for e in res.errors:
            st.error(e)
    if res.warnings:
        with st.expander(f"⚠️ Peringatan ({len(res.warnings)})", expanded=False):
            for w in res.warnings:
                st.warning(w)
    else:
        st.success("✅ Tidak ada peringatan: seluruh sheet, kolom, dan baris berhasil dipasangkan dengan akurat.")

    tab1, tab2, tab3 = st.tabs(["Detail per sheet", "Pratinjau perubahan", "Verifikasi format asli"])
    with tab1:
        st.dataframe(pd.DataFrame(res.sheet_details), use_container_width=True, hide_index=True)
    with tab2:
        if res.preview_rows:
            df = pd.DataFrame(res.preview_rows)
            sheets = ["(Semua)"] + sorted(df["Sheet"].unique())
            pick = st.selectbox("Filter Sheet:", sheets)
            if pick != "(Semua)":
                df = df[df["Sheet"] == pick]
            st.dataframe(df, use_container_width=True, hide_index=True, height=400)
        else:
            st.info("Tidak ada sel yang diubah.")
    with tab3:
        for line in res.format_report:
            st.write("• " + line)

    # ------------------------------------------------------------ Download Section
    st.subheader("5️⃣ Download Hasil & Laporan Audit")
    dl_col1, dl_col2 = st.columns(2)
    base_id_name = en_file.name if (report and report.was_swapped) else (id_file.name if id_file else None)
    dl_filename = get_output_filename(base_id_name)
    audit_filename = get_audit_filename(base_id_name)

    with dl_col1:
        st.download_button(
            f"📥 DOWNLOAD HASIL EXCEL ({dl_filename})",
            data=res.output_bytes,
            file_name=dl_filename,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True,
        )

    with dl_col2:
        if res.audit_bytes:
            st.download_button(
                f"📊 DOWNLOAD LAPORAN AUDIT ({audit_filename})",
                data=res.audit_bytes,
                file_name=audit_filename,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )
        else:
            st.button("Laporan Audit Tidak Tersedia", disabled=True, use_container_width=True)
