"""
Aplikasi Streamlit: Penggabungan Excel Karakteristik RM (Bahasa Indonesia + English).

Jalankan:  streamlit run app.py
"""

import pandas as pd
import streamlit as st

from bilingual_merger import OUTPUT_FILENAME, ValidationError, process_excel, get_output_filename

st.set_page_config(page_title="Penggabung Excel Bilingual", page_icon="📑", layout="wide")

st.markdown(
    """
    <style>
    /* Berikan jarak aman dari navbar atas Streamlit agar judul tidak terpotong */
    .block-container {
        padding-top: 5rem !important;
        padding-bottom: 3rem !important;
    }
    .app-title {
        font-size: 2.15rem;
        font-weight: 700;
        margin-top: 0.5rem;
        margin-bottom: 0.25rem;
        line-height: 1.35;
    }
    .app-sub {
        color: #9ca3af;
        font-size: 1.05rem;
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

st.markdown('<p class="app-title">📑 Penggabung Excel Bilingual — Karakteristik Bahan Baku & Kemasan</p>',
            unsafe_allow_html=True)
st.markdown('<p class="app-sub">Menggabungkan file Bahasa Indonesia dan Bahasa Inggris (Karakteristik Bahan Baku, '
            'Penolong, BTP, maupun Bahan Kemas) menjadi format '
            '<b>Bahasa Indonesia / <i>English</i></b> (bagian teks Bahasa Inggris otomatis diformat <i>italic</i>) '
            'dengan menyesuaikan struktur kolom & header secara dinamis serta mempertahankan layout Excel asli.</p>',
            unsafe_allow_html=True)

with st.sidebar:
    st.header("⚙️ Pengaturan")
    include_header = st.checkbox("Gabungkan juga baris judul kolom (header)", value=True,
                                 help="Baris header (NO, Nama Bahan Baku, ...) ikut dibuat bilingual.")
    st.divider()
    st.markdown(
        "**Aturan penggabungan:**\n"
        "1. ID & EN ada → `ID / `*`EN`*\n"
        "2. ID sudah bilingual → dipertahankan\n"
        "3. ID bilingual + EN tambahan → dipertahankan\n"
        "4. EN kosong → ID saja\n"
        "5. ID kosong → *EN* saja\n"
        "6. Keduanya kosong → kosong\n"
        "7. Isi sama → ditulis sekali\n\n"
        "✨ **Khusus Bahasa Inggris diformat miring (*italic*)** secara otomatis menggunakan Excel Rich Text.\n\n"
        "Baris dicocokkan otomatis berdasarkan **nomor urut (NO)** bahan baku / bahan kemas. "
        "Posisi kolom & baris header dideteksi secara dinamis.\n\n"
        "Tidak ada penerjemahan otomatis."
    )

# ---------------------------------------------------------------- Bagian 1: Upload
st.subheader("1️⃣ Upload File")
c1, c2 = st.columns(2)
with c1:
    id_file = st.file_uploader("Upload File Excel Bahasa Indonesia", type=["xlsx"], key="id_file")
    if id_file:
        if ".id.en" in id_file.name.lower() or ".en." in id_file.name.lower():
            st.warning(f"⚠️ {id_file.name} (Tampaknya file Bahasa Inggris, sistem akan otomatis menukar posisinya)")
        else:
            st.success(f"✅ {id_file.name}")
with c2:
    en_file = st.file_uploader("Upload File Excel Bahasa Inggris", type=["xlsx"], key="en_file")
    if en_file:
        st.success(f"✅ {en_file.name}")

# ---------------------------------------------------------------- Bagian 2: Proses
st.subheader("2️⃣ Proses Penggabungan")
ready = bool(id_file and en_file)
if not ready:
    st.info("Unggah kedua file terlebih dahulu untuk mengaktifkan proses penggabungan.")

if st.button("PROSES PENGGABUNGAN EXCEL", type="primary", disabled=not ready, use_container_width=True):
    bar = st.progress(0, text="Memulai…")
    try:
        result = process_excel(
            id_file.getvalue(), en_file.getvalue(),
            id_name=id_file.name, en_name=en_file.name,
            include_header=include_header,
            progress=lambda p, msg: bar.progress(int(p * 100), text=msg),
        )
        st.session_state["result"] = result
        st.session_state["source_names"] = (id_file.name, en_file.name)
    except ValidationError as exc:
        bar.empty()
        st.session_state.pop("result", None)
        st.error(f"❌ Validasi gagal: {exc}")
    except Exception as exc:  # pragma: no cover
        bar.empty()
        st.session_state.pop("result", None)
        st.exception(exc)

result = st.session_state.get("result")
if result and st.session_state.get("source_names") == ((id_file.name, en_file.name) if ready else None):
    # ------------------------------------------------------------ Bagian 3: Ringkasan
    st.subheader("3️⃣ Ringkasan Hasil")
    s = result.stats
    m = st.columns(6)
    m[0].metric("Sheet diproses", s.get("sheets_processed", 0))
    m[1].metric("Item bahan diperiksa", s.get("materials_checked", 0))
    m[2].metric("Sel dilengkapi", s.get("cells_completed", 0))
    m[3].metric("Sudah bilingual (dilewati)", s.get("bilingual_skip", 0))
    m[4].metric("Sel kosong", s.get("empty", 0))
    m[5].metric("Data tanpa pasangan", s.get("unmatched_rows", 0) + s.get("sheets_unmatched", 0))
    st.caption(f"Isi sama (ditulis sekali): {s.get('same', 0)} • Hanya Indonesia (EN kosong): "
               f"{s.get('id_only', 0)} • Diisi dari Inggris (ID kosong): {s.get('en_only', 0)} • "
               f"Sheet dicocokkan: " + ", ".join(f"'{a}' ↔ '{b}'" for a, b in result.sheet_pairs))

    if result.errors:
        for e in result.errors:
            st.error(e)
    if result.warnings:
        with st.expander(f"⚠️ Peringatan ({len(result.warnings)})", expanded=True):
            for w in result.warnings:
                st.warning(w)
    else:
        st.success("Tidak ada peringatan: semua sheet dan nomor bahan baku memiliki pasangan.")

    tab1, tab2, tab3 = st.tabs(["Detail per sheet", "Pratinjau perubahan", "Verifikasi format"])
    with tab1:
        st.dataframe(pd.DataFrame(result.sheet_details), use_container_width=True, hide_index=True)
    with tab2:
        if result.preview_rows:
            df = pd.DataFrame(result.preview_rows)
            sheets = ["(Semua)"] + sorted(df["Sheet"].unique())
            pick = st.selectbox("Filter sheet", sheets)
            if pick != "(Semua)":
                df = df[df["Sheet"] == pick]
            st.dataframe(df, use_container_width=True, hide_index=True, height=420)
        else:
            st.info("Tidak ada sel yang diubah.")
    with tab3:
        for line in result.format_report:
            st.write("• " + line)

    # ------------------------------------------------------------ Bagian 4: Download
    st.subheader("4️⃣ Download Hasil")
    dl_filename = get_output_filename(id_file.name if id_file else None)
    st.download_button(
        f"DOWNLOAD HASIL EXCEL ({dl_filename})",
        data=result.output_bytes,
        file_name=dl_filename,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        use_container_width=True,
    )
