import streamlit as st
import tempfile
from pathlib import Path

from processors.buat_perencanaan import run


st.set_page_config(
    page_title="Template Perencanaan",
    page_icon="📊",
    layout="wide"
)

st.title("📊 Generator Kinerja Wilayah")
st.caption("Membuat file Kinerja Wilayah berdasarkan template dan data realisasi.")

st.divider()

st.subheader("1. Upload file")

col1, col2 = st.columns(2)

with col1:
    file_template = st.file_uploader(
        "Upload TEMPLATE SEP.xlsx",
        type=["xlsx"],
        key="template"
    )

with col2:
    file_data = st.file_uploader(
        "Upload data sepwilayah.xlsx",
        type=["xlsx"],
        key="data"
    )

st.divider()

st.subheader("2. Nama file output")
nama_output = st.text_input(
    "Nama file hasil",
    value="Kinerja wilayah 092026.xlsx"
)

if not nama_output.lower().endswith(".xlsx"):
    nama_output += ".xlsx"

st.divider()

if st.button("🚀 Proses Kinerja Wilayah", type="primary", use_container_width=True):
    if file_template is None or file_data is None:
        st.error("Silakan upload kedua file Excel terlebih dahulu.")
    else:
        try:
            with st.spinner("Sedang membuat file Kinerja Wilayah..."):
                with tempfile.TemporaryDirectory() as temp_dir:
                    temp_path = Path(temp_dir)

                    path_template = temp_path / "TEMPLATE_SEP.xlsx"
                    path_data = temp_path / "data_sepwilayah.xlsx"
                    path_output = temp_path / nama_output

                    path_template.write_bytes(file_template.getvalue())
                    path_data.write_bytes(file_data.getvalue())

                    run(
                        file_template=path_template,
                        file_data=path_data,
                        file_output=path_output
                    )

                    if not path_output.exists():
                        raise FileNotFoundError("File output tidak ditemukan.")

                    hasil = path_output.read_bytes()

            st.success("File Kinerja Wilayah berhasil dibuat!")

            st.download_button(
                label="⬇️ Download Kinerja Wilayah",
                data=hasil,
                file_name=nama_output,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )

        except Exception as e:
            st.error(f"Terjadi kesalahan: {e}")
            st.exception(e)

st.divider()
st.caption("Template Perencanaan | MIS Data Processing")
