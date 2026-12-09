"""
Web UI for PV Technical-Descriptive Report Generator (NOM-001-SEDE-2012)
Run locally: streamlit run app_web.py
Deploy free: https://share.streamlit.io
"""

import os
import tempfile
import streamlit as st

from generar_memoria_tecnica import run_pipeline

st.set_page_config(
    page_title="PV Technical Report Generator",
    page_icon="☀️",
    layout="centered",
)

st.title("PV Technical Report Generator")
st.caption("Generates a NOM-001-SEDE-2012 Word (.docx) report from your calculation spreadsheet and single-line diagram.")

excel_file = st.file_uploader(
    "1. Calculation Spreadsheet (.xlsx, .xlsm, or .pdf)",
    type=["xlsx", "xlsm", "pdf"],
)
sld_file = st.file_uploader(
    "2. Single-Line Diagram (.pdf)",
    type=["pdf"],
)

col1, col2 = st.columns(2)
with col1:
    firm_name = st.text_input("Engineering Firm (optional)", value="Proenergy Energía Renovable")
with col2:
    author_name = st.text_input("Author / Engineer (optional)", value="")

client_name = st.text_input("Client Name (optional)", value="")
output_name = st.text_input("Output File Name", value="Memoria_Tecnica_Descriptiva.docx")

if st.button("Generate Technical Report", type="primary", use_container_width=True):
    if not excel_file or not sld_file:
        st.warning("Please upload both the calculation file and the single-line diagram PDF.")
    else:
        with st.spinner("Generating Word report..."):
            try:
                with tempfile.TemporaryDirectory() as tmpdir:
                    excel_ext = os.path.splitext(excel_file.name)[1]
                    excel_path = os.path.join(tmpdir, f"calc{excel_ext}")
                    sld_path = os.path.join(tmpdir, "sld.pdf")
                    out_filename = output_name.strip() or "Memoria_Tecnica_Descriptiva.docx"
                    if not out_filename.lower().endswith(".docx"):
                        out_filename += ".docx"
                    out_path = os.path.join(tmpdir, out_filename)

                    with open(excel_path, "wb") as f:
                        f.write(excel_file.getbuffer())
                    with open(sld_path, "wb") as f:
                        f.write(sld_file.getbuffer())

                    run_pipeline(
                        excel_path,
                        sld_path,
                        out_path,
                        client_name=client_name.strip() or None,
                        engineering_firm=firm_name.strip() or None,
                        prepared_by=author_name.strip() or None,
                    )

                    with open(out_path, "rb") as f:
                        docx_bytes = f.read()

                st.success("Report generated successfully!")
                st.download_button(
                    label="Download Word Report (.docx)",
                    data=docx_bytes,
                    file_name=out_filename,
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    use_container_width=True,
                )
            except Exception as exc:
                st.error(f"Error generating report: {exc}")