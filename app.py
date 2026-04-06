"""Web UI: upload multiple Excel files, download one consolidated workbook."""

import io
import tempfile
from pathlib import Path

import streamlit as st

from consolidate import consolidate_streams

st.set_page_config(page_title="Excel consolidator", page_icon="📑", layout="centered")
st.title("Excel consolidator")
st.caption(
    "Upload `.xlsx`, `.xls`, and/or `.csv` files. Each Excel sheet and each CSV "
    "becomes its own tab in one downloadable workbook."
)

uploaded = st.file_uploader(
    "Spreadsheet files",
    type=["xlsx", "xls", "csv"],
    accept_multiple_files=True,
)

if uploaded:
    if st.button("Consolidate", type="primary"):
        pairs = []
        for uf in uploaded:
            data = uf.getvalue()
            pairs.append((uf.name, io.BytesIO(data)))

        with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as tmp:
            out = Path(tmp.name)

        try:
            n = consolidate_streams(pairs, out)
            blob = out.read_bytes()
            st.success(f"Created workbook with **{n}** sheet(s).")
            st.download_button(
                label="Download consolidated.xlsx",
                data=blob,
                file_name="consolidated.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
        finally:
            out.unlink(missing_ok=True)

st.divider()
st.markdown(
    "**CLI:** `python cli.py file1.xlsx data.csv -o merged.xlsx`"
)
