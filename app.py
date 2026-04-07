"""Web UI: upload multiple Excel files, download one consolidated workbook."""

import io
import tempfile
from pathlib import Path

import streamlit as st

from consolidate import consolidate_streams
from native_excel_merge import merge_with_excel_native

st.set_page_config(page_title="Excel consolidator", page_icon="📑", layout="centered")
st.title("Excel consolidator")
st.caption(
    "Use **`.xlsx` / `.xlsm`** for a true merge: formulas, formatting, filters, "
    "and most sheet content are copied as-is. Output is **`.xlsx`** (macros, charts, "
    "and images are not carried over). **`.xls` / `.csv`** are data-only—save as "
    "`.xlsx` in Excel first if you need formulas and styles."
)

uploaded = st.file_uploader(
    "Spreadsheet files",
    type=["xlsx", "xls", "csv"],
    accept_multiple_files=True,
)

engine = st.selectbox(
    "Merge engine",
    options=["python", "excel_native_local"],
    index=0,
    help=(
        "'python' works on Streamlit Cloud. 'excel_native_local' uses Microsoft "
        "Excel via xlwings for highest fidelity and only works on your local machine."
    ),
)

align_mode = st.selectbox(
    "Alignment (optional)",
    options=["none", "left", "center", "right"],
    index=0,
    help="Keep 'none' to preserve source alignment as much as possible.",
    disabled=engine != "python",
)

if uploaded:
    if any(Path(f.name).suffix.lower() == ".xls" for f in uploaded):
        st.warning(
            "Legacy **.xls** files are converted from values only (formulas and "
            "formatting are not preserved). Use **Save As → .xlsx** in Excel for "
            "full fidelity."
        )
    if st.button("Consolidate", type="primary"):
        pairs = []
        for uf in uploaded:
            data = uf.getvalue()
            pairs.append((uf.name, io.BytesIO(data)))

        with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as tmp:
            out = Path(tmp.name)

        try:
            if engine == "excel_native_local":
                temp_inputs: list[Path] = []
                with tempfile.TemporaryDirectory() as d:
                    temp_dir = Path(d)
                    for uf in uploaded:
                        p = temp_dir / uf.name
                        p.write_bytes(uf.getvalue())
                        temp_inputs.append(p)
                    n = merge_with_excel_native(temp_inputs, out)
            else:
                n = consolidate_streams(pairs, out, align_mode=align_mode)
            blob = out.read_bytes()
            st.success(f"Created workbook with **{n}** sheet(s).")
            st.download_button(
                label="Download consolidated.xlsx",
                data=blob,
                file_name="consolidated.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
        except Exception as exc:
            st.error(f"Could not consolidate files: {exc}")
        finally:
            out.unlink(missing_ok=True)

st.divider()
st.markdown(
    "**CLI:** `python cli.py file1.xlsx data.csv -o merged.xlsx`"
)
