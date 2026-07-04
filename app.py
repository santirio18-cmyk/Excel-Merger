"""Web UI: upload multiple Excel files, download one consolidated workbook."""

import io
import tempfile
from pathlib import Path

import streamlit as st

from consolidate import consolidate_streams
from native_excel_merge import merge_with_excel_native

st.set_page_config(
    page_title="Excel Merger Pro",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="collapsed"
)

st.markdown("""
<style>
    .main {
        background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
        padding: 2rem;
    }
    .stApp {
        background: transparent;
    }
    div.block-container {
        padding-top: 2rem;
        padding-bottom: 2rem;
        background: white;
        border-radius: 20px;
        box-shadow: 0 10px 40px rgba(0,0,0,0.1);
        max-width: 900px;
        margin: auto;
    }
    h1 {
        color: #667eea;
        font-size: 3rem !important;
        font-weight: 700 !important;
        text-align: center;
        margin-bottom: 0.5rem !important;
        background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
        -webkit-background-clip: text;
        -webkit-text-fill-color: transparent;
        background-clip: text;
    }
    .subtitle {
        text-align: center;
        color: #6c757d;
        font-size: 1.2rem;
        margin-bottom: 2rem;
    }
    .info-box {
        background: linear-gradient(135deg, #f5f7fa 0%, #c3cfe2 100%);
        padding: 1.5rem;
        border-radius: 15px;
        border-left: 5px solid #667eea;
        margin: 1.5rem 0;
    }
    .stButton>button {
        width: 100%;
        background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
        color: white;
        font-weight: 600;
        border: none;
        padding: 0.75rem 2rem;
        border-radius: 10px;
        font-size: 1.1rem;
        transition: all 0.3s ease;
        box-shadow: 0 4px 15px rgba(102, 126, 234, 0.4);
    }
    .stButton>button:hover {
        transform: translateY(-2px);
        box-shadow: 0 6px 20px rgba(102, 126, 234, 0.6);
    }
    .stDownloadButton>button {
        width: 100%;
        background: linear-gradient(135deg, #11998e 0%, #38ef7d 100%);
        color: white;
        font-weight: 600;
        border: none;
        padding: 0.75rem 2rem;
        border-radius: 10px;
        font-size: 1.1rem;
        transition: all 0.3s ease;
        box-shadow: 0 4px 15px rgba(17, 153, 142, 0.4);
    }
    .stDownloadButton>button:hover {
        transform: translateY(-2px);
        box-shadow: 0 6px 20px rgba(17, 153, 142, 0.6);
    }
    .stSelectbox>div>div {
        border-radius: 10px;
        border: 2px solid #e0e0e0;
    }
    .uploadedFile {
        background: #f8f9fa;
        border-radius: 10px;
        padding: 0.5rem;
        margin: 0.25rem 0;
    }
    .stAlert {
        border-radius: 10px;
        border: none;
    }
    .css-1v0mbdj {
        border-radius: 10px;
    }
    hr {
        margin: 2rem 0;
        border: none;
        height: 2px;
        background: linear-gradient(90deg, transparent, #667eea, transparent);
    }
    .footer-text {
        text-align: center;
        color: #6c757d;
        font-size: 0.9rem;
        padding: 1rem;
        margin-top: 2rem;
    }
</style>
""", unsafe_allow_html=True)

st.title("📊 Excel Merger Pro")
st.markdown('<p class="subtitle">Merge multiple Excel files effortlessly with professional results</p>', unsafe_allow_html=True)

st.markdown("""
<div class="info-box">
    <strong>📝 Supported Formats:</strong><br/>
    • <strong>.xlsx / .xlsm</strong> – Full fidelity merge with formulas, formatting, and filters<br/>
    • <strong>.xls / .csv</strong> – Data-only (convert to .xlsx in Excel for full features)<br/>
    • <strong>Output:</strong> .xlsx format (macros, charts, and images are not preserved)
</div>
""", unsafe_allow_html=True)

col1, col2 = st.columns([2, 1])

with col1:
    uploaded = st.file_uploader(
        "📁 Upload Your Excel Files",
        type=["xlsx", "xls", "csv"],
        accept_multiple_files=True,
        help="Drag and drop files here or click to browse"
    )

with col2:
    st.markdown("### ⚙️ Settings")
    engine = st.selectbox(
        "Merge Engine",
        options=["python", "excel_native_local"],
        index=0,
        help=(
            "• Python: Works everywhere\n"
            "• Excel Native: Highest fidelity (local only)"
        ),
    )
    
    align_mode = st.selectbox(
        "Text Alignment",
        options=["none", "left", "center", "right"],
        index=0,
        help="Preserve source alignment or apply uniform alignment",
        disabled=engine != "python",
    )

if uploaded:
    st.markdown(f"### 📎 {len(uploaded)} file(s) uploaded")
    
    if any(Path(f.name).suffix.lower() == ".xls" for f in uploaded):
        st.warning(
            "⚠️ **Legacy .xls files detected!** These are converted from values only. "
            "For formulas and formatting, save as .xlsx in Excel first."
        )
    
    st.markdown("---")
    
    if st.button("🚀 Consolidate Files", type="primary"):
        with st.spinner("✨ Merging your files... This may take a moment."):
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
                
                st.success(f"✅ Success! Created workbook with **{n}** sheet(s).")
                st.balloons()
                
                st.download_button(
                    label="⬇️ Download Consolidated File",
                    data=blob,
                    file_name="consolidated.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )
            except Exception as exc:
                st.error(f"❌ Consolidation failed: {exc}")
            finally:
                out.unlink(missing_ok=True)
else:
    st.info("👆 Upload your Excel files above to get started!")

st.divider()

st.markdown("""
<div class="footer-text">
    <strong>💻 Command Line Interface:</strong><br/>
    <code>python cli.py file1.xlsx data.csv -o merged.xlsx</code><br/><br/>
    Made with ❤️ for seamless Excel merging
</div>
""", unsafe_allow_html=True)
