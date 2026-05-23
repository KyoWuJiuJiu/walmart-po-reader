"""
Walmart PO Batch Processor - Web App
Upload RTF files → Download structured Excel workbook.
"""
import os
import sys
import tempfile
import streamlit as st

# App config
st.set_page_config(
    page_title="Walmart PO Batch Processor",
    page_icon="📦",
    layout="centered"
)

st.title("📦 Walmart PO Batch Processor")
st.markdown(
    "Upload Walmart Import Purchase Order **RTF files**, and get a "
    "standardized Excel workbook with all PO data organized by factory."
)

# Sidebar
with st.sidebar:
    st.header("About")
    st.markdown(
        "This tool converts Walmart PO RTF files into a structured Excel workbook "
        "with 4+ sheets:\n"
        "- **PO Information** — all line items\n"
        "- **Item Material Breakdown** — HTS, materials, classifier\n"
        "- **Each CDU Breakdown** — child-item details\n"
        "- **出货清单** (per factory) — shipping manifest\n\n"
        "Works on Streamlit Cloud (Linux) or locally."
    )

# File upload
uploaded_files = st.file_uploader(
    "Upload poDel*.rtf files (select multiple)",
    type=['rtf'],
    accept_multiple_files=True,
    help="Select the RTF PO files exported from Walmart's system."
)

if uploaded_files:
    st.success(f"✅ {len(uploaded_files)} file(s) uploaded")

    if st.button("🚀 Process POs", type="primary"):
        with st.spinner("Converting RTF → text → Excel..."):
            # Create temp dirs
            with tempfile.TemporaryDirectory() as tmpdir:
                rtf_dir = os.path.join(tmpdir, 'rtf')
                txt_dir = os.path.join(tmpdir, '_rtf_txt')
                os.makedirs(rtf_dir)
                
                # Save uploaded files
                for f in uploaded_files:
                    path = os.path.join(rtf_dir, f.name)
                    with open(path, 'wb') as out:
                        out.write(f.read())
                
                # Convert RTF to text
                try:
                    from rtf_parser import convert_all_rtfs
                    convert_all_rtfs(rtf_dir, txt_dir)
                except RuntimeError as e:
                    st.error(f"RTF conversion failed: {e}")
                    st.stop()
                
                # Run batch processor in the tmpdir
                orig_cwd = os.getcwd()
                try:
                    # Copy template to tmpdir
                    import shutil
                    template_src = os.path.join(orig_cwd, 'Walmart_PO_Template_Test.xlsx')
                    shutil.copy(template_src, os.path.join(tmpdir, 'Walmart_PO_Template_Test.xlsx'))
                    os.chdir(tmpdir)
                    
                    # Run processor
                    sys.path.insert(0, orig_cwd)
                    from batch_processor import main as run_batch
                    run_batch()
                    os.chdir(orig_cwd)
                    
                    # Read result
                    result_path = os.path.join(tmpdir, 'Walmart_PO_Batch_Results.xlsx')
                    with open(result_path, 'rb') as f:
                        excel_data = f.read()
                    
                    st.success("🎉 Excel generated successfully!")
                    st.download_button(
                        label="📥 Download Excel Workbook",
                        data=excel_data,
                        file_name="Walmart_PO_Batch_Results.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    )
                    
                    # Show summary
                    from openpyxl import load_workbook
                    from io import BytesIO
                    wb = load_workbook(BytesIO(excel_data))
                    st.subheader("📊 Summary")
                    ws = wb['PO Information']
                    po_count = sum(1 for row in ws.iter_rows(min_row=2, values_only=True) if row[0])
                    st.write(f"- **PO Information**: {po_count} line items")
                    ws = wb['Item Material Breakdown']
                    mat_count = sum(1 for row in ws.iter_rows(min_row=2, values_only=True) if row[0])
                    st.write(f"- **Item Material Breakdown**: {mat_count} entries")
                    ws = wb['Each CDU Breakdown']
                    cdu_count = sum(1 for row in ws.iter_rows(min_row=2, values_only=True) if row[0])
                    st.write(f"- **Each CDU Breakdown**: {cdu_count} rows")
                    factory_sheets = [s for s in wb.sheetnames 
                                     if s not in ['PO Information', 'Item Material Breakdown', 'Each CDU Breakdown']]
                    st.write(f"- **出货清单 sheets**: {len(factory_sheets)} factories")
                    for sn in factory_sheets:
                        ws = wb[sn]
                        data_count = sum(1 for row in ws.iter_rows(min_row=8, values_only=True) if row[2])
                        st.write(f"  - {sn}: {data_count} lines")
                    
                except Exception as e:
                    os.chdir(orig_cwd)
                    st.error(f"Processing error: {e}")
                    raise
else:
    st.info("👆 Upload PO RTF files to get started.")

st.markdown("---")
st.markdown(
    "Made with ❤️ for Kyo's team · "
    "[GitHub](https://github.com/KyoWuJiuJiu/walmart-po-reader)"
)
