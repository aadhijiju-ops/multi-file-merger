import io
import pandas as pd
import streamlit as st
from pypdf import PdfWriter
from pptx import Presentation

# Configure page layout
st.set_page_config(
    page_title="Multi-File Merger",
    page_icon="📑",
    layout="centered"
)

st.title("📑 Multi-File Merger")
st.write("Merge PDFs, Excel workbooks, or PowerPoint presentations all in one app.")

# Tab Selection
tab_pdf, tab_excel, tab_ppt = st.tabs(["📄 PDF Merger", "📊 Excel Merger", "🖼️ PPT Merger"])

# ==========================================
# 1. PDF MERGER
# ==========================================
with tab_pdf:
    st.header("PDF Merger")
    st.write("Upload multiple PDF files to combine them into a single PDF in order.")

    pdf_files = st.file_uploader("Choose PDF files", type=["pdf"], accept_multiple_files=True, key="pdf_uploader")

    if pdf_files:
        st.write(f"Selected **{len(pdf_files)}** file(s).")
        if st.button("Merge PDFs", type="primary", key="merge_pdf_btn"):
            merger = PdfWriter()
            try:
                for pdf in pdf_files:
                    merger.append(pdf)

                output = io.BytesIO()
                merger.write(output)
                merger.close()
                output.seek(0)

                st.success("PDFs merged successfully!")
                st.download_button(
                    label="Download Merged PDF",
                    data=output,
                    file_name="merged_document.pdf",
                    mime="application/pdf"
                )
            except Exception as e:
                st.error(f"Error merging PDFs: {e}")

# ==========================================
# 2. EXCEL MERGER
# ==========================================
with tab_excel:
    st.header("Excel Merger")
    st.write("Combine multiple Excel workbooks into a single workbook (each file becomes a separate sheet).")

    excel_files = st.file_uploader("Choose Excel files (.xlsx)", type=["xlsx"], accept_multiple_files=True,
                                   key="excel_uploader")

    if excel_files:
        st.write(f"Selected **{len(excel_files)}** file(s).")
        if st.button("Merge Excel Files", type="primary", key="merge_excel_btn"):
            try:
                output = io.BytesIO()
                with pd.ExcelWriter(output, engine="openpyxl") as writer:
                    for idx, uploaded_file in enumerate(excel_files):
                        xls = pd.ExcelFile(uploaded_file)
                        base_name = uploaded_file.name.rsplit('.', 1)[0][:20]

                        for sheet_name in xls.sheet_names:
                            df = pd.read_excel(xls, sheet_name=sheet_name)
                            final_sheet_name = f"{base_name}_{sheet_name}"[:31]
                            df.to_excel(writer, sheet_name=final_sheet_name, index=False)

                output.seek(0)
                st.success("Excel files merged successfully!")
                st.download_button(
                    label="Download Merged Excel",
                    data=output,
                    file_name="merged_workbook.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
            except Exception as e:
                st.error(f"Error merging Excel files: {e}")

# ==========================================
# 3. PPT MERGER
# ==========================================
with tab_ppt:
    st.header("PPT Merger")
    st.write("Combine slides from multiple PowerPoint files into one presentation.")

    ppt_files = st.file_uploader("Choose PowerPoint files (.pptx)", type=["pptx"], accept_multiple_files=True,
                                 key="ppt_uploader")

    if ppt_files:
        st.write(f"Selected **{len(ppt_files)}** file(s).")
        if st.button("Merge PowerPoint Files", type="primary", key="merge_ppt_btn"):
            try:
                merged_prs = Presentation(ppt_files[0])

                for ppt_file in ppt_files[1:]:
                    sub_prs = Presentation(ppt_file)
                    for slide in sub_prs.slides:
                        blank_slide_layout = merged_prs.slide_layouts[6]
                        new_slide = merged_prs.slides.add_slide(blank_slide_layout)
                        for shape in slide.shapes:
                            new_slide.shapes._spTree.insert_element_before(
                                shape.element, 'p:extLst'
                            )

                output = io.BytesIO()
                merged_prs.save(output)
                output.seek(0)

                st.success("PowerPoint files merged successfully!")
                st.download_button(
                    label="Download Merged Presentation",
                    data=output,
                    file_name="merged_presentation.pptx",
                    mime="application/vnd.openxmlformats-officedocument.presentationml.presentation"
                )
            except Exception as e:
                st.error(f"Error merging PPT files: {e}")