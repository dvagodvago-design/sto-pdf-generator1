import streamlit as st
import pandas as pd
from sto_generator import generate_pdf

st.set_page_config(
    page_title="STO Transcript Generator",
    page_icon="📦",
    layout="centered"
)

DOC_COL_ALIASES = [
    'doc no by S4', 'Doc no by S4', 'doc num by s4',
    'doc no. by s4', 'Doc no. by s4'
]

def detect_doc_col(df):
    for c in DOC_COL_ALIASES:
        if c in df.columns:
            return c
    return None


st.title("📦 STO Transcript Generator")
st.caption("Upload your STO Excel file and download a formatted PDF — one page break per STO document.")

with st.expander("ℹ️ Supported column formats"):
    st.markdown("""
    The app **auto-detects column names** across different export formats. Your file should contain:

    | Field | Accepted column names |
    |---|---|
    | STO Doc No | `doc no by S4`, `Doc no by S4`, `doc num by s4` |
    | Manufacturer | `manf`, `Manf`, `menuf`, `manuf` |
    | Unit Case | `unit case`, `Unit case` |
    | Box Qty | `Box qty`, `box qty`, `box req` |
    | Barcode *(optional)* | `ALU`, `upc` |
    | WH On-Hand *(optional)* | `wh onhand`, `whoh`, `mul wh onhand`, `Bantva wh onhand` |
    """)

uploaded_file = st.file_uploader(
    "Upload Excel file (.xlsx or .xls)",
    type=["xlsx", "xls"],
    help="Your STO data file exported from S4"
)

if uploaded_file:
    try:
        engine = "xlrd" if uploaded_file.name.endswith(".xls") else "openpyxl"
        df = pd.read_excel(uploaded_file, engine=engine)

        doc_col = detect_doc_col(df)
        n_docs  = df[doc_col].nunique() if doc_col else 0

        col1, col2, col3 = st.columns(3)
        col1.metric("STO Documents", f"{n_docs:,}" if doc_col else "—")
        col2.metric("Total Rows", f"{len(df):,}")
        col3.metric("Columns", len(df.columns))

        if not doc_col:
            st.warning("Could not detect a STO document number column. "
                       "Check your column names match the supported formats above.")

        st.dataframe(df.head(8), use_container_width=True)
        st.divider()

        if st.button("Generate PDF", type="primary",
                     use_container_width=True, disabled=not doc_col):
            with st.spinner(f"Building PDF for {n_docs} STO documents..."):
                try:
                    pdf_bytes = generate_pdf(df)
                    fname = uploaded_file.name.rsplit(".", 1)[0] + "_STO_Transcript.pdf"
                    st.success(f"Done — {n_docs} STOs, {len(df):,} rows")
                    st.download_button(
                        label="Download PDF",
                        data=pdf_bytes,
                        file_name=fname,
                        mime="application/pdf",
                        use_container_width=True,
                        type="primary"
                    )
                except Exception as e:
                    st.error(f"PDF generation failed: {e}")
                    st.exception(e)

    except Exception as e:
        st.error(f"Could not read file: {e}")
        st.exception(e)

st.divider()
st.caption("Generates portrait A4 PDFs · repeating headers on page breaks · per-STO page numbering")
