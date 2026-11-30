
import streamlit as st
import pandas as pd
import sqlite3
import fitz
import os

from pathlib import Path
from datetime import datetime


# =====================================
# 1. CONFIGURATION
# =====================================

BASE_DIR = Path(__file__).resolve().parent

PDF_DIR = BASE_DIR / "storage" / "PDFs"
EXCEL_DIR = BASE_DIR / "storage" / "Excel"
DB_PATH = BASE_DIR / "storage" / "outlook.db"

st.set_page_config(
    page_title="Vessel & Cargo Manager",
    page_icon="🚢",
    layout="wide"
)

# =====================================
# 2. DATABASE
# =====================================

def get_metadata():

    if not DB_PATH.exists():
        return pd.DataFrame()

    try:
        conn = sqlite3.connect(DB_PATH)

        df = pd.read_sql_query(
            "SELECT * FROM attachments ORDER BY imported_at DESC",
            conn
        )

        conn.close()

        return df

    except Exception as e:
        st.error(f"Database error: {e}")
        return pd.DataFrame()


# =====================================
# 3. GET LOCAL FILES
# =====================================

def get_files(folder, extensions):

    if not folder.exists():
        return []

    return sorted(
        [
            f for f in folder.iterdir()
            if f.is_file() and f.suffix.lower() in extensions
        ],
        key=lambda f: f.stat().st_mtime,
        reverse=True
    )


pdf_files = get_files(PDF_DIR, [".pdf"])

excel_files = get_files(
    EXCEL_DIR,
    [".xlsx", ".xls"]
)

metadata = get_metadata()


# =====================================
# 4. HEADER
# =====================================

st.title("🚢 Vessel & Cargo Management System")

st.caption(
    "Outlook Document Manager | Local Offline Storage"
)

col1, col2, col3 = st.columns(3)

with col1:
    st.metric("PDF Documents", len(pdf_files))

with col2:
    st.metric("Excel Documents", len(excel_files))

with col3:
    st.metric(
        "Total Imported",
        len(metadata)
    )

st.divider()


# =====================================
# 5. SIDEBAR
# =====================================

st.sidebar.title("Navigation")

page = st.sidebar.radio(
    "Select Module",
    [
        "Dashboard",
        "PDF Documents",
        "Excel Documents",
        "Email History"
    ]
)

if st.sidebar.button("🔄 Refresh Documents"):
    st.rerun()

st.sidebar.divider()

st.sidebar.caption("Storage Location")

st.sidebar.code(str(BASE_DIR / "storage"))


# =====================================
# 6. DASHBOARD
# =====================================

if page == "Dashboard":

    st.subheader("Document Overview")

    left, right = st.columns(2)

    with left:

        st.markdown("### 📄 Recent PDF Reports")

        for file in pdf_files[:5]:

            st.write("📕", file.name)

    with right:

        st.markdown("### 📊 Recent Excel Reports")

        for file in excel_files[:5]:

            st.write("📗", file.name)

    st.divider()

    st.subheader("Latest Email Imports")

    if not metadata.empty:

        display_cols = [
            "original_filename",
            "email_subject",
            "sender",
            "received_time"
        ]

        st.dataframe(
            metadata[display_cols].head(10),
            use_container_width=True,
            hide_index=True
        )

    else:
        st.info("No Outlook attachment records found yet.")


# =====================================
# 7. PDF DOCUMENT VIEWER
# =====================================

elif page == "PDF Documents":

    st.subheader("📄 PDF Document Library")

    search = st.text_input(
        "Search PDF by filename"
    )

    filtered = [
        f for f in pdf_files
        if search.lower() in f.name.lower()
    ]

    if not filtered:

        st.warning("No PDF documents found.")

    else:

        selected = st.selectbox(
            "Select PDF document",
            filtered,
            format_func=lambda x: x.name
        )

        st.success(f"Selected: {selected.name}")

        with open(selected, "rb") as f:
            pdf_bytes = f.read()

        st.download_button(
            "⬇ Download PDF",
            data=pdf_bytes,
            file_name=selected.name,
            mime="application/pdf"
        )

        # Extract PDF text
        try:

            doc = fitz.open(stream=pdf_bytes, filetype="pdf")

            st.write(
                f"Pages: {len(doc)}"
            )

            page_number = st.number_input(
                "Preview Page",
                min_value=1,
                max_value=max(1, len(doc)),
                value=1
            )

            page_text = doc[page_number - 1].get_text()

            st.markdown("### Extracted PDF Text")

            st.text_area(
                "Document Content",
                value=page_text,
                height=350
            )

            doc.close()

        except Exception as e:

            st.error(f"PDF extraction error: {e}")


# =====================================
# 8. EXCEL DOCUMENT VIEWER
# =====================================

elif page == "Excel Documents":

    st.subheader("📊 Excel Document Library")

    search = st.text_input(
        "Search Excel by filename"
    )

    filtered = [
        f for f in excel_files
        if search.lower() in f.name.lower()
    ]

    if not filtered:

        st.warning("No Excel documents found.")

    else:

        selected = st.selectbox(
            "Select Excel document",
            filtered,
            format_func=lambda x: x.name
        )

        st.success(f"Selected: {selected.name}")

        with open(selected, "rb") as f:
            excel_bytes = f.read()

        st.download_button(
            "⬇ Download Excel",
            data=excel_bytes,
            file_name=selected.name,
            mime=(
                "application/vnd.openxmlformats-officedocument."
                "spreadsheetml.sheet"
                if selected.suffix.lower() == ".xlsx"
                else "application/vnd.ms-excel"
            )
        )

        try:

            excel_file = pd.ExcelFile(selected)

            sheet = st.selectbox(
                "Select Worksheet",
                excel_file.sheet_names
            )

            df = pd.read_excel(
                selected,
                sheet_name=sheet
            )

            st.markdown("### Spreadsheet Preview")

            st.metric("Total Rows", len(df))

            st.metric("Total Columns", len(df.columns))

            st.dataframe(
                df,
                use_container_width=True,
                height=400
            )

        except Exception as e:

            st.error(f"Excel reading error: {e}")


# =====================================
# 9. EMAIL HISTORY
# =====================================

elif page == "Email History":

    st.subheader("📧 Outlook Import History")

    if metadata.empty:

        st.info("No email history available.")

    else:

        search = st.text_input(
            "Search by sender or subject"
        )

        filtered = metadata.copy()

        if search:

            mask = (
                filtered["sender"].fillna("").str.contains(
                    search,
                    case=False
                )
                |
                filtered["email_subject"].fillna("").str.contains(
                    search,
                    case=False
                )
            )

            filtered = filtered[mask]

        st.dataframe(
            filtered,
            use_container_width=True,
            hide_index=True
        )


# =====================================
# 10. FOOTER
# =====================================

st.divider()

st.caption(
    "Vessel & Cargo Management System | "
    "Powered by Python, Streamlit, SQLite and Outlook"
)
