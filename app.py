"""
GSIT JIRA Report Formatter — Streamlit Web App
================================================
Run with:
    streamlit run app.py
"""

import streamlit as st
from jira_report_formatter import process_csv_to_excel_bytes, build_output_filename

# ---------------------------------------------------------------------------
# Page config
# ---------------------------------------------------------------------------
st.set_page_config(
    page_title="GSIT JIRA Report Formatter",
    page_icon="📊",
    layout="centered",
)

# ---------------------------------------------------------------------------
# Minimal custom CSS — clean, professional
# ---------------------------------------------------------------------------
st.markdown(
    """
    <style>
        /* Centre the main block and cap its width */
        .block-container { max-width: 680px; padding-top: 2.5rem; }

        /* Upload area */
        [data-testid="stFileUploader"] {
            border: 2px dashed #4472C4;
            border-radius: 8px;
            padding: 1rem;
            background: #f7f8fa;
        }

        /* Download button */
        [data-testid="stDownloadButton"] > button {
            background-color: #4472C4;
            color: white;
            border: none;
            border-radius: 6px;
            padding: 0.55rem 1.4rem;
            font-size: 0.95rem;
            font-weight: 600;
            width: 100%;
        }
        [data-testid="stDownloadButton"] > button:hover {
            background-color: #2f5496;
        }

        /* Divider spacing */
        hr { margin: 1.5rem 0; }
    </style>
    """,
    unsafe_allow_html=True,
)

# ---------------------------------------------------------------------------
# Header
# ---------------------------------------------------------------------------
st.title("📊 GSIT JIRA Report Formatter")
st.caption(
    "Upload a JIRA CSV export and download a fully-formatted Excel report "
    "with correct column order, date formats, NETWORKDAYS formula, and styling."
)
st.divider()

# ---------------------------------------------------------------------------
# File uploader
# ---------------------------------------------------------------------------
uploaded_file = st.file_uploader(
    "**Upload JIRA CSV export**",
    type=["csv"],
    help="Export your issues from JIRA as CSV and upload the file here.",
)

# ---------------------------------------------------------------------------
# Process + download
# ---------------------------------------------------------------------------
if uploaded_file is not None:
    st.markdown(f"**File:** `{uploaded_file.name}`  ·  {uploaded_file.size / 1024:.1f} KB")
    st.divider()

    with st.spinner("Processing — building report …"):
        try:
            xlsx_bytes   = process_csv_to_excel_bytes(uploaded_file)
            output_name  = build_output_filename()
            success      = True
        except Exception as exc:
            success = False
            error_msg = str(exc)

    if success:
        st.success("✅ Report ready!")
        st.download_button(
            label=f"⬇️  Download  {output_name}",
            data=xlsx_bytes,
            file_name=output_name,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
        st.caption(
            "The file includes: column reorder (A–N), "
            "NETWORKDAYS formula, date formatting, bold headers, "
            "freeze pane, auto-filter, and auto-fit column widths."
        )
    else:
        st.error(f"❌ Something went wrong:\n\n```\n{error_msg}\n```")
        st.info(
            "Make sure the uploaded file is a valid JIRA CSV export. "
            "The formatter handles missing columns gracefully — "
            "check that the file isn't empty or corrupted."
        )
else:
    st.info("👆 Upload a CSV file to get started.")

# ---------------------------------------------------------------------------
# Footer
# ---------------------------------------------------------------------------
st.divider()
st.markdown(
    "<p style='text-align:center; font-size:12px; color:#57606a;'>"
    "GSIT JIRA Report Formatter · CORE Defects"
    "</p>",
    unsafe_allow_html=True,
)
