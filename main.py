#!/usr/bin/env python3
"""Streamlit UI for the RTWP antenna data processor.

Keep this file in the same folder as rtwp_antenna_processor.py.
Run locally with: streamlit run main.py
"""

from __future__ import annotations

import hashlib
import io
from pathlib import Path
from typing import Any

import pandas as pd
import streamlit as st

import rtwp_antenna_processor as rtwp


st.set_page_config(
    page_title="RTWP Antenna Processor",
    page_icon="📡",
    layout="wide",
    initial_sidebar_state="expanded",
)


# -----------------------------------------------------------------------------
# Page styling
# -----------------------------------------------------------------------------
st.markdown(
    """
    <style>
      .block-container {padding-top: 2rem; padding-bottom: 3rem; max-width: 1250px;}
      .hero {
        padding: 1.35rem 1.55rem;
        border: 1px solid rgba(128,128,128,.25);
        border-radius: 16px;
        margin-bottom: 1.2rem;
        background: linear-gradient(115deg, rgba(35,105,180,.11), rgba(35,105,180,.025));
      }
      .hero-kicker {
        font-size: .78rem; font-weight: 700; letter-spacing: .12em;
        text-transform: uppercase; opacity: .72; margin-bottom: .35rem;
      }
      .hero-title {font-size: 2rem; font-weight: 750; line-height: 1.15; margin: 0;}
      .hero-copy {font-size: .98rem; opacity: .78; margin-top: .55rem;}
      div[data-testid="stMetric"] {
        border: 1px solid rgba(128,128,128,.22);
        border-radius: 12px;
        padding: .85rem 1rem;
      }
      .section-note {opacity: .72; font-size: .9rem;}
    </style>
    """,
    unsafe_allow_html=True,
)


# -----------------------------------------------------------------------------
# Helpers
# -----------------------------------------------------------------------------
def make_output_workbook(output_df: pd.DataFrame) -> bytes:
    """Serialize processed data to an Excel workbook held in memory."""
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        output_df.to_excel(writer, index=False, sheet_name="Sheet1")

        # Basic usability formatting; data and column names remain unchanged.
        worksheet = writer.sheets["Sheet1"]
        worksheet.freeze_panes = "A2"
        worksheet.auto_filter.ref = worksheet.dimensions
        column_widths = {
            "A": 22,
            "B": 18,
            "C": 17,
            "D": 17,
            "E": 17,
            "F": 17,
            "G": 16,
        }
        for column, width in column_widths.items():
            worksheet.column_dimensions[column].width = width

    return output.getvalue()


def format_error(error: Exception) -> str:
    """Return a concise, user-facing error message."""
    message = str(error).strip() or error.__class__.__name__
    return message


def file_signature(file_bytes: bytes, sheet_name: str, header_row: int) -> str:
    """Identify the current upload and processing settings."""
    digest = hashlib.sha256(file_bytes).hexdigest()
    return f"{digest}:{sheet_name}:{header_row}"


# -----------------------------------------------------------------------------
# Header
# -----------------------------------------------------------------------------
st.markdown(
    """
    <div class="hero">
      <div class="hero-kicker">Radio performance toolkit</div>
      <div class="hero-title">📡 RTWP Antenna Data Processor</div>
      <div class="hero-copy">
        Upload an Excel report, map RTWP receive branches, calculate Rx diversity,
        and download the processed workbook.
      </div>
    </div>
    """,
    unsafe_allow_html=True,
)


# -----------------------------------------------------------------------------
# Sidebar: processing settings
# -----------------------------------------------------------------------------
with st.sidebar:
    st.header("Processing settings")
    header_row = st.number_input(
        "Header row in Excel",
        min_value=1,
        max_value=100,
        value=2,
        step=1,
        help="Enter the Excel row that contains the column names. The sample input uses row 2.",
    )
    st.caption("The processor expects these key columns:")
    st.code("Radio module\nAntenna/Port\nRX carrier", language="text")

    with st.expander("Antenna mapping rules", expanded=False):
        st.markdown(
            """
            **Single radio module**
            - ANT1 → Rx ant 1
            - ANT2 → Rx ant 2
            - ANT3 → Rx ant 3
            - ANT4 → Rx ant 4

            **Two radio modules**
            - First module: ANT1 → Rx ant 1; ANT3 → Rx ant 2
            - Second module: ANT1 → Rx ant 3; ANT3 → Rx ant 4

            **Partial two-port carrier**
            - ANT1 → Rx ant 1
            - ANT2 or ANT3 → Rx ant 2
            - Rx ant 3 and 4 remain blank

            **Rx diversity** = maximum valid branch − minimum valid branch.
            """
        )


# -----------------------------------------------------------------------------
# Upload and workbook inspection
# -----------------------------------------------------------------------------
st.subheader("1. Upload input workbook")
uploaded_file = st.file_uploader(
    "Choose the RTWP input Excel file",
    type=["xlsx"],
    help="Upload an .xlsx workbook containing the RTWP antenna measurements.",
)

if uploaded_file is None:
    st.info("Upload an Excel workbook to begin processing.")
    st.markdown(
        '<p class="section-note">Supported format: .xlsx. The original uploaded file is not modified.</p>',
        unsafe_allow_html=True,
    )
    st.stop()

file_bytes = uploaded_file.getvalue()
if not file_bytes:
    st.error("The uploaded file is empty. Please choose a valid .xlsx file.")
    st.stop()

try:
    workbook = pd.ExcelFile(io.BytesIO(file_bytes), engine="openpyxl")
    sheet_names = workbook.sheet_names
except Exception as exc:  # pandas/openpyxl can raise different workbook exceptions
    st.error(f"Unable to read this Excel workbook: {format_error(exc)}")
    st.stop()

if not sheet_names:
    st.error("No worksheets were found in the uploaded workbook.")
    st.stop()

col_file, col_sheet = st.columns([2, 1])
with col_file:
    st.write("**Uploaded file**")
    st.write(f"`{uploaded_file.name}`")
with col_sheet:
    selected_sheet = st.selectbox("Worksheet", options=sheet_names, index=0)

current_signature = file_signature(file_bytes, selected_sheet, int(header_row))

st.divider()
st.subheader("2. Process RTWP measurements")
st.markdown(
    '<p class="section-note">The app uses the existing processing module, so the UI does not change the antenna mapping or diversity calculation rules.</p>',
    unsafe_allow_html=True,
)

process_clicked = st.button(
    "⚙️ Process workbook",
    type="primary",
    use_container_width=False,
)

if process_clicked:
    try:
        with st.spinner("Validating antenna records and calculating Rx diversity..."):
            input_df = pd.read_excel(
                io.BytesIO(file_bytes),
                sheet_name=selected_sheet,
                header=int(header_row) - 1,
                dtype=object,
                engine="openpyxl",
            )
            output_df = rtwp.process_rtwp_data(input_df)
            output_bytes = make_output_workbook(output_df)

        st.session_state["rtwp_result"] = {
            "signature": current_signature,
            "output_df": output_df,
            "output_bytes": output_bytes,
            "input_rows": len(input_df),
            "file_name": uploaded_file.name,
        }
        st.success("Processing completed successfully.")
    except Exception as exc:
        st.session_state.pop("rtwp_result", None)
        st.error(f"Processing failed: {format_error(exc)}")


# -----------------------------------------------------------------------------
# Results
# -----------------------------------------------------------------------------
result: dict[str, Any] | None = st.session_state.get("rtwp_result")
if result and result.get("signature") == current_signature:
    output_df: pd.DataFrame = result["output_df"]
    output_bytes: bytes = result["output_bytes"]

    st.divider()
    st.subheader("3. Processed results")

    carrier_count = int(output_df["LNCEL Name"].nunique()) if not output_df.empty else 0
    timestamp_count = (
        int(output_df["Period start time"].nunique()) if not output_df.empty else 0
    )
    record_count = int(len(output_df))

    metric_cols = st.columns(3)
    metric_cols[0].metric("RX carriers", f"{carrier_count:,}")
    metric_cols[1].metric("Measurement timestamps", f"{timestamp_count:,}")
    metric_cols[2].metric("Output records", f"{record_count:,}")

    output_name = f"{Path(uploaded_file.name).stem}_processed.xlsx"
    st.download_button(
        label="⬇️ Download processed Excel file",
        data=output_bytes,
        file_name=output_name,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )

    with st.expander("Preview processed data", expanded=True):
        preview_rows = min(100, len(output_df))
        st.dataframe(
            output_df.head(preview_rows),
            hide_index=True,
            use_container_width=True,
        )
        if len(output_df) > preview_rows:
            st.caption(f"Showing the first {preview_rows:,} of {len(output_df):,} records.")

    st.caption(
        "Blank or non-numeric antenna measurements are excluded from the diversity calculation. "
        "When all four branches are blank for a timestamp, the processor returns 0.0 for diversity."
    )
elif result:
    st.info("The uploaded file or processing settings changed. Process the workbook again to refresh the results.")


# -----------------------------------------------------------------------------
# Footer
# -----------------------------------------------------------------------------
st.divider()
st.caption("RTWP Antenna Data Processor · Streamlit UI · Uses rtwp_antenna_processor.py")
