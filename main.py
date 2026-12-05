#!/usr/bin/env python3
"""Streamlit UI for the section-aware RTWP antenna processor.

Run locally:
    pip install -r requirements.txt
    streamlit run main.py

Keep this file beside rtwp_antenna_processor.py.
"""

from __future__ import annotations

import hashlib
import io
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

st.markdown(
    """
    <style>
      .block-container {max-width: 1260px; padding-top: 2rem; padding-bottom: 3rem;}
      .hero {padding: 1.35rem 1.55rem; border: 1px solid rgba(128,128,128,.24);
        border-radius: 16px; margin-bottom: 1.15rem;
        background: linear-gradient(115deg, rgba(35,105,180,.12), rgba(35,105,180,.025));}
      .hero-kicker {font-size: .78rem; font-weight: 700; letter-spacing: .12em;
        text-transform: uppercase; opacity: .72; margin-bottom: .35rem;}
      .hero-title {font-size: 2rem; font-weight: 760; line-height: 1.15; margin: 0;}
      .hero-copy {font-size: .98rem; opacity: .78; margin-top: .55rem;}
      div[data-testid="stMetric"] {border: 1px solid rgba(128,128,128,.22);
        border-radius: 12px; padding: .85rem 1rem;}
    </style>
    """,
    unsafe_allow_html=True,
)

st.markdown(
    """
    <div class="hero">
      <div class="hero-kicker">Radio performance toolkit</div>
      <div class="hero-title">📡 RTWP Antenna Data Processor</div>
      <div class="hero-copy">
        Upload a network-element CSV report. The app extracts only RTWP (dBm),
        maps ANT branches, excludes PHYANT-only carriers, and calculates Rx diversity.
      </div>
    </div>
    """,
    unsafe_allow_html=True,
)

with st.sidebar:
    st.header("Processing rules")
    st.caption("Only the RTWP (dBm) section is processed.")
    st.caption("PHYANT-only RX carriers are excluded.")
    with st.expander("Antenna mapping", expanded=True):
        st.markdown(
            """
            **Single module**
            - ANT1 → Rx ant1
            - ANT2 → Rx ant2
            - ANT3 → Rx ant3
            - ANT4 → Rx ant4

            **Two modules**
            - Module 1: ANT1 → Rx ant1; ANT3 → Rx ant2
            - Module 2: ANT1 → Rx ant3; ANT3 → Rx ant4

            **Partial two-port carrier**
            - ANT1 → Rx ant1
            - ANT2 or ANT3 → Rx ant2
            - Rx ant3 and ant4 remain blank

            **Diversity** = max(valid branches) − min(valid branches).
            """
        )

st.subheader("1. Upload source report")
uploaded_file = st.file_uploader(
    "Choose a CSV report",
    type=["csv"],
    help="The CSV must contain an 'RTWP (dBm)' section with Radio module, Antenna/Port, RX carrier, and timestamp columns.",
)

if uploaded_file is None:
    st.info("Upload a CSV report to begin.")
    st.markdown(
        "**Expected report sections:** VSWR, RTWP (dBm), RSSI (dBm), ETP (mW), etc. "
        "Only RTWP (dBm) is used."
    )
    st.stop()

file_bytes = uploaded_file.getvalue()
if not file_bytes:
    st.error("The uploaded file is empty. Please select a valid CSV file.")
    st.stop()

file_signature = hashlib.sha256(file_bytes).hexdigest()
left, right = st.columns([2, 1])
with left:
    st.write("**Uploaded file**")
    st.code(uploaded_file.name)
with right:
    st.write("**Input format**")
    st.code("CSV · section-aware")

st.divider()
st.subheader("2. Process RTWP measurements")
process_clicked = st.button("⚙️ Process RTWP data", type="primary")

if process_clicked:
    try:
        with st.spinner("Locating RTWP section, validating antenna records, and calculating diversity..."):
            raw_df = rtwp.read_input_csv(io.BytesIO(file_bytes))
            output_df = rtwp.process_rtwp_data(raw_df)
            output_bytes = rtwp.output_workbook_bytes(output_df)

        st.session_state["rtwp_result"] = {
            "signature": file_signature,
            "output_df": output_df,
            "output_bytes": output_bytes,
            "file_name": uploaded_file.name,
        }
        st.success("RTWP processing completed successfully.")
    except Exception as exc:
        st.session_state.pop("rtwp_result", None)
        st.error(f"Processing failed: {str(exc).strip() or exc.__class__.__name__}")

result: dict[str, Any] | None = st.session_state.get("rtwp_result")
if result and result.get("signature") == file_signature:
    output_df: pd.DataFrame = result["output_df"]
    output_bytes: bytes = result["output_bytes"]
    processed_carriers = output_df.attrs.get("processed_carriers", [])
    excluded_carriers = output_df.attrs.get("excluded_phyant_carriers", [])
    timestamp_columns = output_df.attrs.get("timestamp_columns", [])

    st.divider()
    st.subheader("3. Processed results")
    metrics = st.columns(4)
    metrics[0].metric("ANT-configured RX carriers", f"{len(processed_carriers):,}")
    metrics[1].metric("Timestamps per carrier", f"{len(timestamp_columns):,}")
    metrics[2].metric("Output records", f"{len(output_df):,}")
    metrics[3].metric("PHYANT-only carriers excluded", f"{len(excluded_carriers):,}")

    if excluded_carriers:
        st.info("Excluded PHYANT-only carriers: " + ", ".join(excluded_carriers))

    output_name = f"{uploaded_file.name.rsplit('.', 1)[0]}_RTWP_processed.xlsx"
    st.download_button(
        label="⬇️ Download processed Excel file",
        data=output_bytes,
        file_name=output_name,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )

    with st.expander("Preview processed output", expanded=True):
        st.dataframe(output_df, hide_index=True, use_container_width=True)

    st.caption(
        "Blank, non-numeric, NaN, and infinite readings are left blank and excluded "
        "from diversity. If no valid branch values exist at a timestamp, diversity is 0."
    )
elif result:
    st.info("The uploaded file changed. Process it again to refresh the result.")

st.divider()
st.caption("RTWP Antenna Data Processor · Streamlit UI · Uses rtwp_antenna_processor.py")
