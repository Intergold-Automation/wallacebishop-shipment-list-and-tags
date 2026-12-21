from pathlib import Path

import pandas as pd
import streamlit as st

from extractor import DEFAULT_PO_ROOT, process_shipment_file


st.set_page_config(
    page_title="Shipment List & PO Confirmation Processor",
    page_icon="📦",
    layout="wide",
)

st.title("📦 Shipment List & PO Confirmation Processor")
st.caption(
    "Upload a Shipment List (.xlsx / .xlsm) to auto-fill Sku#, Description, and Order Type, "
    "validate Qty & USD costs against PO Confirmations, and download the output ZIP."
)

project_dir = Path(__file__).resolve().parent

with st.sidebar:
    st.header("Configuration")
    po_folder_path = st.text_input(
        "PO Confirmation Root Folder",
        value=DEFAULT_PO_ROOT,
        help="Folder (and all subfolders inside it) where Summary PO Confirmation files are searched.",
    )

    st.divider()
    st.subheader("Reference Files Status")
    mappings_exists = (project_dir / "mappings.xlsx").exists()
    labels_files = [f.name for f in project_dir.glob("*Labels*.xlsx") if not f.name.startswith("~$")]

    if mappings_exists:
        st.success("`mappings.xlsx` found")
    else:
        st.error("`mappings.xlsx` missing in project folder")

    if labels_files:
        st.success(f"Labels template found: `{labels_files[0]}`")
    else:
        st.warning("No `*Labels*.xlsx` template found (will use default column headers)")

uploaded_file = st.file_uploader(
    "Upload Shipment List Excel File (.xlsx or .xlsm)",
    type=["xlsx", "xlsm"],
)

if uploaded_file is not None:
    if st.button("🚀 Process Shipment List", type="primary"):
        with st.spinner("Searching PO Confirmation folders, matching styles, and validating values..."):
            result = process_shipment_file(
                uploaded_bytes=uploaded_file.getvalue(),
                original_filename=uploaded_file.name,
                po_root_dir=po_folder_path.strip(),
                project_dir=project_dir,
            )

        logs = result.get("logs", [])
        report_rows = result.get("report", [])

        # 1. Summary Metrics
        if report_rows:
            total_rows = len(report_rows)
            true_count = sum(1 for r in report_rows if r["Match Status"] is True)
            false_count = total_rows - true_count
            error_count = sum(1 for l in logs if l["Level"] == "ERROR")

            c1, c2, c3, c4 = st.columns(4)
            c1.metric("Total Data Rows", total_rows)
            c2.metric("Validation Passed (True)", true_count)
            c3.metric("Validation Failed (False)", false_count)
            c4.metric("Errors Logged", error_count)

        # 2. Download ZIP Button
        if result.get("zip_bytes"):
            st.success(
                f"Generated ZIP containing **{result['out_a_name']}** and **{result['out_b_name']}**."
            )
            st.download_button(
                label=f"⬇️ Download Output ZIP ({result['zip_filename']})",
                data=result["zip_bytes"],
                file_name=result["zip_filename"],
                mime="application/zip",
                type="primary",
            )

        # 3. Exact Error & Warning Log Panel
        st.subheader("🚨 Error & Warning Log")
        if not logs:
            st.info("No errors or warnings encountered. All rows matched cleanly!")
        else:
            for entry in logs:
                if entry["Level"] == "ERROR":
                    st.error(entry["Message"])
                else:
                    st.warning(entry["Message"])

            log_df = pd.DataFrame(logs)
            st.dataframe(log_df, use_container_width=True, hide_index=True)

        # 4. Row-by-Row Validation Report (True / False)
        if report_rows:
            st.subheader("📋 Row-by-Row Validation Report")
            report_df = pd.DataFrame(report_rows)

            def highlight_status(val):
                if val is True:
                    return "background-color: #d4edda; color: #155724; font-weight: bold;"
                if val is False:
                    return "background-color: #f8d7da; color: #721c24; font-weight: bold;"
                return ""

            styled_df = report_df.style.map(highlight_status, subset=["Match Status"])
            st.dataframe(styled_df, use_container_width=True, hide_index=True)