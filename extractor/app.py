import json
import os
import sys
import tempfile
from pathlib import Path

import streamlit as st


PROJECT_DIR = Path(__file__).resolve().parent
EXTRACTOR_DIR = PROJECT_DIR / "extractor"
sys.path.insert(0, str(EXTRACTOR_DIR))

from comparison_engine import compare_titleblocks
from cad_extractor import extract_cad_data
from excel_export import build_excel_report
from visio_extractor import extract_visio_data


CAD_FORMATS = {
    "DWF": "dwf",
    "PDF": "pdf",
}

# AutoCAD COM automation is available only on Windows with AutoCAD installed.
# Streamlit Cloud runs Linux, so hide DWG there while retaining DWG support for
# the existing Windows deployment.
if os.name == "nt":
    CAD_FORMATS = {"DWG": "dwg", **CAD_FORMATS}


st.set_page_config(
    page_title="CAD to Visio Validation",
    page_icon="✅",
    layout="wide",
)


def _save_upload(uploaded_file, folder):
    path = Path(folder) / uploaded_file.name
    path.write_bytes(uploaded_file.getbuffer())
    return path


def _extract_visio_data(vsdx_path):
    pages = extract_visio_data(str(vsdx_path))
    return {
        "file_name": vsdx_path.name,
        "page_count": len(pages),
        "pages": pages,
    }


st.title("CAD to Visio Title Block Validation")


st.info(
    "DWG extraction is available only on Windows with AutoCAD installed. "
    "DWF and vector PDF extraction use the local Python parsers. "
    "The VSDX parser does not require Microsoft Visio."
)

cad_format = st.selectbox(
    "Select CAD file format",
    options=list(CAD_FORMATS),
    format_func=lambda value: f"{value} (supported)",
    help="Select the format of the CAD source file you want to compare with Visio.",
)
cad_file = st.file_uploader(
    f"Upload {cad_format} file",
    type=[CAD_FORMATS[cad_format]],
)
vsdx_file = st.file_uploader("Upload Visio VSDX", type=["vsdx"])

if st.button("Run validation", type="primary", disabled=not (cad_file and vsdx_file)):
    try:
        with tempfile.TemporaryDirectory(prefix="cad_visio_validation_") as work_dir:
            work_path = Path(work_dir)
            cad_path = _save_upload(cad_file, work_path)
            vsdx_path = _save_upload(vsdx_file, work_path)

            with st.status("Extracting and comparing all sheets...", expanded=True) as status:
                st.write(f"Extracting {cad_format} title blocks...")
                dwg_data = extract_cad_data(cad_path, cad_format)

                st.write("Extracting Visio pages and shapes...")
                visio_data = _extract_visio_data(vsdx_path)

                st.write("Comparing title blocks sheet by sheet...")
                report = compare_titleblocks(dwg_data, visio_data)
                status.update(label="Validation completed", state="complete")

            st.session_state["report"] = report
            st.session_state["excel_report"] = build_excel_report(report).getvalue()

    except Exception as error:
        st.error(f"Validation failed: {error}")


report = st.session_state.get("report")
if report:
    overall = report["overall_status"]
    if overall == "PASS":
        st.success("All sheets passed validation.")
    else:
        st.error("Validation completed with failures. Review the sheet details below.")

    metrics = st.columns(6)
    metrics[0].metric("Sheets", report["total_sheets"])
    metrics[1].metric("Passed sheets", report["passed_sheets"])
    metrics[2].metric("Failed sheets", report["failed_sheets"])
    metrics[3].metric("Fields", report["total_fields"])
    metrics[4].metric("Passed fields", report["passed"])
    metrics[5].metric("Failed fields", report["failed"])

    rows = []
    for sheet in report["sheets"]:
        for result in sheet["results"]:
            rows.append({
                "Sheet": sheet["sheet"],
                "Field": result["field"],
                "Expected (DWG)": result["expected_dwg"],
                "Actual (Visio)": result["actual_visio"],
                "Status": result["status"],
            })

    st.subheader("Comparison details")
    st.dataframe(rows, use_container_width=True, hide_index=True)

    st.download_button(
        "Download Excel report",
        data=st.session_state["excel_report"],
        file_name="cad_visio_validation_report.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
    st.download_button(
        "Download JSON report",
        data=json.dumps(report, indent=4, ensure_ascii=False),
        file_name="comparison_report.json",
        mime="application/json",
    )
