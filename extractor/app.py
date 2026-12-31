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
    # Directory uploads preserve the relative path in ``name`` (for example
    # ``CAD/7799048.dwg``). The extractors only need the file itself, so keep
    # the basename and avoid requiring the uploaded subdirectories to exist.
    file_name = Path(str(uploaded_file.name).replace("\\", "/")).name
    path = Path(folder) / file_name
    path.write_bytes(uploaded_file.getbuffer())
    return path


def _extract_visio_data(vsdx_path):
    pages = extract_visio_data(str(vsdx_path))
    return {
        "file_name": vsdx_path.name,
        "page_count": len(pages),
        "pages": pages,
    }


def _file_key(file_name):
    """Return the case-insensitive filename stem used for pairing uploads."""

    return Path(file_name).stem.casefold()


def _index_uploads(uploaded_files, description):
    """Index uploads by stem and reject ambiguous duplicate stems."""

    indexed = {}
    duplicates = []
    for uploaded_file in uploaded_files:
        key = _file_key(uploaded_file.name)
        if key in indexed:
            duplicates.append(f"{description}: {uploaded_file.name} and {indexed[key].name}")
        indexed[key] = uploaded_file
    if duplicates:
        raise ValueError("Duplicate filename stems cannot be matched uniquely: " + "; ".join(duplicates))
    return indexed


def _build_batch_report(file_reports, unmatched_cad, unmatched_visio):
    """Flatten per-file reports into the shape used by the UI and exports."""

    sheets = []
    for item in file_reports:
        for sheet in item["report"].get("sheets", []):
            sheets.append({
                **sheet,
                "cad_file": item["cad_file"],
                "visio_file": item["visio_file"],
            })

    return {
        "is_batch": True,
        "overall_status": (
            "PASS"
            if file_reports
            and not unmatched_cad
            and not unmatched_visio
            and all(item["report"]["overall_status"] == "PASS" for item in file_reports)
            else "FAIL"
        ),
        "total_files": len(file_reports) + len(unmatched_cad),
        "matched_files": len(file_reports),
        "failed_files": sum(item["report"]["overall_status"] != "PASS" for item in file_reports),
        "unmatched_cad": sorted(unmatched_cad),
        "unmatched_visio": sorted(unmatched_visio),
        "files": [
            {
                "cad_file": item["cad_file"],
                "visio_file": item["visio_file"],
                "overall_status": item["report"]["overall_status"],
            }
            for item in file_reports
        ],
        "total_sheets": sum(item["report"]["total_sheets"] for item in file_reports),
        "passed_sheets": sum(item["report"]["passed_sheets"] for item in file_reports),
        "failed_sheets": sum(item["report"]["failed_sheets"] for item in file_reports),
        "total_fields": sum(item["report"]["total_fields"] for item in file_reports),
        "passed": sum(item["report"]["passed"] for item in file_reports),
        "failed": sum(item["report"]["failed"] for item in file_reports),
        "missing": sum(item["report"]["missing"] for item in file_reports),
        "sheets": sheets,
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
cad_files = st.file_uploader(
    f"Select {cad_format} folder",
    type=[CAD_FORMATS[cad_format]],
    accept_multiple_files="directory",
    help="Select a folder containing CAD files. Each file is matched to a VSDX file with the same filename stem.",
)
vsdx_files = st.file_uploader(
    "Select Visio VSDX folder",
    type=["vsdx"],
    accept_multiple_files="directory",
    help="Select a folder containing VSDX files with the same filename stems as the CAD files.",
)

if st.button("Run bulk validation", type="primary", disabled=not (cad_files and vsdx_files)):
    try:
        with tempfile.TemporaryDirectory(prefix="cad_visio_validation_") as work_dir:
            work_path = Path(work_dir)
            cad_by_key = _index_uploads(cad_files, cad_format)
            vsdx_by_key = _index_uploads(vsdx_files, "VSDX")
            matched_keys = sorted(cad_by_key.keys() & vsdx_by_key.keys())
            unmatched_cad = [cad_by_key[key].name for key in cad_by_key.keys() - vsdx_by_key.keys()]
            unmatched_visio = [vsdx_by_key[key].name for key in vsdx_by_key.keys() - cad_by_key.keys()]

            if not matched_keys:
                raise ValueError("No CAD/VSDX pair has the same filename stem.")

            file_reports = []
            with st.status(f"Processing {len(matched_keys)} matched file pair(s)...", expanded=True) as status:
                for index, key in enumerate(matched_keys, start=1):
                    cad_file = cad_by_key[key]
                    vsdx_file = vsdx_by_key[key]
                    st.write(f"[{index}/{len(matched_keys)}] {cad_file.name} ↔ {vsdx_file.name}")
                    cad_path = _save_upload(cad_file, work_path)
                    vsdx_path = _save_upload(vsdx_file, work_path)

                    cad_data = extract_cad_data(cad_path, cad_format)
                    visio_data = _extract_visio_data(vsdx_path)
                    file_reports.append({
                        "cad_file": cad_file.name,
                        "visio_file": vsdx_file.name,
                        "report": compare_titleblocks(cad_data, visio_data),
                    })

                report = _build_batch_report(file_reports, unmatched_cad, unmatched_visio)
                status.update(label="Bulk validation completed", state="complete")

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
    metrics[0].metric("Files", report.get("total_files", 1))
    metrics[1].metric("Matched files", report.get("matched_files", 1))
    metrics[2].metric("Failed files", report.get("failed_files", 0))
    metrics[3].metric("Sheets", report["total_sheets"])
    metrics[4].metric("Passed fields", report["passed"])
    metrics[5].metric("Failed fields", report["failed"])

    if report.get("unmatched_cad"):
        st.warning("CAD files without matching VSDX: " + ", ".join(report["unmatched_cad"]))
    if report.get("unmatched_visio"):
        st.warning("VSDX files without matching CAD: " + ", ".join(report["unmatched_visio"]))

    rows = []
    for sheet in report["sheets"]:
        for result in sheet["results"]:
            rows.append({
                "CAD file": sheet.get("cad_file", report.get("dwg_file", "")),
                "Visio file": sheet.get("visio_file", report.get("visio_file", "")),
                "Sheet": sheet["sheet"],
                "Field": result["field"],
                "Expected (CAD)": result["expected_dwg"],
                "Actual (Visio)": result["actual_visio"],
                "Status": result["status"],
            })

    st.subheader("Comparison details")
    st.dataframe(rows, use_container_width=True, hide_index=True)

    st.download_button(
        "Download Excel report",
        data=st.session_state["excel_report"],
        file_name="cad_visio_bulk_validation_report.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
    st.download_button(
        "Download JSON report",
        data=json.dumps(report, indent=4, ensure_ascii=False),
        file_name="comparison_report.json",
        mime="application/json",
    )
