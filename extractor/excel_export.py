from io import BytesIO

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
PASS_FILL = PatternFill("solid", fgColor="C6EFCE")
FAIL_FILL = PatternFill("solid", fgColor="FFC7CE")
MISSING_FILL = PatternFill("solid", fgColor="FFEB9C")


def _style_header(row):
    for cell in row:
        cell.fill = HEADER_FILL
        cell.font = Font(color="FFFFFF", bold=True)
        cell.alignment = Alignment(horizontal="center")


def _style_status(cell):
    cell.font = Font(bold=True)
    if cell.value == "PASS":
        cell.fill = PASS_FILL
    elif cell.value == "FAIL":
        cell.fill = FAIL_FILL
    elif cell.value == "MISSING":
        cell.fill = MISSING_FILL


def _fit_columns(sheet):
    for column_cells in sheet.columns:
        width = max(len(str(cell.value or "")) for cell in column_cells) + 2
        sheet.column_dimensions[get_column_letter(column_cells[0].column)].width = min(width, 42)


def _add_results_sheet(workbook, title, sheets):
    worksheet = workbook.create_sheet(title)
    worksheet.append(["Sheet", "Field", "Expected (DWG)", "Actual (Visio)", "Status"])
    _style_header(worksheet[1])

    for sheet in sheets:
        for result in sheet["results"]:
            worksheet.append([
                sheet["sheet"],
                result["field"],
                result["expected_dwg"],
                result["actual_visio"],
                result["status"],
            ])
            _style_status(worksheet.cell(worksheet.max_row, 5))

    worksheet.freeze_panes = "A2"
    worksheet.auto_filter.ref = worksheet.dimensions
    _fit_columns(worksheet)
    return worksheet


def build_excel_report(report):
    """Return the comparison report as an in-memory XLSX workbook."""

    if report.get("is_batch"):
        return build_bulk_excel_report(report)

    workbook = Workbook()
    summary = workbook.active
    summary.title = "Summary"

    summary.append(["CAD to Visio Validation Report"])
    summary["A1"].font = Font(size=16, bold=True, color="FFFFFF")
    summary["A1"].fill = HEADER_FILL
    summary.merge_cells("A1:B1")

    summary_rows = [
        ("DWG file", report.get("dwg_file", "")),
        ("Visio file", report.get("visio_file", "")),
        ("Overall result", report.get("overall_status", "")),
        ("Total sheets", report.get("total_sheets", 0)),
        ("Passed sheets", report.get("passed_sheets", 0)),
        ("Failed sheets", report.get("failed_sheets", 0)),
        ("Total fields", report.get("total_fields", 0)),
        ("Passed fields", report.get("passed", 0)),
        ("Failed fields", report.get("failed", 0)),
        ("Missing fields", report.get("missing", 0)),
    ]

    for row in summary_rows:
        summary.append(list(row))

    summary["A3"].font = Font(bold=True)
    summary["B3"].font = Font(bold=True)
    summary["B3"].fill = PASS_FILL if report.get("overall_status") == "PASS" else FAIL_FILL

    summary.append([])
    summary.append(["Sheet", "Result", "Passed", "Failed", "Missing"])
    _style_header(summary[summary.max_row])
    for sheet in report.get("sheets", []):
        summary.append([
            sheet["sheet"],
            sheet["overall_status"],
            sheet["passed"],
            sheet["failed"],
            sheet["missing"],
        ])
        _style_status(summary.cell(summary.max_row, 2))

    summary.freeze_panes = "A13"
    _fit_columns(summary)

    _add_results_sheet(workbook, "All Results", report.get("sheets", []))

    for sheet in report.get("sheets", []):
        sheet_name = f"Sheet {sheet['sheet']}"[:31]
        _add_results_sheet(workbook, sheet_name, [sheet])

    output = BytesIO()
    workbook.save(output)
    output.seek(0)
    return output


def build_bulk_excel_report(report):
    """Return one workbook containing a batch summary and all field results."""

    workbook = Workbook()
    summary = workbook.active
    summary.title = "Summary"
    summary.append(["CAD to Visio Bulk Validation Report"])
    summary["A1"].font = Font(size=16, bold=True, color="FFFFFF")
    summary["A1"].fill = HEADER_FILL
    summary.merge_cells("A1:B1")

    summary_rows = [
        ("Overall result", report.get("overall_status", "")),
        ("Total CAD files", report.get("total_files", 0)),
        ("Matched files", report.get("matched_files", 0)),
        ("Unmatched CAD files", len(report.get("unmatched_cad", []))),
        ("Unmatched Visio files", len(report.get("unmatched_visio", []))),
        ("Failed files", report.get("failed_files", 0)),
        ("Total sheets", report.get("total_sheets", 0)),
        ("Passed sheets", report.get("passed_sheets", 0)),
        ("Failed sheets", report.get("failed_sheets", 0)),
        ("Total fields", report.get("total_fields", 0)),
        ("Passed fields", report.get("passed", 0)),
        ("Failed fields", report.get("failed", 0)),
        ("Missing fields", report.get("missing", 0)),
    ]
    for row in summary_rows:
        summary.append(list(row))

    summary["A3"].font = Font(bold=True)
    summary["B3"].font = Font(bold=True)
    _style_status(summary["B3"])

    summary.append([])
    summary.append(["CAD file", "Visio file", "Result"])
    _style_header(summary[summary.max_row])
    for item in report.get("files", []):
        summary.append([item["cad_file"], item["visio_file"], item["overall_status"]])
        _style_status(summary.cell(summary.max_row, 3))
    summary.freeze_panes = "A18"
    _fit_columns(summary)

    worksheet = workbook.create_sheet("All Results")
    worksheet.append(["CAD file", "Visio file", "Sheet", "Field", "Expected (CAD)", "Actual (Visio)", "Status"])
    _style_header(worksheet[1])
    for sheet in report.get("sheets", []):
        for result in sheet["results"]:
            worksheet.append([
                sheet.get("cad_file", ""),
                sheet.get("visio_file", ""),
                sheet["sheet"],
                result["field"],
                result["expected_dwg"],
                result["actual_visio"],
                result["status"],
            ])
            _style_status(worksheet.cell(worksheet.max_row, 7))
    worksheet.freeze_panes = "A2"
    worksheet.auto_filter.ref = worksheet.dimensions
    _fit_columns(worksheet)

    unmatched = workbook.create_sheet("Unmatched Files")
    unmatched.append(["Type", "File"])
    _style_header(unmatched[1])
    for file_name in report.get("unmatched_cad", []):
        unmatched.append(["CAD without matching VSDX", file_name])
    for file_name in report.get("unmatched_visio", []):
        unmatched.append(["VSDX without matching CAD", file_name])
    _fit_columns(unmatched)

    output = BytesIO()
    workbook.save(output)
    output.seek(0)
    return output
