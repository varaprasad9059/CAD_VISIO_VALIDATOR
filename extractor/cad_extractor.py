"""Extract title-block fields from DWG, DWF, and vector PDF files."""

import re
from pathlib import Path

DATE_PATTERN = re.compile(r"\d{1,2}/[A-Z]{3}/\d{2,4}", re.IGNORECASE)
LABEL_WORDS = {
    "CAD",
    "FILENAME:",
    "TITLE:",
    "DATE:",
    "SHEET",
    "REVISION",
    "DRAWN",
    "BY:",
    "CHANGE",
    "ORDER",
    "REL",
    "RELEASED",
    "PRINT",
    "TECHNICAL",
    "SERVICES",
    "REVISION",
    "DRAWN BY:",
    "CAD FILENAME:",
    "CHANGE ORDER",
    "SHEET",
    "TITLE:",
}


def _clean(value):
    return re.sub(r"\s+", " ", str(value or "")).strip()


def _empty_attributes():
    return {
        "SNO": "",
        "PROJECT": "",
        "HISTORY_DATE": "",
        "DATE": "",
        "CAD_FILE": "",
        "SHEET": "",
        "REVISION": "",
        "HISTORY": "",
        "TITLE1": "",
        "TITLE2": "",
        "TITLE3": "",
        "DRAFTER": "",
        "DRAWN_BY": "",
    }


def _titleblock(file_name, layout, attributes, block_name="PUBLISHED TITLEBLOCK"):
    return {
        "block_name": block_name,
        "layout": layout,
        "handle": "",
        "attributes": {**_empty_attributes(), **attributes},
    }


def _result(file_path, titleblocks, skipped_entities=None):
    return {
        "file_name": Path(file_path).name,
        "file_path": str(Path(file_path).resolve()),
        "titleblock_count": len(titleblocks),
        "titleblocks": titleblocks,
        "skipped_entities": skipped_entities or [],
    }


def _group_rows(items, y_key, tolerance=4):
    rows = []
    for item in sorted(items, key=lambda value: value[y_key]):
        if not rows or abs(rows[-1][0][y_key] - item[y_key]) > tolerance:
            rows.append([item])
        else:
            rows[-1].append(item)
    return [sorted(row, key=lambda value: value["x"]) for row in rows]


def _row_text(row):
    return _clean(" ".join(item["text"] for item in row))


def _find_text(items, text):
    expected = _clean(text).upper()
    return [item for item in items if _clean(item["text"]).upper() == expected]


def _nearest(items, anchor, predicate=lambda item: True):
    candidates = [item for item in items if predicate(item)]
    if not candidates:
        return ""
    return min(
        candidates,
        key=lambda item: abs(item["x"] - anchor["x"]) + abs(item["y"] - anchor["y"]),
    )["text"]


def _extract_dwf_attributes(text_entities, file_stem, sheet_name):
    items = [
        {"text": _clean(entity.text), "x": entity.points[0].x, "y": entity.points[0].y}
        for entity in text_entities
        if entity.text and entity.points
    ]
    labels = {item["text"].upper(): item for item in items}
    attributes = _empty_attributes()

    cad_label = labels.get("CAD FILENAME:")
    if cad_label is None:
        cad_label = labels.get("CAD")
    sheet_label = labels.get("SHEET")
    date_label = labels.get("DATE:")
    revision_label = labels.get("REVISION")
    drawn_label = labels.get("DRAWN BY:")

    numeric = lambda item: bool(re.fullmatch(r"\d{3,}", item["text"]))
    date = lambda item: bool(DATE_PATTERN.fullmatch(item["text"]))

    attributes["CAD_FILE"] = _nearest(items, cad_label, numeric) if cad_label else file_stem
    attributes["PROJECT"] = attributes["CAD_FILE"] or file_stem
    attributes["SHEET"] = _nearest(items, sheet_label, numeric) if sheet_label else sheet_name.rsplit("-", 1)[-1]
    attributes["DATE"] = _nearest(items, date_label, date) if date_label else ""
    attributes["HISTORY_DATE"] = attributes["DATE"]
    attributes["REVISION"] = (
        _nearest(items, revision_label, lambda item: len(item["text"]) <= 4)
        if revision_label else ""
    )
    attributes["HISTORY"] = attributes["REVISION"]

    if drawn_label:
        attributes["DRAWN_BY"] = _nearest(
            items,
            drawn_label,
            lambda item: item["text"].upper() not in LABEL_WORDS
            and not item["text"].isdigit()
            and not DATE_PATTERN.fullmatch(item["text"]),
        )

    title_label = labels.get("TITLE:")
    title_candidates = [
        item for item in items
        if title_label
        and item["x"] >= title_label["x"]
        and title_label["y"] - 0.45 <= item["y"] <= title_label["y"]
        and item["text"].upper() not in LABEL_WORDS
    ]
    title_rows = _group_rows(title_candidates, "y", tolerance=0.04)
    title_rows = [_row_text(row) for row in sorted(title_rows, key=lambda row: row[0]["y"], reverse=True)]
    for index, value in enumerate(title_rows[:3], start=1):
        attributes[f"TITLE{index}"] = value

    return attributes


def extract_dwf_data(dwf_path):
    """Extract title-block text from every sheet in a DWF package."""

    import ezdwf

    path = Path(dwf_path)
    drawing = ezdwf.read(str(path))
    titleblocks = []
    for sheet in drawing.sheets:
        attributes = _extract_dwf_attributes(sheet.query("TEXT"), path.stem, sheet.name)
        titleblocks.append(_titleblock(path.name, sheet.name, attributes, "DWF TITLEBLOCK"))
    return _result(path, titleblocks)


def _pdf_words(page):
    return [
        {
            "text": _clean(word["text"]),
            "x": float(word["x0"]),
            "y": float(word["top"]),
        }
        for word in page.extract_words()
        if word.get("text")
    ]


def _pdf_label(words, first, second=None):
    matches = []
    for index, word in enumerate(words):
        if word["text"].upper() != first:
            continue
        if second is None:
            matches.append(word)
            continue
        if index + 1 < len(words) and words[index + 1]["text"].upper() == second:
            matches.append({**word, "x": word["x"]})
    return max(matches, key=lambda item: item["y"]) if matches else None


def _extract_pdf_attributes(page, file_stem, page_number):
    words = _pdf_words(page)
    attributes = _empty_attributes()
    cad_label = _pdf_label(words, "CAD", "FILENAME:")
    title_label = _pdf_label(words, "TITLE:")
    sheet_label = _pdf_label(words, "SHEET")
    date_label = _pdf_label(words, "DATE:")
    revision_label = _pdf_label(words, "REVISION")

    def near(label, predicate):
        return _nearest(words, label, predicate) if label else ""

    numeric = lambda item: bool(re.fullmatch(r"\d{3,}", item["text"]))
    date = lambda item: bool(DATE_PATTERN.fullmatch(item["text"]))
    attributes["CAD_FILE"] = near(cad_label, numeric) or file_stem
    attributes["PROJECT"] = attributes["CAD_FILE"]
    attributes["SHEET"] = near(sheet_label, numeric) or str(page_number)
    attributes["DATE"] = near(date_label, date)
    attributes["HISTORY_DATE"] = attributes["DATE"]
    attributes["REVISION"] = near(revision_label, lambda item: len(item["text"]) <= 4)
    attributes["HISTORY"] = attributes["REVISION"]

    if title_label:
        candidates = [
            item for item in words
            if item["x"] >= title_label["x"]
            and title_label["y"] - 10 <= item["y"] <= title_label["y"] + 35
            and item["text"].upper() not in LABEL_WORDS
        ]
        rows = [_row_text(row) for row in _group_rows(candidates, "y")]
        for index, value in enumerate(rows[:3], start=1):
            attributes[f"TITLE{index}"] = value

    draw_label = _pdf_label(words, "DRAWN", "BY:")
    if draw_label:
        drawn_candidates = [
            item for item in words
            if draw_label["x"] <= item["x"] <= draw_label["x"] + 90
            and draw_label["y"] - 2 <= item["y"] <= draw_label["y"] + 10
            and item["text"].upper() not in LABEL_WORDS
            and not DATE_PATTERN.fullmatch(item["text"])
        ]
        if drawn_candidates:
            attributes["DRAWN_BY"] = _row_text(drawn_candidates)
        else:
            attributes["DRAWN_BY"] = near(
                draw_label,
                lambda item: item["text"].upper() not in LABEL_WORDS
                and not DATE_PATTERN.fullmatch(item["text"]),
            )

    return attributes


def extract_pdf_data(pdf_path):
    """Extract title-block text from every PDF page."""

    import pdfplumber

    path = Path(pdf_path)
    titleblocks = []
    with pdfplumber.open(path) as document:
        for page_number, page in enumerate(document.pages, start=1):
            attributes = _extract_pdf_attributes(page, path.stem, page_number)
            titleblocks.append(
                _titleblock(path.name, attributes["SHEET"] or str(page_number), attributes, "PDF TITLEBLOCK")
            )
    return _result(path, titleblocks)


def extract_cad_data(cad_path, cad_format):
    """Dispatch extraction based on the selected CAD format."""

    format_name = cad_format.upper()
    if format_name == "DWG":
        # Load the AutoCAD/pywin32 integration only when DWG is requested.
        # This keeps DWF and PDF deployments compatible with Linux hosts such
        # as Streamlit Community Cloud.
        from dwg_extractor import extract_dwg_data

        return extract_dwg_data(str(cad_path))
    if format_name == "DWF":
        return extract_dwf_data(str(cad_path))
    if format_name == "PDF":
        return extract_pdf_data(str(cad_path))
    raise ValueError(f"Unsupported CAD format: {cad_format}")
