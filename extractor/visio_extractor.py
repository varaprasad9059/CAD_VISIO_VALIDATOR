import argparse
import json
import math
import os
import re
import zipfile
import xml.etree.ElementTree as ET


# --------------------------------------------------
# CONFIGURATION
# --------------------------------------------------

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

DEFAULT_VSDX_PATH = os.path.join(
    BASE_DIR,
    "sample_data",
    "7799157.vsdx"
)

DEFAULT_OUTPUT_PATH = os.path.join(
    BASE_DIR,
    "output",
    "visio_extracted.json"
)

REL_NS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"


# --------------------------------------------------
# XML HELPERS
# --------------------------------------------------

def get_local_name(tag):
    """Remove XML namespace from tag name."""
    return tag.split("}")[-1]


def get_direct_child(element, child_name):
    """Find a direct child element by its local XML name."""

    for child in element:
        if get_local_name(child.tag) == child_name:
            return child

    return None


def get_direct_children(element, child_name):
    """Return all direct children with the given local XML name."""

    return [
        child
        for child in element
        if get_local_name(child.tag) == child_name
    ]


def to_float(value, default=0.0):
    """Convert a Visio cell value to float when possible."""

    if value is None or value == "":
        return default

    try:
        return float(value)
    except (TypeError, ValueError):
        return default


# --------------------------------------------------
# EXTRACT CELL VALUES
# --------------------------------------------------

def get_cell_value(shape, cell_name):
    """
    Read a Visio cell value directly from the shape.

    Visio XML commonly stores PinX, PinY, Width,
    Height and Angle as direct Cell children.
    """

    for child in shape:

        if get_local_name(child.tag) == "Cell":

            if child.attrib.get("N") == cell_name:
                return child.attrib.get("V")

    return None


def get_section_rows(shape, section_name):
    """Return Row elements from a named Shape section."""

    rows = []

    for child in shape:

        if get_local_name(child.tag) != "Section":
            continue

        if child.attrib.get("N") != section_name:
            continue

        for row in child:

            if get_local_name(row.tag) == "Row":
                rows.append(row)

    return rows


def get_row_cell_value(row, cell_name):
    """Read a named Cell value from a section Row."""

    for child in row:

        if get_local_name(child.tag) != "Cell":
            continue

        if child.attrib.get("N") == cell_name:
            return child.attrib.get("V")

    return None


# --------------------------------------------------
# EXTRACT TEXT FROM A VISIO SHAPE
# --------------------------------------------------

def collect_text_content(element):
    """
    Collect visible text from a Visio Text element.

    Visio stores some strings as element tails, for example:

        <Text><cp IX="0"/><pp IX="0"/>24.12.2026</Text>

    Field values are stored inside <fld> elements.
    Nested child shapes are not part of this Text node.
    """

    parts = []

    if element.text:
        parts.append(element.text)

    for child in element:

        parts.append(collect_text_content(child))

        if child.tail:
            parts.append(child.tail)

    return "".join(parts)


def extract_shape_text(shape):
    """
    Read only this shape's own Text element.

    Nested child shapes are processed separately.
    """

    text_parts = []

    for child in shape:

        if get_local_name(child.tag) != "Text":
            continue

        raw_text = collect_text_content(child)
        cleaned_lines = [
            line.strip()
            for line in raw_text.splitlines()
        ]
        cleaned_text = "\n".join(
            line
            for line in cleaned_lines
            if line
        ).strip()

        if cleaned_text:
            text_parts.append(cleaned_text)

    return "\n".join(text_parts).strip()


# --------------------------------------------------
# EXTRACT SHAPE GEOMETRY
# --------------------------------------------------

def extract_shape_geometry(shape):

    return {
        "pin_x": get_cell_value(shape, "PinX"),
        "pin_y": get_cell_value(shape, "PinY"),
        "width": get_cell_value(shape, "Width"),
        "height": get_cell_value(shape, "Height"),
        "loc_pin_x": get_cell_value(shape, "LocPinX"),
        "loc_pin_y": get_cell_value(shape, "LocPinY"),
        "angle": get_cell_value(shape, "Angle"),
        "flip_x": get_cell_value(shape, "FlipX"),
        "flip_y": get_cell_value(shape, "FlipY")
    }


def local_point_to_page(local_x, local_y, parent_transform):
    """
    Convert a point from a parent shape's local coordinates
    into page coordinates.
    """

    if parent_transform is None:
        return local_x, local_y

    delta_x = local_x - parent_transform["loc_pin_x"]
    delta_y = local_y - parent_transform["loc_pin_y"]

    if parent_transform["flip_x"]:
        delta_x = -delta_x

    if parent_transform["flip_y"]:
        delta_y = -delta_y

    angle = parent_transform["page_angle"]
    cos_a = math.cos(angle)
    sin_a = math.sin(angle)

    page_x = (
        parent_transform["page_pin_x"]
        + (delta_x * cos_a)
        - (delta_y * sin_a)
    )
    page_y = (
        parent_transform["page_pin_y"]
        + (delta_x * sin_a)
        + (delta_y * cos_a)
    )

    return page_x, page_y


def build_page_transform(geometry, parent_transform):
    """Compute page pin position and page angle for one shape."""

    local_pin_x = to_float(geometry.get("pin_x"))
    local_pin_y = to_float(geometry.get("pin_y"))
    local_angle = to_float(geometry.get("angle"))
    flip_x = to_float(geometry.get("flip_x")) != 0.0
    flip_y = to_float(geometry.get("flip_y")) != 0.0

    page_pin_x, page_pin_y = local_point_to_page(
        local_pin_x,
        local_pin_y,
        parent_transform
    )

    parent_angle = 0.0
    if parent_transform is not None:
        parent_angle = parent_transform["page_angle"]
        if parent_transform["flip_x"] != parent_transform["flip_y"]:
            local_angle = -local_angle

    return {
        "page_pin_x": page_pin_x,
        "page_pin_y": page_pin_y,
        "page_angle": parent_angle + local_angle,
        "loc_pin_x": to_float(geometry.get("loc_pin_x")),
        "loc_pin_y": to_float(geometry.get("loc_pin_y")),
        "flip_x": flip_x,
        "flip_y": flip_y
    }


# --------------------------------------------------
# EXTRACT SHAPE METADATA
# --------------------------------------------------

def extract_user_cells(shape):
    """Read User-defined cells such as DWGEntityType."""

    user_cells = {}

    for row in get_section_rows(shape, "User"):

        row_name = row.attrib.get("N") or row.attrib.get("IX")

        if not row_name:
            continue

        user_cells[row_name] = get_row_cell_value(row, "Value")

    return user_cells


def extract_custom_properties(shape):
    """Read Shape Data / custom properties."""

    properties = {}

    for row in get_section_rows(shape, "Prop"):

        label = (
            get_row_cell_value(row, "Label")
            or row.attrib.get("N")
            or row.attrib.get("IX")
        )
        value = get_row_cell_value(row, "Value")

        if label:
            properties[label] = value

    return properties


def extract_shape_metadata(shape):

    return {
        "shape_id": shape.attrib.get("ID", ""),
        "shape_name": shape.attrib.get("Name", ""),
        "shape_name_u": shape.attrib.get("NameU", ""),
        "shape_type": shape.attrib.get("Type", ""),
        "master": shape.attrib.get("Master", ""),
        "master_shape": shape.attrib.get("MasterShape", ""),
        "unique_id": shape.attrib.get("UniqueID", "")
    }


# --------------------------------------------------
# PAGE AND MASTER INFORMATION
# --------------------------------------------------

def load_relationship_map(zip_file, rels_path):
    """Map relationship IDs to target file names."""

    relationships = {}

    xml_data = zip_file.read(rels_path)
    root = ET.fromstring(xml_data)

    for relationship in root:

        if get_local_name(relationship.tag) != "Relationship":
            continue

        rel_id = relationship.attrib.get("Id")
        target = relationship.attrib.get("Target", "")

        if rel_id and target:
            relationships[rel_id] = os.path.basename(target)

    return relationships


def get_page_catalog(zip_file):
    """
    Return page metadata keyed by page XML file name.

    Page IDs in Visio often start at 0, while page files
    are named page1.xml, page2.xml, and so on.
    """

    page_catalog = {}

    rels_path = "visio/pages/_rels/pages.xml.rels"
    pages_path = "visio/pages/pages.xml"

    relationships = load_relationship_map(zip_file, rels_path)
    xml_data = zip_file.read(pages_path)
    root = ET.fromstring(xml_data)

    for page in root:

        if get_local_name(page.tag) != "Page":
            continue

        rel_element = get_direct_child(page, "Rel")
        rel_id = None

        if rel_element is not None:
            rel_id = rel_element.attrib.get(REL_NS + "id")

        page_file = relationships.get(rel_id)

        if not page_file:
            continue

        page_catalog[page_file] = {
            "page_id": page.attrib.get("ID", ""),
            "page_name": page.attrib.get("Name", ""),
            "page_name_u": page.attrib.get("NameU", "")
        }

    return page_catalog


def load_masters(zip_file):
    """Load master ID to master name mapping."""

    masters = {}
    masters_path = "visio/masters/masters.xml"

    if masters_path not in zip_file.namelist():
        return masters

    root = ET.fromstring(zip_file.read(masters_path))

    for master in root.iter():

        if get_local_name(master.tag) != "Master":
            continue

        master_id = master.attrib.get("ID")

        if not master_id:
            continue

        masters[master_id] = {
            "name": master.attrib.get("Name", ""),
            "name_u": master.attrib.get("NameU", ""),
            "unique_id": master.attrib.get("UniqueID", "")
        }

    return masters


def extract_page_connects(page_root):
    """Extract glue / connection records from a page."""

    connects = []
    connects_element = get_direct_child(page_root, "Connects")

    if connects_element is None:
        return connects

    for connect in connects_element:

        if get_local_name(connect.tag) != "Connect":
            continue

        connects.append({
            "from_sheet": connect.attrib.get("FromSheet", ""),
            "from_cell": connect.attrib.get("FromCell", ""),
            "from_part": connect.attrib.get("FromPart", ""),
            "to_sheet": connect.attrib.get("ToSheet", ""),
            "to_cell": connect.attrib.get("ToCell", ""),
            "to_part": connect.attrib.get("ToPart", "")
        })

    return connects


# --------------------------------------------------
# RECURSIVE SHAPE EXTRACTION
# --------------------------------------------------

def extract_shape_record(
    shape,
    masters,
    parent_shape_id,
    parent_transform,
    inherited_master_id
):
    """Build one shape record, including page coordinates."""

    metadata = extract_shape_metadata(shape)
    geometry = extract_shape_geometry(shape)
    user_cells = extract_user_cells(shape)
    page_transform = build_page_transform(
        geometry,
        parent_transform
    )

    master_id = metadata["master"] or inherited_master_id
    master_info = masters.get(master_id, {})

    child_ids = []
    shapes_element = get_direct_child(shape, "Shapes")

    if shapes_element is not None:

        for child_shape in get_direct_children(shapes_element, "Shape"):
            child_ids.append(child_shape.attrib.get("ID", ""))

    shape_data = {
        **metadata,
        "parent_shape_id": parent_shape_id or "",
        "child_shape_ids": child_ids,
        "master_name": master_info.get("name", ""),
        "master_name_u": master_info.get("name_u", ""),
        "text": extract_shape_text(shape),
        "dwg_entity_type": user_cells.get("DWGEntityType", ""),
        "user_cells": user_cells,
        "custom_properties": extract_custom_properties(shape),
        "geometry": {
            **geometry,
            "page_pin_x": page_transform["page_pin_x"],
            "page_pin_y": page_transform["page_pin_y"],
            "page_angle": page_transform["page_angle"]
        }
    }

    return shape_data, page_transform, master_id


def extract_shapes_recursive(
    shapes_element,
    masters,
    parent_shape_id=None,
    parent_transform=None,
    inherited_master_id=""
):
    """Extract shapes and nested group children in document order."""

    extracted = []

    if shapes_element is None:
        return extracted

    for shape in get_direct_children(shapes_element, "Shape"):

        shape_data, page_transform, master_id = extract_shape_record(
            shape,
            masters,
            parent_shape_id,
            parent_transform,
            inherited_master_id
        )

        extracted.append(shape_data)

        nested_shapes = get_direct_child(shape, "Shapes")

        if nested_shapes is not None:

            extracted.extend(
                extract_shapes_recursive(
                    nested_shapes,
                    masters,
                    parent_shape_id=shape.attrib.get("ID", ""),
                    parent_transform=page_transform,
                    inherited_master_id=master_id
                )
            )

    return extracted


# --------------------------------------------------
# EXTRACT ALL SHAPES FROM VSDX
# --------------------------------------------------

def extract_visio_data(vsdx_path):

    pages_data = []

    try:
        zip_file = zipfile.ZipFile(vsdx_path, "r")
    except zipfile.BadZipFile as error:
        raise ValueError(
            f"Corrupted or invalid VSDX file: {vsdx_path}"
        ) from error

    with zip_file:

        try:
            page_catalog = get_page_catalog(zip_file)
        except KeyError as error:
            raise ValueError(
                "VSDX is missing page relationship or pages.xml data."
            ) from error
        except ET.ParseError as error:
            raise ValueError(
                "Unable to parse Visio pages.xml."
            ) from error

        masters = load_masters(zip_file)

        page_files = [
            name
            for name in zip_file.namelist()
            if re.fullmatch(
                r"visio/pages/page\d+\.xml",
                name
            )
        ]

        page_files = sorted(
            page_files,
            key=lambda name: int(
                re.search(
                    r"page(\d+)\.xml",
                    name
                ).group(1)
            )
        )

        print("Visio pages found:", len(page_files))

        for page_index, page_file in enumerate(page_files, start=1):

            print("\nScanning:", page_file)

            try:
                xml_data = zip_file.read(page_file)
                root = ET.fromstring(xml_data)
            except KeyError as error:
                raise ValueError(
                    f"Missing page XML: {page_file}"
                ) from error
            except ET.ParseError as error:
                raise ValueError(
                    f"Unable to parse {page_file}."
                ) from error

            page_file_name = os.path.basename(page_file)
            page_info = page_catalog.get(page_file_name, {})

            shapes_element = get_direct_child(root, "Shapes")
            all_shapes = extract_shapes_recursive(
                shapes_element,
                masters
            )

            shapes_with_text = [
                shape
                for shape in all_shapes
                if shape["text"]
            ]

            pages_data.append({
                "page_number": page_index,
                "page_id": page_info.get("page_id", ""),
                "page_name": page_info.get(
                    "page_name",
                    f"Page {page_index}"
                ),
                "page_name_u": page_info.get("page_name_u", ""),
                "total_shape_count": len(all_shapes),
                "shape_count_with_text": len(shapes_with_text),
                "connect_count": 0,
                "connects": extract_page_connects(root),
                "shapes": all_shapes
            })

            pages_data[-1]["connect_count"] = len(
                pages_data[-1]["connects"]
            )

            print("Page name:", pages_data[-1]["page_name"])
            print("Total shapes:", len(all_shapes))
            print("Shapes with text:", len(shapes_with_text))
            print("Connections:", pages_data[-1]["connect_count"])

    return pages_data


# --------------------------------------------------
# MAIN
# --------------------------------------------------

def parse_arguments():

    parser = argparse.ArgumentParser(
        description="Extract Visio VSDX shape data to JSON."
    )
    parser.add_argument(
        "--vsdx",
        default=DEFAULT_VSDX_PATH,
        help="Path to the input VSDX file."
    )
    parser.add_argument(
        "--output",
        default=DEFAULT_OUTPUT_PATH,
        help="Path to the output JSON file."
    )
    return parser.parse_args()


def main():

    args = parse_arguments()
    vsdx_path = os.path.abspath(args.vsdx)
    output_path = os.path.abspath(args.output)

    if not os.path.exists(vsdx_path):
        raise FileNotFoundError(
            f"Visio file not found: {vsdx_path}"
        )

    if not vsdx_path.lower().endswith(".vsdx"):
        raise ValueError(
            f"Input file is not a VSDX file: {vsdx_path}"
        )

    os.makedirs(
        os.path.dirname(output_path),
        exist_ok=True
    )

    print("Reading Visio file:", vsdx_path)

    pages = extract_visio_data(vsdx_path)

    results = {
        "file_name": os.path.basename(vsdx_path),
        "page_count": len(pages),
        "pages": pages
    }

    with open(output_path, "w", encoding="utf-8") as file:
        json.dump(
            results,
            file,
            indent=4,
            ensure_ascii=False
        )

    print("\n" + "=" * 50)
    print("VISIO EXTRACTION COMPLETED")
    print("=" * 50)
    print("Pages:", len(pages))
    print("Output:", output_path)


if __name__ == "__main__":
    main()
