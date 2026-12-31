import argparse
import json
import os
import time

import pythoncom
import pywintypes
import win32com.client


# --------------------------------------------------
# CONFIGURATION
# --------------------------------------------------

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

DEFAULT_DWG_PATH = os.path.join(
    BASE_DIR,
    "sample_data",
    "7799157.dwg"
)

DEFAULT_OUTPUT_PATH = os.path.join(
    BASE_DIR,
    "output",
    "dwg_titleblock.json"
)


# --------------------------------------------------
# COM RETRY
# --------------------------------------------------

def retry_com(function, description, attempts=30):

    last_error = None

    for attempt in range(attempts):

        try:
            pythoncom.PumpWaitingMessages()
            return function()

        except pywintypes.com_error as error:

            last_error = error
            print(f"Retrying {description}: {attempt + 1}/{attempts}")
            time.sleep(1)

    raise last_error


# --------------------------------------------------
# CONNECT TO AUTOCAD
# --------------------------------------------------

def connect_autocad():
    """
    Attach to a running AutoCAD session when possible.
    Start AutoCAD only when no active session is available.
    """

    acad = None

    try:
        acad = win32com.client.GetActiveObject(
            "AutoCAD.Application"
        )
        print("Connected to running AutoCAD.")

    except Exception:
        acad = win32com.client.gencache.EnsureDispatch(
            "AutoCAD.Application"
        )
        print("Started AutoCAD.")

    acad.Visible = True

    retry_com(
        lambda: acad.Documents.Count,
        "waiting for AutoCAD"
    )

    print("Connected to AutoCAD.")

    return acad


def normalize_path(path_value):
    return os.path.normcase(os.path.abspath(path_value))


def com_collection_count(collection, description):
    """Read a COM collection count without relying on Python enumeration."""

    try:
        return int(retry_com(lambda: collection.Count, description))
    except AttributeError:
        return len(collection)


def com_collection_item(collection, index, description):
    """Read one COM collection item using Item(index) or indexed access."""

    item_method = getattr(collection, "Item", None)
    if item_method is not None:
        return retry_com(lambda: collection.Item(index), description)
    return collection[index]


def find_open_document(acad, dwg_path):
    """Return the document if this exact DWG path is already open."""

    target = normalize_path(dwg_path)
    document_count = retry_com(
        lambda: acad.Documents.Count,
        "getting open document count"
    )

    for index in range(document_count):

        document = retry_com(
            lambda i=index: acad.Documents.Item(i),
            f"getting open document {index}"
        )

        try:
            full_name = retry_com(
                lambda: document.FullName,
                "reading open document path"
            )
        except Exception:
            continue

        if full_name and normalize_path(full_name) == target:
            return document

    return None


def open_drawing(acad, dwg_path):
    """
    Open the DWG read-only.

    Returns (document, opened_by_us).
    A drawing that was already open is left open afterwards.
    """

    existing = find_open_document(acad, dwg_path)

    if existing is not None:
        print("Drawing already open:", existing.FullName)
        return existing, False

    document = retry_com(
        lambda: acad.Documents.Open(dwg_path, True),
        "opening DWG"
    )

    retry_com(
        lambda: document.Layouts.Count,
        "waiting for drawing layouts"
    )

    opened_path = retry_com(
        lambda: document.FullName,
        "reading opened drawing path"
    )

    if normalize_path(opened_path) != normalize_path(dwg_path):
        raise RuntimeError(
            "AutoCAD opened a different drawing than requested: "
            f"{opened_path}"
        )

    print("Drawing opened:", opened_path)

    return document, True


# --------------------------------------------------
# EXTRACT ATTRIBUTES
# --------------------------------------------------

def extract_attributes(block_ref):

    attributes = {}

    has_attributes = retry_com(
        lambda: block_ref.HasAttributes,
        "checking attributes"
    )

    if not has_attributes:
        return attributes

    attribute_refs = retry_com(
        lambda: block_ref.GetAttributes(),
        "getting attributes"
    )

    attribute_count = com_collection_count(
        attribute_refs,
        "getting attribute count",
    )
    for index in range(attribute_count):
        attr = com_collection_item(
            attribute_refs,
            index,
            f"getting attribute {index}",
        )

        tag = retry_com(
            lambda: attr.TagString,
            "reading attribute tag"
        ).strip().upper()

        value = retry_com(
            lambda: attr.TextString,
            f"reading {tag}"
        ).strip()

        attributes[tag] = value

    return attributes


# --------------------------------------------------
# EXTRACT TITLE BLOCKS FROM ALL PAPER LAYOUTS
# --------------------------------------------------

def extract_titleblocks(doc):

    titleblocks = []
    skipped_entities = []

    layouts = retry_com(
        lambda: doc.Layouts,
        "getting layouts"
    )

    layout_count = retry_com(
        lambda: layouts.Count,
        "getting layout count"
    )

    print("\nTotal layouts:", layout_count)

    for i in range(layout_count):

        layout = retry_com(
            lambda: layouts.Item(i),
            f"getting layout {i}"
        )

        layout_name = retry_com(
            lambda: layout.Name,
            "getting layout name"
        )

        if layout_name.strip().lower() == "model":
            print("\nSkipping Model Space.")
            continue

        print(f"\nScanning layout: {layout_name}")

        layout_block = retry_com(
            lambda: layout.Block,
            f"getting entities from {layout_name}"
        )

        entity_count = com_collection_count(
            layout_block,
            f"getting entity count from {layout_name}",
        )

        for entity_index in range(entity_count):

            try:

                entity = com_collection_item(
                    layout_block,
                    entity_index,
                    f"getting entity {entity_index} from {layout_name}",
                )

                object_name = retry_com(
                    lambda: entity.ObjectName,
                    "reading entity type"
                )

                if object_name != "AcDbBlockReference":
                    continue

                # Important: cast generic entity to block reference.
                block_ref = win32com.client.CastTo(
                    entity,
                    "IAcadBlockReference"
                )

                block_name = retry_com(
                    lambda: block_ref.EffectiveName,
                    "reading block name"
                ).strip()

                print("  Block:", block_name)

                if "TITLEBLOCK" not in block_name.upper():
                    continue

                attributes = extract_attributes(block_ref)
                handle = retry_com(
                    lambda: block_ref.Handle,
                    "reading title block handle"
                )

                titleblocks.append({
                    "block_name": block_name,
                    "layout": layout_name,
                    "handle": handle,
                    "attributes": attributes
                })

                print("  Title block extracted successfully.")

            except Exception as error:

                skipped_entities.append({
                    "layout": layout_name,
                    "reason": str(error)
                })
                print("  Entity error:", error)

    return titleblocks, skipped_entities


def extract_dwg_data(dwg_path):
    """Extract all paper-layout title blocks from a DWG file."""

    dwg_path = os.path.abspath(dwg_path)

    if not os.path.exists(dwg_path):
        raise FileNotFoundError(dwg_path)

    if not dwg_path.lower().endswith(".dwg"):
        raise ValueError(f"Input file is not a DWG file: {dwg_path}")

    pythoncom.CoInitialize()

    doc = None
    opened_by_us = False

    try:
        acad = connect_autocad()
        print("\nOpening:", dwg_path)

        doc, opened_by_us = open_drawing(acad, dwg_path)
        titleblocks, skipped_entities = extract_titleblocks(doc)

        results = {
            "file_name": os.path.basename(dwg_path),
            "file_path": dwg_path,
            "titleblock_count": len(titleblocks),
            "titleblocks": titleblocks,
            "skipped_entities": skipped_entities,
        }

        if not titleblocks:
            raise RuntimeError(
                "No title block was found in the DWG paper layouts."
            )

        return results

    finally:
        if doc is not None and opened_by_us:
            try:
                retry_com(
                    lambda: doc.Close(False),
                    "closing DWG",
                )
                print("Drawing closed without saving.")
            except Exception as error:
                print("Close error:", error)
        elif doc is not None:
            print("Drawing was already open; left it open.")

        pythoncom.CoUninitialize()


# --------------------------------------------------
# MAIN
# --------------------------------------------------

def parse_arguments():

    parser = argparse.ArgumentParser(
        description="Extract AutoCAD title-block attributes to JSON."
    )
    parser.add_argument(
        "--dwg",
        default=DEFAULT_DWG_PATH,
        help="Path to the input DWG file."
    )
    parser.add_argument(
        "--output",
        default=DEFAULT_OUTPUT_PATH,
        help="Path to the output JSON file."
    )
    return parser.parse_args()


def main():

    args = parse_arguments()
    dwg_path = os.path.abspath(args.dwg)
    output_path = os.path.abspath(args.output)

    if not os.path.exists(dwg_path):
        raise FileNotFoundError(dwg_path)

    if not dwg_path.lower().endswith(".dwg"):
        raise ValueError(
            f"Input file is not a DWG file: {dwg_path}"
        )

    os.makedirs(
        os.path.dirname(output_path),
        exist_ok=True
    )

    results = extract_dwg_data(dwg_path)

    with open(output_path, "w", encoding="utf-8") as file:
        json.dump(results, file, indent=4, ensure_ascii=False)

    print("\n" + "=" * 50)
    print("EXTRACTION COMPLETED")
    print("=" * 50)
    print("Title blocks:", results["titleblock_count"])
    print("Skipped entities:", len(results["skipped_entities"]))
    print("Output:", output_path)


if __name__ == "__main__":
    main()
