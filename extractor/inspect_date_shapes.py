import os
import zipfile
import xml.etree.ElementTree as ET

VSDX_FILE = os.path.abspath(
    "sample_data/7799048.vsdx"
)

TARGET_IDS = {"797", "798"}

with zipfile.ZipFile(VSDX_FILE, "r") as zip_file:
    page_xml = zip_file.read("visio/pages/page1.xml")

root = ET.fromstring(page_xml)

for shape in root.iter():
    if shape.tag.split("}")[-1] == "Shape":
        shape_id = shape.attrib.get("ID")

        if shape_id in TARGET_IDS:
            print("\n" + "=" * 60)
            print("SHAPE ID:", shape_id)
            print("=" * 60)

            xml_text = ET.tostring(
                shape,
                encoding="unicode"
            )

            print(xml_text)
