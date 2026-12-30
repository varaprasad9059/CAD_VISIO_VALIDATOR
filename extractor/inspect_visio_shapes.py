
import zipfile
import xml.etree.ElementTree as ET
import os


VSDX_PATH = os.path.abspath(
    "sample_data/7799048.vsdx"
)

TARGET_IDS = {
    "795", "796", "797", "798",
    "799", "800", "801", "802",
    "803", "804", "805", "806"
}


def local_name(tag):
    return tag.split("}")[-1]


def inspect_shapes():

    with zipfile.ZipFile(VSDX_PATH, "r") as z:

        xml_data = z.read(
            "visio/pages/page1.xml"
        )

        root = ET.fromstring(xml_data)

        for shape in root.iter():

            if local_name(shape.tag) != "Shape":
                continue

            shape_id = shape.attrib.get("ID")

            if shape_id not in TARGET_IDS:
                continue

            print("\n" + "=" * 60)

            print("SHAPE ID:", shape_id)
            print("NAME:", shape.attrib.get("Name"))
            print("TYPE:", shape.attrib.get("Type"))

            print("-" * 60)

            for child in shape:

                tag = local_name(child.tag)

                if tag == "Cell":

                    print(
                        "CELL:",
                        child.attrib.get("N"),
                        "=",
                        child.attrib.get("V")
                    )

                elif tag == "Text":

                    print("TEXT ELEMENT:")

                    for item in child.iter():

                        if item.text and item.text.strip():
                            print(" ", repr(item.text.strip()))

                elif tag == "Section":

                    print(
                        "SECTION:",
                        child.attrib.get("N")
                    )

                elif tag in ("Shapes", "Shape"):

                    print(
                        "CHILD ELEMENT:",
                        tag
                    )

                else:

                    print("ELEMENT:", tag)


if __name__ == "__main__":
    inspect_shapes()
