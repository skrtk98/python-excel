from xml.etree import ElementTree as ET
from zipfile import ZipFile

from openpyxl import load_workbook

CTRL_PROP = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/ctrlProp"
)

path = "sample.xlsx"
ws = load_workbook(path)["設計図"]

with ZipFile(path) as archive:
    for rel in ws._rels.find(CTRL_PROP):
        props = ET.fromstring(archive.read(rel.target))
        if props.get("objectType") != "CheckBox":
            continue

        print({
            "relationship_id": rel.id,
            "state": props.get("checked"),
            "linked_cell": props.get("fmlaLink"),
        })