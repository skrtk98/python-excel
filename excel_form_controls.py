"""Read shape text and worksheet form controls from an Excel OOXML workbook."""

from argparse import ArgumentParser
import json
from posixpath import basename, dirname, join, normpath
from urllib.parse import unquote
from xml.etree import ElementTree as ET
from zipfile import ZipFile

REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS = {
    "s": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "xdr": "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "a14": "http://schemas.microsoft.com/office/drawing/2010/main",
    "v": "urn:schemas-microsoft-com:vml",
    "o": "urn:schemas-microsoft-com:office:office",
    "x": "urn:schemas-microsoft-com:office:excel",
    "x14": "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main",
}
RID = f"{{{REL_NS}}}id"
VML_TYPES = {
    "Button": "Button", "Checkbox": "CheckBox", "CheckBox": "CheckBox",
    "Drop": "Drop", "Edit": "EditBox", "GBox": "GBox", "Label": "Label",
    "List": "List", "Radio": "Radio", "Scroll": "Scroll", "Spin": "Spin",
    "Dialog": "Dialog",
}
VML_STATES = {"0": "Unchecked", "1": "Checked", "2": "Mixed"}


def read_xml(archive, part):
    return ET.fromstring(archive.read(part))


def relationships(archive, part):
    folder = dirname(part)
    rels_part = join(folder, "_rels", basename(part) + ".rels")
    if rels_part not in archive.namelist():
        return {}

    return {
        rel.attrib["Id"]: (
            rel.attrib["Type"],
            normpath(join(folder, unquote(rel.attrib["Target"]))).lstrip("/"),
        )
        for rel in read_xml(archive, rels_part)
        if rel.get("TargetMode") != "External"
    }


def read_sheet(archive, sheet_name):
    workbook = "xl/workbook.xml"
    for sheet in read_xml(archive, workbook).findall("s:sheets/s:sheet", NS):
        if sheet.get("name") == sheet_name:
            _, sheet_part = relationships(archive, workbook)[sheet.attrib[RID]]
            return read_xml(archive, sheet_part), relationships(archive, sheet_part)
    raise KeyError(sheet_name)


def read_related_xml(archive, element, rels):
    if element is None:
        return None
    relation = rels.get(element.get(RID))
    return read_xml(archive, relation[1]) if relation else None


def drawing_caption(shape):
    paragraphs = shape.findall("xdr:txBody/a:p", NS)
    if not paragraphs:
        return None

    return "\n".join(
        "".join(
            "\n" if child.tag == f"{{{NS['a']}}}br"
            else child.findtext("a:t", default="", namespaces=NS)
            for child in paragraph
        )
        for paragraph in paragraphs
    )


def read_shape_texts(filename, sheet_name):
    """Return (shape name, text) pairs for nonempty DrawingML shapes."""
    with ZipFile(filename) as archive:
        sheet, rels = read_sheet(archive, sheet_name)
        drawing = read_related_xml(archive, sheet.find("s:drawing", NS), rels)
        if drawing is None:
            return []

        result = []
        for shape in drawing.findall(".//xdr:sp", NS):
            props = shape.find("xdr:nvSpPr/xdr:cNvPr", NS)
            name = props.get("name", "") if props is not None else ""
            text = drawing_caption(shape)
            if text:
                result.append((name, text))
        return result


def read_vml_controls(root):
    if root is None:
        return {}

    controls = {}
    for shape in root.findall(".//v:shape", NS):
        data = shape.find("x:ClientData", NS)
        if data is None or data.get("ObjectType") not in VML_TYPES:
            continue

        shape_key = shape.get(f"{{{NS['o']}}}spid") or shape.get("id")
        if not shape_key:
            continue

        textbox = shape.find("v:textbox", NS)
        properties = {
            child.tag.rsplit("}", 1)[-1]: child.text for child in data
        }
        controls[shape_key] = {
            "shape_id": shape_key.removeprefix("_x0000_s"),
            "name": (
                shape.get("id") if not shape.get("id", "").startswith("_x0000_s")
                else None
            ),
            "type": VML_TYPES[data.attrib["ObjectType"]],
            "caption": "".join(textbox.itertext()).strip() if textbox is not None else None,
            "state": VML_STATES.get((properties.get("Checked") or "").strip()),
            "linked_cell": properties.get("FmlaLink"),
            "source_range": properties.get("FmlaRange"),
            "items": [],
            "properties": properties,
        }
    return controls


def read_form_controls(filename, sheet_name):
    """Return saved form-control properties and captions for one worksheet."""
    with ZipFile(filename) as archive:
        sheet, rels = read_sheet(archive, sheet_name)
        drawing = read_related_xml(archive, sheet.find("s:drawing", NS), rels)
        vml = read_related_xml(archive, sheet.find("s:legacyDrawing", NS), rels)
        legacy_controls = read_vml_controls(vml)

        shapes = {}
        if drawing is not None:
            for shape in drawing.findall(".//xdr:sp", NS):
                props = shape.find("xdr:nvSpPr/xdr:cNvPr", NS)
                if props is not None and props.get("id"):
                    shapes.setdefault(props.attrib["id"], (shape, props))

        controls = []
        seen = set()
        for control in sheet.findall(".//s:control", NS):
            rel = rels.get(control.get(RID))
            if not rel or rel[0] != f"{REL_NS}/ctrlProp":
                continue

            shape_id = control.attrib["shapeId"]
            if shape_id in seen:
                continue
            seen.add(shape_id)

            props = read_xml(archive, rel[1])
            shape, shape_props = shapes.get(shape_id, (None, None))
            name = shape_props.get("name") if shape_props is not None else None
            compat = (
                shape_props.find(".//a14:compatExt", NS)
                if shape_props is not None else None
            )
            legacy_id = compat.get("spid") if compat is not None else None
            legacy = legacy_controls.pop(legacy_id or f"_x0000_s{shape_id}", {})
            caption = drawing_caption(shape) if shape is not None else None

            controls.append({
                "shape_id": shape_id,
                "name": control.get("name") or name or legacy.get("name"),
                "type": props.get("objectType") or legacy.get("type"),
                "caption": caption if caption is not None else legacy.get("caption"),
                "state": props.get("checked") or legacy.get("state"),
                "linked_cell": props.get("fmlaLink") or legacy.get("linked_cell"),
                "source_range": props.get("fmlaRange") or legacy.get("source_range"),
                "items": [
                    item.attrib["val"] for item in props.findall("x14:itemLst/x14:item", NS)
                    if "val" in item.attrib
                ],
                "properties": dict(props.attrib),
            })

        return controls + list(legacy_controls.values())


if __name__ == "__main__":
    parser = ArgumentParser(description=__doc__)
    parser.add_argument("filename")
    parser.add_argument("sheet_name")
    args = parser.parse_args()
    print(json.dumps(read_form_controls(args.filename, args.sheet_name),
                     ensure_ascii=False, indent=2))
