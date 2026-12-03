"""Read DrawingML shapes and shape text from an Excel workbook."""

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
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
}
RID = f"{{{REL_NS}}}id"
ANCHOR_TYPES = {"oneCellAnchor", "twoCellAnchor", "absoluteAnchor"}
SHAPE_TYPES = {
    "sp": ("shape", "xdr:nvSpPr", "xdr:spPr"),
    "cxnSp": ("connector", "xdr:nvCxnSpPr", "xdr:spPr"),
    "grpSp": ("group", "xdr:nvGrpSpPr", "xdr:grpSpPr"),
}
FILL_TYPES = {"noFill", "solidFill", "gradFill", "pattFill", "blipFill", "grpFill"}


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


def drawing_children(parent):
    for child in parent:
        if child.tag == f"{{{NS['mc']}}}AlternateContent":
            branch = child.find("mc:Choice", NS)
            if branch is None:
                branch = child.find("mc:Fallback", NS)
            if branch is not None:
                yield from drawing_children(branch)
        else:
            yield child


def anchor_marker(anchor, tag):
    marker = anchor.find(tag, NS)
    if marker is None:
        return None

    col_index = int(marker.findtext("xdr:col", namespaces=NS))
    row = int(marker.findtext("xdr:row", namespaces=NS)) + 1
    col = col_index + 1
    letters = ""
    while col:
        col, remainder = divmod(col - 1, 26)
        letters = chr(ord("A") + remainder) + letters
    return {
        "cell": f"{letters}{row}",
        "col_offset_emu": int(marker.findtext("xdr:colOff", default="0", namespaces=NS)),
        "row_offset_emu": int(marker.findtext("xdr:rowOff", default="0", namespaces=NS)),
    }


def coordinates(parent, tag):
    element = None if parent is None else parent.find(tag, NS)
    return None if element is None else {key: int(value) for key, value in element.attrib.items()}


def fill_details(element):
    if element is None:
        return None
    for child in element:
        fill_type = child.tag.rsplit("}", 1)[-1]
        if fill_type in FILL_TYPES:
            result = {"type": fill_type}
            if fill_type == "solidFill" and len(child):
                color = child[0]
                result["color"] = {
                    "type": color.tag.rsplit("}", 1)[-1],
                    "attributes": dict(color.attrib),
                }
                if len(color):
                    result["color"]["transforms"] = [
                        {"type": item.tag.rsplit("}", 1)[-1], **item.attrib}
                        for item in color
                    ]
            return result
    return None


def describe_drawing_shapes(parent, anchor, group_path=()):
    for shape in drawing_children(parent):
        prefix = f"{{{NS['xdr']}}}"
        if not shape.tag.startswith(prefix):
            continue
        shape_type = shape.tag.removeprefix(prefix)
        if shape_type not in SHAPE_TYPES:
            continue
        kind, nv_path, props_path = SHAPE_TYPES[shape_type]
        info = shape.find(f"{nv_path}/xdr:cNvPr", NS)
        textbox = shape.find(f"{nv_path}/xdr:cNvSpPr", NS)
        if textbox is not None and textbox.get("txBox") in {"1", "true"}:
            kind = "text_box"

        props = shape.find(props_path, NS)
        transform = props.find("a:xfrm", NS) if props is not None else None
        preset = props.find("a:prstGeom", NS) if props is not None else None
        custom = props.find("a:custGeom", NS) if props is not None else None
        geometry = preset.get("prst") if preset is not None else None
        line = props.find("a:ln", NS) if props is not None else None
        dash = line.find("a:prstDash", NS) if line is not None else None
        line_width = line.get("w") if line is not None else None
        metadata = {} if info is None else info.attrib
        shape_id, name = metadata.get("id"), metadata.get("name")

        yield {
            "id": shape_id,
            "name": name,
            "description": metadata.get("descr"),
            "hidden": metadata.get("hidden") in {"1", "true"},
            "kind": kind,
            "geometry": "custom" if custom is not None else geometry,
            "text": drawing_caption(shape),
            "group_path": list(group_path),
            "anchor": anchor if not group_path else None,
            "transform": {
                "offset_emu": coordinates(transform, "a:off"),
                "size_emu": coordinates(transform, "a:ext"),
                "rotation_degrees": int(transform.get("rot", "0")) / 60000,
                "flip_horizontal": transform.get("flipH") in {"1", "true"},
                "flip_vertical": transform.get("flipV") in {"1", "true"},
                **({
                    "child_offset_emu": coordinates(transform, "a:chOff"),
                    "child_size_emu": coordinates(transform, "a:chExt"),
                } if kind == "group" else {}),
            } if transform is not None else None,
            "fill": fill_details(props),
            "line": {
                "width_emu": int(line_width) if line_width is not None else None,
                "dash": dash.get("val") if dash is not None else None,
                "fill": fill_details(line),
            } if line is not None else None,
        }
        if kind == "group":
            group = {"id": shape_id, "name": name}
            yield from describe_drawing_shapes(shape, anchor, (*group_path, group))


def read_shapes(filename, sheet_name):
    """Return DrawingML shapes, connectors and groups, including those without text."""
    with ZipFile(filename) as archive:
        sheet, rels = read_sheet(archive, sheet_name)
        drawing = read_related_xml(archive, sheet.find("s:drawing", NS), rels)
        if drawing is None:
            return []

        shapes = []
        for element in drawing_children(drawing):
            anchor_type = element.tag.removeprefix(f"{{{NS['xdr']}}}")
            if anchor_type not in ANCHOR_TYPES:
                continue
            anchor = {
                "type": anchor_type,
                "edit_as": element.get("editAs"),
                "from": anchor_marker(element, "xdr:from"),
                "to": anchor_marker(element, "xdr:to"),
                "position_emu": coordinates(element, "xdr:pos"),
                "size_emu": coordinates(element, "xdr:ext"),
            }
            shapes.extend(describe_drawing_shapes(element, anchor))
        return shapes

if __name__ == "__main__":
    parser = ArgumentParser(description=__doc__)
    parser.add_argument("filename")
    parser.add_argument("sheet_name")
    args = parser.parse_args()
    print(json.dumps(read_shapes(args.filename, args.sheet_name),
                     ensure_ascii=False, indent=2))
