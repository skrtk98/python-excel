from pathlib import Path
from zipfile import ZipFile

from openpyxl import load_workbook
from openpyxl.drawing.spreadsheet_drawing import SpreadsheetDrawing
from openpyxl.xml.functions import fromstring

path = Path("data") / "sample.xlsx"
wb = load_workbook(path)
ws = wb.active

with ZipFile(path) as archive:
    for rel in ws._rels.find(SpreadsheetDrawing._rel_type):
        drawing = SpreadsheetDrawing.from_tree(
            fromstring(archive.read(rel.target))
        )
        anchors = (
            *drawing.oneCellAnchor,
            *drawing.twoCellAnchor,
            *drawing.absoluteAnchor,
        )
        for anchor in anchors:
            shape = anchor.sp
            if shape is None or shape.txBody is None:
                continue

            name = shape.nvSpPr.cNvPr.name
            text = "\n".join(
                "".join(run.t or "" for run in paragraph.r)
                for paragraph in shape.txBody.p
            )
            print(f"{name=}, {repr(text)=}")