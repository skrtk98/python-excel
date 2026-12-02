from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

path = Path("data") / "sample.xlsx"
wb = load_workbook(path)
ws = wb.active
out = Path("images")
out.mkdir(exist_ok=True)

for i, image in enumerate(ws._images, start=1):
    path = out / f"image_{i}.{image.format}"
    path.write_bytes(image.ref.getvalue())

    marker = getattr(image.anchor, "_from", None)
    if marker is not None:
        cell = f"{get_column_letter(marker.col + 1)}{marker.row + 1}"
        print(path, cell)  # 画像の左上を基準とするセル
    else:
        print(path)