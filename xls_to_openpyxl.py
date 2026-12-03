"""Convert .xls cell data and basic formatting into an openpyxl workbook."""

from argparse import ArgumentParser
from functools import cache
from os import PathLike, fspath

import xlrd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.styles.numbers import is_timedelta_format
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import MAC_EPOCH, WINDOWS_EPOCH, from_excel

# BIFF FillPattern identifiers, in numerical order.
FILL_PATTERNS = (
    None, "solid", "mediumGray", "darkGray", "lightGray",
    "darkHorizontal", "darkVertical", "darkDown", "darkUp", "darkGrid",
    "darkTrellis", "lightHorizontal", "lightVertical", "lightDown",
    "lightUp", "lightGrid", "lightTrellis", "gray125", "gray0625",
)
HORIZONTAL_POSITIONS = dict(enumerate((
    "general", "left", "center", "right", "fill", "justify",
    "centerContinuous", "distributed",
)))
VERTICAL_POSITIONS = dict(enumerate((
    "top", "center", "bottom", "justify", "distributed",
)))


def _argb(book, index, fallback):
    rgb = book.colour_map.get(index)
    if rgb is None:
        return fallback
    return "FF" + "".join(f"{channel:02X}" for channel in rgb)


def _cell_style(book, xf_index):
    xf = book.xf_list[xf_index]
    parent = book.xf_list[xf.parent_style_index] if not xf.is_style else None

    # An unset cell XF flag inherits the corresponding valid parent style.
    font_xf = xf
    fill_xf = xf
    alignment_xf = xf
    if parent is not None and parent.is_style:
        if not xf._font_flag and not parent._font_flag:
            font_xf = parent
        if not xf._background_flag and not parent._background_flag:
            fill_xf = parent
        if not xf._alignment_flag and not parent._alignment_flag:
            alignment_xf = parent

    source_font = book.font_list[font_xf.font_index]
    font = Font(color=_argb(book, source_font.colour_index, "FF000000"))
    source_alignment = alignment_xf.alignment
    alignment = Alignment(
        horizontal=HORIZONTAL_POSITIONS.get(source_alignment.hor_align),
        vertical=VERTICAL_POSITIONS.get(source_alignment.vert_align),
        indent=source_alignment.indent_level,
        wrap_text=bool(source_alignment.text_wrapped),
    )

    background = fill_xf.background
    pattern = background.fill_pattern
    if not 0 < pattern < len(FILL_PATTERNS):
        return font, PatternFill(), alignment

    foreground = _argb(book, background.pattern_colour_index, "FF000000")
    if pattern == 1:
        return font, PatternFill(patternType="solid", fgColor=foreground), alignment

    background_color = _argb(book, background.background_colour_index, "FFFFFFFF")
    return font, PatternFill(
        patternType=FILL_PATTERNS[pattern],
        fgColor=foreground,
        bgColor=background_color,
    ), alignment


def _copy_dimensions(source, target, style):
    default_height = source.default_row_height
    if default_height is not None:
        target.sheet_format.defaultRowHeight = default_height / 20
    if source.default_row_hidden:
        target.sheet_format.zeroHeight = True

    default_width = source.standardwidth
    if default_width is None or source.biff_version < 80:
        default_width = (source.defcolwidth if source.defcolwidth is not None else 8) * 256
    target.sheet_format.defaultColWidth = default_width / 256

    for row_index, row in source.rowinfo_map.items():
        dimension = target.row_dimensions[row_index + 1]
        if not row.has_default_height or row.height_mismatch:
            dimension.height = row.height / 20
        dimension.hidden = bool(row.hidden)
        if row.has_default_xf_index:
            dimension.font, dimension.fill, dimension.alignment = style(row.xf_index)

    # Scan the complete BIFF column range, including dimension-only columns.
    for col_index in range(256):
        width = source.computed_column_width(col_index)
        column = source.colinfo_map.get(col_index)
        if column is None and width == default_width:
            continue
        dimension = target.column_dimensions[get_column_letter(col_index + 1)]
        dimension.width = width / 256
        dimension.hidden = width == 0 or (column is not None and bool(column.hidden))
        if column is not None and column.xf_index is not None and column.xf_index >= 0:
            dimension.font, dimension.fill, dimension.alignment = style(column.xf_index)


def _copy_value(cell, source, book, epoch, xf_index):
    value = source.value
    if source.ctype == xlrd.XL_CELL_TEXT:
        cell.value = value
        cell.data_type = "s"  # Keep literal text beginning with "=" or resembling an error.
    elif source.ctype == xlrd.XL_CELL_BOOLEAN:
        cell.value = bool(value)
    elif source.ctype == xlrd.XL_CELL_ERROR:
        cell.value = xlrd.error_text_from_code[value]
        cell.data_type = "e"
    elif source.ctype == xlrd.XL_CELL_DATE:
        format_key = book.xf_list[xf_index].format_key
        number_format = book.format_map.get(format_key)
        elapsed = number_format is not None and is_timedelta_format(number_format.format_str)
        cell.value = from_excel(value, epoch, timedelta=elapsed)
    elif source.ctype == xlrd.XL_CELL_NUMBER:
        cell.value = value


def xls_to_workbook(path: str | PathLike[str]) -> Workbook:
    """Read every worksheet of a .xls file and return an in-memory workbook.

    Formulas are copied as their saved results. Colors are stored as opaque aRGB.
    """
    book = xlrd.open_workbook(fspath(path), formatting_info=True, ragged_rows=True)
    try:
        workbook = Workbook()
        workbook.epoch = MAC_EPOCH if book.datemode else WINDOWS_EPOCH
        if book.nsheets:
            workbook.remove(workbook.active)

        @cache
        def style(xf_index):
            return _cell_style(book, xf_index)

        for source in book.sheets():
            target = workbook.create_sheet(source.name)
            _copy_dimensions(source, target, style)
            for row_index in range(source.nrows):
                for col_index, source_cell in enumerate(source.row(row_index)):
                    if source_cell.ctype == xlrd.XL_CELL_EMPTY:
                        continue
                    cell = target.cell(row=row_index + 1, column=col_index + 1)
                    xf_index = source_cell.xf_index
                    cell.font, cell.fill, cell.alignment = style(xf_index)
                    _copy_value(cell, source_cell, book, workbook.epoch, xf_index)

            # xlrd ranges are zero-based and end-exclusive. openpyxl uses
            # one-based inclusive coordinates.
            for row_start, row_end, col_start, col_end in source.merged_cells:
                target.merge_cells(
                    start_row=row_start + 1, end_row=row_end,
                    start_column=col_start + 1, end_column=col_end,
                )
        return workbook
    finally:
        book.release_resources()


if __name__ == "__main__":
    parser = ArgumentParser(description=__doc__)
    parser.add_argument("input", help="source .xls file")
    parser.add_argument("output", help="destination .xlsx file")
    args = parser.parse_args()
    xls_to_workbook(args.input).save(args.output)
