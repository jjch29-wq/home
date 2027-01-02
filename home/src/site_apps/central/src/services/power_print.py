"""A4 settings for generated power project tables, excluding signed templates."""
from copy import copy
from math import ceil
from unicodedata import east_asian_width

from openpyxl.utils import get_column_letter


def print_table(sheet, *, header=1, repeat_from=None, landscape=True):
    setup = sheet.page_setup
    setup.paperSize = sheet.PAPERSIZE_A4
    setup.orientation = "landscape" if landscape else "portrait"
    setup.scale = None
    setup.fitToWidth = 1
    setup.fitToHeight = 0 if landscape else 1
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.page_margins.left = sheet.page_margins.right = 0.4
    sheet.page_margins.top = 0.55
    sheet.page_margins.bottom = 0.5
    sheet.page_margins.footer = 0.22
    sheet.print_options.horizontalCentered = True
    sheet.print_area = f"A1:{get_column_letter(sheet.max_column)}{sheet.max_row}"
    sheet.sheet_view.showGridLines = False
    sheet.oddFooter.center.text = f"{sheet.title}   &P / &N"
    if not header:
        return
    sheet.print_title_rows = f"{repeat_from or header}:{header}"
    sheet.row_dimensions[header].height = max(sheet.row_dimensions[header].height or 0, 30)
    for cells in sheet.iter_rows(min_row=header):
        height = 22
        for cell in cells:
            if cell.value is None:
                continue
            merged = next((area for area in sheet.merged_cells.ranges
                           if area.min_row == cell.row and area.min_col == cell.column), None)
            if merged and merged.max_row != cell.row:
                continue
            alignment = copy(cell.alignment)
            alignment.wrap_text = cell.data_type != "n"
            if cell.data_type == "n":
                alignment.shrink_to_fit = True
            alignment.vertical = "center"
            cell.alignment = alignment
            if cell.data_type == "n":
                continue
            last = merged.max_col if merged else cell.column
            width = max(4, sum(sheet.column_dimensions[get_column_letter(col)].width
                               for col in range(cell.column, last + 1)) - 2)
            lines = sum(max(1, ceil(sum(2 if east_asian_width(c) in "FW" else 1 for c in line) / width))
                        for line in str(cell.value).splitlines())
            height = max(height, 16 * lines + 5)
        dimension = sheet.row_dimensions[cells[0].row]
        dimension.height = min(409, max(dimension.height or 0, height))
