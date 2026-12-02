"""Shared one-page layout for the central billing cover and contract sheet."""


def fit_billing_print_frame(sheet, last_cell, spacer_row):
    frame = sheet.Range(f"A1:{last_cell}")
    margin = 20  # 업체별 수량내역과 같은 위쪽 인쇄 여백
    a4_width = 297 * 72 / 25.4
    a4_height = 210 * 72 / 25.4
    printable_ratio = (a4_height - 2 * margin) / (a4_width - 2 * margin)
    target_height = frame.Width * printable_ratio
    height_scale = target_height / frame.Height
    for row_no in range(1, frame.Rows.Count + 1):
        cover_row_range = sheet.Rows(row_no)
        cover_row_range.RowHeight = cover_row_range.RowHeight * height_scale
    # Excel rounds each row height. Absorb the accumulated difference in the spacer.
    spacer = sheet.Rows(spacer_row)
    spacer.RowHeight = spacer.RowHeight + target_height - frame.Height

    for edge in (7, 8, 9, 10):
        border = frame.Borders(edge)
        border.LineStyle = 1
        border.Weight = -4138  # xlMedium

    page = sheet.PageSetup
    page.PrintArea = frame.Address
    page.PaperSize = 9  # xlPaperA4
    page.Orientation = 2  # xlLandscape
    page.Zoom = False
    page.FitToPagesWide = 1
    page.FitToPagesTall = 1
    page.LeftMargin = margin
    page.RightMargin = margin
    page.TopMargin = margin
    page.BottomMargin = margin
    page.CenterHorizontally = True
    page.CenterVertically = True
