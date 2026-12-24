import json
import sys
from pathlib import Path

from openpyxl import load_workbook

sys.stdout.reconfigure(encoding="utf-8")


path = Path(sys.argv[1])
wb = load_workbook(path, data_only=False, read_only=False)
cached = load_workbook(path, data_only=True, read_only=False)

result = {
    "file": str(path),
    "properties": {
        "title": wb.properties.title,
        "subject": wb.properties.subject,
        "creator": wb.properties.creator,
        "lastModifiedBy": wb.properties.lastModifiedBy,
        "created": str(wb.properties.created),
        "modified": str(wb.properties.modified),
    },
    "defined_names": [str(x) for x in wb.defined_names.values()],
    "sheets": [],
}

for ws in wb.worksheets:
    cws = cached[ws.title]
    populated = []
    formulas = []
    errors = []
    for row in ws.iter_rows():
        for cell in row:
            if cell.value is None:
                continue
            item = {
                "cell": cell.coordinate,
                "value": cell.value,
                "cached": cws[cell.coordinate].value,
                "number_format": cell.number_format,
                "style_id": cell.style_id,
            }
            populated.append(item)
            if cell.data_type == "f":
                formulas.append(item)
            if cell.data_type == "e" or (isinstance(cell.value, str) and cell.value.startswith("#")):
                errors.append(item)

    validations = []
    if ws.data_validations:
        for dv in ws.data_validations.dataValidation:
            validations.append({
                "range": str(dv.sqref), "type": dv.type,
                "formula1": dv.formula1, "formula2": dv.formula2,
                "allow_blank": dv.allowBlank,
            })

    result["sheets"].append({
        "title": ws.title,
        "state": ws.sheet_state,
        "dimensions": ws.calculate_dimension(),
        "freeze_panes": str(ws.freeze_panes) if ws.freeze_panes else None,
        "auto_filter": str(ws.auto_filter.ref) if ws.auto_filter.ref else None,
        "merged_cells": [str(x) for x in ws.merged_cells.ranges],
        "hidden_rows": [i for i, d in ws.row_dimensions.items() if d.hidden],
        "hidden_columns": [i for i, d in ws.column_dimensions.items() if d.hidden],
        "print_area": str(ws.print_area),
        "print_titles": str(ws.print_titles),
        "page_setup": {
            "orientation": ws.page_setup.orientation,
            "paperSize": ws.page_setup.paperSize,
            "fitToWidth": ws.page_setup.fitToWidth,
            "fitToHeight": ws.page_setup.fitToHeight,
            "scale": ws.page_setup.scale,
        },
        "sheet_view": {
            "showGridLines": ws.sheet_view.showGridLines,
            "zoomScale": ws.sheet_view.zoomScale,
        },
        "validations": validations,
        "tables": list(ws.tables.keys()),
        "images": len(ws._images),
        "charts": len(ws._charts),
        "populated": populated,
        "formulas": formulas,
        "errors": errors,
    })

print(json.dumps(result, ensure_ascii=False, indent=2, default=str))
