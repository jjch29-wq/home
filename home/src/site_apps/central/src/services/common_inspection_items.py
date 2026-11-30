"""Read and normalize common inspection item names and their observed methods."""
from collections import defaultdict
import re
import unicodedata

from openpyxl import load_workbook


def display_item(value):
    text = " ".join(unicodedata.normalize("NFKC", str(value or "")).split())
    return re.sub(r"\s*,\s*", ", ", text).strip()


def item_key(value):
    return display_item(value).casefold()


def read_inspection_items(path):
    items = {}
    methods = defaultdict(set)
    found = False
    workbook = load_workbook(path, read_only=True, data_only=True, keep_links=False)
    try:
        for sheet in workbook.worksheets:
            sheet.reset_dimensions()
            header = next(sheet.iter_rows(values_only=True), ())
            labels = [item_key(value) for value in header]
            if "품명" not in labels:
                continue
            found = True
            column = labels.index("품명")
            method_column = labels.index("검사방법") if "검사방법" in labels else column
            for row in sheet.iter_rows(min_row=2, max_col=max(column, method_column) + 1, values_only=True):
                if not isinstance(row[column], str):
                    continue
                name = display_item(row[column])
                key = item_key(name)
                if key in ("", "-", "nan", "none"):
                    continue
                items.setdefault(key, name)
                if method_column != column and (method := item_key(row[method_column]).upper()):
                    methods[key].add(method)
    finally:
        workbook.close()
    if not found:
        raise ValueError("품명 열을 찾을 수 없습니다.")
    return items, methods


def common_item_candidates(names, methods, method):
    method = item_key(method).upper()
    return sorted({name for name in names
                   if not method or not methods.get(item_key(name)) or method in methods[item_key(name)]},
                  key=item_key)
