"""Build a profile's inspection conversion rules from its reviewed design workbook."""
import argparse
import json
import re
from decimal import Decimal, DecimalException
from pathlib import Path
import sys

from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))
from site_apps.central.src.inspection_conversion import REFERENCE, calculate_rule, range_cells


COUNT_HEADER = re.compile(
    r"수량|개수|개소|검사횟수|검사면(?!적)|총호기수|Bucket\s*수|Blade\s*수|Plugging\s*수", re.I
)
DIMENSION_HEADER = re.compile(r"면적|길이|폭|외경|내경|두께|보정|산출|합계|소계")


def input_label(sheet, cell, start):
    for row in range(cell.row - 1, start, -1):
        header = sheet.cell(row, cell.column).value
        if not isinstance(header, str) or header.startswith("="):
            continue
        header = " ".join(header.split())
        if COUNT_HEADER.search(header) and not DIMENSION_HEADER.search(header):
            labels = []
            for column in range(3, min(cell.column, 7)):
                value = sheet.cell(cell.row, column).value
                if isinstance(value, str) and not value.startswith("="):
                    labels.append(" ".join(value.split()))
            if not labels:
                value = sheet.cell(cell.row, 3).value
                if isinstance(value, str) and not value.startswith("="):
                    labels.append(value.strip())
            stage = sheet.cell(cell.row, 3).value
            if stage in ("Mid", "Outer"):
                for earlier in range(cell.row - 1, row, -1):
                    initial = sheet.cell(earlier, 3).value
                    if isinstance(initial, str) and initial.endswith("-Inner"):
                        labels[0:1] = [initial.removesuffix("-Inner") + "-" + stage]
                        break
            return " / ".join(labels + [header])
        if DIMENSION_HEADER.search(header):
            return None
    return None


def extract_rule(sheet, cached_sheet, output, expected, start, end, method):
    cells, fields = {}, {}

    def visit(address):
        if address in cells:
            return
        cell = sheet[address]
        value = cell.value
        cells[address] = 0 if value is None else value
        if (type(value) in (int, float) or cell.data_type == "f") and start < cell.row <= end:
            if label := input_label(sheet, cell, start):
                if cell.data_type != "f" or (
                    cell.column_letter == "G" and re.fullmatch(r"=C\d+-C\d+", value)
                ):
                    fields[address] = label
        if cell.data_type == "f":
            for match in REFERENCE.finditer(value.replace("$", "")):
                for ref in range_cells(*match.groups()) if match[2] else (match[1],):
                    visit(ref)

    visit(output)
    # Scope counts and pass counts must be independently editable. A zero
    # baseline proves that an untouched dialog does not add planned work.
    rule = dict(sheet=sheet.title, output=output, expected=expected,
                unit="본" if method == "ECT" else "m", cells=cells, fields=fields,
                defaults={address: cached_sheet[address].value for address in fields})
    try:
        if any(isinstance(value, str) and "길이환산 미적용" in value for value in cells.values()):
            raise ValueError("길이환산 미적용 메모와 계산 수식 대조 필요")
        calculated = calculate_rule(rule, {})
        if abs(calculated - Decimal(str(expected))) > Decimal("0.00000001"):
            raise ValueError("설계 수량 재현 불일치")
        if not fields or calculate_rule(rule, dict.fromkeys(fields, 0)) != 0:
            raise ValueError("고정·직접 입력 물량 또는 수량 입력 범위 확인 필요")
    except (ValueError, SyntaxError, DecimalException, ArithmeticError) as error:
        rule = {key: rule[key] for key in ("sheet", "output", "expected", "unit")}
        rule["review"] = str(error)
    return rule


def build(workbook_path):
    workbook = load_workbook(workbook_path)
    values = load_workbook(workbook_path, data_only=True, read_only=False)
    sections = {}
    for summary in workbook:
        match = re.match(r"^5\.[1-4] ([1-4]CC)검사물량", summary.title)
        if not match:
            continue
        section = sections.setdefault(match[1], {})
        for row in range(3, summary.max_row + 1):
            title = values[summary.title].cell(row, 3).value
            code = re.match(r"^\[([A-Z]+-\d+)\]", str(title or "").strip())
            link = re.fullmatch(r"='([^']+)'!([A-Z]+\d+)", str(summary.cell(row, 4).value))
            title_link = re.match(r"='[^']+'!C(\d+)", str(summary.cell(row, 3).value))
            if not (code and link and title_link):
                continue
            sheet_name, output = link.groups()
            section[code[1]] = extract_rule(
                workbook[sheet_name], values[sheet_name], output, values[summary.title].cell(row, 4).value,
                int(title_link[1]), int(re.search(r"\d+", output)[0]), code[1].split("-")[0],
            )
    return sections


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("workbook", type=Path)
    parser.add_argument("output", type=Path)
    args = parser.parse_args()
    sections = build(args.workbook)
    args.output.write_text(json.dumps(sections, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    for name, rules in sections.items():
        print(name, len(rules), "자동 검증", sum("review" not in rule for rule in rules.values()))
        print("확인 필요", ", ".join(f"{key}({rule['review']})" for key, rule in rules.items() if "review" in rule))
