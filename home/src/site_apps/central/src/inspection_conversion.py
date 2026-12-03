"""Evaluate the arithmetic used by the verified inspection design rules."""
import ast
import math
import operator
import re
from decimal import Decimal, ROUND_DOWN, ROUND_HALF_UP
from functools import lru_cache


REFERENCE = re.compile(r"\b([A-Z]{1,3}[1-9][0-9]*)(?::([A-Z]{1,3}[1-9][0-9]*))?\b")
OPERATORS = {ast.Add: operator.add, ast.Sub: operator.sub, ast.Mult: operator.mul,
             ast.Div: operator.truediv, ast.Pow: operator.pow}


def range_cells(start, end):
    def split(cell):
        column, row = re.fullmatch(r"([A-Z]+)(\d+)", cell).groups()
        number = 0
        for char in column:
            number = number * 26 + ord(char) - 64
        return number, int(row)

    def column_name(number):
        result = ""
        while number:
            number, digit = divmod(number - 1, 26)
            result = chr(65 + digit) + result
        return result

    left, top = split(start)
    right, bottom = split(end)
    for row in range(top, bottom + 1):
        for column in range(left, right + 1):
            yield f"{column_name(column)}{row}"


@lru_cache(maxsize=4096)
def parse_formula(formula):
    if any(char in formula for char in "'![]\""):
        raise ValueError("외부·복합 참조")
    expression = formula[1:].replace("$", "").replace("^", "**")

    def replace(match):
        if match[2]:
            return ",".join(range_cells(match[1], match[2]))
        return match[1]

    return ast.parse(REFERENCE.sub(replace, expression), mode="eval").body


def calculate_rule(rule, inputs):
    cells = rule["cells"]
    visiting = set()

    @lru_cache(maxsize=None)
    def cell(address):
        if address in visiting:
            raise ValueError("순환 참조")
        visiting.add(address)
        try:
            value = inputs.get(address, cells.get(address, 0))
            if isinstance(value, str) and value.startswith("="):
                return evaluate(parse_formula(value))
            return Decimal(str(value))
        finally:
            visiting.remove(address)

    def evaluate(node):
        if isinstance(node, ast.Name) and REFERENCE.fullmatch(node.id):
            return cell(node.id)
        if isinstance(node, ast.Constant) and type(node.value) in (float, int):
            return Decimal(str(node.value))
        if isinstance(node, ast.BinOp) and type(node.op) in OPERATORS:
            return OPERATORS[type(node.op)](evaluate(node.left), evaluate(node.right))
        if isinstance(node, ast.UnaryOp) and isinstance(node.op, (ast.UAdd, ast.USub)):
            value = evaluate(node.operand)
            return -value if isinstance(node.op, ast.USub) else value
        if isinstance(node, ast.Call) and isinstance(node.func, ast.Name) and not node.keywords:
            func = node.func.id.upper()
            if func == "SUM":
                values = []
                for arg in node.args:
                    if isinstance(arg, ast.Name):
                        raw = inputs.get(arg.id, cells.get(arg.id))
                        if isinstance(raw, str) and not raw.startswith("=") and arg.id not in inputs:
                            try:
                                Decimal(raw)
                            except ArithmeticError:
                                continue
                    values.append(evaluate(arg))
                return sum(values, Decimal(0))
            args = [evaluate(arg) for arg in node.args]
            if func == "PI" and not args:
                return Decimal(str(math.pi))
            if func in ("ROUND", "ROUNDDOWN") and len(args) == 2:
                rounding = ROUND_HALF_UP if func == "ROUND" else ROUND_DOWN
                return args[0].quantize(Decimal(1).scaleb(-int(args[1])), rounding=rounding)
        raise ValueError("지원하지 않는 산식")

    return cell(rule["output"])
