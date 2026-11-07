"""Identify report cells whose values are additive under record splitting.

A cell is additive when its formula is built only from ``SUM``, ``+``, and ``-``
over input reference-row cells and other additive report cells, with no
non-zero constants and no non-linear operations. Numeric reconciliation compares
included + excluded against the original for these cells only.
"""

from __future__ import annotations

from openpyxl.formula import Tokenizer
from openpyxl.formula.tokenizer import TokenizerError
from openpyxl.utils import get_column_letter
from openpyxl.utils.cell import range_boundaries
from openpyxl.workbook.workbook import Workbook

from app.workbook.formula_inventory import extract_references
from app.workbook.schema import INPUT_SHEETS, REPORT_SHEETS

ALLOWED_FUNCTIONS = {"SUM"}
ALLOWED_OPERATORS = {"+", "-"}


def _range_cells(start: str, end: str | None) -> list[str]:
    if not end or start == end:
        return [start]
    min_col, min_row, max_col, max_row = range_boundaries(f"{start}:{end}")
    cells: list[str] = []
    for row in range(min_row, max_row + 1):
        for column in range(min_col, max_col + 1):
            cells.append(f"{_column_letter(column)}{row}")
    return cells


def _column_letter(column: int) -> str:
    return get_column_letter(column)


def additive_report_cells(workbook: Workbook) -> set[tuple[str, str]]:
    report_names = set(REPORT_SHEETS)
    input_names = set(INPUT_SHEETS)
    memo: dict[tuple[str, str], bool] = {}
    visiting: set[tuple[str, str]] = set()

    def is_additive(sheet_name: str, coordinate: str) -> bool:
        key = (sheet_name, coordinate)
        if key in memo:
            return memo[key]
        if key in visiting:
            return False
        visiting.add(key)

        cell = workbook[sheet_name][coordinate]
        value = cell.value
        if not (isinstance(value, str) and value.startswith("=")):
            result = value in (0, 0.0)
            memo[key] = result
            visiting.discard(key)
            return result

        try:
            tokens = Tokenizer(value).items
        except (TokenizerError, ValueError):
            memo[key] = False
            visiting.discard(key)
            return False

        for token in tokens:
            if token.type == "OPERAND" and token.subtype == "NUMBER":
                try:
                    if float(token.value) != 0:
                        memo[key] = False
                        visiting.discard(key)
                        return False
                except ValueError:
                    memo[key] = False
                    visiting.discard(key)
                    return False
            if token.type == "FUNC" and token.subtype == "OPEN":
                name = token.value.split("(", 1)[0].strip().upper()
                if name not in ALLOWED_FUNCTIONS:
                    memo[key] = False
                    visiting.discard(key)
                    return False
            if token.type.startswith("OPERATOR") and token.value not in ALLOWED_OPERATORS:
                memo[key] = False
                visiting.discard(key)
                return False

        for reference in extract_references(value):
            target_sheet = reference.sheet or sheet_name
            if target_sheet in input_names:
                continue
            if target_sheet not in report_names:
                memo[key] = False
                visiting.discard(key)
                return False
            for target in _range_cells(reference.start, reference.end):
                if not is_additive(target_sheet, target):
                    memo[key] = False
                    visiting.discard(key)
                    return False

        memo[key] = True
        visiting.discard(key)
        return True

    additive: set[tuple[str, str]] = set()
    for sheet_name in REPORT_SHEETS:
        worksheet = workbook[sheet_name]
        for cell in worksheet._cells.values():
            if is_additive(sheet_name, cell.coordinate):
                additive.add((sheet_name, cell.coordinate))
    return additive
