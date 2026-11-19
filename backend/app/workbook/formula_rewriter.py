"""Report formula repair and approved external-reference replacement."""

from __future__ import annotations

import re

from openpyxl.utils import quote_sheetname
from openpyxl.workbook.workbook import Workbook

from app.core.errors import ProcessingError
from app.workbook.schema import REPORT_SHEETS, normalize_label

REPORT_REFERENCE_RE = re.compile(
    r"'(?P<sheet>(?:[^']|'')+)'!"
    r"(?P<col_abs>\$?)(?P<col>[A-Za-z]{1,3})"
    r"(?P<row_abs>\$?)(?P<row>\d+)"
)

# Verified replacement table for the 12 NBB external cells. Each entry maps the
# NBB cell to the target input sheet and column; the row is the output-specific
# report-reference row.
NBB_EXTERNAL_REPLACEMENTS: dict[str, tuple[str, str]] = {
    "D15": ("POS '21", "GC"),
    "E15": ("NHTS'21", "GC"),
    "F15": ("LIFETIME '21", "GC"),
    "D16": ("POS '21", "GD"),
    "E16": ("NHTS'21", "GD"),
    "F16": ("LIFETIME '21", "GD"),
    "D19": ("POS '21", "GG"),
    "E19": ("NHTS'21", "GG"),
    "F19": ("LIFETIME '21", "GG"),
    "D20": ("POS '21", "GB"),
    "E20": ("NHTS'21", "GB"),
    "F20": ("LIFETIME '21", "GB"),
}

CONSO_EXTERNAL_CELL = "C80"
TOTAL_PACKAGE_LABEL = "TOTAL PACKAGE"


def unquote_sheet_name(value: str) -> str:
    if value.startswith("'") and value.endswith("'"):
        value = value[1:-1]
    return value.replace("''", "'")


def rewrite_report_references(
    workbook: Workbook,
    old_to_new_rows: dict[str, dict[int, int]],
) -> int:
    """Rewrite report references from old to new input reference rows."""

    rewrites = 0

    for sheet_name in REPORT_SHEETS:
        worksheet = workbook[sheet_name]
        for row in worksheet.iter_rows():
            for cell in row:
                value = cell.value
                if not (isinstance(value, str) and value.startswith("=")):
                    continue

                def replace(match: re.Match[str]) -> str:
                    nonlocal rewrites
                    target_sheet = unquote_sheet_name(match.group("sheet"))
                    row_map = old_to_new_rows.get(target_sheet)
                    if not row_map:
                        return match.group(0)
                    old_row = int(match.group("row"))
                    new_row = row_map.get(old_row)
                    if new_row is None or new_row == old_row:
                        return match.group(0)
                    rewrites += 1
                    return (
                        f"{quote_sheetname(target_sheet)}!"
                        f"{match.group('col_abs')}{match.group('col')}"
                        f"{match.group('row_abs')}{new_row}"
                    )

                cell.value = REPORT_REFERENCE_RE.sub(replace, value)

    return rewrites


def find_stale_report_references(
    workbook: Workbook,
    old_to_new_rows: dict[str, dict[int, int]],
) -> list[tuple[str, str, str]]:
    """Return report formulas that still point at an old reference row.

    A rewritten reference can land on a row that was also an old mapping key.
    For example, the new reference row may equal the old grand-total row. Such a
    row is a valid new target, not a stale reference, so it must not be flagged.
    """

    new_rows_by_sheet = {
        sheet_name: set(row_map.values())
        for sheet_name, row_map in old_to_new_rows.items()
    }
    stale: list[tuple[str, str, str]] = []
    for sheet_name in REPORT_SHEETS:
        worksheet = workbook[sheet_name]
        for row in worksheet.iter_rows():
            for cell in row:
                value = cell.value
                if not (isinstance(value, str) and value.startswith("=")):
                    continue
                for match in REPORT_REFERENCE_RE.finditer(value):
                    target_sheet = unquote_sheet_name(match.group("sheet"))
                    row_map = old_to_new_rows.get(target_sheet)
                    if not row_map:
                        continue
                    old_row = int(match.group("row"))
                    new_row = row_map.get(old_row)
                    if (
                        new_row is not None
                        and new_row != old_row
                        and old_row not in new_rows_by_sheet[target_sheet]
                    ):
                        stale.append((sheet_name, cell.coordinate, value))
    return stale


def _find_total_package_row(workbook: Workbook) -> int:
    worksheet = workbook["NBB SUM"]
    rows = []
    target = normalize_label(TOTAL_PACKAGE_LABEL)
    for row in range(1, worksheet.max_row + 1):
        for column in range(1, 8):
            value = worksheet.cell(row=row, column=column).value
            if isinstance(value, str) and normalize_label(value) == target:
                rows.append(row)
                break
    if len(rows) != 1:
        raise ProcessingError(
            "The NBB report does not contain exactly one TOTAL PACKAGE row."
        )
    return rows[0]


def replace_external_references(
    workbook: Workbook,
    reference_rows: dict[str, int],
) -> int:
    """Replace approved external formulas with internal ones where present."""

    replacements = 0
    nbb = workbook["NBB SUM"]
    for coordinate, (target_sheet, column) in NBB_EXTERNAL_REPLACEMENTS.items():
        value = nbb[coordinate].value
        if not (isinstance(value, str) and value.startswith("=") and "[" in value):
            continue
        target_row = reference_rows[target_sheet]
        nbb[coordinate] = f"={quote_sheetname(target_sheet)}!{column}{target_row}"
        replacements += 1

    conso = workbook["CONSO SUM"]
    total_package_row = _find_total_package_row(workbook)
    conso[CONSO_EXTERNAL_CELL] = f"='NBB SUM'!C{total_package_row}"
    replacements += 1

    return replacements


def find_external_formulas(workbook: Workbook) -> list[tuple[str, str, str]]:
    external: list[tuple[str, str, str]] = []
    for worksheet in workbook.worksheets:
        for cell in worksheet._cells.values():
            value = cell.value
            if isinstance(value, str) and value.startswith("=") and "[" in value:
                external.append((worksheet.title, cell.coordinate, value))
    return external


def repair_report_formulas(
    workbook: Workbook,
    old_to_new_rows: dict[str, dict[int, int]],
    reference_rows: dict[str, int],
) -> tuple[int, int]:
    rewrites = rewrite_report_references(workbook, old_to_new_rows)
    replacements = replace_external_references(workbook, reference_rows)

    stale = find_stale_report_references(workbook, old_to_new_rows)
    if stale:
        sheet, coordinate, _formula = stale[0]
        raise ProcessingError(
            f"Report formula {sheet}!{coordinate} still references an old "
            "input reference row."
        )

    external = find_external_formulas(workbook)
    if external:
        sheet, coordinate, _formula = external[0]
        raise ProcessingError(
            f"External workbook reference remains in {sheet}!{coordinate}."
        )

    return rewrites, replacements
