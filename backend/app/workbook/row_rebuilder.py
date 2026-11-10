"""Controlled row snapshot, clear, and rebuild operations."""

from __future__ import annotations

import copy
import re
from collections import defaultdict
from dataclasses import dataclass

from openpyxl.cell.cell import Cell
from openpyxl.worksheet.worksheet import Worksheet

from app.core.errors import WorkbookStructureError

# Match an A1 reference while avoiding function names, sheet-qualified names,
# literal numbers, and absolute rows.
CELL_REFERENCE_RE = re.compile(
    r"(?<![A-Za-z0-9_$!])"
    r"(?P<col_abs>\$?)(?P<col>[A-Za-z]{1,3})(?P<row_abs>\$?)(?P<row>\d+)"
    r"(?!\d)"
)


@dataclass
class CellSnapshot:
    column: int
    value: object
    style: object
    number_format: str
    hyperlink: object | None
    comment: object | None


@dataclass
class RowSnapshot:
    row: int
    cells: list[CellSnapshot]
    height: float | None
    hidden: bool
    outline_level: int
    collapsed: bool
    thick_top: bool
    thick_bot: bool
    pivot_button: bool


def index_cells(worksheet: Worksheet) -> dict[int, list[Cell]]:
    """Index every materialized cell by row.

    ``Worksheet._cells`` is the sparse cell store. Using it avoids creating
    hundreds of empty cells per row.
    """

    index: dict[int, list[Cell]] = defaultdict(list)
    for (row, _column), cell in worksheet._cells.items():
        index[row].append(cell)
    for cells in index.values():
        cells.sort(key=lambda cell: cell.column)
    return index


def snapshot_row(
    worksheet: Worksheet,
    row: int,
    cells: list[Cell],
) -> RowSnapshot:
    """Snapshot one row from a pre-indexed cell list.

    ``cells`` is required on purpose. The previous optional fallback scanned
    the entire sparse cell store for every row, which is quadratic on large
    workbooks. Callers must build an index with :func:`index_cells` once.
    """

    dimension = worksheet.row_dimensions.get(row)
    return RowSnapshot(
        row=row,
        cells=[
            CellSnapshot(
                column=cell.column,
                value=cell.value,
                style=copy.copy(cell._style),
                number_format=cell.number_format,
                hyperlink=copy.copy(cell.hyperlink) if cell.hyperlink else None,
                comment=copy.copy(cell.comment) if cell.comment else None,
            )
            for cell in cells
        ],
        height=dimension.height if dimension else None,
        hidden=dimension.hidden if dimension else False,
        outline_level=dimension.outlineLevel if dimension else 0,
        collapsed=dimension.collapsed if dimension else False,
        thick_top=dimension.thickTop if dimension else False,
        thick_bot=dimension.thickBot if dimension else False,
        pivot_button=dimension.pivotButton if dimension else False,
    )


def translate_row_formula(formula: str, source_row: int, target_row: int) -> str:
    """Translate a same-row formula from one row to another.

    Data-row formulas in the supported workbook reference only their own row.
    """

    def replace(match: re.Match[str]) -> str:
        if match.group("row_abs"):
            return match.group(0)
        if int(match.group("row")) != source_row:
            return match.group(0)
        return (
            f"{match.group('col_abs')}{match.group('col')}"
            f"{match.group('row_abs')}{target_row}"
        )

    return CELL_REFERENCE_RE.sub(replace, formula)


def rewrite_formula_rows(formula: str, row_map: dict[int, int]) -> str:
    """Rewrite local row references using an explicit row mapping."""

    def replace(match: re.Match[str]) -> str:
        row = int(match.group("row"))
        if row not in row_map:
            return match.group(0)
        return (
            f"{match.group('col_abs')}{match.group('col')}"
            f"{match.group('row_abs')}{row_map[row]}"
        )

    return CELL_REFERENCE_RE.sub(replace, formula)


def _write_row_dimension(worksheet: Worksheet, target_row: int, snapshot: RowSnapshot) -> None:
    dimension = worksheet.row_dimensions[target_row]
    dimension.height = snapshot.height
    dimension.hidden = snapshot.hidden
    dimension.outlineLevel = snapshot.outline_level
    dimension.collapsed = snapshot.collapsed
    dimension.thickTop = snapshot.thick_top
    dimension.thickBot = snapshot.thick_bot
    dimension.pivotButton = snapshot.pivot_button


def write_row_snapshot(
    worksheet: Worksheet,
    snapshot: RowSnapshot,
    target_row: int,
    *,
    row_map: dict[int, int] | None = None,
    translate_from: int | None = None,
    value_overrides: dict[int, object] | None = None,
) -> None:
    """Write a row snapshot to ``target_row``.

    Exactly one of ``row_map`` or ``translate_from`` may be supplied for
    formula translation.
    """

    overrides = value_overrides or {}

    for cell_snapshot in snapshot.cells:
        override_present = cell_snapshot.column in overrides
        value = overrides.get(cell_snapshot.column, cell_snapshot.value)

        if not override_present and isinstance(value, str) and value.startswith("="):
            if translate_from is not None:
                value = translate_row_formula(value, translate_from, target_row)
            elif row_map is not None:
                value = rewrite_formula_rows(value, row_map)

        target = worksheet.cell(row=target_row, column=cell_snapshot.column)
        target._style = copy.copy(cell_snapshot.style)
        target.number_format = cell_snapshot.number_format
        target.value = value
        target.hyperlink = copy.copy(cell_snapshot.hyperlink) if cell_snapshot.hyperlink else None
        target.comment = copy.copy(cell_snapshot.comment) if cell_snapshot.comment else None

    _write_row_dimension(worksheet, target_row, snapshot)


def clear_values_from(
    worksheet: Worksheet,
    cells_by_row: dict[int, list[Cell]],
    start_row: int,
) -> int:
    """Clear values, hyperlinks, and comments at or below ``start_row``.

    Styles and row dimensions are intentionally retained; data rows are fully
    overwritten by the rebuild and empty template rows remain styled.
    """

    cleared = 0
    for row, cells in cells_by_row.items():
        if row < start_row:
            continue
        for cell in cells:
            if cell.value is not None:
                cleared += 1
                cell.value = None
            if cell.hyperlink is not None:
                cell.hyperlink = None
            if cell.comment is not None:
                cell.comment = None
    return cleared


def trim_rows_after(worksheet: Worksheet, last_row: int) -> int:
    """Remove empty materialized rows below ``last_row``.

    Only cells without values, hyperlinks, or comments are removed. Row
    numbers are not shifted, so print areas, defined names, and report
    formulas keep referring to the same rows. Returns the number of cells
    removed.
    """

    stale = [key for key in worksheet._cells if key[0] > last_row]
    for key in stale:
        cell = worksheet._cells[key]
        if (
            cell.value not in (None, "")
            or cell.hyperlink is not None
            or cell.comment is not None
        ):
            raise WorkbookStructureError(
                f"Sheet '{worksheet.title}' has unexpected data below its "
                "summary block."
            )

    for key in stale:
        del worksheet._cells[key]

    for row in [row for row in worksheet.row_dimensions if row > last_row]:
        del worksheet.row_dimensions[row]

    for merged in list(worksheet.merged_cells.ranges):
        if merged.min_row > last_row:
            worksheet.merged_cells.ranges.remove(merged)

    return len(stale)
