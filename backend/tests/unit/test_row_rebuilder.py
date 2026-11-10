"""Unit tests for formula translation and row snapshots."""

from __future__ import annotations

import pytest
from openpyxl import Workbook

from app.core.errors import WorkbookStructureError
from app.workbook.row_rebuilder import (
    clear_values_from,
    index_cells,
    rewrite_formula_rows,
    snapshot_row,
    translate_row_formula,
    trim_rows_after,
    write_row_snapshot,
)


def test_translate_same_row_formula() -> None:
    assert translate_row_formula("=SUM(L4:AC4)", 4, 10) == "=SUM(L10:AC10)"
    assert translate_row_formula("=BM4+1", 4, 10) == "=BM10+1"


def test_translate_preserves_absolute_rows_and_sheet_refs() -> None:
    assert translate_row_formula("=L$4", 4, 10) == "=L$4"
    assert translate_row_formula("=$L4", 4, 10) == "=$L10"
    assert translate_row_formula("='POS ''21'!L4", 4, 10) == "='POS ''21'!L4"


def test_translate_does_not_touch_literals_or_functions() -> None:
    assert translate_row_formula("=4+5", 4, 10) == "=4+5"
    assert translate_row_formula("=LOG10(100)", 4, 10) == "=LOG10(100)"
    assert translate_row_formula("=921.6/1.2", 4, 10) == "=921.6/1.2"


def test_rewrite_rows_uses_explicit_map() -> None:
    assert rewrite_formula_rows("=L239", {239: 100}) == "=L100"
    assert (
        rewrite_formula_rows("=SUM(L4:L238)", {238: 50}) == "=SUM(L4:L50)"
    )
    assert rewrite_formula_rows("=L239+AQ240", {239: 10, 240: 11}) == "=L10+AQ11"
    assert rewrite_formula_rows("=$L$239", {239: 10}) == "=$L$10"
    assert rewrite_formula_rows("=$L$4", {239: 10}) == "=$L$4"


def test_snapshot_clear_and_write_row() -> None:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Test"

    worksheet["A1"] = "source"
    worksheet["A1"].number_format = "0.00"
    worksheet["B1"] = "=A1+1"
    worksheet["A2"] = "stale"
    worksheet["B2"] = "=A2+1"

    cells = index_cells(worksheet)
    snapshot = snapshot_row(worksheet, 1, cells[1])

    cleared = clear_values_from(worksheet, cells, start_row=1)
    assert cleared == 4
    assert worksheet["A1"].value is None

    write_row_snapshot(worksheet, snapshot, 5, translate_from=1)

    assert worksheet["A5"].value == "source"
    assert worksheet["A5"].number_format == "0.00"
    assert worksheet["B5"].value == "=A5+1"
    assert worksheet["A1"].value is None


def test_trim_rows_after_removes_only_empty_trailing_rows() -> None:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Test"
    worksheet["A5"] = "keep"
    worksheet["A6"].number_format = "0.00"
    worksheet["B7"] = None
    worksheet.row_dimensions[6].height = 30
    worksheet.merge_cells("A7:B7")

    removed = trim_rows_after(worksheet, 5)

    assert removed >= 3
    assert worksheet["A5"].value == "keep"
    assert 6 not in worksheet.row_dimensions
    assert all(key[0] <= 5 for key in worksheet._cells)
    assert not any(merged.min_row > 5 for merged in worksheet.merged_cells.ranges)
    assert worksheet.max_row == 5


def test_trim_rows_after_refuses_to_drop_data() -> None:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Test"
    worksheet["A6"] = "unexpected"

    with pytest.raises(WorkbookStructureError):
        trim_rows_after(worksheet, 5)
