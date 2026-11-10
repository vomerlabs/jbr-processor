"""Unit tests for inspector helper checks."""

from __future__ import annotations

from types import SimpleNamespace

from openpyxl import Workbook

from app.workbook.inspector import (
    _count_total_range_mismatches,
    _count_unexpected_column_values,
    _template_last_column,
)


class _CountingWorksheet:
    """Minimal worksheet stub that counts ``max_column`` reads."""

    def __init__(self, max_column: int) -> None:
        self._max_column = max_column
        self.max_column_reads = 0

    @property
    def max_column(self) -> int:
        self.max_column_reads += 1
        return self._max_column

    def cell(self, row: int, column: int) -> SimpleNamespace:
        return SimpleNamespace(value=None, coordinate=f"R{row}C{column}")


def test_total_range_accepts_padded_template_end() -> None:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet["L7"] = "=SUM(L4:L6)"

    assert _count_total_range_mismatches(worksheet, 7, 4, 4) == 0


def test_total_range_accepts_last_record_or_grand_total_minus_one() -> None:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet["L7"] = "=SUM(L4:L4)"
    worksheet["M7"] = "=SUM(M4:M6)"

    assert _count_total_range_mismatches(worksheet, 7, 4, 4) == 0


def test_total_range_rejects_bad_start_columns_and_rows() -> None:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet["L7"] = "=SUM(L5:L6)"
    worksheet["M7"] = "=SUM(L4:M6)"
    worksheet["N7"] = "=SUM(N4:N7)"

    assert _count_total_range_mismatches(worksheet, 7, 4, 4) == 3


def test_unexpected_column_value_is_detected() -> None:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet["B2"] = "DATE TRANSMITTED"
    worksheet["A4"] = "1"
    worksheet["B4"] = "09/01/26"
    worksheet["L4"] = "=SUM(A4:K4)"
    worksheet["N5"] = "stray"

    last_column = _template_last_column(worksheet, 4)
    assert last_column == 12
    count, coordinates = _count_unexpected_column_values(worksheet, 4, 5, last_column)
    assert count == 1
    assert coordinates == ["N5"]


def test_unexpected_column_scan_reads_max_column_once() -> None:
    worksheet = _CountingWorksheet(max_column=25)

    _count_unexpected_column_values(worksheet, 4, 20, 10)

    assert worksheet.max_column_reads == 1


def test_template_extent_reads_max_column_once() -> None:
    worksheet = _CountingWorksheet(max_column=25)

    _template_last_column(worksheet, 4)

    assert worksheet.max_column_reads == 1
