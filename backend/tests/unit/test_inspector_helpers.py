"""Unit tests for inspector helper checks."""

from __future__ import annotations

from openpyxl import Workbook

from app.workbook.inspector import (
    _count_total_range_mismatches,
    _count_unexpected_column_values,
    _template_last_column,
)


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
