"""Unit tests for input-region rebuilds."""

from __future__ import annotations

from datetime import date

from openpyxl import Workbook

from app.schemas.workbook import InputSheetSummary
from app.workbook.splitter import rebuild_input_sheet


def _summary() -> InputSheetSummary:
    return InputSheetSummary(
        name="REGULAR '21",
        header_row=2,
        data_start_row=4,
        data_end_row=5,
        grand_total_row=6,
        helper_row=7,
        reference_row=8,
        records=2,
        unique_dates=2,
        earliest_date=date(2026, 9, 1),
        latest_date=date(2026, 9, 2),
        undated=0,
        invalid_dates=0,
        total_range_mismatches=0,
    )


def _workbook() -> Workbook:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "REGULAR '21"
    worksheet["A1"] = "header"
    worksheet["B2"] = "DATE TRANSMITTED"

    for row, day, value in [(4, "09/01/26", 10), (5, "09/02/26", 20)]:
        worksheet[f"A{row}"] = str(row)
        worksheet[f"B{row}"] = day
        worksheet[f"L{row}"] = value
        worksheet[f"AD{row}"] = f"=SUM(L{row}:AC{row})"

    worksheet["L6"] = "=SUM(L4:L5)"
    worksheet["AD6"] = "=SUM(AD4:AD5)"
    worksheet["AE6"] = 30

    worksheet["AQ7"] = "=L6-L6"

    worksheet["L8"] = "=L6"
    worksheet["AE8"] = 30
    return workbook


def test_rebuild_selected_row_and_summary_block() -> None:
    workbook = _workbook()
    worksheet = workbook["REGULAR '21"]

    result = rebuild_input_sheet(
        workbook,
        workbook,
        _summary(),
        selected_rows=[5],
    )

    assert result.data_end_row == 4
    assert result.grand_total_row == 5
    assert result.helper_row == 6
    assert result.reference_row == 7

    assert worksheet["A4"].value == "5"
    assert worksheet["B4"].value == "09/02/26"
    assert worksheet["AD4"].value == "=SUM(L4:AC4)"

    assert worksheet["L5"].value == "=SUM(L4:L4)"
    assert worksheet["AD5"].value == "=SUM(AD4:AD4)"
    assert worksheet["AQ6"].value == "=L5-L5"
    assert worksheet["L7"].value == "=L5"
    assert worksheet["AE7"].value == "=AE5"

    # The old summary and data rows are cleared.
    assert worksheet["A8"].value is None
    assert worksheet["L6"].value is None


def test_rebuild_with_no_selected_rows_produces_zero_totals() -> None:
    workbook = _workbook()
    worksheet = workbook["REGULAR '21"]

    result = rebuild_input_sheet(
        workbook,
        workbook,
        _summary(),
        selected_rows=[],
    )

    assert result.data_end_row == 3
    assert result.grand_total_row == 4
    assert result.helper_row == 5
    assert result.reference_row == 6

    assert worksheet["L4"].value == 0
    assert worksheet["AD4"].value == 0
    assert worksheet["AQ5"].value == "=L4-L4"
    assert worksheet["L6"].value == "=L4"
    assert worksheet["A7"].value is None


def test_padded_total_range_is_rewritten_to_new_last_row() -> None:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "REGULAR '21"
    worksheet["B2"] = "DATE TRANSMITTED"
    worksheet["A4"] = "1"
    worksheet["B4"] = "09/01/26"
    worksheet["L4"] = 10
    worksheet["AD4"] = "=SUM(L4:AC4)"
    for row in range(5, 8):
        worksheet[f"G{row}"] = row
        worksheet[f"AD{row}"] = f"=SUM(L{row}:AC{row})"
    worksheet["L8"] = "=SUM(L4:L7)"
    worksheet["AD8"] = "=SUM(AD4:AD7)"
    worksheet["AE8"] = 10
    worksheet["AQ9"] = "=L8-L8"
    worksheet["L10"] = "=L8"
    worksheet["AE10"] = 10

    summary = InputSheetSummary(
        name="REGULAR '21",
        header_row=2,
        data_start_row=4,
        data_end_row=4,
        grand_total_row=8,
        helper_row=9,
        reference_row=10,
        records=1,
        unique_dates=1,
        earliest_date=date(2026, 9, 1),
        latest_date=date(2026, 9, 1),
        undated=0,
        invalid_dates=0,
        total_range_mismatches=0,
    )

    result = rebuild_input_sheet(workbook, workbook, summary, selected_rows=[4])

    assert result.data_end_row == 4
    assert result.grand_total_row == 5
    assert result.helper_row == 6
    assert result.reference_row == 7
    assert worksheet["L5"].value == "=SUM(L4:L4)"
    assert worksheet["AD5"].value == "=SUM(AD4:AD4)"
    assert worksheet["AQ6"].value == "=L5-L5"
    assert worksheet["L7"].value == "=L5"
    assert worksheet["AE7"].value == "=AE5"
    assert worksheet["G5"].value is None
    assert worksheet["L8"].value is None


def test_renumber_no_uses_output_row_order() -> None:
    workbook = _workbook()
    worksheet = workbook["REGULAR '21"]
    worksheet["G4"] = 10
    worksheet["G5"] = 20

    rebuild_input_sheet(
        workbook,
        workbook,
        _summary(),
        selected_rows=[5, 4],
        renumber_no=True,
    )

    assert worksheet["A4"].value == "5"
    assert worksheet["G4"].value == 1
    assert worksheet["A5"].value == "4"
    assert worksheet["G5"].value == 2


def test_renumber_no_is_off_by_default() -> None:
    workbook = _workbook()
    worksheet = workbook["REGULAR '21"]
    worksheet["G4"] = 10
    worksheet["G5"] = 20

    rebuild_input_sheet(
        workbook,
        workbook,
        _summary(),
        selected_rows=[5, 4],
    )

    assert worksheet["G4"].value == 20
    assert worksheet["G5"].value == 10
