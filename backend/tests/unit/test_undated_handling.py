"""Unit tests for automatic omission of undated and invalid records."""

from __future__ import annotations

from datetime import date

from openpyxl import Workbook

from app.schemas.workbook import (
    FormulaInventorySummary,
    InputSheetSummary,
    WorkbookInspection,
)
from app.workbook.schema import EXPECTED_SHEETS, INPUT_SHEETS
from app.workbook.split_plan import build_split_plan


def _workbook() -> Workbook:
    workbook = Workbook()
    workbook.remove(workbook.active)
    for name in INPUT_SHEETS:
        worksheet = workbook.create_sheet(name)
        worksheet["B2"] = "DATE TRANSMITTED"
        worksheet["A4"] = "1"
        worksheet["B4"] = "09/01/26"
        worksheet["A5"] = "2"
        worksheet["B5"] = None
        worksheet["A6"] = "3"
        worksheet["B6"] = "not-a-date"
        worksheet["A7"] = "4"
        worksheet["B7"] = "08/31/26"
    return workbook


def _inspection() -> WorkbookInspection:
    summaries = [
        InputSheetSummary(
            name=name,
            header_row=2,
            data_start_row=4,
            data_end_row=7,
            grand_total_row=8,
            helper_row=9,
            reference_row=10,
            records=4,
            unique_dates=1,
            earliest_date=date(2026, 9, 1),
            latest_date=date(2026, 9, 1),
            undated=1,
            invalid_dates=1,
            total_range_mismatches=0,
        )
        for name in INPUT_SHEETS
    ]
    return WorkbookInspection(
        sheet_order_ok=True,
        expected_sheets=list(EXPECTED_SHEETS),
        actual_sheets=list(EXPECTED_SHEETS),
        sheets=[],
        input_sheets=summaries,
        formula_inventory=FormulaInventorySummary(
            total=0,
            input_sheets=0,
            report_sheets=0,
            external_formula_cells=0,
            external_link_count=0,
        ),
        external_references=[],
        reference_rows=[],
        warnings=[],
    )


def _plan():
    return build_split_plan(
        _workbook(),
        _inspection(),
        start_date=date(2026, 9, 1),
        end_date=date(2026, 9, 1),
    )


def test_undated_and_invalid_rows_are_omitted() -> None:
    plan = _plan()

    assert plan.original_total == 16
    assert plan.included_total == 4
    assert plan.not_selected_total == 4
    assert plan.undated_total == 8
    assert plan.invalid_total == 4

    for sheet in plan.sheets:
        assert sheet.original_rows == [4, 5, 6, 7]
        assert sheet.included_rows == [4]
        assert sheet.not_selected_rows == [7]
        assert sheet.undated_rows == [5, 6]
        assert sheet.invalid_rows == [6]
        assert (
            set(sheet.included_rows)
            | set(sheet.not_selected_rows)
            | set(sheet.undated_rows)
        ) == set(sheet.original_rows)


def _unsorted_workbook() -> Workbook:
    workbook = Workbook()
    workbook.remove(workbook.active)
    for name in INPUT_SHEETS:
        worksheet = workbook.create_sheet(name)
        worksheet["B2"] = "DATE TRANSMITTED"
        for row, serial, day in [
            (4, "1", "09/03/26"),
            (5, "2", "09/01/26"),
            (6, "3", "09/02/26"),
            (7, "4", "09/01/26"),
        ]:
            worksheet[f"A{row}"] = serial
            worksheet[f"B{row}"] = day
    return workbook


def _unsorted_inspection() -> WorkbookInspection:
    summaries = [
        InputSheetSummary(
            name=name,
            header_row=2,
            data_start_row=4,
            data_end_row=7,
            grand_total_row=8,
            helper_row=9,
            reference_row=10,
            records=4,
            unique_dates=3,
            earliest_date=date(2026, 9, 1),
            latest_date=date(2026, 9, 3),
            undated=0,
            invalid_dates=0,
            total_range_mismatches=0,
        )
        for name in INPUT_SHEETS
    ]
    return WorkbookInspection(
        sheet_order_ok=True,
        expected_sheets=list(EXPECTED_SHEETS),
        actual_sheets=list(EXPECTED_SHEETS),
        sheets=[],
        input_sheets=summaries,
        formula_inventory=FormulaInventorySummary(
            total=0,
            input_sheets=0,
            report_sheets=0,
            external_formula_cells=0,
            external_link_count=0,
        ),
        external_references=[],
        reference_rows=[],
        warnings=[],
    )


def test_included_rows_are_sorted_by_date_with_stable_ties() -> None:
    plan = build_split_plan(
        _unsorted_workbook(),
        _unsorted_inspection(),
        start_date=date(2026, 9, 1),
        end_date=date(2026, 9, 3),
    )

    for sheet in plan.sheets:
        assert sheet.included_rows == [5, 7, 6, 4]
