"""Unit tests for ICD-10 classification in the filter plan."""

from __future__ import annotations

from datetime import date

import pytest
from openpyxl import Workbook

from app.core.errors import FilterError
from app.schemas.workbook import (
    FormulaInventorySummary,
    Icd10CodeCount,
    Icd10Summary,
    InputSheetSummary,
    WorkbookInspection,
)
from app.workbook import split_plan as split_plan_module
from app.workbook.schema import EXPECTED_SHEETS, INPUT_SHEETS
from app.workbook.split_plan import (
    build_split_plan,
    validate_selected_codes,
)

ROWS = [
    ("1", "09/01/26", "A09.9"),
    ("2", "09/01/26", "J18.92"),
    ("3", "09/01/26", None),
    ("4", "09/02/26", "A09.9"),
    ("5", "09/03/26", "B01.2+J17.1"),
]


def _workbook() -> Workbook:
    workbook = Workbook()
    workbook.remove(workbook.active)
    for name in INPUT_SHEETS:
        worksheet = workbook.create_sheet(name)
        worksheet["B2"] = "DATE TRANSMITTED"
        worksheet["C3"] = "ICD-10 CODE"
        for offset, (serial, day, code) in enumerate(ROWS, start=4):
            worksheet.cell(row=offset, column=1).value = serial
            worksheet.cell(row=offset, column=2).value = day
            worksheet.cell(row=offset, column=3).value = code
    return workbook


def _inspection(*, available: bool = True) -> WorkbookInspection:
    summaries = [
        InputSheetSummary(
            name=name,
            header_row=2,
            data_start_row=4,
            data_end_row=8,
            grand_total_row=9,
            helper_row=10,
            reference_row=11,
            records=5,
            unique_dates=3,
            earliest_date=date(2026, 9, 1),
            latest_date=date(2026, 9, 3),
        )
        for name in INPUT_SHEETS
    ]
    codes = [
        Icd10CodeCount(code="A09.9", records=8),
        Icd10CodeCount(code="J18.92", records=4),
        Icd10CodeCount(code="B01.2", records=4),
        Icd10CodeCount(code="J17.1", records=4),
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
        icd10=Icd10Summary(
            available=available,
            distinct_codes=len(codes),
            coded_records=16,
            uncoded_records=4,
            codes=codes if available else [],
        ),
        warnings=[],
    )


def _plan(*, codes=(), start=date(2026, 9, 1), end=date(2026, 9, 3)):
    return build_split_plan(
        _workbook(),
        _inspection(),
        start_date=start,
        end_date=end,
        selected_codes=codes,
    )


def test_no_code_selection_preserves_date_only_behavior() -> None:
    plan = _plan()

    assert plan.code_filter_active is False
    assert plan.original_total == 20
    assert plan.included_total == 20
    assert plan.not_selected_total == 0
    assert plan.code_excluded_total == 0
    assert plan.uncoded_total == 0


def test_single_code_filters_and_counts_uncoded_records() -> None:
    plan = _plan(codes=["A09.9"])

    assert plan.code_filter_active is True
    assert plan.included_total == 8
    assert plan.not_selected_total == 0
    assert plan.code_excluded_total == 12
    assert plan.uncoded_total == 4
    for sheet in plan.sheets:
        assert sheet.included_rows == [4, 7]
        assert sheet.code_excluded_rows == [5, 6, 8]
        assert sheet.uncoded_rows == [6]
        assert (
            sheet.included_count
            + sheet.not_selected_count
            + sheet.code_excluded_count
            + sheet.undated_count
            == sheet.original_count
        )


def test_date_and_code_filters_are_intersected() -> None:
    plan = _plan(codes=["A09.9"], start=date(2026, 9, 1), end=date(2026, 9, 1))

    assert plan.included_total == 4
    assert plan.not_selected_total == 8
    assert plan.code_excluded_total == 8
    assert plan.uncoded_total == 4


def test_multi_code_cell_matches_either_component() -> None:
    for code in ("B01.2", "J17.1", "b01.2"):
        plan = _plan(codes=[code])
        assert plan.included_total == 4
        assert plan.selected_codes == (code.upper(),)


def test_unknown_code_is_rejected() -> None:
    with pytest.raises(FilterError):
        _plan(codes=["not-a-code"])


def test_unavailable_filtering_is_rejected() -> None:
    with pytest.raises(FilterError):
        validate_selected_codes(_inspection(available=False), ["A09.9"])


def test_selection_cap_is_enforced(monkeypatch) -> None:
    monkeypatch.setattr(split_plan_module, "MAX_SELECTED_CODES", 1)
    with pytest.raises(FilterError):
        validate_selected_codes(_inspection(), ["A09.9", "J18.92"])


def test_validate_selected_codes_normalizes_input() -> None:
    assert validate_selected_codes(_inspection(), [" a09.9 ", "A09.9"]) == (
        "A09.9",
    )
    assert validate_selected_codes(_inspection(), None) == ()
