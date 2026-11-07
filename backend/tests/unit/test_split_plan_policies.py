"""Unit tests for undated-record policies in split planning."""

from __future__ import annotations

from datetime import date

import pytest
from openpyxl import Workbook

from app.core.errors import UndatedRecordsError
from app.schemas.workbook import (
    FormulaInventorySummary,
    InputSheetSummary,
    WorkbookInspection,
)
from app.workbook.classifier import FilterMode, UndatedPolicy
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
    return workbook


def _inspection() -> WorkbookInspection:
    summaries = [
        InputSheetSummary(
            name=name,
            header_row=2,
            data_start_row=4,
            data_end_row=6,
            grand_total_row=7,
            helper_row=8,
            reference_row=9,
            records=3,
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


def _plan(policy: UndatedPolicy):
    return build_split_plan(
        _workbook(),
        _inspection(),
        mode=FilterMode.INCLUDE_RANGE,
        start_date=date(2026, 9, 1),
        end_date=date(2026, 9, 1),
        undated_policy=policy,
    )


def test_require_review_leaves_undated_unassigned() -> None:
    plan = _plan(UndatedPolicy.REQUIRE_REVIEW)
    assert plan.requires_review is True
    assert plan.undated_total == 8
    assert plan.invalid_total == 4
    for sheet in plan.sheets:
        assert sheet.original_rows == [4, 5, 6]
        assert sheet.included_rows == [4]
        assert sheet.excluded_rows == []
        assert sheet.undated_rows == [5, 6]
        assert sheet.invalid_rows == [6]


def test_included_policy_assigns_undated_to_included() -> None:
    plan = _plan(UndatedPolicy.INCLUDED)
    assert plan.requires_review is False
    for sheet in plan.sheets:
        assert sheet.included_rows == [4, 5, 6]
        assert sheet.excluded_rows == []
        assert sheet.undated_rows == [5, 6]


def test_excluded_policy_assigns_undated_to_excluded() -> None:
    plan = _plan(UndatedPolicy.EXCLUDED)
    assert plan.requires_review is False
    for sheet in plan.sheets:
        assert sheet.included_rows == [4]
        assert sheet.excluded_rows == [5, 6]


def test_stop_policy_rejects_undated_records() -> None:
    with pytest.raises(UndatedRecordsError):
        _plan(UndatedPolicy.STOP)
