"""Unit tests for per-sheet ICD-10 classification in the filter plan."""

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
    validate_selected_codes_by_sheet,
)

ROWS_BY_SHEET = {
    "REGULAR '21": [
        ("1", "09/01/26", "A09.9"),
        ("2", "09/01/26", "J18.92"),
        ("3", "09/01/26", None),
        ("4", "09/02/26", "A09.9"),
        ("5", "09/03/26", "B01.2+J17.1"),
    ],
    "POS '21": [
        ("1", "09/01/26", "J18.92"),
        ("2", "09/01/26", "99460"),
        ("3", "09/01/26", None),
        ("4", "09/02/26", "J18.92"),
        ("5", "09/03/26", "J18.92"),
    ],
    "NHTS'21": [
        ("1", "09/01/26", "A09.9"),
        ("2", "09/01/26", None),
        ("3", "09/02/26", "A09.9"),
        ("4", "09/03/26", None),
        ("5", "09/03/26", "A09.9"),
    ],
    "LIFETIME '21": [
        ("1", "09/01/26", "99460"),
        ("2", "09/01/26", "99460"),
        ("3", "09/01/26", None),
        ("4", "09/02/26", "99460"),
        ("5", "09/03/26", "99460"),
    ],
}

CODES_BY_SHEET = {
    "REGULAR '21": [
        Icd10CodeCount(code="A09.9", records=2),
        Icd10CodeCount(code="B01.2", records=1),
        Icd10CodeCount(code="J17.1", records=1),
        Icd10CodeCount(code="J18.92", records=1),
    ],
    "POS '21": [
        Icd10CodeCount(code="J18.92", records=3),
        Icd10CodeCount(code="99460", records=1),
    ],
    "NHTS'21": [Icd10CodeCount(code="A09.9", records=3)],
    "LIFETIME '21": [Icd10CodeCount(code="99460", records=4)],
}

CODED_BY_SHEET = {
    "REGULAR '21": (4, 1),
    "POS '21": (4, 1),
    "NHTS'21": (3, 2),
    "LIFETIME '21": (4, 1),
}


def _workbook() -> Workbook:
    workbook = Workbook()
    workbook.remove(workbook.active)
    for name in INPUT_SHEETS:
        worksheet = workbook.create_sheet(name)
        worksheet["B2"] = "DATE TRANSMITTED"
        worksheet["C3"] = "ICD-10 CODE"
        for offset, (serial, day, code) in enumerate(
            ROWS_BY_SHEET[name], start=4
        ):
            worksheet.cell(row=offset, column=1).value = serial
            worksheet.cell(row=offset, column=2).value = day
            worksheet.cell(row=offset, column=3).value = code
    return workbook


def _inspection(*, unavailable_sheets: set[str] | None = None) -> WorkbookInspection:
    unavailable = unavailable_sheets or set()
    summaries = []
    for name in INPUT_SHEETS:
        coded, uncoded = CODED_BY_SHEET[name]
        summaries.append(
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
                icd10_available=name not in unavailable,
                icd10_header_row=None if name in unavailable else 3,
                icd10_coded=0 if name in unavailable else coded,
                icd10_uncoded=0 if name in unavailable else uncoded,
                icd10_distinct_codes=0
                if name in unavailable
                else len(CODES_BY_SHEET[name]),
                icd10_reason=(
                    "ICD-10 filtering is unavailable on this sheet."
                    if name in unavailable
                    else None
                ),
                icd10_codes=[] if name in unavailable else CODES_BY_SHEET[name],
            )
        )

    all_codes = [
        Icd10CodeCount(code="A09.9", records=5),
        Icd10CodeCount(code="99460", records=5),
        Icd10CodeCount(code="J18.92", records=4),
        Icd10CodeCount(code="B01.2", records=1),
        Icd10CodeCount(code="J17.1", records=1),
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
            available=not unavailable,
            distinct_codes=5,
            coded_records=15,
            uncoded_records=5,
            codes=all_codes if not unavailable else [],
        ),
        warnings=[],
    )


def _plan(
    selected: dict[str, list[str]] | None = None,
    *,
    start: date = date(2026, 9, 1),
    end: date = date(2026, 9, 3),
):
    workbook = _workbook()
    try:
        return build_split_plan(
            workbook,
            _inspection(),
            start_date=start,
            end_date=end,
            selected_codes_by_sheet=selected or {},
        )
    finally:
        workbook.close()


def _sheet(plan, name: str):
    return plan.sheet(name)


def test_no_code_selection_preserves_date_only_behavior() -> None:
    plan = _plan()

    assert plan.code_filter_active is False
    assert plan.original_total == 20
    assert plan.included_total == 20
    assert plan.not_selected_total == 0
    assert plan.code_excluded_total == 0
    assert plan.uncoded_total == 0
    assert plan.selected_codes_by_sheet == {}


def test_filtering_one_sheet_leaves_other_sheets_unfiltered() -> None:
    plan = _plan({"REGULAR '21": ["A09.9"]})

    regular = _sheet(plan, "REGULAR '21")
    assert regular.included_rows == [4, 7]
    assert regular.code_excluded_rows == [5, 6, 8]
    assert regular.uncoded_rows == [6]
    assert _sheet(plan, "POS '21").included_rows == [4, 5, 6, 7, 8]
    assert _sheet(plan, "NHTS'21").included_rows == [4, 5, 6, 7, 8]
    assert _sheet(plan, "LIFETIME '21").included_rows == [4, 5, 6, 7, 8]

    assert plan.included_total == 17
    assert plan.code_excluded_total == 3
    assert plan.uncoded_total == 1
    assert plan.not_selected_total == 0
    assert plan.selected_codes_by_sheet == {"REGULAR '21": ("A09.9",)}


def test_independent_selections_on_two_sheets() -> None:
    plan = _plan(
        {
            "REGULAR '21": ["A09.9"],
            "POS '21": ["J18.92"],
        }
    )

    assert _sheet(plan, "REGULAR '21").included_rows == [4, 7]
    assert _sheet(plan, "REGULAR '21").code_excluded_rows == [5, 6, 8]
    assert _sheet(plan, "POS '21").included_rows == [4, 7, 8]
    assert _sheet(plan, "POS '21").code_excluded_rows == [5, 6]
    assert _sheet(plan, "POS '21").uncoded_rows == [6]
    assert _sheet(plan, "NHTS'21").included_rows == [4, 5, 6, 7, 8]
    assert _sheet(plan, "LIFETIME '21").included_rows == [4, 5, 6, 7, 8]

    assert plan.included_total == 15
    assert plan.code_excluded_total == 5
    assert plan.uncoded_total == 2
    assert plan.selected_codes_by_sheet == {
        "REGULAR '21": ("A09.9",),
        "POS '21": ("J18.92",),
    }


def test_date_and_per_sheet_code_filters_are_intersected() -> None:
    plan = _plan(
        {"REGULAR '21": ["A09.9"]},
        start=date(2026, 9, 1),
        end=date(2026, 9, 1),
    )

    regular = _sheet(plan, "REGULAR '21")
    assert regular.included_rows == [4]
    assert regular.code_excluded_rows == [5, 6]
    assert regular.not_selected_rows == [7, 8]
    assert regular.uncoded_rows == [6]

    assert plan.included_total == 9
    assert plan.not_selected_total == 9
    assert plan.code_excluded_total == 2
    assert plan.uncoded_total == 1


def test_multi_code_cell_matches_either_component() -> None:
    for code in ("B01.2", "J17.1", " b01.2 "):
        plan = _plan({"REGULAR '21": [code]})
        regular = _sheet(plan, "REGULAR '21")
        assert regular.included_rows == [8]
        assert plan.selected_codes_by_sheet == {
            "REGULAR '21": (code.strip().upper(),)
        }


def test_unknown_code_is_rejected() -> None:
    with pytest.raises(FilterError):
        _plan({"REGULAR '21": ["not-a-code"]})


def test_wrong_sheet_code_is_rejected() -> None:
    with pytest.raises(FilterError):
        _plan({"REGULAR '21": ["99460"]})


def test_unknown_sheet_is_rejected() -> None:
    with pytest.raises(FilterError):
        _plan({"PHIC SUM": ["A09.9"]})


def test_unavailable_sheet_filtering_is_rejected() -> None:
    workbook = _workbook()
    try:
        with pytest.raises(FilterError):
            build_split_plan(
                workbook,
                _inspection(unavailable_sheets={"REGULAR '21"}),
                start_date=date(2026, 9, 1),
                end_date=date(2026, 9, 3),
                selected_codes_by_sheet={"REGULAR '21": ["A09.9"]},
            )
    finally:
        workbook.close()


def test_selection_cap_is_enforced(monkeypatch) -> None:
    monkeypatch.setattr(split_plan_module, "MAX_SELECTED_CODES", 1)
    with pytest.raises(FilterError):
        validate_selected_codes_by_sheet(
            _inspection(),
            {"REGULAR '21": ["A09.9", "J18.92"]},
        )


def test_validate_selected_codes_by_sheet_normalizes_input() -> None:
    assert validate_selected_codes_by_sheet(
        _inspection(),
        {"REGULAR '21": [" a09.9 ", "A09.9"]},
    ) == {"REGULAR '21": ("A09.9",)}
    assert validate_selected_codes_by_sheet(_inspection(), None) == {}
    assert validate_selected_codes_by_sheet(_inspection(), {}) == {}


def test_partition_invariant_holds_per_sheet_for_mixed_filters() -> None:
    plan = _plan(
        {
            "REGULAR '21": ["A09.9"],
            "POS '21": ["J18.92"],
        },
        start=date(2026, 9, 1),
        end=date(2026, 9, 2),
    )

    for sheet in plan.sheets:
        assert (
            sheet.included_count
            + sheet.not_selected_count
            + sheet.code_excluded_count
            + sheet.undated_count
            == sheet.original_count
        )
