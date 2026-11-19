"""Unit tests for merge compatibility checks."""

from __future__ import annotations

from datetime import date
from pathlib import Path

import pytest
from openpyxl import Workbook

from app.core.errors import WorkbookStructureError
from app.schemas.workbook import (
    FormulaInventorySummary,
    InputSheetSummary,
    TotalRangeMismatch,
    WorkbookInspection,
)
from app.workbook.merge import (
    _assert_translatable_formulas,
    _validate_headers_and_columns,
    _validate_sources,
)
from app.workbook.row_rebuilder import CellSnapshot, RowSnapshot
from app.workbook.schema import EXPECTED_SHEETS, INPUT_SHEETS
from app.workbook.sources import SourceWorkbook


def _inspection(
    *,
    data_start_row: int = 4,
    total_range_mismatches: int = 0,
    total_range_mismatch_details: list[TotalRangeMismatch] | None = None,
    mismatch_sheets: set[str] | None = None,
    unexpected_column_values: int = 0,
    padding_rows: int = 0,
    actual_sheets: list[str] | None = None,
    sheet_order_ok: bool = True,
) -> WorkbookInspection:
    data_end_row = 10
    grand_total_row = data_end_row + 1 + padding_rows
    summaries = []
    for name in INPUT_SHEETS:
        sheet_mismatches = (
            total_range_mismatches
            if mismatch_sheets is None or name in mismatch_sheets
            else 0
        )
        summaries.append(
            InputSheetSummary(
                name=name,
                header_row=2,
                data_start_row=data_start_row,
                data_end_row=data_end_row,
                grand_total_row=grand_total_row,
                helper_row=grand_total_row + 1,
                reference_row=grand_total_row + 2,
                records=7,
                unique_dates=1,
                earliest_date=date(2026, 9, 1),
                latest_date=date(2026, 9, 1),
                undated=0,
                invalid_dates=0,
                total_range_mismatches=sheet_mismatches,
                total_range_mismatch_details=list(
                    total_range_mismatch_details or []
                )
                if sheet_mismatches
                else [],
                unexpected_column_values=unexpected_column_values,
            )
        )
    return WorkbookInspection(
        sheet_order_ok=sheet_order_ok,
        expected_sheets=list(EXPECTED_SHEETS),
        actual_sheets=actual_sheets or list(EXPECTED_SHEETS),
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


def _source(position: int, inspection: WorkbookInspection) -> SourceWorkbook:
    return SourceWorkbook(
        position=position,
        filename=f"source-{position}.xlsx",
        path=Path(f"/tmp/source-{position}.xlsx"),
        inspection=inspection,
    )


def test_compatible_sources_pass() -> None:
    _validate_sources([_source(1, _inspection()), _source(2, _inspection())])


def test_missing_sheets_are_rejected() -> None:
    with pytest.raises(WorkbookStructureError):
        _validate_sources(
            [
                _source(1, _inspection()),
                _source(2, _inspection(actual_sheets=list(EXPECTED_SHEETS[:-1]))),
            ]
        )


def test_sheet_order_is_rejected() -> None:
    with pytest.raises(WorkbookStructureError):
        _validate_sources(
            [
                _source(1, _inspection()),
                _source(2, _inspection(sheet_order_ok=False)),
            ]
        )


def test_different_data_start_is_rejected() -> None:
    with pytest.raises(WorkbookStructureError):
        _validate_sources(
            [
                _source(1, _inspection()),
                _source(2, _inspection(data_start_row=5)),
            ]
        )


def _mismatch(
    cell: str = "L11",
    formula: str = "=SUM(L4:L5)",
    expected: str = "L4:L10",
    reason: str = "ends at row 5 instead of row 10",
) -> TotalRangeMismatch:
    return TotalRangeMismatch(
        cell=cell,
        formula=formula,
        expected=expected,
        reason=reason,
    )


def test_total_range_mismatch_is_rejected() -> None:
    inspection = _inspection(
        total_range_mismatches=1,
        total_range_mismatch_details=[_mismatch()],
        mismatch_sheets={"REGULAR '21"},
    )
    with pytest.raises(WorkbookStructureError) as excinfo:
        _validate_sources([_source(1, _inspection()), _source(2, inspection)])

    message = str(excinfo.value)
    assert 'Workbook 2 of 2 ("source-2.xlsx")' in message
    assert 'Sheet "REGULAR \'21"' in message
    assert "L11" in message
    assert "=SUM(L4:L5)" in message
    assert "expected range L4:L10" in message
    assert "GRAND TOTAL row 11" in message
    assert "Errors:" in message
    assert "How to fix:" in message
    assert "Edit only the range inside SUM(...)" in message


def test_count_only_total_mismatch_is_still_rejected() -> None:
    with pytest.raises(WorkbookStructureError) as excinfo:
        _validate_sources(
            [
                _source(1, _inspection()),
                _source(2, _inspection(total_range_mismatches=1)),
            ]
        )

    message = str(excinfo.value)
    assert "has 1 total formula that does not match" in message
    assert "How to fix:" in message
    assert "Edit only the range inside SUM(...)" in message


def test_total_range_mismatch_lists_all_sheets() -> None:
    inspection = _inspection(
        total_range_mismatches=1,
        total_range_mismatch_details=[_mismatch()],
        mismatch_sheets={"REGULAR '21", "POS '21"},
    )
    with pytest.raises(WorkbookStructureError) as excinfo:
        _validate_sources([_source(1, _inspection()), _source(2, inspection)])

    message = str(excinfo.value)
    assert 'Sheet "REGULAR \'21"' in message
    assert 'Sheet "POS \'21"' in message


def test_different_padding_counts_pass() -> None:
    _validate_sources(
        [
            _source(1, _inspection()),
            _source(2, _inspection(padding_rows=7)),
        ]
    )


def test_unexpected_column_values_are_not_a_merge_blocker() -> None:
    # The supported compact fixture has a stray NM96 value, so inspection
    # warns about extra-column values but merge does not reject solely for them.
    _validate_sources(
        [
            _source(1, _inspection()),
            _source(2, _inspection(unexpected_column_values=1)),
        ]
    )


def test_different_reference_offsets_are_rejected() -> None:
    inspection = _inspection()
    for summary in inspection.input_sheets:
        summary.reference_row += 1
    with pytest.raises(WorkbookStructureError):
        _validate_sources([_source(1, _inspection()), _source(2, inspection)])


def _row(formula: str) -> RowSnapshot:
    return RowSnapshot(
        row=4,
        cells=[
            CellSnapshot(
                column=1,
                value=formula,
                style=None,
                number_format="General",
                hyperlink=None,
                comment=None,
            )
        ],
        height=None,
        hidden=False,
        outline_level=0,
        collapsed=False,
        thick_top=False,
        thick_bot=False,
        pivot_button=False,
    )


def test_same_row_formula_is_translatable() -> None:
    _assert_translatable_formulas(_row("=SUM(L4:AC4)"), "REGULAR '21", _source(2, _inspection()))


def test_cross_row_formula_is_rejected() -> None:
    with pytest.raises(WorkbookStructureError):
        _assert_translatable_formulas(
            _row("=A1+1"), "REGULAR '21", _source(2, _inspection())
        )


def test_absolute_row_formula_is_rejected() -> None:
    with pytest.raises(WorkbookStructureError):
        _assert_translatable_formulas(
            _row("=L$4"), "REGULAR '21", _source(2, _inspection())
        )


def test_sheet_qualified_formula_is_rejected() -> None:
    with pytest.raises(WorkbookStructureError):
        _assert_translatable_formulas(
            _row("='POS ''21'!L4"), "REGULAR '21", _source(2, _inspection())
        )


def _header_workbook(value: str) -> Workbook:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "REGULAR '21"
    worksheet["A2"] = "SERIAL #"
    worksheet["B2"] = "DATE TRANSMITTED"
    worksheet["L3"] = value
    worksheet["L4"] = "=A4"
    return workbook


def test_non_report_header_difference_is_allowed_with_warning() -> None:
    base = _header_workbook("ROYMED")
    source = _header_workbook("PIMA")
    summary = _inspection().input_sheets[0]

    warnings = _validate_headers_and_columns(
        base["REGULAR '21"],
        source["REGULAR '21"],
        summary,
        summary,
        _source(2, _inspection()),
        set(),
    )

    assert len(warnings) == 1
    assert "columns L" in warnings[0]


def test_source_values_outside_base_columns_are_preserved_with_warning() -> None:
    base = _header_workbook("ROYMED")
    source = _header_workbook("ROYMED")
    source["REGULAR '21"]["M2"] = "extra header"
    source["REGULAR '21"]["M4"] = "extra data"
    summary = _inspection().input_sheets[0]

    warnings = _validate_headers_and_columns(
        base["REGULAR '21"],
        source["REGULAR '21"],
        summary,
        summary,
        _source(2, _inspection()),
        set(),
    )

    assert len(warnings) == 1
    assert "outside the first workbook's columns" in warnings[0]
    assert "M2" in warnings[0]
    assert "M4" in warnings[0]


def test_report_referenced_header_difference_is_rejected() -> None:
    base = _header_workbook("ROYMED")
    source = _header_workbook("PIMA")
    summary = _inspection().input_sheets[0]

    with pytest.raises(WorkbookStructureError):
        _validate_headers_and_columns(
            base["REGULAR '21"],
            source["REGULAR '21"],
            summary,
            summary,
            _source(2, _inspection()),
            {"L"},
        )
