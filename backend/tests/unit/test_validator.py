"""Unit tests for validation helpers."""

from __future__ import annotations

from datetime import date

from openpyxl import Workbook

from app.schemas.validation import ValidationCheckStatus
from app.schemas.workbook import (
    FormulaInventorySummary,
    InputSheetSummary,
    ReferenceRowSummary,
    WorkbookInspection,
)
from app.workbook.row_rebuilder import index_cells
from app.workbook.schema import EXPECTED_SHEETS, REPORT_SHEETS
from app.workbook.split_plan import SheetSplitPlan, SplitPlan
from app.workbook.splitter import SheetBuildResult
from app.workbook.validator import (
    _code_filter_consistency,
    _fingerprint,
    _full_range_identity,
    _included_totals,
    _partition,
    _reference_rows,
    _total_formulas,
)


def test_fingerprint_ignores_formulas_and_float_noise() -> None:
    workbook = Workbook()
    worksheet = workbook.active

    worksheet["A1"] = 1.0000000001
    worksheet["B1"] = "=A1"
    worksheet["C1"] = "text"
    worksheet["A2"] = 1.0
    worksheet["B2"] = "=A1+1"
    worksheet["C2"] = "text"
    worksheet["G1"] = 1
    worksheet["G2"] = 2

    cells = index_cells(worksheet)
    assert _fingerprint(worksheet, 1, cells) == _fingerprint(worksheet, 2, cells)

    worksheet["C2"] = "different"
    assert _fingerprint(worksheet, 1, cells) != _fingerprint(worksheet, 2, cells)


def test_included_totals_reconciles() -> None:
    formulas = Workbook()
    formula_sheet = formulas.active
    formula_sheet.title = "REGULAR '21"
    formula_sheet["L6"] = "=SUM(L4:L5)"

    values = Workbook()
    value_sheet = values.active
    value_sheet.title = "REGULAR '21"
    value_sheet["L4"] = 10
    value_sheet["L5"] = 20
    value_sheet["L6"] = 30

    build = SheetBuildResult(
        sheet="REGULAR '21",
        selected_rows=[4, 5],
        data_start_row=4,
        data_end_row=5,
        grand_total_row=6,
        helper_row=7,
        reference_row=8,
        cleared_cells=0,
        dynamic_reference_cells=0,
        intentional_zero_cells=0,
        preserved_static_cells=0,
    )

    check = _included_totals({"REGULAR '21": [12]}, values, [build], 0.1)
    assert check.status == ValidationCheckStatus.PASS


def test_included_totals_detects_mismatch() -> None:
    formulas = Workbook()
    formula_sheet = formulas.active
    formula_sheet.title = "REGULAR '21"
    formula_sheet["L6"] = "=SUM(L4:L5)"

    values = Workbook()
    value_sheet = values.active
    value_sheet.title = "REGULAR '21"
    value_sheet["L4"] = 10
    value_sheet["L5"] = 20
    value_sheet["L6"] = 99

    build = SheetBuildResult(
        sheet="REGULAR '21",
        selected_rows=[4, 5],
        data_start_row=4,
        data_end_row=5,
        grand_total_row=6,
        helper_row=7,
        reference_row=8,
        cleared_cells=0,
        dynamic_reference_cells=0,
        intentional_zero_cells=0,
        preserved_static_cells=0,
    )

    check = _included_totals({"REGULAR '21": [12]}, values, [build], 0.1)
    assert check.status == ValidationCheckStatus.FAIL


def test_full_range_identity_compares_report_values() -> None:
    source = Workbook()
    source.remove(source.active)
    for name in REPORT_SHEETS:
        source.create_sheet(name)
    source["PHIC SUM"]["C10"] = 42

    output = Workbook()
    output.remove(output.active)
    for name in REPORT_SHEETS:
        output.create_sheet(name)
    output["PHIC SUM"]["C10"] = 42

    check = _full_range_identity(source, output, 0.1)
    assert check.status == ValidationCheckStatus.PASS

    output["PHIC SUM"]["C10"] = 43
    check = _full_range_identity(source, output, 0.1)
    assert check.status == ValidationCheckStatus.FAIL


def test_partition_allows_omitted_undated_rows() -> None:
    plan = SplitPlan(
        start_date=date(2026, 9, 1),
        end_date=date(2026, 9, 1),
        sheets=[
            SheetSplitPlan(
                sheet="REGULAR '21",
                original_rows=[4, 5, 6],
                included_rows=[4],
                not_selected_rows=[],
                undated_rows=[5, 6],
                invalid_rows=[6],
            )
        ],
    )
    assert _partition(plan).status == ValidationCheckStatus.PASS


def test_partition_rejects_overlapping_undated_rows() -> None:
    plan = SplitPlan(
        start_date=date(2026, 9, 1),
        end_date=date(2026, 9, 1),
        sheets=[
            SheetSplitPlan(
                sheet="REGULAR '21",
                original_rows=[4, 5],
                included_rows=[4],
                not_selected_rows=[5],
                undated_rows=[5],
            )
        ],
    )
    assert _partition(plan).status == ValidationCheckStatus.FAIL


def test_partition_allows_code_excluded_and_uncoded_rows() -> None:
    plan = SplitPlan(
        start_date=date(2026, 9, 1),
        end_date=date(2026, 9, 1),
        selected_codes_by_sheet={"REGULAR '21": ("A09.9",)},
        sheets=[
            SheetSplitPlan(
                sheet="REGULAR '21",
                original_rows=[4, 5, 6, 7],
                included_rows=[4],
                not_selected_rows=[],
                code_excluded_rows=[5, 6],
                uncoded_rows=[6],
                undated_rows=[7],
                invalid_rows=[],
            )
        ],
    )
    assert _partition(plan).status == ValidationCheckStatus.PASS


def test_partition_rejects_uncoded_outside_code_excluded() -> None:
    plan = SplitPlan(
        start_date=date(2026, 9, 1),
        end_date=date(2026, 9, 1),
        selected_codes_by_sheet={"REGULAR '21": ("A09.9",)},
        sheets=[
            SheetSplitPlan(
                sheet="REGULAR '21",
                original_rows=[4, 5],
                included_rows=[4],
                code_excluded_rows=[],
                uncoded_rows=[5],
            )
        ],
    )
    assert _partition(plan).status == ValidationCheckStatus.FAIL


def _code_build(sheet: str = "REGULAR '21") -> SheetBuildResult:
    return SheetBuildResult(
        sheet=sheet,
        selected_rows=[4],
        data_start_row=4,
        data_end_row=4,
        grand_total_row=5,
        helper_row=6,
        reference_row=7,
        cleared_cells=0,
        dynamic_reference_cells=0,
        intentional_zero_cells=0,
        preserved_static_cells=0,
    )


def test_code_filter_consistency_passes_when_included_rows_match() -> None:
    output = Workbook()
    worksheet = output.active
    worksheet.title = "REGULAR '21"
    worksheet["C4"] = "A09.9/ J18.92"

    plan = SplitPlan(
        start_date=date(2026, 9, 1),
        end_date=date(2026, 9, 1),
        selected_codes_by_sheet={"REGULAR '21": ("J18.92",)},
    )
    check = _code_filter_consistency(output, plan, [_code_build()])
    assert check.status == ValidationCheckStatus.PASS


def test_code_filter_consistency_fails_for_wrong_code() -> None:
    output = Workbook()
    worksheet = output.active
    worksheet.title = "REGULAR '21"
    worksheet["C4"] = "J18.92"

    plan = SplitPlan(
        start_date=date(2026, 9, 1),
        end_date=date(2026, 9, 1),
        selected_codes_by_sheet={"REGULAR '21": ("A09.9",)},
    )
    check = _code_filter_consistency(output, plan, [_code_build()])
    assert check.status == ValidationCheckStatus.FAIL


def test_code_filter_consistency_skips_without_code_filter() -> None:
    output = Workbook()
    worksheet = output.active
    worksheet.title = "REGULAR '21"
    worksheet["C4"] = "J18.92"

    plan = SplitPlan(
        start_date=date(2026, 9, 1),
        end_date=date(2026, 9, 1),
    )
    check = _code_filter_consistency(output, plan, [_code_build()])
    assert check.status == ValidationCheckStatus.PASS


def test_code_filter_consistency_skips_unfiltered_sheets() -> None:
    output = Workbook()
    regular = output.active
    regular.title = "REGULAR '21"
    regular["C4"] = "A09.9"
    pos = output.create_sheet("POS '21")
    pos["C4"] = "J18.92"

    plan = SplitPlan(
        start_date=date(2026, 9, 1),
        end_date=date(2026, 9, 1),
        selected_codes_by_sheet={"REGULAR '21": ("A09.9",)},
    )
    check = _code_filter_consistency(
        output,
        plan,
        [_code_build("REGULAR '21"), _code_build("POS '21")],
    )
    assert check.status == ValidationCheckStatus.PASS
    assert check.details is not None
    assert check.details["filtered_sheets"] == ["REGULAR '21"]


def _reference_check(workbook: Workbook, intentional_zero_cells: list[str]):
    build = SheetBuildResult(
        sheet="REGULAR '21",
        selected_rows=[4],
        data_start_row=4,
        data_end_row=4,
        grand_total_row=4,
        helper_row=5,
        reference_row=5,
        cleared_cells=0,
        dynamic_reference_cells=0,
        intentional_zero_cells=0,
        preserved_static_cells=0,
    )
    summary = InputSheetSummary(
        name="REGULAR '21",
        header_row=2,
        data_start_row=4,
        data_end_row=4,
        grand_total_row=4,
        helper_row=5,
        reference_row=5,
        records=1,
        unique_dates=1,
        earliest_date=date(2026, 9, 1),
        latest_date=date(2026, 9, 1),
    )
    inspection = WorkbookInspection(
        sheet_order_ok=True,
        expected_sheets=list(EXPECTED_SHEETS),
        actual_sheets=list(EXPECTED_SHEETS),
        sheets=[],
        input_sheets=[summary],
        formula_inventory=FormulaInventorySummary(
            total=0,
            input_sheets=0,
            report_sheets=0,
            external_formula_cells=0,
            external_link_count=0,
        ),
        external_references=[],
        reference_rows=[
            ReferenceRowSummary(
                sheet="REGULAR '21",
                reference_row=5,
                referenced_cells=0,
                formula_cells=0,
                dynamic_cells=0,
                intentional_zero_cells=intentional_zero_cells,
            )
        ],
        warnings=[],
    )
    return _reference_rows(workbook, inspection, [build])


def test_reference_rows_skips_zero_check_when_source_has_none() -> None:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "REGULAR '21"
    worksheet["L5"] = "=L4"
    worksheet["AE5"] = "=AE4"
    worksheet["FY5"] = "=FY4"

    check = _reference_check(workbook, [])
    assert check.status == ValidationCheckStatus.PASS


def test_reference_rows_checks_source_intentional_zeros() -> None:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "REGULAR '21"
    worksheet["L5"] = "=L4"
    worksheet["AE5"] = "=AE4"
    worksheet["FY5"] = 0

    check = _reference_check(workbook, ["FY5"])
    assert check.status == ValidationCheckStatus.PASS

    worksheet["FY5"] = 1
    check = _reference_check(workbook, ["FY5"])
    assert check.status == ValidationCheckStatus.FAIL


def _total_build() -> SheetBuildResult:
    return SheetBuildResult(
        sheet="REGULAR '21",
        selected_rows=[4, 5],
        data_start_row=4,
        data_end_row=5,
        grand_total_row=6,
        helper_row=7,
        reference_row=8,
        cleared_cells=0,
        dynamic_reference_cells=0,
        intentional_zero_cells=0,
        preserved_static_cells=0,
    )


def test_total_formulas_accepts_grand_total_row_subtotal() -> None:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "REGULAR '21"
    worksheet["L6"] = "=SUM(L4:L5)"
    worksheet["AO6"] = "=SUM(AE6:AN6)"

    check = _total_formulas(workbook, [_total_build()])

    assert check.status == ValidationCheckStatus.PASS
    assert check.details["checked"] == 1
    assert check.details["row_subtotals"] == 1


def test_total_formulas_rejects_vertical_boundary_mismatch() -> None:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "REGULAR '21"
    worksheet["L6"] = "=SUM(L4:L4)"
    worksheet["AO6"] = "=SUM(AE6:AN6)"

    check = _total_formulas(workbook, [_total_build()])

    assert check.status == ValidationCheckStatus.FAIL
    assert check.details["problems"] == [
        "REGULAR '21: total formula range mismatch"
    ]
