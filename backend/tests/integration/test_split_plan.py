"""Integration tests for filter planning."""

from __future__ import annotations

from datetime import date

import pytest

from app.core.errors import FilterError
from app.workbook.io import load_workbook_safe
from app.workbook.split_plan import build_split_plan

pytestmark = pytest.mark.integration


def _plan(reference_workbook_path, reference_inspection, **kwargs):
    workbook = load_workbook_safe(reference_workbook_path, data_only=False)
    try:
        return build_split_plan(workbook, reference_inspection, **kwargs)
    finally:
        workbook.close()


def test_include_single_day(reference_workbook_path, reference_inspection) -> None:
    plan = _plan(
        reference_workbook_path,
        reference_inspection,
        start_date=date(2026, 9, 1),
        end_date=date(2026, 9, 1),
    )

    assert plan.original_total == 1_188
    assert plan.included_total == 47
    assert plan.not_selected_total == 1_141
    assert plan.undated_total == 0
    assert plan.invalid_total == 0

    for sheet in plan.sheets:
        assert (
            sheet.included_count
            + sheet.not_selected_count
            + sheet.code_excluded_count
            + sheet.undated_count
            == sheet.original_count
        )
        assert sheet.included_rows == sorted(sheet.included_rows)
        assert sheet.not_selected_rows == sorted(sheet.not_selected_rows)
        assert not set(sheet.included_rows) & set(sheet.not_selected_rows)


def test_range_outside_coverage_selects_no_records(
    reference_workbook_path, reference_inspection
) -> None:
    plan = _plan(
        reference_workbook_path,
        reference_inspection,
        start_date=date(2026, 1, 1),
        end_date=date(2026, 1, 31),
    )

    assert plan.included_total == 0
    assert plan.not_selected_total == 1_188
    assert all(sheet.included_rows == [] for sheet in plan.sheets)


def test_invalid_range_is_rejected(reference_workbook_path, reference_inspection) -> None:
    with pytest.raises(FilterError):
        _plan(
            reference_workbook_path,
            reference_inspection,
            start_date=date(2026, 9, 30),
            end_date=date(2026, 9, 1),
            )


def test_icd10_code_filter_full_range(
    reference_workbook_path, reference_inspection
) -> None:
    plan = _plan(
        reference_workbook_path,
        reference_inspection,
        start_date=date(2026, 9, 1),
        end_date=date(2026, 9, 30),
        selected_codes=["A09.9"],
    )

    assert plan.code_filter_active is True
    assert plan.selected_codes == ("A09.9",)
    assert plan.included_total == 100
    assert plan.not_selected_total == 0
    assert plan.code_excluded_total == 1_088
    assert plan.uncoded_total == 0
    assert plan.undated_total == 0


def test_icd10_code_filter_intersects_date_range(
    reference_workbook_path, reference_inspection
) -> None:
    plan = _plan(
        reference_workbook_path,
        reference_inspection,
        start_date=date(2026, 9, 1),
        end_date=date(2026, 9, 1),
        selected_codes=["A09.9"],
    )

    assert plan.included_total == 5
    assert plan.not_selected_total == 1_141
    assert plan.code_excluded_total == 42
    for sheet in plan.sheets:
        assert (
            sheet.included_count
            + sheet.not_selected_count
            + sheet.code_excluded_count
            + sheet.undated_count
            == sheet.original_count
        )


def test_icd10_multi_code_cell_matches_any_code(
    reference_workbook_path, reference_inspection
) -> None:
    plan = _plan(
        reference_workbook_path,
        reference_inspection,
        start_date=date(2026, 9, 1),
        end_date=date(2026, 9, 30),
        selected_codes=["58600"],
    )

    assert plan.included_total == 17


def test_unknown_icd10_code_is_rejected(
    reference_workbook_path, reference_inspection
) -> None:
    with pytest.raises(FilterError):
        _plan(
            reference_workbook_path,
            reference_inspection,
            start_date=date(2026, 9, 1),
            end_date=date(2026, 9, 30),
            selected_codes=["not-a-code"],
        )
