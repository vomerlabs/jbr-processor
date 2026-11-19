"""Characterization tests for the streaming inspector and record index."""

from __future__ import annotations

from datetime import date
from pathlib import Path

import pytest

from app.workbook.inspector import inspect_workbook
from app.workbook.inspector_stream import inspect_workbook_stream
from app.workbook.io import load_workbook_safe
from app.workbook.schema import INPUT_SHEETS
from app.workbook.split_plan import (
    build_split_plan,
    build_split_plan_from_index,
)

pytestmark = [pytest.mark.integration, pytest.mark.slow]


def test_streaming_inspector_matches_full_inspector(
    reference_workbook_path: Path,
) -> None:
    full = inspect_workbook(reference_workbook_path)
    streamed, index = inspect_workbook_stream(reference_workbook_path)

    assert streamed.model_dump() == full.model_dump()
    assert index.is_complete()
    assert index.record_count == sum(
        summary.records for summary in full.input_sheets
    )


def test_total_range_mismatch_details_match_between_inspectors(
    total_range_mismatch_workbook: Path,
) -> None:
    full = inspect_workbook(total_range_mismatch_workbook)
    streamed, _index = inspect_workbook_stream(total_range_mismatch_workbook)

    assert streamed.model_dump() == full.model_dump()

    summary = next(
        item for item in full.input_sheets if item.name == "REGULAR '21"
    )
    assert summary.total_range_mismatches == 1
    assert len(summary.total_range_mismatch_details) == 1
    detail = summary.total_range_mismatch_details[0]
    assert detail.cell == "L239"
    assert detail.formula == "=SUM(L4:L5)"
    assert detail.expected == "L4:L238"
    assert "ends at row 5 instead of row 238" in detail.reason

    warning = next(
        item for item in full.warnings if "total formula" in item
    )
    assert 'Sheet "REGULAR \'21"' in warning
    assert "L239" in warning
    assert "=SUM(L4:L5)" in warning
    assert "expected range L4:L238" in warning
    assert "Errors:" in warning
    assert "How to fix:" in warning
    assert "Edit only the range inside SUM(...)" in warning
    assert "+0.01/-0.01" in warning


def test_grand_total_row_subtotal_is_accepted(
    grand_total_row_subtotal_workbook: Path,
) -> None:
    full = inspect_workbook(grand_total_row_subtotal_workbook)
    streamed, _index = inspect_workbook_stream(
        grand_total_row_subtotal_workbook
    )

    assert streamed.model_dump() == full.model_dump()

    summary = next(
        item for item in full.input_sheets if item.name == "REGULAR '21"
    )
    assert summary.total_range_mismatches == 0
    assert summary.total_range_mismatch_details == []
    assert not any("total formula" in item for item in full.warnings)


def test_index_plan_matches_workbook_plan(
    reference_workbook_path: Path,
    reference_inspection,
) -> None:
    _, index = inspect_workbook_stream(reference_workbook_path)
    workbook = load_workbook_safe(reference_workbook_path, data_only=False)
    try:
        cases = [
            (date(2026, 9, 1), date(2026, 9, 1), None),
            (date(2026, 9, 1), date(2026, 9, 30), None),
            (
                date(2026, 9, 1),
                date(2026, 9, 30),
                {"REGULAR '21": ["A09.9"]},
            ),
            (
                date(2026, 9, 1),
                date(2026, 9, 30),
                {"REGULAR '21": ["A09.9"], "POS '21": ["J18.92"]},
            ),
            (
                date(2026, 9, 1),
                date(2026, 9, 30),
                {name: ["A09.9"] for name in INPUT_SHEETS},
            ),
            (date(2026, 8, 1), date(2026, 8, 31), None),
        ]
        for start, end, selected in cases:
            expected = build_split_plan(
                workbook,
                reference_inspection,
                start_date=start,
                end_date=end,
                selected_codes_by_sheet=selected,
            )
            actual = build_split_plan_from_index(
                index,
                reference_inspection,
                start_date=start,
                end_date=end,
                selected_codes_by_sheet=selected,
            )
            assert actual == expected
            assert actual.sheets == expected.sheets
    finally:
        workbook.close()
