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
