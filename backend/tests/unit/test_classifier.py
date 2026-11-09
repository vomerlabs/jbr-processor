"""Unit tests for date-range classification."""

from __future__ import annotations

from datetime import date

import pytest

from app.core.errors import FilterError
from app.workbook.classifier import (
    RecordDisposition,
    classify_record,
    validate_range,
)

START = date(2026, 9, 1)
END = date(2026, 9, 15)


@pytest.mark.parametrize(
    "record_date,expected",
    [
        (date(2026, 9, 1), RecordDisposition.INCLUDED),
        (date(2026, 9, 10), RecordDisposition.INCLUDED),
        (date(2026, 9, 15), RecordDisposition.INCLUDED),
        (date(2026, 8, 31), RecordDisposition.NOT_SELECTED),
        (date(2026, 9, 16), RecordDisposition.NOT_SELECTED),
    ],
)
def test_include_range_is_inclusive(
    record_date: date, expected: RecordDisposition
) -> None:
    assert classify_record(record_date, START, END) == expected


def test_undated_is_always_undated() -> None:
    assert classify_record(None, START, END) == RecordDisposition.UNDATED


def test_invalid_range_is_rejected() -> None:
    with pytest.raises(FilterError):
        validate_range(END, START)
