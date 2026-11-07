"""Unit tests for date parsing."""

from __future__ import annotations

from datetime import date, datetime

import pytest

from app.workbook.date_parser import (
    InvalidDateError,
    parse_date,
    parse_date_detailed,
)


@pytest.mark.parametrize(
    "raw,expected",
    [
        ("09/01/26", date(2026, 9, 1)),
        ("09/30/26", date(2026, 9, 30)),
        ("12/31/2026", date(2026, 12, 31)),
        (" 09/01/26 ", date(2026, 9, 1)),
    ],
)
def test_text_dates(raw: str, expected: date) -> None:
    parsed = parse_date_detailed(raw)
    assert parsed is not None
    assert parsed.value == expected
    assert parsed.source == "text"


def test_native_dates() -> None:
    assert parse_date(datetime(2026, 9, 1, 12, 30)) == date(2026, 9, 1)
    assert parse_date(date(2026, 9, 1)) == date(2026, 9, 1)


@pytest.mark.parametrize("raw", [None, "", "   "])
def test_blank_dates(raw: object) -> None:
    assert parse_date(raw) is None
    assert parse_date_detailed(raw) is None


@pytest.mark.parametrize(
    "raw",
    [
        "not a date",
        "13/01/26",
        "09/31/26",
        "2026-09-01",
        "01/01",
        45870,
        45870.0,
    ],
)
def test_invalid_dates_are_not_guessed(raw: object) -> None:
    with pytest.raises(InvalidDateError):
        parse_date(raw)


def test_inclusive_boundaries_are_just_dates() -> None:
    start = parse_date("09/01/26")
    end = parse_date("09/15/26")
    assert start is not None and end is not None
    assert start <= date(2026, 9, 1) <= end
    assert start <= date(2026, 9, 15) <= end
    assert not (start <= date(2026, 9, 16) <= end)
