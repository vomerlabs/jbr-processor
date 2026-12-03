"""Unit tests for the report-sheet period label."""

from __future__ import annotations

from datetime import date

import pytest
from openpyxl import Workbook

from app.workbook.report_period import (
    PERIOD_PREFIX,
    apply_report_period,
    format_date_range,
    report_period_label,
)
from app.workbook.schema import REPORT_PERIOD_CELL, REPORT_SHEETS


@pytest.mark.parametrize(
    ("start_date", "end_date", "expected"),
    [
        (date(2026, 9, 1), date(2026, 9, 1), "SEPTEMBER 1, 2026"),
        (date(2026, 9, 1), date(2026, 9, 30), "SEPTEMBER 1-30, 2026"),
        (date(2026, 2, 1), date(2026, 2, 28), "FEBRUARY 1-28, 2026"),
        (
            date(2026, 9, 30),
            date(2026, 10, 29),
            "SEPTEMBER 30 - OCTOBER 29, 2026",
        ),
        (
            date(2025, 12, 1),
            date(2026, 1, 31),
            "DECEMBER 1, 2025 - JANUARY 31, 2026",
        ),
        (date(2024, 2, 29), date(2024, 2, 29), "FEBRUARY 29, 2024"),
    ],
)
def test_format_date_range(
    start_date: date, end_date: date, expected: str
) -> None:
    assert format_date_range(start_date, end_date) == expected


def test_report_period_label_has_prefix() -> None:
    label = report_period_label(date(2026, 9, 1), date(2026, 9, 30))
    assert label == f"{PERIOD_PREFIX}SEPTEMBER 1-30, 2026"


def test_format_date_range_rejects_reversed_range() -> None:
    with pytest.raises(ValueError):
        format_date_range(date(2026, 9, 2), date(2026, 9, 1))


def _workbook() -> Workbook:
    workbook = Workbook()
    workbook.remove(workbook.active)
    for name in REPORT_SHEETS:
        workbook.create_sheet(name)
    workbook.create_sheet("EXTRA")
    return workbook


def test_apply_report_period_writes_every_report_sheet() -> None:
    workbook = _workbook()

    written = apply_report_period(workbook, date(2026, 9, 1), date(2026, 9, 30))

    assert written == REPORT_SHEETS
    expected = f"{PERIOD_PREFIX}SEPTEMBER 1-30, 2026"
    for name in REPORT_SHEETS:
        assert workbook[name][REPORT_PERIOD_CELL].value == expected
    assert workbook["EXTRA"][REPORT_PERIOD_CELL].value is None


def test_apply_report_period_is_idempotent() -> None:
    workbook = _workbook()
    start, end = date(2026, 9, 1), date(2026, 9, 30)

    apply_report_period(workbook, start, end)
    first = workbook[REPORT_SHEETS[0]][REPORT_PERIOD_CELL].value
    apply_report_period(workbook, start, end)

    assert workbook[REPORT_SHEETS[0]][REPORT_PERIOD_CELL].value == first
    assert first.startswith(PERIOD_PREFIX)


def test_apply_report_period_keeps_unexpected_content() -> None:
    workbook = _workbook()
    workbook[REPORT_SHEETS[2]][REPORT_PERIOD_CELL] = "HOSPITAL SUMMARY"

    written = apply_report_period(workbook, date(2026, 9, 1), date(2026, 9, 30))

    assert REPORT_SHEETS[2] not in written
    assert (
        workbook[REPORT_SHEETS[2]][REPORT_PERIOD_CELL].value
        == "HOSPITAL SUMMARY"
    )
    for name in REPORT_SHEETS:
        if name == REPORT_SHEETS[2]:
            continue
        assert workbook[name][REPORT_PERIOD_CELL].value.startswith(
            PERIOD_PREFIX
        )
