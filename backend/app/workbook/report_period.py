"""Report title period label shown on the five report sheets.

The supported template stores a literal label such as
``FOR THE PERIOD OF SEPTEMBER 1-30, 2026`` in ``A5`` of each report sheet.
Uploads often carry a stale label from an older month, so the filtered output
rewrites it from the dates the operator selected.

Month names are hard-coded: ``strftime("%B")`` follows the process locale, and
the label must stay uppercase English on every deployment.
"""

from __future__ import annotations

from datetime import date

from openpyxl.workbook.workbook import Workbook

from app.workbook.schema import REPORT_PERIOD_CELL, REPORT_SHEETS

PERIOD_PREFIX = "FOR THE PERIOD OF "

MONTH_NAMES = (
    "JANUARY",
    "FEBRUARY",
    "MARCH",
    "APRIL",
    "MAY",
    "JUNE",
    "JULY",
    "AUGUST",
    "SEPTEMBER",
    "OCTOBER",
    "NOVEMBER",
    "DECEMBER",
)


def _month_name(value: date) -> str:
    return MONTH_NAMES[value.month - 1]


def format_date_range(start_date: date, end_date: date) -> str:
    """Render an inclusive date range in the template's uppercase style."""

    if start_date > end_date:
        raise ValueError("The start date must not be after the end date.")

    start_month = _month_name(start_date)
    end_month = _month_name(end_date)

    if start_date == end_date:
        return f"{start_month} {start_date.day}, {start_date.year}"

    if (start_date.year, start_date.month) == (end_date.year, end_date.month):
        return (
            f"{start_month} {start_date.day}-{end_date.day}, {start_date.year}"
        )

    if start_date.year == end_date.year:
        return (
            f"{start_month} {start_date.day} - "
            f"{end_month} {end_date.day}, {start_date.year}"
        )

    return (
        f"{start_month} {start_date.day}, {start_date.year} - "
        f"{end_month} {end_date.day}, {end_date.year}"
    )


def report_period_label(start_date: date, end_date: date) -> str:
    """Return the full label written to the report sheets."""

    return PERIOD_PREFIX + format_date_range(start_date, end_date)


def apply_report_period(
    workbook: Workbook, start_date: date, end_date: date
) -> list[str]:
    """Write the period label to every report sheet and return their names.

    An ``A5`` cell that holds unrelated content is left untouched so a template
    deviation is reported by validation instead of being overwritten.
    """

    label = report_period_label(start_date, end_date)
    written: list[str] = []
    for sheet_name in REPORT_SHEETS:
        if sheet_name not in workbook.sheetnames:
            continue
        cell = workbook[sheet_name][REPORT_PERIOD_CELL]
        existing = cell.value
        if existing not in (None, "") and not (
            isinstance(existing, str) and existing.startswith(PERIOD_PREFIX)
        ):
            continue
        cell.value = label
        written.append(sheet_name)
    return written
