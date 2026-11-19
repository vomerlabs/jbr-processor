"""Detect grand-total SUM ranges that do not cover the data block.

The inspectors use this module so the full and streaming paths report exactly
the same cells, ranges, and wording. Only the structural ``SUM(...)``
expression and cell addresses are returned; record values are never echoed.

A ``SUM`` on the grand-total row is not always a column total. The supported
monthly variants also contain row subtotals that sum across other grand-total
cells, such as ``=SUM(AE406:AN406)``. Those are accepted and preserved; only
same-column totals are checked against the data boundary.
"""

from __future__ import annotations

import re
from collections.abc import Iterable

from openpyxl.utils import get_column_letter

from app.schemas.workbook import TotalRangeMismatch

SUM_RANGE_RE = re.compile(
    r"=SUM\(\s*([A-Za-z]+)(\d+)\s*:\s*([A-Za-z]+)(\d+)\s*\)", re.IGNORECASE
)
MAX_REPORTED_MISMATCHES = 10
TOTAL_RANGE_FIX_HEADING = "How to fix:"
TOTAL_RANGE_FIX_STEPS = (
    "Open the source workbook and go to each listed GRAND TOTAL cell.",
    "Edit only the range inside SUM(...) so it starts at the first data row "
    "and ends at the last record row or the row directly above GRAND TOTAL.",
    "Keep any +0.01/-0.01 adjustment on the formula.",
    "Upload the corrected workbook(s) again.",
)


def total_range_fix_lines() -> list[str]:
    """Return the bulleted correction steps shared by both error paths."""

    return [
        TOTAL_RANGE_FIX_HEADING,
        *(f"• {step}" for step in TOTAL_RANGE_FIX_STEPS),
    ]


def _accepted_end_rows(total_row: int, expected_end: int) -> list[int]:
    ends = [expected_end]
    if total_row - 1 != expected_end:
        ends.append(total_row - 1)
    return ends


def _expected_range(column: str, expected_start: int, ends: list[int]) -> str:
    return " or ".join(f"{column}{expected_start}:{column}{end}" for end in ends)


def is_grand_total_row_subtotal(
    start_col: str,
    start_row: int,
    end_col: str,
    end_row: int,
    grand_total_row: int,
) -> bool:
    """True for a row subtotal across cells on the grand-total row itself."""

    return (
        start_col.upper() != end_col.upper()
        and start_row == grand_total_row
        and end_row == grand_total_row
    )


def _mismatch_reasons(
    *,
    start_col: str,
    end_col: str,
    start_row: int,
    end_row: int,
    expected_start: int,
    accepted_ends: list[int],
) -> list[str]:
    reasons: list[str] = []
    if start_col != end_col:
        reasons.append(
            f"spans columns {start_col}:{end_col} instead of one column"
        )
    if start_row != expected_start:
        reasons.append(
            f"starts at row {start_row} instead of row {expected_start}"
        )
    if end_row not in accepted_ends:
        if len(accepted_ends) == 1:
            target = f"row {accepted_ends[0]}"
        else:
            target = (
                f"row {accepted_ends[0]} or row {accepted_ends[1]}"
            )
        reasons.append(f"ends at row {end_row} instead of {target}")
    return reasons


def find_total_range_mismatches(
    cells: Iterable[tuple[int, object]],
    *,
    total_row: int,
    expected_start: int,
    expected_end: int,
) -> list[TotalRangeMismatch]:
    """Return one detail per grand-total ``SUM`` range that is out of bounds."""

    accepted_ends = _accepted_end_rows(total_row, expected_end)
    accepted_end_set = set(accepted_ends)
    details: list[TotalRangeMismatch] = []

    for column, value in sorted(cells, key=lambda item: item[0]):
        if not (isinstance(value, str) and value.startswith("=")):
            continue
        match = SUM_RANGE_RE.search(value)
        if match is None:
            continue

        start_col, start_row_text, end_col, end_row_text = match.groups()
        start_col = start_col.upper()
        end_col = end_col.upper()
        start_row = int(start_row_text)
        end_row = int(end_row_text)

        if is_grand_total_row_subtotal(
            start_col, start_row, end_col, end_row, total_row
        ):
            continue

        if (
            start_col == end_col
            and start_row == expected_start
            and end_row in accepted_end_set
        ):
            continue

        column_letter = get_column_letter(column)
        details.append(
            TotalRangeMismatch(
                cell=f"{column_letter}{total_row}",
                formula=f"=SUM({start_col}{start_row}:{end_col}{end_row})",
                expected=_expected_range(
                    column_letter, expected_start, accepted_ends
                ),
                reason="; ".join(
                    _mismatch_reasons(
                        start_col=start_col,
                        end_col=end_col,
                        start_row=start_row,
                        end_row=end_row,
                        expected_start=expected_start,
                        accepted_ends=accepted_ends,
                    )
                ),
            )
        )
    return details


def describe_total_range_mismatches(
    sheet_name: str,
    details: list[TotalRangeMismatch],
    *,
    data_start_row: int,
    data_end_row: int,
    grand_total_row: int,
) -> list[str]:
    """Format a summary line and one bullet per mismatched total cell."""

    count = len(details)
    noun = "formula" if count == 1 else "formulas"
    verb = "does" if count == 1 else "do"
    if data_start_row == data_end_row:
        scope = f"row {data_start_row}"
    else:
        scope = f"rows {data_start_row}-{data_end_row}"

    lines = [
        f'Sheet "{sheet_name}" has {count} total {noun} that {verb} not match '
        f"its data (detected data {scope}; "
        f"GRAND TOTAL row {grand_total_row}).",
        "Errors:",
    ]
    reported = details[:MAX_REPORTED_MISMATCHES]
    for detail in reported:
        lines.append(
            f"• {detail.cell}: {detail.formula} {detail.reason}; "
            f"expected range {detail.expected}."
        )
    remaining = count - len(reported)
    if remaining:
        lines.append(f"• ... and {remaining} more mismatched total cells.")
    return lines
