"""Unit tests for grand-total range mismatch diagnostics."""

from __future__ import annotations

from app.schemas.workbook import TotalRangeMismatch
from app.workbook.total_ranges import (
    MAX_REPORTED_MISMATCHES,
    describe_total_range_mismatches,
    find_total_range_mismatches,
    is_grand_total_row_subtotal,
    total_range_fix_lines,
)


def _find(cells, *, total_row: int, expected_start: int = 4, expected_end: int):
    return find_total_range_mismatches(
        cells,
        total_row=total_row,
        expected_start=expected_start,
        expected_end=expected_end,
    )


def test_accepts_compact_and_padded_end_rows() -> None:
    assert _find([(12, "=SUM(L4:L10)")], total_row=11, expected_end=10) == []
    assert _find([(12, "=SUM(L4:L11)")], total_row=12, expected_end=10) == []


def test_reports_wrong_end_row() -> None:
    details = _find([(12, "=SUM(L4:L5)")], total_row=12, expected_end=10)

    assert len(details) == 1
    detail = details[0]
    assert detail.cell == "L12"
    assert detail.formula == "=SUM(L4:L5)"
    assert detail.expected == "L4:L10 or L4:L11"
    assert detail.reason == "ends at row 5 instead of row 10 or row 11"


def test_reports_cross_column_range() -> None:
    details = _find([(13, "=SUM(L4:M11)")], total_row=12, expected_end=10)

    assert len(details) == 1
    detail = details[0]
    assert detail.cell == "M12"
    assert detail.formula == "=SUM(L4:M11)"
    assert detail.expected == "M4:M10 or M4:M11"
    assert detail.reason == "spans columns L:M instead of one column"


def test_reports_wrong_start_row() -> None:
    details = _find([(12, "=SUM(L5:L11)")], total_row=12, expected_end=10)

    assert len(details) == 1
    assert details[0].reason == "starts at row 5 instead of row 4"
    assert details[0].expected == "L4:L10 or L4:L11"


def test_combines_reasons_for_multiple_problems() -> None:
    details = _find([(12, "=SUM(L5:M5)")], total_row=12, expected_end=10)

    assert len(details) == 1
    detail = details[0]
    assert detail.reason == (
        "spans columns L:M instead of one column; "
        "starts at row 5 instead of row 4; "
        "ends at row 5 instead of row 10 or row 11"
    )


def test_accepts_grand_total_row_subtotal() -> None:
    assert (
        _find(
            [(41, "=SUM(AE406:AN406)")],
            total_row=406,
            expected_end=323,
        )
        == []
    )


def test_rejects_row_subtotal_on_another_row() -> None:
    details = _find(
        [(41, "=SUM(AE405:AN405)")],
        total_row=406,
        expected_end=323,
    )

    assert len(details) == 1
    assert details[0].cell == "AO406"
    assert "spans columns AE:AN" in details[0].reason
    assert "starts at row 405" in details[0].reason


def test_rejects_multi_row_cross_column_range() -> None:
    details = _find(
        [(41, "=SUM(AE4:AN405)")],
        total_row=406,
        expected_end=323,
    )

    assert len(details) == 1
    assert "spans columns AE:AN" in details[0].reason


def test_vertical_mismatch_still_reported_alongside_row_subtotal() -> None:
    details = _find(
        [
            (12, "=SUM(L4:L5)"),
            (41, "=SUM(AE406:AN406)"),
        ],
        total_row=406,
        expected_end=323,
    )

    assert [detail.cell for detail in details] == ["L406"]


def test_grand_total_row_subtotal_helper() -> None:
    assert is_grand_total_row_subtotal("AE", 406, "AN", 406, 406)
    assert not is_grand_total_row_subtotal("AE", 405, "AN", 405, 406)
    assert not is_grand_total_row_subtotal("L", 4, "L", 323, 406)


def test_ignores_non_sum_formulas() -> None:
    cells = [
        (12, 10),
        (13, "=L4"),
        (14, "=SUM(L4:L10)+0.01"),
    ]

    assert _find(cells, total_row=11, expected_end=10) == []


def test_expected_range_is_not_duplicated_when_ends_match() -> None:
    details = _find([(12, "=SUM(L4:L5)")], total_row=11, expected_end=10)

    assert len(details) == 1
    assert details[0].expected == "L4:L10"


def test_details_are_ordered_by_column() -> None:
    cells = [
        (14, "=SUM(N4:N5)"),
        (12, "=SUM(L4:L5)"),
        (13, "=SUM(M4:M11)"),
    ]

    details = _find(cells, total_row=12, expected_end=10)

    assert [detail.cell for detail in details] == ["L12", "N12"]


def _details(count: int) -> list[TotalRangeMismatch]:
    return [
        TotalRangeMismatch(
            cell=f"L{11 + index}",
            formula="=SUM(L4:L5)",
            expected="L4:L10",
            reason="ends at row 5 instead of row 10",
        )
        for index in range(count)
    ]


def test_describe_caps_reported_cells() -> None:
    lines = describe_total_range_mismatches(
        "REGULAR '21",
        _details(MAX_REPORTED_MISMATCHES + 2),
        data_start_row=4,
        data_end_row=10,
        grand_total_row=11,
    )

    assert lines[0] == (
        'Sheet "REGULAR \'21" has 12 total formulas that do not match its data '
        "(detected data rows 4-10; GRAND TOTAL row 11)."
    )
    assert lines[1] == "Errors:"
    assert len(lines) == 2 + MAX_REPORTED_MISMATCHES + 1
    assert lines[-1] == "• ... and 2 more mismatched total cells."
    assert all(line.startswith("• ") for line in lines[2:])


def test_describe_uses_singular_and_plural() -> None:
    singular = describe_total_range_mismatches(
        "REGULAR '21",
        _details(1),
        data_start_row=4,
        data_end_row=10,
        grand_total_row=11,
    )
    plural = describe_total_range_mismatches(
        "REGULAR '21",
        _details(2),
        data_start_row=4,
        data_end_row=10,
        grand_total_row=11,
    )

    assert "1 total formula that does not match" in singular[0]
    assert "2 total formulas that do not match" in plural[0]


def test_fix_steps_are_bulleted() -> None:
    lines = total_range_fix_lines()

    assert lines[0] == "How to fix:"
    assert all(line.startswith("• ") for line in lines[1:])
    text = "\n".join(lines)
    assert "Edit only the range inside SUM(...)" in text
    assert "+0.01/-0.01" in text
    assert "GRAND TOTAL" in text
