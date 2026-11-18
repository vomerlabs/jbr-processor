"""Unit tests for ICD-10 extraction and normalization."""

from __future__ import annotations

from collections import Counter

from openpyxl import Workbook

from app.schemas.workbook import Icd10Summary
from app.workbook import icd10
from app.workbook.icd10 import (
    SheetCodeStats,
    build_icd10_summary,
    extract_sheet_codes,
    finalize_sheet_stats,
    normalize_code,
    normalize_selected_codes,
    parse_codes,
    sorted_code_counts,
)


def test_normalize_code() -> None:
    assert normalize_code("  a09.9 ") == "A09.9"
    assert normalize_code(99460) == "99460"
    assert normalize_code(99460.0) == "99460"
    assert normalize_code("A09.9 J18.92") is None
    assert normalize_code(None) is None
    assert normalize_code("") is None
    assert normalize_code("=A1") is None
    assert normalize_code("#N/A") is None
    assert normalize_code("X" * 65) is None


def test_parse_codes_splits_and_deduplicates() -> None:
    assert parse_codes("A09.9") == ("A09.9",)
    assert parse_codes("  a09.9  ") == ("A09.9",)
    assert parse_codes("59513/ 58600") == ("59513", "58600")
    assert parse_codes("B01.2+J17.1") == ("B01.2", "J17.1")
    assert parse_codes("A09.9, J18.92; I10.1") == ("A09.9", "J18.92", "I10.1")
    assert parse_codes("A09.9 A09.9") == ("A09.9",)
    assert parse_codes("A09.9 / #N/A") == ("A09.9",)
    assert parse_codes("A09.9 /=A1") == ("A09.9",)
    assert parse_codes(None) == ()
    assert parse_codes("") == ()
    assert parse_codes("=A1") == ()
    assert parse_codes("#N/A") == ()
    assert parse_codes("X" * 65) == ()


def test_normalize_selected_codes_flattens_and_deduplicates() -> None:
    assert normalize_selected_codes(
        ["a09.9", "A09.9", "j18.92/ i10.1", "", None]
    ) == ("A09.9", "J18.92", "I10.1")
    assert normalize_selected_codes(None) == ()
    assert normalize_selected_codes("A09.9") == ("A09.9",)


def _worksheet(rows: list[tuple[str, str, object]], header: str | None = "ICD-10 CODE"):
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "REGULAR '21"
    if header is not None:
        worksheet.cell(row=3, column=3).value = header
    for offset, (serial, date, code) in enumerate(rows, start=4):
        worksheet.cell(row=offset, column=1).value = serial
        worksheet.cell(row=offset, column=2).value = date
        worksheet.cell(row=offset, column=3).value = code
    return workbook, worksheet


def test_extract_sheet_codes_counts_records_and_codes() -> None:
    workbook, worksheet = _worksheet(
        [
            ("1", "09/01/26", "A09.9"),
            ("2", "09/01/26", "A09.9/ J18.92"),
            ("3", "09/02/26", None),
            ("4", "09/02/26", "=A1"),
            ("5", "09/03/26", "I10.1"),
        ]
    )
    try:
        stats = extract_sheet_codes(
            worksheet, data_start_row=4, data_end_row=8
        )
    finally:
        workbook.close()

    assert stats.available is True
    assert stats.header_row == 3
    assert stats.coded_records == 3
    assert stats.uncoded_records == 2
    assert stats.invalid_cells == 1
    assert stats.distinct_codes == 3
    assert stats.counts == Counter({"A09.9": 2, "J18.92": 1, "I10.1": 1})


def test_extract_sheet_codes_accepts_header_variant() -> None:
    workbook, worksheet = _worksheet(
        [("1", "09/01/26", "A09.9")], header="ICD 10 CODE"
    )
    try:
        stats = extract_sheet_codes(
            worksheet, data_start_row=4, data_end_row=4
        )
    finally:
        workbook.close()

    assert stats.available is True
    assert stats.header_row == 3


def test_extract_sheet_codes_without_header_is_unavailable() -> None:
    workbook, worksheet = _worksheet(
        [("1", "09/01/26", "A09.9")], header=None
    )
    try:
        stats = extract_sheet_codes(
            worksheet, data_start_row=4, data_end_row=4
        )
    finally:
        workbook.close()

    assert stats.available is False
    assert stats.coded_records == 0
    assert stats.uncoded_records == 0


def test_build_summary_aggregates_and_sorts() -> None:
    stats = {
        "REGULAR '21": SheetCodeStats(
            available=True,
            header_row=3,
            coded_records=2,
            uncoded_records=1,
            distinct_codes=2,
            counts=Counter({"A09.9": 2, "J18.92": 1}),
            invalid_cells=1,
        ),
        "POS '21": SheetCodeStats(
            available=True,
            header_row=3,
            coded_records=1,
            uncoded_records=0,
            distinct_codes=1,
            counts=Counter({"A09.9": 1}),
        ),
        "NHTS'21": SheetCodeStats(
            available=True,
            header_row=3,
            coded_records=0,
            uncoded_records=0,
            distinct_codes=0,
        ),
        "LIFETIME '21": SheetCodeStats(
            available=True,
            header_row=3,
            coded_records=0,
            uncoded_records=0,
            distinct_codes=0,
        ),
    }

    summary, warnings = build_icd10_summary(stats)
    assert summary.available is True
    assert summary.distinct_codes == 2
    assert summary.coded_records == 3
    assert summary.uncoded_records == 1
    assert [(item.code, item.records) for item in summary.codes] == [
        ("A09.9", 3),
        ("J18.92", 1),
    ]
    assert any("formulas, errors, or too long" in warning for warning in warnings)


def test_build_summary_missing_sheet_disables_filtering() -> None:
    summary, warnings = build_icd10_summary(
        {
            "REGULAR '21": SheetCodeStats(
                available=True,
                header_row=3,
                coded_records=1,
                uncoded_records=0,
                distinct_codes=1,
                counts=Counter({"A09.9": 1}),
            )
        }
    )

    assert summary.available is False
    assert summary.codes == []
    assert summary.reason is not None
    assert "unavailable" in summary.reason.lower()
    assert len(warnings) == 3


def test_finalize_sheet_stats_caps_one_sheet(monkeypatch) -> None:
    monkeypatch.setattr(icd10, "MAX_DISTINCT_CODES", 1)
    stats = SheetCodeStats(
        available=True,
        header_row=3,
        coded_records=2,
        uncoded_records=0,
        distinct_codes=2,
        counts=Counter({"A09.9": 1, "J18.92": 1}),
    )

    finalized = finalize_sheet_stats(stats)
    assert finalized.available is False
    assert finalized.counts == Counter()
    assert finalized.distinct_codes == 2
    assert finalized.coded_records == 2
    assert finalized.reason is not None
    assert "1 distinct" in finalized.reason


def test_build_summary_records_per_sheet_unavailable_reason() -> None:
    stats = {
        "REGULAR '21": SheetCodeStats(
            available=True,
            header_row=3,
            coded_records=1,
            uncoded_records=0,
            distinct_codes=1,
            counts=Counter({"A09.9": 1}),
        ),
        "POS '21": SheetCodeStats(
            available=False,
            header_row=None,
            coded_records=0,
            uncoded_records=0,
            distinct_codes=0,
            reason="POS header missing.",
        ),
        "NHTS'21": SheetCodeStats(
            available=True,
            header_row=3,
            coded_records=0,
            uncoded_records=0,
            distinct_codes=0,
        ),
        "LIFETIME '21": SheetCodeStats(
            available=True,
            header_row=3,
            coded_records=0,
            uncoded_records=0,
            distinct_codes=0,
        ),
    }

    summary, warnings = build_icd10_summary(stats)
    assert summary.available is False
    assert summary.codes == []
    assert summary.reason is not None
    assert "POS '21" in summary.reason
    assert any("POS '21" in warning for warning in warnings)


def test_sorted_code_counts_orders_by_frequency_then_code() -> None:
    ordered = sorted_code_counts({"B": 1, "A": 3, "C": 3})
    assert [(item.code, item.records) for item in ordered] == [
        ("A", 3),
        ("C", 3),
        ("B", 1),
    ]


def test_empty_summary_defaults() -> None:
    summary = Icd10Summary()
    assert summary.available is False
    assert summary.codes == []
