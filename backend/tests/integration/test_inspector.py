"""Integration tests against the real reference workbook."""

from __future__ import annotations

from datetime import date
from pathlib import Path

import pytest

from app.core.security import sha256_file
from app.workbook.inspector import inspect_workbook
from app.workbook.schema import EXPECTED_SHEETS

pytestmark = [pytest.mark.integration, pytest.mark.slow]


def test_inspection_matches_verified_baseline(reference_workbook_path: Path) -> None:
    checksum_before = sha256_file(reference_workbook_path)

    result = inspect_workbook(reference_workbook_path)

    assert sha256_file(reference_workbook_path) == checksum_before
    assert result.sheet_order_ok is True
    assert result.actual_sheets == EXPECTED_SHEETS

    summaries = {summary.name: summary for summary in result.input_sheets}
    assert set(summaries) == {
        "REGULAR '21",
        "POS '21",
        "NHTS'21",
        "LIFETIME '21",
    }

    expected = {
        "REGULAR '21": (235, 22, 238, 239, 240, 241),
        "POS '21": (626, 22, 629, 630, 631, 632),
        "NHTS'21": (150, 22, 153, 154, 155, 156),
        "LIFETIME '21": (177, 21, 180, 181, 182, 183),
    }
    for name, (
        records,
        unique_dates,
        data_end,
        total_row,
        helper_row,
        reference_row,
    ) in expected.items():
        summary = summaries[name]
        assert summary.records == records
        assert summary.unique_dates == unique_dates
        assert summary.data_end_row == data_end
        assert summary.grand_total_row == total_row
        assert summary.helper_row == helper_row
        assert summary.reference_row == reference_row
        assert summary.undated == 0
        assert summary.invalid_dates == 0
        assert summary.total_range_mismatches == 0
        assert summary.earliest_date == date(2026, 9, 1)
        assert summary.latest_date == date(2026, 9, 30)

    inventory = result.formula_inventory
    assert inventory.total == 121_800
    assert inventory.input_sheets == 120_604
    assert inventory.report_sheets == 1_196
    assert inventory.external_formula_cells == 13
    assert inventory.external_link_count == 2

    categories = [item.category for item in result.external_references]
    assert categories.count("nbb_external") == 12
    assert categories.count("conso_external") == 1

    references = {summary.sheet: summary for summary in result.reference_rows}
    assert references["REGULAR '21"].referenced_cells == 123
    assert references["REGULAR '21"].formula_cells == 23
    assert (
        len(references["REGULAR '21"].dynamic_static_cells)
        == references["REGULAR '21"].dynamic_cells
        - references["REGULAR '21"].formula_cells
    )
    assert "AE241" in references["REGULAR '21"].dynamic_static_cells
    assert references["REGULAR '21"].intentional_zero_cells == [
        "FY241",
        "GJ241",
        "GK241",
        "GL241",
        "GM241",
    ]
    assert references["REGULAR '21"].static_other_cells == []

    assert references["POS '21"].referenced_cells == 149
    assert references["POS '21"].formula_cells == 40
    assert references["POS '21"].intentional_zero_cells == []
    assert references["POS '21"].static_other_cells == []

    assert references["NHTS'21"].referenced_cells == 150
    assert references["NHTS'21"].formula_cells == 49
    assert references["NHTS'21"].intentional_zero_cells == []
    assert references["NHTS'21"].static_other_cells == []

    assert references["LIFETIME '21"].referenced_cells == 148
    assert references["LIFETIME '21"].formula_cells == 40
    assert references["LIFETIME '21"].intentional_zero_cells == []
    assert references["LIFETIME '21"].static_other_cells == []

    icd10 = result.icd10
    assert icd10.available is True
    assert icd10.distinct_codes == 156
    assert icd10.coded_records == 1_188
    assert icd10.uncoded_records == 0
    counts = {item.code: item.records for item in icd10.codes}
    assert counts["J18.92"] == 131
    assert counts["A09.9"] == 100
    assert counts["99460"] == 124
    expected_icd = {
        "REGULAR '21": 65,
        "POS '21": 111,
        "NHTS'21": 60,
        "LIFETIME '21": 65,
    }
    for name, distinct in expected_icd.items():
        assert summaries[name].icd10_available is True
        assert summaries[name].icd10_reason is None
        assert summaries[name].icd10_distinct_codes == distinct
        assert len(summaries[name].icd10_codes) == distinct
        assert summaries[name].icd10_coded == summaries[name].records
        assert summaries[name].icd10_uncoded == 0

    per_sheet_counts = {
        name: {item.code: item.records for item in summaries[name].icd10_codes}
        for name in expected_icd
    }
    assert per_sheet_counts["REGULAR '21"]["A09.9"] == 23
    assert per_sheet_counts["POS '21"]["A09.9"] == 59
    assert per_sheet_counts["NHTS'21"]["A09.9"] == 13
    assert per_sheet_counts["LIFETIME '21"]["A09.9"] == 5
    assert per_sheet_counts["REGULAR '21"]["J18.92"] == 28
    assert per_sheet_counts["POS '21"]["J18.92"] == 69
    assert per_sheet_counts["REGULAR '21"]["99460"] == 33
    assert per_sheet_counts["POS '21"]["99460"] == 77
    assert "99460" not in per_sheet_counts["LIFETIME '21"]
