"""Integration tests for the row-rebuild and filter engine."""

from __future__ import annotations

from datetime import date
from pathlib import Path

import pytest

from app.core.security import sha256_file
from app.workbook.external_links import count_external_link_parts
from app.workbook.icd10 import parse_codes
from app.workbook.io import load_workbook_safe
from app.workbook.report_period import report_period_label
from app.workbook.row_rebuilder import translate_row_formula
from app.workbook.schema import EXPECTED_SHEETS, REPORT_PERIOD_CELL, REPORT_SHEETS
from app.workbook.split_plan import build_split_plan
from app.workbook.splitter import build_filtered_workbook

pytestmark = [pytest.mark.integration, pytest.mark.slow]


def test_build_filtered_workbook_one_day(
    reference_workbook_path: Path,
    reference_inspection,
    tmp_path: Path,
) -> None:
    source_workbook = load_workbook_safe(reference_workbook_path, data_only=False)
    try:
        plan = build_split_plan(
            source_workbook,
            reference_inspection,
            start_date=date(2026, 9, 1),
            end_date=date(2026, 9, 1),
        )
    finally:
        source_workbook.close()

    checksum_before = sha256_file(reference_workbook_path)
    result = build_filtered_workbook(
        reference_workbook_path,
        reference_inspection,
        plan,
        tmp_path / "outputs",
    )
    assert sha256_file(reference_workbook_path) == checksum_before
    assert result.path.exists()
    assert not (tmp_path / "outputs" / "excluded.xlsx").exists()

    source_workbook = load_workbook_safe(reference_workbook_path, data_only=False)
    try:
        plan_sheets = {sheet.sheet: sheet for sheet in plan.sheets}
        summaries = {summary.name: summary for summary in reference_inspection.input_sheets}

        workbook = load_workbook_safe(result.path, data_only=False)
        try:
            assert workbook.sheetnames == EXPECTED_SHEETS

            expected_period = report_period_label(
                date(2026, 9, 1), date(2026, 9, 1)
            )
            assert expected_period == "FOR THE PERIOD OF SEPTEMBER 1, 2026"
            for sheet_name in REPORT_SHEETS:
                report_sheet = workbook[sheet_name]
                period_cell = report_sheet[REPORT_PERIOD_CELL]
                assert period_cell.value == expected_period
                assert "A5:G5" in {
                    str(cell_range)
                    for cell_range in report_sheet.merged_cells.ranges
                }
                assert period_cell.font.b is True
                assert period_cell.alignment.horizontal == "center"

            for build in result.sheets:
                worksheet = workbook[build.sheet]
                source_worksheet = source_workbook[build.sheet]
                summary = summaries[build.sheet]
                sheet_plan = plan_sheets[build.sheet]
                selected_rows = sheet_plan.included_rows

                assert build.selected_rows == selected_rows
                assert build.data_end_row == 4 + len(selected_rows) - 1
                assert build.grand_total_row == build.data_end_row + 1
                assert build.helper_row == build.data_end_row + 2
                assert build.reference_row == build.data_end_row + 3
                assert worksheet.max_row == build.reference_row
                assert all(
                    row <= build.reference_row for row, _column in worksheet._cells
                )

                if selected_rows:
                    assert (
                        worksheet[f"L{build.grand_total_row}"].value
                        == f"=SUM(L4:L{build.data_end_row})"
                    )
                    assert (
                        worksheet[f"L{build.reference_row}"].value
                        == f"=L{build.grand_total_row}"
                    )

                if build.sheet == "REGULAR '21":
                    reference_row = build.reference_row
                    total_row = build.grand_total_row
                    assert (
                        worksheet[f"AE{reference_row}"].value
                        == f"=AE{total_row}"
                    )
                    for column in ("FY", "GJ", "GK", "GL", "GM"):
                        assert worksheet[f"{column}{reference_row}"].value == 0

                for offset, source_row in enumerate(selected_rows):
                    target_row = 4 + offset
                    assert (
                        worksheet[f"A{target_row}"].value
                        == source_worksheet[f"A{source_row}"].value
                    )
                    assert (
                        worksheet[f"B{target_row}"].value
                        == source_worksheet[f"B{source_row}"].value
                    )

                if selected_rows:
                    source_row = selected_rows[0]
                    source_formula = source_worksheet[f"AD{source_row}"].value
                    if isinstance(source_formula, str) and source_formula.startswith("="):
                        assert worksheet["AD4"].value == translate_row_formula(
                            source_formula, source_row, 4
                        )

                assert (
                    worksheet[f"L{build.grand_total_row}"].number_format
                    == source_worksheet[f"L{summary.grand_total_row}"].number_format
                )

                below = build.reference_row + 1
                assert worksheet[f"A{below}"].value is None
                assert worksheet[f"L{below}"].value is None

            reference_by_sheet = {
                sheet.sheet: sheet.reference_row for sheet in result.sheets
            }
            regular_ref = reference_by_sheet["REGULAR '21"]
            pos_ref = reference_by_sheet["POS '21"]
            assert (
                workbook["PHIC SUM"]["C10"].value
                == f"='REGULAR ''21'!L{regular_ref}"
            )
            assert (
                workbook["NBB SUM"]["D15"].value
                == f"='POS ''21'!GC{pos_ref}"
            )
            assert workbook["CONSO SUM"]["C80"].value == "='NBB SUM'!C91"

            for worksheet in workbook.worksheets:
                for cell in worksheet._cells.values():
                    value = cell.value
                    if isinstance(value, str) and value.startswith("="):
                        assert "[" not in value

            assert count_external_link_parts(result.path) == 0
        finally:
            workbook.close()
    finally:
        source_workbook.close()


def test_build_filtered_workbook_with_icd10_code_filter(
    reference_workbook_path: Path,
    reference_inspection,
    tmp_path: Path,
) -> None:
    source_workbook = load_workbook_safe(reference_workbook_path, data_only=False)
    try:
        plan = build_split_plan(
            source_workbook,
            reference_inspection,
            start_date=date(2026, 9, 1),
            end_date=date(2026, 9, 30),
            selected_codes_by_sheet={
                name: ["A09.9"]
                for name in (
                    "REGULAR '21",
                    "POS '21",
                    "NHTS'21",
                    "LIFETIME '21",
                )
            },
        )
    finally:
        source_workbook.close()

    assert plan.included_total == 100
    result = build_filtered_workbook(
        reference_workbook_path,
        reference_inspection,
        plan,
        tmp_path / "outputs",
    )

    output = load_workbook_safe(result.path, data_only=False)
    try:
        for build in result.sheets:
            sheet_plan = plan.sheet(build.sheet)
            assert build.selected_rows == sheet_plan.included_rows
            worksheet = output[build.sheet]
            for offset in range(len(build.selected_rows)):
                output_row = build.data_start_row + offset
                codes = set(
                    parse_codes(
                        worksheet.cell(row=output_row, column=3).value
                    )
                )
                assert "A09.9" in codes
    finally:
        output.close()
