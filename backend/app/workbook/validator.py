"""Output validation gates."""

from __future__ import annotations

import hashlib
import re
import zipfile
from datetime import date, datetime
from pathlib import Path

from openpyxl.workbook.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet

from app.core.security import REQUIRED_PARTS, sha256_file
from app.schemas.validation import (
    ValidationCheck,
    ValidationCheckStatus,
    ValidationReport,
    ValidationStatus,
)
from app.schemas.workbook import WorkbookInspection
from app.workbook.formula_inventory import cell_row, extract_references
from app.workbook.formula_rewriter import (
    find_external_formulas,
    find_stale_report_references,
)
from app.workbook.icd10 import parse_codes
from app.workbook.io import load_workbook_safe
from app.workbook.report_period import report_period_label
from app.workbook.row_rebuilder import index_cells
from app.workbook.schema import (
    DATE_COLUMN,
    DATE_HEADER,
    EXPECTED_SHEETS,
    GRAND_TOTAL_LABEL,
    ICD10_COLUMN,
    ICD10_HEADER,
    ICD10_HEADER_LABELS,
    INPUT_SHEETS,
    NO_COLUMN,
    REPORT_PERIOD_CELL,
    REPORT_SHEETS,
    normalize_label,
)
from app.workbook.sources import SourceWorkbook
from app.workbook.split_plan import SplitPlan, row_has_record
from app.workbook.splitter import OutputBuildResult, SheetBuildResult
from app.workbook.total_ranges import is_grand_total_row_subtotal

SUM_RANGE_RE = re.compile(
    r"=SUM\(\s*([A-Za-z]+)(\d+)\s*:\s*([A-Za-z]+)(\d+)\s*\)", re.IGNORECASE
)
SUM_TOTAL_RE = re.compile(
    r"^=SUM\(\s*([A-Za-z]+)(\d+)\s*:\s*([A-Za-z]+)(\d+)\s*\)$", re.IGNORECASE
)
ERROR_VALUES = {"#REF!", "#VALUE!", "#NAME?", "#DIV/0!", "#N/A", "#NUM!", "#NULL!"}
NUMERIC_TOLERANCE = 0.1


def _check(
    name: str,
    passed: bool,
    message: str,
    *,
    critical: bool = True,
    details: dict | None = None,
) -> ValidationCheck:
    if passed:
        status = ValidationCheckStatus.PASS
    elif critical:
        status = ValidationCheckStatus.FAIL
    else:
        status = ValidationCheckStatus.WARNING
    return ValidationCheck(name=name, status=status, message=message, details=details)


def _normalise(value: object) -> str:
    if isinstance(value, bool):
        return f"b{int(value)}"
    if isinstance(value, (int, float)):
        # openpyxl can round-trip floats with tiny representation differences.
        return f"n{float(value):.6f}"
    if isinstance(value, datetime):
        return f"d{value.isoformat()}"
    if isinstance(value, date):
        return f"d{value.isoformat()}"
    if isinstance(value, str):
        return f"s{value}"
    return f"o{value!r}"


def _fingerprint(worksheet: Worksheet, row: int, cells_by_row: dict) -> str:
    parts: list[str] = []
    for cell in cells_by_row.get(row, []):
        if cell.column == NO_COLUMN:
            continue
        value = cell.value
        if isinstance(value, str) and value.startswith("="):
            continue
        if value is None:
            continue
        parts.append(f"{cell.column}:{_normalise(value)}")
    return hashlib.sha256("\x1f".join(parts).encode("utf-8")).hexdigest()


def _source_unchanged(source_path: Path, expected_checksum: str) -> ValidationCheck:
    actual = sha256_file(source_path)
    return _check(
        "source_unchanged",
        actual == expected_checksum,
        "The original upload is unchanged."
        if actual == expected_checksum
        else "The original upload changed during processing.",
    )


def _package_integrity(paths: list[Path]) -> ValidationCheck:
    problems: list[str] = []
    for path in paths:
        if not path.exists():
            problems.append(f"{path.name}: missing")
            continue
        if not zipfile.is_zipfile(path):
            problems.append(f"{path.name}: not a ZIP package")
            continue
        try:
            with zipfile.ZipFile(path) as archive:
                names = set(archive.namelist())
                if not REQUIRED_PARTS.issubset(names):
                    problems.append(f"{path.name}: required parts missing")
                if any(name.startswith("xl/externalLinks/") for name in names):
                    problems.append(f"{path.name}: external-link parts remain")
        except zipfile.BadZipFile:
            problems.append(f"{path.name}: unreadable package")
    return _check(
        "package_integrity",
        not problems,
        "Both output packages are structurally valid."
        if not problems
        else "Output package validation failed.",
        details={"problems": problems[:10]} if problems else None,
    )


def _sheet_structure(workbooks: list[Workbook]) -> ValidationCheck:
    problems: list[str] = []
    for workbook in workbooks:
        if workbook.sheetnames != EXPECTED_SHEETS:
            problems.append("Worksheet order or names differ from the template.")
            break
    return _check(
        "sheet_structure",
        not problems,
        "All nine worksheets are present in the original order."
        if not problems
        else "Worksheet structure differs from the template.",
        details={"problems": problems} if problems else None,
    )


def _input_structure(
    workbook: Workbook,
    inspection: WorkbookInspection,
    build_sheets: list[SheetBuildResult],
) -> ValidationCheck:
    problems: list[str] = []
    summaries = {summary.name: summary for summary in inspection.input_sheets}
    builds = {build.sheet: build for build in build_sheets}
    icd_labels = {normalize_label(label) for label in ICD10_HEADER_LABELS}

    for sheet_name in INPUT_SHEETS:
        summary = summaries[sheet_name]
        build = builds[sheet_name]
        worksheet = workbook[sheet_name]

        header = worksheet.cell(row=summary.header_row, column=DATE_COLUMN).value
        if not (
            isinstance(header, str)
            and normalize_label(header) == normalize_label(DATE_HEADER)
        ):
            problems.append(f"{sheet_name}: date header missing")

        if summary.icd10_available:
            icd_header_row = summary.icd10_header_row or summary.header_row
            icd_header = worksheet.cell(
                row=icd_header_row, column=ICD10_COLUMN
            ).value
            if not (
                isinstance(icd_header, str)
                and normalize_label(icd_header) in icd_labels
            ):
                problems.append(f"{sheet_name}: {ICD10_HEADER} header missing")

        expected_end = 4 + len(build.selected_rows) - 1
        if build.data_end_row != expected_end:
            problems.append(f"{sheet_name}: record boundary mismatch")
        if build.grand_total_row != build.data_end_row + 1:
            problems.append(f"{sheet_name}: grand total row mismatch")
        if build.helper_row != build.data_end_row + 2:
            problems.append(f"{sheet_name}: helper row mismatch")
        if build.reference_row != build.data_end_row + 3:
            problems.append(f"{sheet_name}: reference row mismatch")

        label = None
        for column in range(1, 15):
            value = worksheet.cell(row=build.grand_total_row, column=column).value
            if isinstance(value, str) and normalize_label(value) == normalize_label(
                GRAND_TOTAL_LABEL
            ):
                label = value
                break
        if label is None:
            problems.append(f"{sheet_name}: grand total label missing")

    return _check(
        "input_structure",
        not problems,
        "The filtered workbook input regions and summary blocks are correct."
        if not problems
        else "The filtered workbook input structure is invalid.",
        details={"problems": problems[:10]} if problems else None,
    )


def _total_formulas(
    workbook: Workbook,
    build_sheets: list[SheetBuildResult],
) -> ValidationCheck:
    problems: list[str] = []
    checked = 0
    row_subtotals = 0

    for build in build_sheets:
        worksheet = workbook[build.sheet]
        if build.data_end_row < 4:
            continue
        for column in range(1, worksheet.max_column + 1):
            value = worksheet.cell(
                row=build.grand_total_row, column=column
            ).value
            if not (isinstance(value, str) and value.startswith("=")):
                continue
            match = SUM_RANGE_RE.search(value)
            if not match:
                continue
            start_col, start_row, end_col, end_row = match.groups()
            start_row_number = int(start_row)
            end_row_number = int(end_row)
            if is_grand_total_row_subtotal(
                start_col,
                start_row_number,
                end_col,
                end_row_number,
                build.grand_total_row,
            ):
                row_subtotals += 1
                continue
            checked += 1
            if (
                start_col.upper() != end_col.upper()
                or start_row_number != build.data_start_row
                or end_row_number != build.data_end_row
            ):
                problems.append(f"{build.sheet}: total formula range mismatch")
                break

    details: dict[str, object] = {
        "checked": checked,
        "row_subtotals": row_subtotals,
    }
    if problems:
        details["problems"] = problems[:10]

    return _check(
        "total_formulas",
        not problems,
        "The filtered workbook total formulas use the new record boundary."
        if not problems
        else "The filtered workbook total formulas are invalid.",
        details=details,
    )


def _reference_rows(
    workbook: Workbook,
    inspection: WorkbookInspection,
    build_sheets: list[SheetBuildResult],
) -> ValidationCheck:
    problems: list[str] = []
    summaries = {summary.name: summary for summary in inspection.input_sheets}
    reference_summaries = {summary.sheet: summary for summary in inspection.reference_rows}

    for build in build_sheets:
        worksheet = workbook[build.sheet]
        total = build.grand_total_row
        reference = build.reference_row

        if worksheet[f"L{reference}"].value != f"=L{total}":
            problems.append(f"{build.sheet}: report reference is not linked to the total")
        if worksheet[f"AE{reference}"].value != f"=AE{total}":
            problems.append(f"{build.sheet}: dynamic reference cell is not linked")

        reference_summary = reference_summaries.get(build.sheet)
        if reference_summary is not None:
            for coordinate in reference_summary.intentional_zero_cells:
                match = re.match(r"^([A-Za-z]+)\d+$", coordinate)
                if match is None:
                    continue
                column = match.group(1)
                if worksheet[f"{column}{reference}"].value != 0:
                    problems.append(
                        f"{build.sheet}: intentional zero {column} changed"
                    )

        for column in range(1, worksheet.max_column + 1):
            value = worksheet.cell(row=reference, column=column).value
            if not (isinstance(value, str) and value.startswith("=")):
                continue
            for ref in extract_references(value):
                if ref.sheet not in (None, build.sheet):
                    continue
                if cell_row(ref.start) > reference:
                    problems.append(
                        f"{build.sheet}: reference row points below the new summary"
                    )
                    break

        old_reference = summaries[build.sheet].reference_row
        if old_reference != reference:
            for column in range(1, worksheet.max_column + 1):
                value = worksheet.cell(row=reference, column=column).value
                if isinstance(value, str) and value.startswith("="):
                    if str(old_reference) in value:
                        problems.append(
                            f"{build.sheet}: old reference row still used"
                        )
                        break

    return _check(
        "reference_rows",
        not problems,
        "The filtered workbook report-reference rows are correctly rebuilt."
        if not problems
        else "The filtered workbook report-reference rows are invalid.",
        details={"problems": problems[:10]} if problems else None,
    )


def _report_references(
    workbook: Workbook,
    inspection: WorkbookInspection,
    build_sheets: list[SheetBuildResult],
) -> ValidationCheck:
    summaries = {summary.name: summary for summary in inspection.input_sheets}
    old_to_new = {
        build.sheet: {
            summaries[build.sheet].reference_row: build.reference_row,
            summaries[build.sheet].grand_total_row: build.grand_total_row,
        }
        for build in build_sheets
    }
    stale = find_stale_report_references(workbook, old_to_new)
    external = find_external_formulas(workbook)
    problems = [
        *(f"{sheet}!{cell}" for sheet, cell, _ in stale[:10]),
        *(f"{sheet}!{cell}" for sheet, cell, _ in external[:10]),
    ]
    return _check(
        "report_references",
        not problems,
        "The filtered workbook report formulas use current references."
        if not problems
        else "The filtered workbook report formulas contain stale or external references.",
        details={"problems": problems[:10]} if problems else None,
    )


def _partition(plan: SplitPlan) -> ValidationCheck:
    problems: list[str] = []
    for sheet in plan.sheets:
        original = set(sheet.original_rows)
        included = set(sheet.included_rows)
        not_selected = set(sheet.not_selected_rows)
        code_excluded = set(sheet.code_excluded_rows)
        uncoded = set(sheet.uncoded_rows)
        undated = set(sheet.undated_rows)

        if (
            len(included) != len(sheet.included_rows)
            or len(not_selected) != len(sheet.not_selected_rows)
            or len(code_excluded) != len(sheet.code_excluded_rows)
            or len(uncoded) != len(sheet.uncoded_rows)
            or len(undated) != len(sheet.undated_rows)
        ):
            problems.append(f"{sheet.sheet}: duplicate rows in the filter plan")

        if (
            not included.isdisjoint(not_selected)
            or not included.isdisjoint(code_excluded)
            or not included.isdisjoint(undated)
            or not not_selected.isdisjoint(code_excluded)
            or not not_selected.isdisjoint(undated)
            or not code_excluded.isdisjoint(undated)
            or (included | not_selected | code_excluded | undated) != original
        ):
            problems.append(f"{sheet.sheet}: records were lost or duplicated")

        if not uncoded <= code_excluded:
            problems.append(f"{sheet.sheet}: uncoded records are not code-excluded")

    return _check(
        "record_partition",
        not problems,
        "Every record is included, outside the date range, excluded by ICD-10, "
        "or omitted as undated exactly once."
        if not problems
        else "Record partitioning failed.",
        details={"problems": problems[:10]} if problems else None,
    )


def _record_reconciliation(
    source: Workbook,
    output: Workbook,
    build_sheets: list[SheetBuildResult],
) -> ValidationCheck:
    problems: list[str] = []
    compared = 0
    source_indices = {sheet: index_cells(source[sheet]) for sheet in INPUT_SHEETS}
    output_indices = {sheet: index_cells(output[sheet]) for sheet in INPUT_SHEETS}
    source_fingerprints: dict[tuple[str, int], str] = {}

    def fingerprint(sheet: str, row: int) -> str:
        key = (sheet, row)
        if key not in source_fingerprints:
            source_fingerprints[key] = _fingerprint(
                source[sheet], row, source_indices[sheet]
            )
        return source_fingerprints[key]

    builds = {build.sheet: build for build in build_sheets}
    for sheet_name in INPUT_SHEETS:
        build = builds[sheet_name]
        selected = build.selected_rows
        output_rows = list(range(build.data_start_row, build.data_end_row + 1))
        if len(output_rows) != len(selected):
            problems.append(f"{sheet_name}: record count mismatch")
            continue
        for offset, (source_row, output_row) in enumerate(
            zip(selected, output_rows, strict=True)
        ):
            output_fingerprint = _fingerprint(
                output[sheet_name], output_row, output_indices[sheet_name]
            )
            if output_fingerprint != fingerprint(sheet_name, source_row):
                problems.append(f"{sheet_name}: record mismatch at position {offset}")
                break
            compared += 1

    return _check(
        "record_reconciliation",
        not problems,
        f"All {compared} records match the source by fingerprint and order."
        if not problems
        else "Record fingerprint reconciliation failed.",
        details={
            "compared": compared,
            "problems": problems[:10],
        }
        if problems
        else {"compared": compared},
    )


def _code_filter_consistency(
    output: Workbook,
    plan: SplitPlan,
    build_sheets: list[SheetBuildResult],
) -> ValidationCheck:
    if not plan.code_filter_active:
        return _check(
            "code_filter_consistency",
            True,
            "No ICD-10 code filter was applied.",
        )

    selected_by_sheet = plan.selected_codes_by_sheet
    problems: list[str] = []
    checked = 0
    filtered_sheets: list[str] = []
    for build in build_sheets:
        selected = set(selected_by_sheet.get(build.sheet, ()))
        if not selected:
            continue
        filtered_sheets.append(build.sheet)
        worksheet = output[build.sheet]
        for row in range(build.data_start_row, build.data_end_row + 1):
            codes = set(
                parse_codes(
                    worksheet.cell(row=row, column=ICD10_COLUMN).value
                )
            )
            checked += 1
            if not codes & selected:
                problems.append(
                    f"{build.sheet}: included record does not match the "
                    "sheet's ICD-10 selection"
                )
                break

    return _check(
        "code_filter_consistency",
        not problems,
        f"All {checked} included records on filtered sheets match their "
        "per-sheet ICD-10 selections."
        if not problems
        else "Included records do not match the per-sheet ICD-10 selections.",
        details={
            "checked": checked,
            "filtered_sheets": filtered_sheets,
            "problems": problems[:10],
        }
        if problems
        else {
            "checked": checked,
            "filtered_sheets": filtered_sheets,
        },
    )


def _collect_value_requirements(
    output: Workbook,
    build_sheets: list[SheetBuildResult],
) -> tuple[dict[str, list[tuple[str, bool]]], dict[str, list[int]]]:
    """Collect report coordinates and total columns before closing the output.

    This lets the value-only workbook be loaded after the formula workbook is
    closed, keeping only one full copy of the output alive at a time.
    """

    report_cells: dict[str, list[tuple[str, bool]]] = {}
    for sheet_name in REPORT_SHEETS:
        cells: list[tuple[str, bool]] = []
        for cell in output[sheet_name]._cells.values():
            is_formula = isinstance(cell.value, str) and cell.value.startswith("=")
            cells.append((cell.coordinate, is_formula))
        report_cells[sheet_name] = cells

    total_columns: dict[str, list[int]] = {}
    for build in build_sheets:
        worksheet = output[build.sheet]
        columns: list[int] = []
        for column in range(1, worksheet.max_column + 1):
            formula = worksheet.cell(
                row=build.grand_total_row, column=column
            ).value
            if not isinstance(formula, str):
                continue
            match = SUM_TOTAL_RE.fullmatch(formula)
            if not match:
                continue
            start_col, start_row, end_col, end_row = match.groups()
            if (
                start_col.upper() == end_col.upper()
                and int(start_row) == build.data_start_row
                and int(end_row) == build.data_end_row
            ):
                columns.append(column)
        total_columns[build.sheet] = columns

    return report_cells, total_columns


def _formula_errors(
    report_cells: dict[str, list[tuple[str, bool]]],
    values: Workbook,
) -> tuple[ValidationCheck, ValidationCheck]:
    report_errors: list[str] = []
    input_errors: list[str] = []
    missing_cached = 0

    for sheet_name, cells in report_cells.items():
        value_worksheet = values[sheet_name]
        for coordinate, is_formula in cells:
            value = value_worksheet[coordinate].value
            if isinstance(value, str) and value.startswith("#"):
                report_errors.append(f"{sheet_name}!{coordinate}")
            if is_formula and value is None:
                missing_cached += 1

    for sheet_name in INPUT_SHEETS:
        for cell in values[sheet_name]._cells.values():
            if isinstance(cell.value, str) and cell.value.startswith("#"):
                input_errors.append(f"{sheet_name}!{cell.coordinate}")

    report_check = _check(
        "report_formula_errors",
        not report_errors and missing_cached == 0,
        "The five report sheets contain no formula errors and all results are cached."
        if not report_errors and missing_cached == 0
        else "Report formula errors or missing cached values were detected.",
        details={
            "error_cells": report_errors[:10],
            "missing_cached": missing_cached,
        }
        if report_errors or missing_cached
        else None,
    )
    input_check = _check(
        "input_formula_errors",
        not input_errors,
        "Input sheets contain no formula errors."
        if not input_errors
        else "Input sheet formula errors were detected.",
        critical=False,
        details={"error_cells": input_errors[:10]} if input_errors else None,
    )
    return report_check, input_check


def _included_totals(
    total_columns: dict[str, list[int]],
    output_values: Workbook,
    build_sheets: list[SheetBuildResult],
    tolerance: float,
) -> ValidationCheck:
    problems: list[str] = []
    checked = 0
    max_difference = 0.0

    for build in build_sheets:
        values = output_values[build.sheet]
        for column in total_columns.get(build.sheet, []):
            total_value = values.cell(
                row=build.grand_total_row, column=column
            ).value
            if not isinstance(total_value, (int, float)):
                problems.append(f"{build.sheet}: non-numeric total column")
                continue
            column_sum = 0.0
            for row in range(build.data_start_row, build.data_end_row + 1):
                value = values.cell(row=row, column=column).value
                if isinstance(value, (int, float)):
                    column_sum += float(value)
            difference = abs(column_sum - float(total_value))
            max_difference = max(max_difference, difference)
            checked += 1
            if difference > tolerance:
                problems.append(f"{build.sheet}: total mismatch")

    return _check(
        "included_totals",
        not problems,
        f"All {checked} checked input totals match the included records within {tolerance}."
        if not problems
        else "Included input totals do not match the included records.",
        details={
            "checked": checked,
            "max_difference": round(max_difference, 6),
            "tolerance": tolerance,
            "problems": problems[:10],
        }
        if problems
        else {
            "checked": checked,
            "max_difference": round(max_difference, 6),
            "tolerance": tolerance,
        },
    )


def _full_range_identity(
    source_values: Workbook,
    output_values: Workbook,
    tolerance: float,
) -> ValidationCheck:
    problems: list[str] = []
    compared = 0
    max_difference = 0.0

    for sheet_name in REPORT_SHEETS:
        for row in source_values[sheet_name].iter_rows():
            for cell in row:
                original = cell.value
                if not isinstance(original, (int, float)) or isinstance(original, bool):
                    continue
                output = output_values[sheet_name][cell.coordinate].value
                if not isinstance(output, (int, float)) or isinstance(output, bool):
                    problems.append(f"{sheet_name}!{cell.coordinate}: non-numeric result")
                    continue
                difference = abs(float(original) - float(output))
                max_difference = max(max_difference, difference)
                compared += 1
                if difference > tolerance:
                    problems.append(f"{sheet_name}!{cell.coordinate}: value mismatch")

    return _check(
        "full_range_identity",
        not problems,
        f"All {compared} report values match the source for the full date range within {tolerance}."
        if not problems
        else "Full-range report values do not match the source.",
        details={
            "compared": compared,
            "max_difference": round(max_difference, 6),
            "tolerance": tolerance,
            "problems": problems[:10],
        }
        if problems
        else {
            "compared": compared,
            "max_difference": round(max_difference, 6),
            "tolerance": tolerance,
        },
    )


def _uploaded_sources_unchanged(sources: list[SourceWorkbook]) -> ValidationCheck:
    problems = [
        f"source {source.position}: checksum changed"
        for source in sources
        if sha256_file(source.path) != source.checksum
    ]
    return _check(
        "uploaded_sources_unchanged",
        not problems,
        "All uploaded source workbooks are unchanged."
        if not problems
        else "An uploaded source workbook changed during processing.",
        details={"problems": problems[:10]} if problems else None,
    )


def _merge_integrity(
    sources: list[SourceWorkbook],
    combined: Workbook,
    inspection: WorkbookInspection,
    expected_fingerprints: dict[str, list[str]] | None = None,
) -> ValidationCheck:
    problems: list[str] = []
    compared = 0
    combined_summaries = {summary.name: summary for summary in inspection.input_sheets}
    combined_indices = {
        sheet: index_cells(combined[sheet]) for sheet in INPUT_SHEETS
    }
    actual_by_sheet = {
        sheet: [
            _fingerprint(
                combined[sheet],
                row,
                combined_indices[sheet],
            )
            for row in range(
                combined_summaries[sheet].data_start_row,
                combined_summaries[sheet].data_end_row + 1,
            )
            if row_has_record(combined[sheet], row)
        ]
        for sheet in INPUT_SHEETS
    }

    if expected_fingerprints is not None:
        expected_by_sheet = expected_fingerprints
    else:
        expected_by_sheet = {sheet: [] for sheet in INPUT_SHEETS}
        for source in sources:
            if source.inspection is None:
                problems.append(f"source {source.position}: missing inspection")
                continue
            source_summaries = {
                summary.name
                for summary in source.inspection.input_sheets
            }
            workbook = load_workbook_safe(source.path, data_only=False)
            try:
                for sheet_name in INPUT_SHEETS:
                    if sheet_name not in source_summaries:
                        problems.append(
                            f"source {source.position}: missing sheet"
                        )
                        continue
                    summary = next(
                        item
                        for item in source.inspection.input_sheets
                        if item.name == sheet_name
                    )
                    indices = index_cells(workbook[sheet_name])
                    for row in range(
                        summary.data_start_row, summary.data_end_row + 1
                    ):
                        if not row_has_record(workbook[sheet_name], row):
                            continue
                        expected_by_sheet[sheet_name].append(
                            _fingerprint(
                                workbook[sheet_name], row, indices
                            )
                        )
            finally:
                workbook.close()

    for sheet_name in INPUT_SHEETS:
        actual = actual_by_sheet[sheet_name]
        expected = expected_by_sheet.get(sheet_name, [])
        compared += len(actual)
        if len(actual) != len(expected):
            problems.append(f"{sheet_name}: combined record count mismatch")
        elif actual != expected:
            problems.append(f"{sheet_name}: combined record order mismatch")

    return _check(
        "merge_integrity",
        not problems,
        f"All {compared} combined records match the uploaded sources in order."
        if not problems
        else "Combined records do not match the uploaded sources.",
        details={"compared": compared, "problems": problems[:10]}
        if problems
        else {"compared": compared},
    )

def _report_layout(
    source: Workbook,
    output: Workbook,
) -> tuple[ValidationCheck, ValidationCheck, ValidationCheck]:
    print_problems: list[str] = []
    merge_problems: list[str] = []
    dimension_problems: list[str] = []

    for sheet_name in REPORT_SHEETS:
        original = source[sheet_name]
        filtered = output[sheet_name]

        original_setup = (
            original.print_area,
            original.page_setup.orientation,
            original.page_setup.paperSize,
            original.page_setup.fitToWidth,
            original.page_setup.fitToHeight,
            original.page_setup.scale,
            original.print_title_rows,
            original.print_title_cols,
        )
        output_setup = (
            filtered.print_area,
            filtered.page_setup.orientation,
            filtered.page_setup.paperSize,
            filtered.page_setup.fitToWidth,
            filtered.page_setup.fitToHeight,
            filtered.page_setup.scale,
            filtered.print_title_rows,
            filtered.print_title_cols,
        )
        if original_setup != output_setup:
            print_problems.append(f"{sheet_name}: print settings differ")

        if {str(r) for r in original.merged_cells.ranges} != {
            str(r) for r in filtered.merged_cells.ranges
        }:
            merge_problems.append(f"{sheet_name}: merged ranges differ")

        original_columns = {
            key: (dimension.width, dimension.hidden)
            for key, dimension in original.column_dimensions.items()
        }
        output_columns = {
            key: (dimension.width, dimension.hidden)
            for key, dimension in filtered.column_dimensions.items()
        }
        original_rows = {
            key: (dimension.height, dimension.hidden)
            for key, dimension in original.row_dimensions.items()
        }
        output_rows = {
            key: (dimension.height, dimension.hidden)
            for key, dimension in filtered.row_dimensions.items()
        }
        if original_columns != output_columns or original_rows != output_rows:
            dimension_problems.append(
                f"{sheet_name}: column or row dimensions differ"
            )

    print_check = _check(
        "report_print_layout",
        not print_problems,
        "Report print areas and page setup are preserved."
        if not print_problems
        else "Report print settings changed.",
        details={"problems": print_problems[:10]} if print_problems else None,
    )
    merge_check = _check(
        "report_merge_layout",
        not merge_problems,
        "Report merged-cell layout is preserved."
        if not merge_problems
        else "Report merged-cell layout changed.",
        critical=False,
        details={"problems": merge_problems[:10]} if merge_problems else None,
    )
    dimension_check = _check(
        "report_dimension_layout",
        not dimension_problems,
        "Report column widths and row heights are preserved."
        if not dimension_problems
        else "Report column or row dimensions changed.",
        critical=False,
        details={"problems": dimension_problems[:10]}
        if dimension_problems
        else None,
    )
    return print_check, merge_check, dimension_check


def _report_period(output: Workbook, plan: SplitPlan) -> ValidationCheck:
    expected = report_period_label(plan.start_date, plan.end_date)
    problems = [
        sheet_name
        for sheet_name in REPORT_SHEETS
        if sheet_name not in output.sheetnames
        or output[sheet_name][REPORT_PERIOD_CELL].value != expected
    ]
    period_check = _check(
        "report_period_label",
        not problems,
        "Report period labels match the processed date range."
        if not problems
        else "Report period labels are missing or do not match the processed "
        "date range.",
        critical=False,
        details={"sheets": problems[:10]} if problems else None,
    )
    return period_check


def validate_outputs(
    source_path: Path,
    inspection: WorkbookInspection,
    plan: SplitPlan,
    build: OutputBuildResult,
    source_checksum_before: str,
    *,
    sources: list[SourceWorkbook] | None = None,
    merge_fingerprints: dict[str, list[str]] | None = None,
    numeric_tolerance: float = NUMERIC_TOLERANCE,
) -> ValidationReport:
    """Validate the filtered workbook and return a privacy-safe report."""

    checks: list[ValidationCheck] = [
        _source_unchanged(source_path, source_checksum_before),
        _package_integrity([build.path]),
    ]
    if sources and len(sources) > 1:
        checks.append(_uploaded_sources_unchanged(sources))

    # Loads are deliberately sequenced. Holding formula and data-only copies
    # of both the source and output at the same time can use several gigabytes
    # on large workbooks; each phase keeps at most two full workbooks alive.
    source = load_workbook_safe(source_path, data_only=False)
    output = load_workbook_safe(build.path, data_only=False)

    try:
        checks.append(_sheet_structure([output]))
        checks.append(_input_structure(output, inspection, build.sheets))
        checks.append(_total_formulas(output, build.sheets))
        checks.append(_reference_rows(output, inspection, build.sheets))
        checks.append(_report_references(output, inspection, build.sheets))
        checks.append(_partition(plan))
        checks.append(
            _record_reconciliation(source, output, build.sheets)
        )
        checks.append(
            _code_filter_consistency(output, plan, build.sheets)
        )
        if sources and len(sources) > 1:
            checks.append(
                _merge_integrity(
                    sources,
                    source,
                    inspection,
                    expected_fingerprints=merge_fingerprints,
                )
            )

        print_check, merge_check, dimension_check = _report_layout(
            source, output
        )
        checks.append(print_check)
        checks.append(merge_check)
        checks.append(dimension_check)
        checks.append(_report_period(output, plan))
        report_cells, total_columns = _collect_value_requirements(
            output, build.sheets
        )
    finally:
        source.close()
        output.close()

    output_values = load_workbook_safe(build.path, data_only=True)
    try:
        report_error_check, input_error_check = _formula_errors(
            report_cells, output_values
        )
        checks.append(report_error_check)
        checks.append(input_error_check)
        checks.append(
            _included_totals(
                total_columns,
                output_values,
                build.sheets,
                numeric_tolerance,
            )
        )
        if (
            plan.included_total == plan.original_total
            and plan.not_selected_total == 0
            and plan.code_excluded_total == 0
        ):
            source_values = load_workbook_safe(
                source_path, data_only=True, read_only=True
            )
            try:
                checks.append(
                    _full_range_identity(
                        source_values, output_values, numeric_tolerance
                    )
                )
            finally:
                source_values.close()
    finally:
        output_values.close()

    failed = sum(1 for check in checks if check.status == ValidationCheckStatus.FAIL)
    warnings = sum(
        1 for check in checks if check.status == ValidationCheckStatus.WARNING
    )
    if failed:
        status = ValidationStatus.FAIL
    elif warnings:
        status = ValidationStatus.WARNING
    else:
        status = ValidationStatus.PASS

    return ValidationReport(
        status=status,
        checks=checks,
        summary={
            "checks": len(checks),
            "failed": failed,
            "warnings": warnings,
        },
    )
