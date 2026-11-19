"""Read-only workbook inspection."""

from __future__ import annotations

import re
import zipfile
from pathlib import Path

from openpyxl.worksheet.worksheet import Worksheet

from app.core.errors import WorkbookStructureError
from app.schemas.workbook import (
    ExternalReference,
    FormulaInventorySummary,
    InputSheetSummary,
    ReferenceRowSummary,
    SheetCheck,
    WorkbookInspection,
)
from app.workbook.date_parser import InvalidDateError, parse_date_detailed
from app.workbook.formula_inventory import (
    cell_column,
    cell_row,
    scan_workbook,
)
from app.workbook.icd10 import (
    SheetCodeStats,
    build_icd10_summary,
    extract_sheet_codes,
    sorted_code_counts,
)
from app.workbook.io import load_workbook_safe
from app.workbook.schema import (
    DATE_COLUMN,
    DATE_HEADER,
    EXPECTED_SHEETS,
    GRAND_TOTAL_LABEL,
    INPUT_SHEETS,
    SHEET_ROLES,
    normalize_label,
)
from app.workbook.total_ranges import (
    describe_total_range_mismatches,
    find_total_range_mismatches,
    total_range_fix_lines,
)

EXTERNAL_LINK_PART_RE = re.compile(r"^xl/externalLinks/externalLink\d+\.xml$")


def _load(path: Path, *, data_only: bool):
    return load_workbook_safe(path, data_only=data_only)


def _find_header_row(worksheet: Worksheet) -> int:
    for row in range(1, min(worksheet.max_row, 15) + 1):
        value = worksheet.cell(row=row, column=DATE_COLUMN).value
        if isinstance(value, str) and normalize_label(value) == normalize_label(DATE_HEADER):
            return row
    raise WorkbookStructureError(
        f"Sheet '{worksheet.title}' is missing the {DATE_HEADER} header."
    )


def _find_first_data_row(worksheet: Worksheet, header_row: int) -> int:
    for row in range(header_row + 1, worksheet.max_row + 1):
        if worksheet.cell(row=row, column=1).value not in (None, "") or worksheet.cell(
            row=row, column=DATE_COLUMN
        ).value not in (None, ""):
            return row
    raise WorkbookStructureError(f"Sheet '{worksheet.title}' contains no data rows.")


def _find_grand_total_row(worksheet: Worksheet, start_row: int) -> int:
    target = normalize_label(GRAND_TOTAL_LABEL)
    for row in range(start_row, worksheet.max_row + 1):
        for column in range(1, 15):
            value = worksheet.cell(row=row, column=column).value
            if isinstance(value, str) and normalize_label(value) == target:
                return row
    raise WorkbookStructureError(
        f"Sheet '{worksheet.title}' is missing the {GRAND_TOTAL_LABEL} row."
    )


def _row_has_record(worksheet: Worksheet, row: int) -> bool:
    return worksheet.cell(row=row, column=1).value not in (None, "") or worksheet.cell(
        row=row, column=DATE_COLUMN
    ).value not in (None, "")


def _template_last_column(worksheet: Worksheet, data_start_row: int) -> int:
    last_column = 0
    # ``Worksheet.max_column`` scans the sparse cell store on every access.
    # Read it once instead of once per row.
    max_column = worksheet.max_column
    for row in range(1, data_start_row + 1):
        for column in range(1, max_column + 1):
            if worksheet.cell(row=row, column=column).value not in (None, ""):
                last_column = max(last_column, column)
    return last_column


def _count_unexpected_column_values(
    worksheet: Worksheet,
    data_start_row: int,
    data_end_row: int,
    template_last_column: int,
) -> tuple[int, list[str]]:
    count = 0
    coordinates: list[str] = []
    # Reading ``max_column`` inside the row loop is quadratic: openpyxl
    # recomputes it by scanning every materialized cell each time.
    max_column = worksheet.max_column
    for row in range(data_start_row, data_end_row + 1):
        for column in range(template_last_column + 1, max_column + 1):
            if worksheet.cell(row=row, column=column).value not in (None, ""):
                count += 1
                if len(coordinates) < 10:
                    coordinates.append(worksheet.cell(row=row, column=column).coordinate)
    return count, coordinates


def _number(value: object) -> float:
    if isinstance(value, (int, float)):
        return float(value)
    return 0.0


def _classify_reference_row(
    worksheet: Worksheet,
    values_worksheet: Worksheet,
    sheet_name: str,
    reference_row: int,
    total_row: int,
    referenced_cells: set[str],
) -> ReferenceRowSummary:
    ref_cells = sorted(
        (cell for cell in referenced_cells if cell_row(cell) == reference_row),
        key=lambda cell: (cell_row(cell), cell_column(cell)),
    )

    formula_cells = 0
    dynamic_cells = 0
    dynamic_static_cells: list[str] = []
    intentional_zero: list[str] = []
    static_other: list[str] = []

    for cell in ref_cells:
        value = worksheet[cell].value
        if isinstance(value, str) and value.startswith("="):
            formula_cells += 1
            dynamic_cells += 1
            continue

        column = cell_column(cell)
        static_value = _number(values_worksheet[cell].value)
        total_value = _number(values_worksheet[f"{column}{total_row}"].value)

        # Reference-row snapshots are rounded to two decimals. A half-cent
        # tolerance keeps 23207.93 (snapshot) equal to 23207.925 (total).
        if abs(static_value - total_value) <= 0.011:
            dynamic_cells += 1
            dynamic_static_cells.append(cell)
        elif static_value == 0 and total_value != 0:
            intentional_zero.append(cell)
        else:
            static_other.append(cell)

    return ReferenceRowSummary(
        sheet=sheet_name,
        reference_row=reference_row,
        referenced_cells=len(ref_cells),
        formula_cells=formula_cells,
        dynamic_cells=dynamic_cells,
        referenced_columns=sorted({cell_column(cell) for cell in ref_cells}),
        dynamic_static_cells=dynamic_static_cells,
        intentional_zero_cells=intentional_zero,
        static_other_cells=static_other,
    )


def _external_link_count(path: Path) -> int:
    try:
        with zipfile.ZipFile(path) as archive:
            return sum(1 for name in archive.namelist() if EXTERNAL_LINK_PART_RE.match(name))
    except zipfile.BadZipFile:
        return 0


def _categorize_external(sheet: str) -> str:
    if sheet == "NBB SUM":
        return "nbb_external"
    if sheet == "CONSO SUM":
        return "conso_external"
    return "other_external"


def inspect_workbook(path: Path) -> WorkbookInspection:
    """Inspect a workbook without modifying it."""

    workbook = _load(path, data_only=False)
    values_workbook = _load(path, data_only=True)

    try:
        actual_sheets = list(workbook.sheetnames)
        missing = [name for name in EXPECTED_SHEETS if name not in actual_sheets]
        if missing:
            raise WorkbookStructureError(
                "The workbook is missing expected sheets: " + ", ".join(missing)
            )

        unexpected = [name for name in actual_sheets if name not in EXPECTED_SHEETS]
        sheet_order_ok = actual_sheets == EXPECTED_SHEETS
        warnings_list: list[str] = []
        if unexpected:
            warnings_list.append(
                "Unexpected worksheets detected and will be preserved: "
                + ", ".join(unexpected)
            )
        if not sheet_order_ok:
            warnings_list.append("Worksheet order differs from the supported template.")

        sheet_checks = [
            SheetCheck(
                name=name,
                role=SHEET_ROLES.get(name),
                present=name in actual_sheets,
                position=actual_sheets.index(name) + 1 if name in actual_sheets else None,
            )
            for name in EXPECTED_SHEETS
        ]

        scan = scan_workbook(workbook)

        input_summaries: list[InputSheetSummary] = []
        reference_rows: list[ReferenceRowSummary] = []
        icd_stats_by_sheet: dict[str, SheetCodeStats] = {}

        for sheet_name in INPUT_SHEETS:
            worksheet = workbook[sheet_name]
            values_worksheet = values_workbook[sheet_name]

            header_row = _find_header_row(worksheet)
            data_start = _find_first_data_row(worksheet, header_row)
            grand_total_row = _find_grand_total_row(worksheet, data_start)
            data_end = grand_total_row - 1

            if data_end < data_start:
                raise WorkbookStructureError(
                    f"Sheet '{sheet_name}' has no records before the grand total."
                )

            records = 0
            undated = 0
            invalid = 0
            parsed_dates: list = []
            last_record_row = data_start - 1

            for row in range(data_start, data_end + 1):
                if not _row_has_record(worksheet, row):
                    continue
                records += 1
                last_record_row = row
                raw_date = worksheet.cell(row=row, column=DATE_COLUMN).value
                try:
                    parsed = parse_date_detailed(raw_date)
                except InvalidDateError:
                    invalid += 1
                    continue
                if parsed is None:
                    undated += 1
                else:
                    parsed_dates.append(parsed.value)

            if grand_total_row != last_record_row + 1:
                warnings_list.append(
                    f"Sheet '{sheet_name}' has pre-filled template rows before the "
                    "grand total."
                )

            icd_stats = extract_sheet_codes(
                worksheet,
                data_start_row=data_start,
                data_end_row=last_record_row,
            )
            icd_stats_by_sheet[sheet_name] = icd_stats

            helper_row = grand_total_row + 1
            reference_row = grand_total_row + 2

            if reference_row > worksheet.max_row:
                raise WorkbookStructureError(
                    f"Sheet '{sheet_name}' is missing its report-reference row."
                )

            reference_has_formula = any(
                isinstance(worksheet.cell(row=reference_row, column=column).value, str)
                and worksheet.cell(row=reference_row, column=column).value.startswith("=")
                for column in range(1, worksheet.max_column + 1)
            )
            if not reference_has_formula:
                warnings_list.append(
                    f"Sheet '{sheet_name}' has no formulas in its report-reference row."
                )

            max_column = worksheet.max_column
            total_details = find_total_range_mismatches(
                (
                    (
                        column,
                        worksheet.cell(row=grand_total_row, column=column).value,
                    )
                    for column in range(1, max_column + 1)
                ),
                total_row=grand_total_row,
                expected_start=data_start,
                expected_end=last_record_row,
            )
            if total_details:
                warnings_list.append(
                    "\n\n".join(
                        [
                            "\n".join(
                                describe_total_range_mismatches(
                                    sheet_name,
                                    total_details,
                                    data_start_row=data_start,
                                    data_end_row=last_record_row,
                                    grand_total_row=grand_total_row,
                                )
                            ),
                            "\n".join(total_range_fix_lines()),
                        ]
                    )
                )

            dependencies = scan.report_input_dependencies.get(sheet_name, set())
            off_reference = sorted(
                cell
                for cell in dependencies
                if cell_row(cell) not in (reference_row, grand_total_row)
            )
            if off_reference:
                warnings_list.append(
                    f"Sheet '{sheet_name}' is referenced by reports at unsupported "
                    f"rows: {', '.join(off_reference[:10])}"
                )

            template_last_column = _template_last_column(worksheet, data_start)
            unexpected_count, unexpected_coordinates = _count_unexpected_column_values(
                worksheet,
                data_start,
                last_record_row,
                template_last_column,
            )
            if unexpected_count:
                noun = "value" if unexpected_count == 1 else "values"
                warnings_list.append(
                    f"Sheet '{sheet_name}' has {unexpected_count} {noun} "
                    "outside the template columns: "
                    + ", ".join(unexpected_coordinates)
                )

            reference_summary = _classify_reference_row(
                worksheet,
                values_worksheet,
                sheet_name,
                reference_row,
                grand_total_row,
                dependencies,
            )
            reference_rows.append(reference_summary)
            if reference_summary.static_other_cells:
                warnings_list.append(
                    f"Sheet '{sheet_name}' has reference cells that match neither the "
                    "total row nor an intentional zero: "
                    + ", ".join(reference_summary.static_other_cells[:10])
                )

            input_summaries.append(
                InputSheetSummary(
                    name=sheet_name,
                    header_row=header_row,
                    data_start_row=data_start,
                    data_end_row=last_record_row,
                    grand_total_row=grand_total_row,
                    helper_row=helper_row,
                    reference_row=reference_row,
                    records=records,
                    unique_dates=len(set(parsed_dates)),
                    earliest_date=min(parsed_dates) if parsed_dates else None,
                    latest_date=max(parsed_dates) if parsed_dates else None,
                    undated=undated,
                    invalid_dates=invalid,
                    total_range_mismatches=len(total_details),
                    total_range_mismatch_details=total_details,
                    unexpected_column_values=unexpected_count,
                    icd10_available=icd_stats.available,
                    icd10_header_row=icd_stats.header_row,
                    icd10_coded=icd_stats.coded_records,
                    icd10_uncoded=icd_stats.uncoded_records,
                    icd10_distinct_codes=icd_stats.distinct_codes,
                    icd10_reason=icd_stats.reason,
                    icd10_codes=sorted_code_counts(icd_stats.counts),
                )
            )

        icd10_summary, icd10_warnings = build_icd10_summary(icd_stats_by_sheet)
        warnings_list.extend(icd10_warnings)

        external_references = [
            ExternalReference(
                sheet=item.sheet,
                cell=item.cell,
                formula=item.formula,
                category=_categorize_external(item.sheet),
            )
            for item in scan.external_cells
        ]
        if external_references:
            warnings_list.append(
                f"{len(external_references)} external workbook formula references "
                "require approved internal replacement."
            )

        inventory = FormulaInventorySummary(
            total=scan.total,
            input_sheets=scan.input_sheets,
            report_sheets=scan.report_sheets,
            external_formula_cells=len(scan.external_cells),
            external_link_count=_external_link_count(path),
        )

        return WorkbookInspection(
            sheet_order_ok=sheet_order_ok,
            expected_sheets=list(EXPECTED_SHEETS),
            actual_sheets=actual_sheets,
            sheets=sheet_checks,
            input_sheets=input_summaries,
            formula_inventory=inventory,
            external_references=external_references,
            reference_rows=reference_rows,
            icd10=icd10_summary,
            warnings=warnings_list,
        )
    finally:
        workbook.close()
        values_workbook.close()
