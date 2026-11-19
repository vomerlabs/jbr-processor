"""Read-only streaming workbook inspection.

The full-load inspector in :mod:`app.workbook.inspector` loads two complete
openpyxl workbooks (formula and cached values). For multi-megabyte JBR files
that costs several hundred megabytes and many seconds per upload. This module
performs the same structural checks in forward-only read-only passes, keeping
only one row of cells in memory at a time, and returns a compact record index
for preview and processing.

The public entry point is :func:`inspect_workbook_stream`. It is intentionally
kept byte-for-byte compatible with the full inspector's
:class:`WorkbookInspection` output; characterization tests compare the two on
the reference fixtures.
"""

from __future__ import annotations

import re
import zipfile
from collections import Counter
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

from openpyxl.utils import get_column_letter

from app.core.errors import WorkbookStructureError
from app.schemas.workbook import (
    ExternalReference,
    FormulaInventorySummary,
    InputSheetSummary,
    ReferenceRowSummary,
    SheetCheck,
    TotalRangeMismatch,
    WorkbookInspection,
)
from app.workbook.date_parser import InvalidDateError, parse_date_detailed
from app.workbook.formula_inventory import (
    ExternalFormula,
    FormulaScan,
    cell_column,
    cell_row,
    extract_references,
)
from app.workbook.icd10 import (
    SheetCodeStats,
    build_icd10_summary,
    finalize_sheet_stats,
    parse_codes,
    sorted_code_counts,
)
from app.workbook.io import load_workbook_safe
from app.workbook.records import RecordRef, SheetRecordIndex, WorkbookRecordIndex
from app.workbook.schema import (
    DATE_COLUMN,
    DATE_HEADER,
    EXPECTED_SHEETS,
    GRAND_TOTAL_LABEL,
    ICD10_COLUMN,
    ICD10_HEADER,
    ICD10_HEADER_LABELS,
    INPUT_SHEETS,
    REPORT_SHEETS,
    SHEET_ROLES,
    normalize_label,
)
from app.workbook.total_ranges import (
    describe_total_range_mismatches,
    find_total_range_mismatches,
    total_range_fix_lines,
)

EXTERNAL_LINK_PART_RE = re.compile(r"^xl/externalLinks/externalLink\d+\.xml$")

_DATE_HEADER_NORM = normalize_label(DATE_HEADER)
_GRAND_TOTAL_NORM = normalize_label(GRAND_TOTAL_LABEL)
_ICD_HEADER_NORMS = {normalize_label(label) for label in ICD10_HEADER_LABELS}
_INPUT_NAMES = frozenset(INPUT_SHEETS)


@dataclass
class _InputSheetPass:
    """Transient structural state collected for one input sheet."""

    sheet: str
    header_row: int | None = None
    data_start_row: int | None = None
    grand_total_row: int | None = None
    last_record_row: int | None = None
    icd_header_row: int | None = None
    records: list[RecordRef] = field(default_factory=list)
    parsed_dates: set[date] = field(default_factory=set)
    undated: int = 0
    invalid_dates: int = 0
    coded_records: int = 0
    uncoded_records: int = 0
    icd_invalid_cells: int = 0
    code_counts: Counter[str] = field(default_factory=Counter)
    template_last_column: int = 0
    unexpected_count: int = 0
    unexpected_coordinates: list[str] = field(default_factory=list)
    total_range_mismatches: int = 0
    total_range_mismatch_details: list[TotalRangeMismatch] = field(
        default_factory=list
    )
    reference_row: int | None = None
    reference_cells: dict[int, object] = field(default_factory=dict)
    reference_has_formula: bool = False
    total_cells: dict[int, object] = field(default_factory=dict)


def _number(value: object) -> float:
    if isinstance(value, (int, float)):
        return float(value)
    return 0.0


def _non_empty_values(row) -> dict[int, object]:
    """Return non-empty cell values keyed by zero-based-independent column."""

    values: dict[int, object] = {}
    for cell in row:
        value = cell.value
        if value in (None, ""):
            continue
        values[cell.column] = value
    return values


def _row_has_record(values: dict[int, object]) -> bool:
    return values.get(1) not in (None, "") or values.get(DATE_COLUMN) not in (
        None,
        "",
    )


def _scan_formula_cells(
    sheet_name: str,
    row_number: int,
    values: dict[int, object],
    scan: FormulaScan,
    *,
    is_input: bool,
    is_report: bool,
) -> None:
    """Count formulas and collect report dependencies for one row."""

    input_names = _INPUT_NAMES
    for column, value in values.items():
        if not (isinstance(value, str) and value.startswith("=")):
            continue
        coordinate = f"{get_column_letter(column)}{row_number}"
        scan.total += 1
        if is_input:
            scan.input_sheets += 1
        elif is_report:
            scan.report_sheets += 1

        if "[" in value:
            scan.external_cells.append(
                ExternalFormula(
                    sheet=sheet_name,
                    cell=coordinate,
                    formula=value,
                )
            )

        if is_report:
            for reference in extract_references(value):
                if reference.sheet in input_names:
                    dependencies = scan.report_input_dependencies.setdefault(
                        reference.sheet, set()
                    )
                    dependencies.add(reference.start)
                    if reference.end:
                        dependencies.add(reference.end)


def _stream_input_sheet(worksheet, sheet_name: str, scan: FormulaScan) -> _InputSheetPass:
    """Inspect one input sheet in a single forward pass."""

    state = _InputSheetPass(sheet=sheet_name)
    max_row = worksheet.max_row
    found_grand_total = False

    for row_number, row in enumerate(worksheet.iter_rows(), start=1):
        values = _non_empty_values(row)
        _scan_formula_cells(
            sheet_name, row_number, values, scan, is_input=True, is_report=False
        )

        if state.data_start_row is None and values:
            # Rows 1..data_start (inclusive) define the template column extent.
            state.template_last_column = max(
                state.template_last_column, max(values)
            )

        if state.header_row is None:
            if row_number <= 15:
                header = values.get(DATE_COLUMN)
                if isinstance(header, str) and normalize_label(header) == _DATE_HEADER_NORM:
                    state.header_row = row_number
            elif row_number == 16:
                raise WorkbookStructureError(
                    f"Sheet '{sheet_name}' is missing the {DATE_HEADER} header."
                )

        if state.data_start_row is None:
            if state.header_row is not None and row_number > state.header_row:
                if _row_has_record(values):
                    state.data_start_row = row_number

            # The ICD-10 header is searched only in rows before the first
            # record. Record it on the fly instead of buffering header rows.
            if state.data_start_row is None and state.icd_header_row is None:
                icd_header = values.get(ICD10_COLUMN)
                if (
                    isinstance(icd_header, str)
                    and normalize_label(icd_header) in _ICD_HEADER_NORMS
                ):
                    state.icd_header_row = row_number

        if state.data_start_row is None:
            continue

        if found_grand_total:
            if row_number == state.reference_row:
                state.reference_cells = dict(values)
                state.reference_has_formula = any(
                    isinstance(value, str) and value.startswith("=")
                    for value in values.values()
                )
            continue

        grand_total = None
        for column, value in values.items():
            if column <= 14 and isinstance(value, str) and normalize_label(
                value
            ) == _GRAND_TOTAL_NORM:
                grand_total = row_number
                break
        if grand_total is not None:
            state.grand_total_row = grand_total
            state.total_cells = dict(values)
            state.reference_row = grand_total + 2
            state.total_range_mismatch_details = find_total_range_mismatches(
                state.total_cells.items(),
                total_row=grand_total,
                expected_start=state.data_start_row,
                expected_end=state.last_record_row or state.data_start_row - 1,
            )
            state.total_range_mismatches = len(
                state.total_range_mismatch_details
            )
            if state.reference_row > max_row:
                raise WorkbookStructureError(
                    f"Sheet '{sheet_name}' is missing its report-reference row."
                )
            found_grand_total = True
            continue

        if not _row_has_record(values):
            continue

        state.last_record_row = row_number
        raw_date = values.get(DATE_COLUMN)
        invalid_date = False
        try:
            parsed = parse_date_detailed(raw_date)
        except InvalidDateError:
            parsed = None
            invalid_date = True
            state.invalid_dates += 1
        if parsed is None:
            state.undated += 1
        else:
            state.parsed_dates.add(parsed.value)

        codes = parse_codes(values.get(ICD10_COLUMN))
        if codes:
            state.coded_records += 1
            state.code_counts.update(set(codes))
        else:
            state.uncoded_records += 1
            raw_code = values.get(ICD10_COLUMN)
            if raw_code not in (None, "") and not (
                isinstance(raw_code, str) and not raw_code.strip()
            ):
                state.icd_invalid_cells += 1

        state.records.append(
            RecordRef(
                row=row_number,
                parsed_date=parsed.value if parsed is not None else None,
                invalid_date=invalid_date,
                codes=codes,
            )
        )

        if row_number != state.data_start_row:
            for column, _value in values.items():
                if column <= state.template_last_column:
                    continue
                state.unexpected_count += 1
                if len(state.unexpected_coordinates) < 10:
                    state.unexpected_coordinates.append(
                        f"{get_column_letter(column)}{row_number}"
                    )

    if state.header_row is None:
        raise WorkbookStructureError(
            f"Sheet '{sheet_name}' is missing the {DATE_HEADER} header."
        )
    if state.data_start_row is None:
        raise WorkbookStructureError(
            f"Sheet '{sheet_name}' contains no data rows."
        )
    if state.grand_total_row is None:
        raise WorkbookStructureError(
            f"Sheet '{sheet_name}' is missing the {GRAND_TOTAL_LABEL} row."
        )
    if state.grand_total_row - 1 < state.data_start_row:
        raise WorkbookStructureError(
            f"Sheet '{sheet_name}' has no records before the grand total."
        )
    if state.reference_row is None:
        state.reference_row = state.grand_total_row + 2
    if state.reference_row > max_row:
        raise WorkbookStructureError(
            f"Sheet '{sheet_name}' is missing its report-reference row."
        )
    return state


def _scan_report_sheet(
    worksheet, sheet_name: str, scan: FormulaScan, *, is_report: bool
) -> None:
    for row_number, row in enumerate(worksheet.iter_rows(), start=1):
        values = _non_empty_values(row)
        _scan_formula_cells(
            sheet_name,
            row_number,
            values,
            scan,
            is_input=False,
            is_report=is_report,
        )


def _classify_reference_row(
    sheet_name: str,
    reference_row: int,
    total_row: int,
    referenced_cells: set[str],
    reference_cells: dict[int, object],
    reference_values: dict[str, object],
    total_values: dict[int, object],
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
        column = cell_column(cell)
        formula_value = reference_cells.get(
            _column_index(column)
        )
        if isinstance(formula_value, str) and formula_value.startswith("="):
            formula_cells += 1
            dynamic_cells += 1
            continue

        static_value = _number(reference_values.get(cell))
        total_value = _number(total_values.get(_column_index(column)))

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


def _column_index(column: str) -> int:
    from openpyxl.utils import column_index_from_string

    return column_index_from_string(column)


def _external_link_count(path: Path) -> int:
    try:
        with zipfile.ZipFile(path) as archive:
            return sum(
                1
                for name in archive.namelist()
                if EXTERNAL_LINK_PART_RE.match(name)
            )
    except zipfile.BadZipFile:
        return 0


def _categorize_external(sheet: str) -> str:
    if sheet == "NBB SUM":
        return "nbb_external"
    if sheet == "CONSO SUM":
        return "conso_external"
    return "other_external"


def _cached_rows(
    data_only_workbook,
    sheet_names: list[str],
    row_bounds: dict[str, tuple[int, int]],
) -> dict[str, tuple[dict[int, object], dict[str, object]]]:
    """Collect cached values for the total and reference rows of each sheet."""

    result: dict[str, tuple[dict[int, object], dict[str, object]]] = {}
    for sheet_name in sheet_names:
        total_row, reference_row = row_bounds[sheet_name]
        worksheet = data_only_workbook[sheet_name]
        total_values: dict[int, object] = {}
        reference_values: dict[str, object] = {}
        for row_number, row in enumerate(
            worksheet.iter_rows(min_row=total_row, max_row=reference_row),
            start=total_row,
        ):
            for cell in row:
                value = cell.value
                if value in (None, ""):
                    continue
                if row_number == total_row:
                    total_values[cell.column] = value
                elif row_number == reference_row:
                    reference_values[cell.coordinate] = value
        result[sheet_name] = (total_values, reference_values)
    return result


def inspect_workbook_stream(
    path: Path,
    *,
    reference_rows_override: list[ReferenceRowSummary] | None = None,
    load_cached_values: bool = True,
) -> tuple[WorkbookInspection, WorkbookRecordIndex]:
    """Inspect a workbook with read-only forward passes and return its index."""

    workbook = load_workbook_safe(path, data_only=False, read_only=True)
    try:
        actual_sheets = list(workbook.sheetnames)
        missing = [name for name in EXPECTED_SHEETS if name not in actual_sheets]
        if missing:
            raise WorkbookStructureError(
                "The workbook is missing expected sheets: " + ", ".join(missing)
            )

        unexpected = [
            name for name in actual_sheets if name not in EXPECTED_SHEETS
        ]
        sheet_order_ok = actual_sheets == EXPECTED_SHEETS
        warnings: list[str] = []
        if unexpected:
            warnings.append(
                "Unexpected worksheets detected and will be preserved: "
                + ", ".join(unexpected)
            )
        if not sheet_order_ok:
            warnings.append("Worksheet order differs from the supported template.")

        sheet_checks = [
            SheetCheck(
                name=name,
                role=SHEET_ROLES.get(name),
                present=name in actual_sheets,
                position=actual_sheets.index(name) + 1
                if name in actual_sheets
                else None,
            )
            for name in EXPECTED_SHEETS
        ]

        scan = FormulaScan()
        passes: dict[str, _InputSheetPass] = {}
        index = WorkbookRecordIndex()

        for sheet_name in actual_sheets:
            worksheet = workbook[sheet_name]
            if sheet_name in INPUT_SHEETS:
                state = _stream_input_sheet(worksheet, sheet_name, scan)
                passes[sheet_name] = state
                index.sheets[sheet_name] = SheetRecordIndex(
                    sheet=sheet_name,
                    data_start_row=state.data_start_row or 0,
                    records=state.records,
                )
            else:
                _scan_report_sheet(
                    worksheet,
                    sheet_name,
                    scan,
                    is_report=sheet_name in REPORT_SHEETS,
                )
    finally:
        workbook.close()

    for sheet_name in INPUT_SHEETS:
        if sheet_name not in passes:
            raise WorkbookStructureError(
                f"The workbook is missing expected sheets: {sheet_name}"
            )

    cached: dict[str, tuple[dict[int, object], dict[str, object]]] = {}
    if reference_rows_override is None and load_cached_values:
        row_bounds = {
            sheet_name: (
                passes[sheet_name].grand_total_row,
                passes[sheet_name].reference_row,
            )
            for sheet_name in INPUT_SHEETS
        }
        value_workbook = load_workbook_safe(
            path, data_only=True, read_only=True
        )
        try:
            cached = _cached_rows(value_workbook, list(INPUT_SHEETS), row_bounds)
        finally:
            value_workbook.close()

    reference_by_sheet: dict[str, ReferenceRowSummary] = {}
    if reference_rows_override is not None:
        for summary in reference_rows_override:
            reference_by_sheet[summary.sheet] = summary
    else:
        for sheet_name in INPUT_SHEETS:
            state = passes[sheet_name]
            dependencies = scan.report_input_dependencies.get(sheet_name, set())
            total_values, reference_values = cached.get(sheet_name, ({}, {}))
            reference_by_sheet[sheet_name] = _classify_reference_row(
                sheet_name,
                state.reference_row,
                state.grand_total_row,
                dependencies,
                state.reference_cells,
                reference_values,
                total_values,
            )

    input_summaries: list[InputSheetSummary] = []
    icd_stats_by_sheet: dict[str, SheetCodeStats] = {}

    for sheet_name in INPUT_SHEETS:
        state = passes[sheet_name]
        if state.icd_header_row is None:
            icd_stats = SheetCodeStats(
                available=False,
                header_row=None,
                coded_records=0,
                uncoded_records=0,
                distinct_codes=0,
                reason=(
                    f"The {ICD10_HEADER} header is missing in column C; "
                    "ICD-10 filtering is disabled for this sheet."
                ),
            )
        else:
            icd_stats = finalize_sheet_stats(
                SheetCodeStats(
                    available=True,
                    header_row=state.icd_header_row,
                    coded_records=state.coded_records,
                    uncoded_records=state.uncoded_records,
                    distinct_codes=len(state.code_counts),
                    counts=state.code_counts,
                    invalid_cells=state.icd_invalid_cells,
                )
            )
        icd_stats_by_sheet[sheet_name] = icd_stats

        reference_summary = reference_by_sheet.get(sheet_name)
        if reference_summary is None:
            raise WorkbookStructureError(
                f"The inspection is missing reference-row metadata for sheet "
                f"'{sheet_name}'."
            )
        if state.grand_total_row != (state.last_record_row or 0) + 1:
            warnings.append(
                f"Sheet '{sheet_name}' has pre-filled template rows before the "
                "grand total."
            )
        if not state.reference_has_formula:
            warnings.append(
                f"Sheet '{sheet_name}' has no formulas in its report-reference row."
            )
        if state.total_range_mismatch_details:
            warnings.append(
                "\n\n".join(
                    [
                        "\n".join(
                            describe_total_range_mismatches(
                                sheet_name,
                                state.total_range_mismatch_details,
                                data_start_row=state.data_start_row or 0,
                                data_end_row=state.last_record_row or 0,
                                grand_total_row=state.grand_total_row or 0,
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
            if cell_row(cell) not in (state.reference_row, state.grand_total_row)
        )
        if off_reference:
            warnings.append(
                f"Sheet '{sheet_name}' is referenced by reports at unsupported "
                f"rows: {', '.join(off_reference[:10])}"
            )

        if state.unexpected_count:
            noun = "value" if state.unexpected_count == 1 else "values"
            warnings.append(
                f"Sheet '{sheet_name}' has {state.unexpected_count} {noun} "
                "outside the template columns: "
                + ", ".join(state.unexpected_coordinates)
            )
        if reference_summary.static_other_cells:
            warnings.append(
                f"Sheet '{sheet_name}' has reference cells that match neither the "
                "total row nor an intentional zero: "
                + ", ".join(reference_summary.static_other_cells[:10])
            )

        input_summaries.append(
            InputSheetSummary(
                name=sheet_name,
                header_row=state.header_row or 0,
                data_start_row=state.data_start_row or 0,
                data_end_row=state.last_record_row or 0,
                grand_total_row=state.grand_total_row or 0,
                helper_row=(state.grand_total_row or 0) + 1,
                reference_row=state.reference_row or 0,
                records=len(state.records),
                unique_dates=len(state.parsed_dates),
                earliest_date=min(state.parsed_dates)
                if state.parsed_dates
                else None,
                latest_date=max(state.parsed_dates)
                if state.parsed_dates
                else None,
                undated=state.undated,
                invalid_dates=state.invalid_dates,
                total_range_mismatches=state.total_range_mismatches,
                total_range_mismatch_details=state.total_range_mismatch_details,
                unexpected_column_values=state.unexpected_count,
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
    warnings.extend(icd10_warnings)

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
        warnings.append(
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

    inspection = WorkbookInspection(
        sheet_order_ok=sheet_order_ok,
        expected_sheets=list(EXPECTED_SHEETS),
        actual_sheets=actual_sheets,
        sheets=sheet_checks,
        input_sheets=input_summaries,
        formula_inventory=inventory,
        external_references=external_references,
        reference_rows=[
            reference_by_sheet[sheet_name] for sheet_name in INPUT_SHEETS
        ],
        icd10=icd10_summary,
        warnings=warnings,
    )
    return inspection, index
