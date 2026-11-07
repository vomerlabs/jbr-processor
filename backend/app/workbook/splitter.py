"""Build independent included and excluded workbooks."""

from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path

from openpyxl.utils import get_column_letter
from openpyxl.workbook.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet

from app.core.errors import UndatedRecordsError, WorkbookStructureError
from app.schemas.workbook import InputSheetSummary, WorkbookInspection
from app.workbook.external_links import count_external_link_parts, strip_external_links
from app.workbook.formula_rewriter import repair_report_formulas
from app.workbook.io import load_workbook_safe
from app.workbook.row_rebuilder import (
    RowSnapshot,
    clear_values_from,
    index_cells,
    snapshot_row,
    write_row_snapshot,
)
from app.workbook.schema import INPUT_SHEETS
from app.workbook.split_plan import SplitPlan

# Reference snapshots are rounded to two decimals. A half-cent tolerance keeps
# a snapshot such as 23207.93 equal to the total 23207.925.
REFERENCE_TOLERANCE = 0.011


@dataclass
class SheetBuildResult:
    sheet: str
    kind: str
    selected_rows: list[int]
    data_start_row: int
    data_end_row: int
    grand_total_row: int
    helper_row: int
    reference_row: int
    cleared_cells: int
    dynamic_reference_cells: int
    intentional_zero_cells: int
    preserved_static_cells: int


@dataclass
class OutputBuildResult:
    kind: str
    path: Path
    sheets: list[SheetBuildResult] = field(default_factory=list)
    report_formula_rewrites: int = 0
    external_replacements: int = 0
    external_link_parts_removed: int = 0


@dataclass
class SplitBuildResult:
    included: OutputBuildResult
    excluded: OutputBuildResult


def _number(value: object) -> float:
    if isinstance(value, (int, float)):
        return float(value)
    return 0.0


def _validate_no_summary_merges(worksheet: Worksheet, data_start: int) -> None:
    for merged in worksheet.merged_cells.ranges:
        if merged.min_row >= data_start:
            raise WorkbookStructureError(
                f"Sheet '{worksheet.title}' has a merged range inside the "
                "record or summary region and cannot be rebuilt safely."
            )


def _reference_overrides(
    reference_snapshot: RowSnapshot,
    values_worksheet: Worksheet,
    total_row: int,
    new_total_row: int,
) -> tuple[dict[int, object], int, int, int]:
    """Return value overrides for the report-reference row.

    Dynamic snapshots become live references to the new total row. Intentional
    zeros and unmatched static values are preserved.
    """

    overrides: dict[int, object] = {}
    dynamic = 0
    intentional_zero = 0
    preserved = 0

    for cell in reference_snapshot.cells:
        value = cell.value
        if isinstance(value, str) and value.startswith("="):
            continue

        static_value = _number(value)
        total_value = _number(values_worksheet.cell(row=total_row, column=cell.column).value)

        if abs(static_value - total_value) <= REFERENCE_TOLERANCE:
            column_letter = get_column_letter(cell.column)
            overrides[cell.column] = f"={column_letter}{new_total_row}"
            dynamic += 1
        elif static_value == 0 and total_value != 0:
            intentional_zero += 1
        else:
            preserved += 1

    return overrides, dynamic, intentional_zero, preserved


def rebuild_input_sheet(
    workbook: Workbook,
    values_workbook: Workbook,
    summary: InputSheetSummary,
    selected_rows: list[int],
    *,
    kind: str,
) -> SheetBuildResult:
    worksheet = workbook[summary.name]
    values_worksheet = values_workbook[summary.name]

    _validate_no_summary_merges(worksheet, summary.data_start_row)

    cells_by_row = index_cells(worksheet)
    data_start = summary.data_start_row

    selected_snapshots = [
        snapshot_row(worksheet, row, cells_by_row.get(row, []))
        for row in selected_rows
    ]
    total_snapshot = snapshot_row(
        worksheet, summary.grand_total_row, cells_by_row.get(summary.grand_total_row, [])
    )
    helper_snapshot = snapshot_row(
        worksheet, summary.helper_row, cells_by_row.get(summary.helper_row, [])
    )
    reference_snapshot = snapshot_row(
        worksheet, summary.reference_row, cells_by_row.get(summary.reference_row, [])
    )

    new_last = data_start + len(selected_snapshots) - 1
    new_total = new_last + 1
    new_helper = new_last + 2
    new_reference = new_last + 3

    reference_overrides, dynamic, intentional_zero, preserved = _reference_overrides(
        reference_snapshot,
        values_worksheet,
        summary.grand_total_row,
        new_total,
    )

    cleared_cells = clear_values_from(worksheet, cells_by_row, data_start)

    row_map = {
        summary.data_end_row: new_last,
        summary.grand_total_row: new_total,
        summary.helper_row: new_helper,
        summary.reference_row: new_reference,
    }

    for offset, snapshot in enumerate(selected_snapshots):
        target_row = data_start + offset
        write_row_snapshot(
            worksheet,
            snapshot,
            target_row,
            translate_from=snapshot.row,
        )

    total_overrides: dict[int, object] = {}
    if new_last < data_start:
        # No records selected: column sums become zero rather than an invalid
        # reversed range such as L4:L3.
        for cell in total_snapshot.cells:
            if isinstance(cell.value, str) and cell.value.startswith("=SUM("):
                total_overrides[cell.column] = 0

    write_row_snapshot(
        worksheet,
        total_snapshot,
        new_total,
        row_map=row_map,
        value_overrides=total_overrides,
    )
    write_row_snapshot(worksheet, helper_snapshot, new_helper, row_map=row_map)

    write_row_snapshot(
        worksheet,
        reference_snapshot,
        new_reference,
        row_map=row_map,
        value_overrides=reference_overrides,
    )

    last_column = get_column_letter(worksheet.max_column)
    worksheet.auto_filter.ref = f"A1:{last_column}{new_reference}"
    worksheet.freeze_panes = "L4"

    return SheetBuildResult(
        sheet=summary.name,
        kind=kind,
        selected_rows=selected_rows,
        data_start_row=data_start,
        data_end_row=new_last,
        grand_total_row=new_total,
        helper_row=new_helper,
        reference_row=new_reference,
        cleared_cells=cleared_cells,
        dynamic_reference_cells=dynamic,
        intentional_zero_cells=intentional_zero,
        preserved_static_cells=preserved,
    )


def _build_output(
    source_path: Path,
    values_workbook: Workbook,
    inspection: WorkbookInspection,
    plan: SplitPlan,
    output_path: Path,
    *,
    kind: str,
    rows_attribute: str,
) -> OutputBuildResult:
    workbook = load_workbook_safe(source_path, data_only=False)
    try:
        summaries = {summary.name: summary for summary in inspection.input_sheets}
        result = OutputBuildResult(kind=kind, path=output_path)

        for sheet_name in INPUT_SHEETS:
            sheet_plan = plan.sheet(sheet_name)
            selected_rows = getattr(sheet_plan, rows_attribute)
            result.sheets.append(
                rebuild_input_sheet(
                    workbook,
                    values_workbook,
                    summaries[sheet_name],
                    selected_rows,
                    kind=kind,
                )
            )

        old_to_new_rows = {
            sheet.sheet: {
                summaries[sheet.sheet].reference_row: sheet.reference_row,
            }
            for sheet in result.sheets
        }
        reference_rows = {
            sheet.sheet: sheet.reference_row for sheet in result.sheets
        }
        (
            result.report_formula_rewrites,
            result.external_replacements,
        ) = repair_report_formulas(workbook, old_to_new_rows, reference_rows)

        try:
            workbook.calculation.fullCalcOnLoad = True
        except AttributeError:
            pass

        workbook.save(output_path)
        result.external_link_parts_removed = strip_external_links(output_path)
        if count_external_link_parts(output_path) != 0:
            raise WorkbookStructureError(
                "External workbook links could not be removed from the output."
            )
        return result
    finally:
        workbook.close()


def build_split_workbooks(
    source_path: Path,
    inspection: WorkbookInspection,
    plan: SplitPlan,
    output_dir: Path,
) -> SplitBuildResult:
    """Create the included and excluded workbooks from two independent copies."""

    if plan.requires_review:
        raise UndatedRecordsError(
            "Undated or invalid records require an explicit disposition before "
            "processing."
        )

    output_dir.mkdir(parents=True, exist_ok=True)
    values_workbook = load_workbook_safe(source_path, data_only=True)
    try:
        included = _build_output(
            source_path,
            values_workbook,
            inspection,
            plan,
            output_dir / "included.xlsx",
            kind="included",
            rows_attribute="included_rows",
        )
        excluded = _build_output(
            source_path,
            values_workbook,
            inspection,
            plan,
            output_dir / "excluded.xlsx",
            kind="excluded",
            rows_attribute="excluded_rows",
        )
    finally:
        values_workbook.close()

    return SplitBuildResult(included=included, excluded=excluded)
