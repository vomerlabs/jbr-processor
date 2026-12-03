"""Build the filtered workbook from selected input rows."""

from __future__ import annotations

import logging
from dataclasses import dataclass, field
from pathlib import Path

from openpyxl.utils import get_column_letter
from openpyxl.workbook.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet

from app.core.errors import WorkbookStructureError
from app.core.logging import log_event
from app.schemas.workbook import (
    InputSheetSummary,
    ReferenceRowSummary,
    WorkbookInspection,
)
from app.workbook.external_links import count_external_link_parts, strip_external_links
from app.workbook.formula_inventory import cell_column
from app.workbook.formula_rewriter import repair_report_formulas
from app.workbook.io import load_workbook_safe
from app.workbook.report_period import apply_report_period
from app.workbook.row_rebuilder import (
    RowSnapshot,
    clear_values_from,
    index_cells,
    snapshot_row,
    trim_rows_after,
    write_row_snapshot,
)
from app.workbook.schema import INPUT_SHEETS, NO_COLUMN
from app.workbook.split_plan import SplitPlan

logger = logging.getLogger(__name__)

# Reference snapshots are rounded to two decimals. A half-cent tolerance keeps
# a snapshot such as 23207.93 equal to the total 23207.925.
REFERENCE_TOLERANCE = 0.011


@dataclass
class SheetBuildResult:
    sheet: str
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
    path: Path
    sheets: list[SheetBuildResult] = field(default_factory=list)
    report_formula_rewrites: int = 0
    external_replacements: int = 0
    external_link_parts_removed: int = 0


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


def reference_summary_is_complete(summary: ReferenceRowSummary | None) -> bool:
    """Whether the summary lists every static reference cell that tracks totals."""

    if summary is None:
        return False
    return len(summary.dynamic_static_cells) == max(
        0, summary.dynamic_cells - summary.formula_cells
    )


def _reference_overrides_from_summary(
    reference_snapshot: RowSnapshot,
    reference_summary: ReferenceRowSummary,
    new_total_row: int,
) -> tuple[dict[int, object], int, int, int]:
    """Return reference-row overrides from stored inspection metadata.

    This is equivalent to comparing against cached total values, but needs no
    second data-only workbook load. Columns are used instead of whole
    coordinates so the summary remains valid after rows are renumbered.
    """

    dynamic_columns = {
        cell_column(cell) for cell in reference_summary.dynamic_static_cells
    }
    intentional_zero_columns = {
        cell_column(cell) for cell in reference_summary.intentional_zero_cells
    }

    overrides: dict[int, object] = {}
    dynamic = 0
    intentional_zero = 0
    preserved = 0

    for cell in reference_snapshot.cells:
        value = cell.value
        if isinstance(value, str) and value.startswith("="):
            continue

        column_letter = get_column_letter(cell.column).upper()
        if column_letter in dynamic_columns:
            overrides[cell.column] = f"={column_letter}{new_total_row}"
            dynamic += 1
        elif column_letter in intentional_zero_columns:
            intentional_zero += 1
        else:
            preserved += 1

    return overrides, dynamic, intentional_zero, preserved


@dataclass
class SheetRebuildResult:
    data_end_row: int
    grand_total_row: int
    helper_row: int
    reference_row: int
    cleared_cells: int
    dynamic_reference_cells: int
    intentional_zero_cells: int
    preserved_static_cells: int


def rebuild_sheet_from_snapshots(
    workbook: Workbook,
    values_workbook: Workbook | None,
    summary: InputSheetSummary,
    snapshots: list[RowSnapshot],
    *,
    reference_summary: ReferenceRowSummary | None = None,
    renumber_no: bool = False,
) -> SheetRebuildResult:
    """Rebuild one input sheet from pre-collected row snapshots."""

    worksheet = workbook[summary.name]

    _validate_no_summary_merges(worksheet, summary.data_start_row)

    cells_by_row = index_cells(worksheet)
    data_start = summary.data_start_row

    total_snapshot = snapshot_row(
        worksheet, summary.grand_total_row, cells_by_row.get(summary.grand_total_row, [])
    )
    helper_snapshot = snapshot_row(
        worksheet, summary.helper_row, cells_by_row.get(summary.helper_row, [])
    )
    reference_snapshot = snapshot_row(
        worksheet, summary.reference_row, cells_by_row.get(summary.reference_row, [])
    )

    new_last = data_start + len(snapshots) - 1
    new_total = new_last + 1
    new_helper = new_last + 2
    new_reference = new_last + 3

    if reference_summary_is_complete(reference_summary):
        assert reference_summary is not None
        reference_overrides, dynamic, intentional_zero, preserved = (
            _reference_overrides_from_summary(
                reference_snapshot,
                reference_summary,
                new_total,
            )
        )
    else:
        if values_workbook is None:
            raise WorkbookStructureError(
                f"Reference-row metadata is incomplete for sheet '{summary.name}' "
                "and no cached values are available."
            )
        reference_overrides, dynamic, intentional_zero, preserved = (
            _reference_overrides(
                reference_snapshot,
                values_workbook[summary.name],
                summary.grand_total_row,
                new_total,
            )
        )

    cleared_cells = clear_values_from(worksheet, cells_by_row, data_start)

    row_map = {
        summary.data_end_row: new_last,
        summary.grand_total_row - 1: new_last,
        summary.grand_total_row: new_total,
        summary.helper_row: new_helper,
        summary.reference_row: new_reference,
    }

    for offset, snapshot in enumerate(snapshots):
        target_row = data_start + offset
        write_row_snapshot(
            worksheet,
            snapshot,
            target_row,
            translate_from=snapshot.row,
            value_overrides={NO_COLUMN: offset + 1} if renumber_no else None,
        )
        if renumber_no:
            worksheet.cell(row=target_row, column=NO_COLUMN).value = offset + 1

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

    return SheetRebuildResult(
        data_end_row=new_last,
        grand_total_row=new_total,
        helper_row=new_helper,
        reference_row=new_reference,
        cleared_cells=cleared_cells,
        dynamic_reference_cells=dynamic,
        intentional_zero_cells=intentional_zero,
        preserved_static_cells=preserved,
    )


def rebuild_input_sheet(
    workbook: Workbook,
    values_workbook: Workbook | None,
    summary: InputSheetSummary,
    selected_rows: list[int],
    *,
    reference_summary: ReferenceRowSummary | None = None,
    renumber_no: bool = False,
) -> SheetBuildResult:
    worksheet = workbook[summary.name]
    cells_by_row = index_cells(worksheet)
    snapshots = [
        snapshot_row(worksheet, row, cells_by_row.get(row, []))
        for row in selected_rows
    ]
    rebuilt = rebuild_sheet_from_snapshots(
        workbook,
        values_workbook,
        summary,
        snapshots,
        reference_summary=reference_summary,
        renumber_no=renumber_no,
    )
    return SheetBuildResult(
        sheet=summary.name,
        selected_rows=selected_rows,
        data_start_row=summary.data_start_row,
        data_end_row=rebuilt.data_end_row,
        grand_total_row=rebuilt.grand_total_row,
        helper_row=rebuilt.helper_row,
        reference_row=rebuilt.reference_row,
        cleared_cells=rebuilt.cleared_cells,
        dynamic_reference_cells=rebuilt.dynamic_reference_cells,
        intentional_zero_cells=rebuilt.intentional_zero_cells,
        preserved_static_cells=rebuilt.preserved_static_cells,
    )

def _build_output(
    source_path: Path,
    inspection: WorkbookInspection,
    plan: SplitPlan,
    output_path: Path,
) -> OutputBuildResult:
    workbook = load_workbook_safe(source_path, data_only=False)
    reference_summaries = {
        summary.sheet: summary for summary in inspection.reference_rows
    }
    incomplete = [
        name
        for name in INPUT_SHEETS
        if not reference_summary_is_complete(reference_summaries.get(name))
    ]
    values_workbook = (
        load_workbook_safe(source_path, data_only=True) if incomplete else None
    )
    try:
        summaries = {summary.name: summary for summary in inspection.input_sheets}
        result = OutputBuildResult(path=output_path)

        for sheet_name in INPUT_SHEETS:
            sheet_plan = plan.sheet(sheet_name)
            build = rebuild_input_sheet(
                workbook,
                values_workbook,
                summaries[sheet_name],
                sheet_plan.included_rows,
                reference_summary=reference_summaries.get(sheet_name),
                renumber_no=True,
            )
            result.sheets.append(build)
            removed = trim_rows_after(
                workbook[sheet_name], build.reference_row
            )
            log_event(
                logger,
                "trimmed_unused_rows",
                sheet=sheet_name,
                count=removed,
            )

        old_to_new_rows = {
            sheet.sheet: {
                summaries[sheet.sheet].reference_row: sheet.reference_row,
                summaries[sheet.sheet].grand_total_row: sheet.grand_total_row,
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

        period_sheets = apply_report_period(
            workbook, plan.start_date, plan.end_date
        )
        log_event(logger, "report_period_updated", count=len(period_sheets))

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
        if values_workbook is not None:
            values_workbook.close()
        workbook.close()


def build_filtered_workbook(
    source_path: Path,
    inspection: WorkbookInspection,
    plan: SplitPlan,
    output_dir: Path,
) -> OutputBuildResult:
    """Create the single filtered workbook from an independent copy."""

    output_dir.mkdir(parents=True, exist_ok=True)
    return _build_output(
        source_path,
        inspection,
        plan,
        output_dir / "included.xlsx",
    )
