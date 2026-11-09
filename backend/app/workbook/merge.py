"""Merge multiple JBR workbooks into one combined source workbook."""

from __future__ import annotations

import copy
import hashlib
import os
import shutil
from collections import Counter
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path

from openpyxl.utils import get_column_letter
from openpyxl.workbook.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet

from app.core.config import Settings
from app.core.errors import ProcessingError, WorkbookStructureError
from app.core.security import validate_xlsx_package
from app.schemas.workbook import InputSheetSummary, WorkbookInspection
from app.workbook.external_links import count_external_link_parts, strip_external_links
from app.workbook.formula_rewriter import repair_report_formulas
from app.workbook.inspector import inspect_workbook
from app.workbook.io import load_workbook_safe
from app.workbook.libreoffice import inject_cached_values, recalculate_workbook
from app.workbook.row_rebuilder import (
    CELL_REFERENCE_RE,
    CellSnapshot,
    RowSnapshot,
    snapshot_row,
)
from app.workbook.schema import EXPECTED_SHEETS, INPUT_SHEETS
from app.workbook.sources import SourceWorkbook
from app.workbook.split_plan import row_has_record
from app.workbook.splitter import rebuild_sheet_from_snapshots

MAX_DATA_ROWS = 1_048_570
ERROR_PREFIXES = ("#",)


@dataclass
class MergeResult:
    path: Path
    inspection: WorkbookInspection
    warnings: list[str]


def _summary_for(
    inspection: WorkbookInspection, sheet_name: str
) -> InputSheetSummary:
    for summary in inspection.input_sheets:
        if summary.name == sheet_name:
            return summary
    raise WorkbookStructureError(
        f"The workbook is missing its summary for sheet '{sheet_name}'."
    )


def _validate_sources(sources: list[SourceWorkbook]) -> None:
    if len(sources) < 2:
        raise ValueError("Merging requires at least two source workbooks.")

    base = sources[0]
    if base.inspection is None:
        raise WorkbookStructureError("The first workbook has not been inspected.")
    base_summaries = {summary.name: summary for summary in base.inspection.input_sheets}

    for source in sources:
        if source.inspection is None:
            raise WorkbookStructureError(
                f"Workbook {source.position} has not been inspected."
            )
        inspection = source.inspection
        if not inspection.sheet_order_ok:
            raise WorkbookStructureError(
                f"Workbook {source.position} does not match the supported sheet order."
            )
        if list(inspection.actual_sheets) != list(EXPECTED_SHEETS):
            raise WorkbookStructureError(
                f"Workbook {source.position} has unexpected worksheets and cannot be merged."
            )

        for sheet_name in INPUT_SHEETS:
            summary = _summary_for(inspection, sheet_name)
            if summary.total_range_mismatches:
                raise WorkbookStructureError(
                    f"Workbook {source.position} has total formulas that do not match "
                    f"sheet '{sheet_name}'."
                )
            base_summary = base_summaries[sheet_name]
            if (
                summary.header_row != base_summary.header_row
                or summary.data_start_row != base_summary.data_start_row
            ):
                raise WorkbookStructureError(
                    f"Workbook {source.position} has a different input layout on "
                    f"sheet '{sheet_name}'."
                )
            if (
                summary.helper_row - summary.grand_total_row
                != base_summary.helper_row - base_summary.grand_total_row
                or summary.reference_row - summary.grand_total_row
                != base_summary.reference_row - base_summary.grand_total_row
            ):
                raise WorkbookStructureError(
                    f"Workbook {source.position} has a different summary layout on "
                    f"sheet '{sheet_name}'."
                )


def _normalized_header_value(value: object) -> object:
    if isinstance(value, str):
        return " ".join(value.split())
    return value


def _validate_headers_and_columns(
    base_worksheet: Worksheet,
    source_worksheet: Worksheet,
    base_summary: InputSheetSummary,
    summary: InputSheetSummary,
    source: SourceWorkbook,
    report_columns: set[str],
) -> list[str]:
    if source_worksheet.max_column > base_worksheet.max_column:
        rows = list(range(1, summary.data_start_row)) + list(
            range(summary.data_start_row, summary.data_end_row + 1)
        )
        for row in rows:
            for column in range(
                base_worksheet.max_column + 1, source_worksheet.max_column + 1
            ):
                value = source_worksheet.cell(row=row, column=column).value
                if value not in (None, ""):
                    raise WorkbookStructureError(
                        f"Workbook {source.position} has data outside the supported "
                        f"columns on sheet '{summary.name}'."
                    )

    allowed_differences: set[str] = set()
    for row in range(1, summary.data_start_row):
        for column in range(1, base_worksheet.max_column + 1):
            base_value = _normalized_header_value(
                base_worksheet.cell(row=row, column=column).value
            )
            source_value = _normalized_header_value(
                source_worksheet.cell(row=row, column=column).value
            )
            if base_value == source_value:
                continue
            column_letter = get_column_letter(column)
            if column_letter.upper() in report_columns:
                raise WorkbookStructureError(
                    f"Workbook {source.position} has a different report-referenced "
                    f"header on sheet '{summary.name}'."
                )
            allowed_differences.add(column_letter)

    if base_summary.header_row != summary.header_row:
        raise WorkbookStructureError(
            f"Workbook {source.position} has a different header row on "
            f"sheet '{summary.name}'."
        )

    if allowed_differences:
        return [
            f"Workbook {source.position} has header label differences on sheet "
            f"'{summary.name}' in columns "
            f"{', '.join(sorted(allowed_differences))}; the first workbook's "
            "labels are kept."
        ]
    return []


def _assert_translatable_formulas(
    snapshot: RowSnapshot,
    sheet_name: str,
    source: SourceWorkbook,
) -> None:
    for cell in snapshot.cells:
        value = cell.value
        if not (isinstance(value, str) and value.startswith("=")):
            continue
        if "!" in value:
            raise WorkbookStructureError(
                f"Workbook {source.position} has a data-row formula on sheet "
                f"'{sheet_name}' that cannot be translated safely."
            )
        for match in CELL_REFERENCE_RE.finditer(value):
            if match.group("row_abs") or int(match.group("row")) != snapshot.row:
                raise WorkbookStructureError(
                    f"Workbook {source.position} has a data-row formula on sheet "
                    f"'{sheet_name}' that cannot be translated safely."
                )


def _template_prototype(
    worksheet: Worksheet, data_start_row: int
) -> tuple[RowSnapshot, CellSnapshot]:
    prototype = snapshot_row(worksheet, data_start_row)
    default_cell = CellSnapshot(
        column=1,
        value=None,
        style=copy.copy(worksheet.cell(row=data_start_row, column=1)._style),
        number_format=worksheet.cell(row=data_start_row, column=1).number_format,
        hyperlink=None,
        comment=None,
    )
    return prototype, default_cell


def _apply_template_style(
    snapshot: RowSnapshot,
    prototype: RowSnapshot,
    default_cell: CellSnapshot,
) -> RowSnapshot:
    prototype_cells = {cell.column: cell for cell in prototype.cells}
    cells: list[CellSnapshot] = []
    for cell in snapshot.cells:
        template = prototype_cells.get(cell.column)
        cells.append(
            CellSnapshot(
                column=cell.column,
                value=cell.value,
                style=copy.copy(template.style)
                if template is not None
                else copy.copy(default_cell.style),
                number_format=template.number_format
                if template is not None
                else default_cell.number_format,
                hyperlink=copy.copy(cell.hyperlink) if cell.hyperlink else None,
                comment=copy.copy(cell.comment) if cell.comment else None,
            )
        )
    return RowSnapshot(
        row=snapshot.row,
        cells=cells,
        height=prototype.height,
        hidden=prototype.hidden,
        outline_level=prototype.outline_level,
        collapsed=prototype.collapsed,
        thick_top=prototype.thick_top,
        thick_bot=prototype.thick_bot,
        pivot_button=prototype.pivot_button,
    )


def _snapshot_records(
    base_workbook: Workbook,
    sources: list[SourceWorkbook],
) -> tuple[dict[str, list[RowSnapshot]], int, list[str]]:
    snapshots: dict[str, list[RowSnapshot]] = {sheet: [] for sheet in INPUT_SHEETS}
    serial_counts: Counter[tuple[str, str]] = Counter()
    warnings: list[str] = []
    base_inspection = sources[0].inspection
    assert base_inspection is not None
    base_summaries = {summary.name: summary for summary in base_inspection.input_sheets}
    base_reference_columns = {
        summary.sheet: {column.upper() for column in summary.referenced_columns}
        for summary in base_inspection.reference_rows
    }

    prototypes: dict[str, tuple[RowSnapshot, CellSnapshot]] = {}
    for sheet_name in INPUT_SHEETS:
        prototypes[sheet_name] = _template_prototype(
            base_workbook[sheet_name], base_summaries[sheet_name].data_start_row
        )

    for source in sources:
        if source.inspection is None:
            raise WorkbookStructureError(
                f"Workbook {source.position} has not been inspected."
            )
        workbook = (
            base_workbook
            if source.position == 1
            else load_workbook_safe(source.path, data_only=False)
        )
        try:
            for sheet_name in INPUT_SHEETS:
                summary = _summary_for(source.inspection, sheet_name)
                base_summary = base_summaries[sheet_name]
                if source.position != 1:
                    warnings.extend(
                        _validate_headers_and_columns(
                            base_workbook[sheet_name],
                            workbook[sheet_name],
                            base_summary,
                            summary,
                            source,
                            base_reference_columns.get(sheet_name, set()),
                        )
                    )

                prototype, default_cell = prototypes[sheet_name]
                for row in range(summary.data_start_row, summary.data_end_row + 1):
                    if not row_has_record(workbook[sheet_name], row):
                        continue
                    snapshot = snapshot_row(workbook[sheet_name], row)
                    _assert_translatable_formulas(snapshot, sheet_name, source)
                    serial_value = next(
                        (cell.value for cell in snapshot.cells if cell.column == 1),
                        None,
                    )
                    if serial_value not in (None, ""):
                        serial_counts[(sheet_name, str(serial_value))] += 1
                    if source.position != 1:
                        snapshot = _apply_template_style(
                            snapshot, prototype, default_cell
                        )
                    snapshots[sheet_name].append(snapshot)
        finally:
            if source.position != 1:
                workbook.close()

    duplicates = sum(count - 1 for count in serial_counts.values() if count > 1)
    return snapshots, duplicates, warnings


def _normalise_value(value: object) -> str:
    if isinstance(value, bool):
        return f"b{int(value)}"
    if isinstance(value, (int, float)):
        return f"n{float(value):.6f}"
    if isinstance(value, datetime):
        return f"d{value.isoformat()}"
    if isinstance(value, date):
        return f"d{value.isoformat()}"
    if isinstance(value, str):
        return f"s{value}"
    return f"o{value!r}"


def _fingerprint_snapshot(snapshot: RowSnapshot) -> str:
    parts: list[str] = []
    for cell in snapshot.cells:
        value = cell.value
        if isinstance(value, str) and value.startswith("="):
            continue
        if value is None:
            continue
        parts.append(f"{cell.column}:{_normalise_value(value)}")
    return hashlib.sha256("\x1f".join(parts).encode("utf-8")).hexdigest()


def _verify_combined(
    base_workbook: Workbook,
    snapshots: dict[str, list[RowSnapshot]],
    inspection: WorkbookInspection,
    output_path: Path,
) -> None:
    summaries = {summary.name: summary for summary in inspection.input_sheets}
    for sheet_name in INPUT_SHEETS:
        summary = summaries[sheet_name]
        expected_count = len(snapshots[sheet_name])
        if summary.records != expected_count:
            raise ProcessingError(
                f"The combined workbook has an unexpected record count on "
                f"sheet '{sheet_name}'."
            )
        if summary.data_end_row != summary.data_start_row + expected_count - 1:
            raise ProcessingError(
                f"The combined workbook has an unexpected data boundary on "
                f"sheet '{sheet_name}'."
            )
        expected = [_fingerprint_snapshot(snapshot) for snapshot in snapshots[sheet_name]]
        actual = [
            _fingerprint_snapshot(
                snapshot_row(base_workbook[sheet_name], row)
            )
            for row in range(
                summary.data_start_row, summary.data_end_row + 1
            )
        ]
        if actual != expected:
            raise ProcessingError(
                f"The combined workbook records do not match on sheet '{sheet_name}'."
            )

    values = load_workbook_safe(output_path, data_only=True)
    try:
        for sheet_name in INPUT_SHEETS:
            for cell in values[sheet_name]._cells.values():
                if isinstance(cell.value, str) and cell.value.startswith(ERROR_PREFIXES):
                    raise ProcessingError(
                        f"The combined workbook contains a formula error on "
                        f"sheet '{sheet_name}'."
                    )
        for sheet_name in inspection.expected_sheets:
            if sheet_name in INPUT_SHEETS:
                continue
            for cell in base_workbook[sheet_name]._cells.values():
                if not (isinstance(cell.value, str) and cell.value.startswith("=")):
                    continue
                value = values[sheet_name][cell.coordinate].value
                if value is None:
                    raise ProcessingError(
                        f"The combined workbook is missing a cached value on "
                        f"sheet '{sheet_name}'."
                    )
                if isinstance(value, str) and value.startswith(ERROR_PREFIXES):
                    raise ProcessingError(
                        f"The combined workbook contains a formula error on "
                        f"sheet '{sheet_name}'."
                    )
    finally:
        values.close()


def merge_workbooks(
    sources: list[SourceWorkbook],
    output_path: Path,
    work_dir: Path,
    profile_root: Path,
    *,
    settings: Settings,
    lo_binary: str = "soffice",
    lo_timeout_seconds: int = 300,
) -> MergeResult:
    """Build and recalculate one combined workbook from the uploaded sources."""

    _validate_sources(sources)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    work_dir.mkdir(parents=True, exist_ok=True)

    base_inspection = sources[0].inspection
    assert base_inspection is not None
    base_summaries = {summary.name: summary for summary in base_inspection.input_sheets}

    formula_workbook = load_workbook_safe(sources[0].path, data_only=False)
    values_workbook = load_workbook_safe(sources[0].path, data_only=True)
    try:
        snapshots, duplicates, header_warnings = _snapshot_records(
            formula_workbook, sources
        )

        old_to_new_rows: dict[str, dict[int, int]] = {}
        reference_rows: dict[str, int] = {}
        for sheet_name in INPUT_SHEETS:
            base_summary = base_summaries[sheet_name]
            combined = snapshots[sheet_name]
            if len(combined) > MAX_DATA_ROWS:
                raise WorkbookStructureError(
                    f"Sheet '{sheet_name}' would exceed the supported record limit "
                    "after merging."
                )
            rebuilt = rebuild_sheet_from_snapshots(
                formula_workbook,
                values_workbook,
                base_summary,
                combined,
            )
            old_to_new_rows[sheet_name] = {
                base_summary.reference_row: rebuilt.reference_row,
                base_summary.grand_total_row: rebuilt.grand_total_row,
            }
            reference_rows[sheet_name] = rebuilt.reference_row

        repair_report_formulas(
            formula_workbook, old_to_new_rows, reference_rows
        )
        try:
            formula_workbook.calculation.fullCalcOnLoad = True
        except AttributeError:
            pass
        formula_workbook.save(output_path)
    finally:
        formula_workbook.close()
        values_workbook.close()

    os.chmod(output_path, 0o600)
    strip_external_links(output_path)
    if count_external_link_parts(output_path) != 0:
        raise WorkbookStructureError(
            "External workbook links could not be removed from the combined source."
        )
    validate_xlsx_package(output_path, settings)

    recalculated = recalculate_workbook(
        output_path,
        work_dir,
        profile_root,
        binary=lo_binary,
        timeout_seconds=lo_timeout_seconds,
    )
    try:
        inject_cached_values(output_path, recalculated)
    finally:
        recalculated.unlink(missing_ok=True)
        shutil.rmtree(recalculated.parent, ignore_errors=True)
        shutil.rmtree(work_dir, ignore_errors=True)

    inspection = inspect_workbook(output_path)

    verify_workbook = load_workbook_safe(output_path, data_only=False)
    try:
        _verify_combined(verify_workbook, snapshots, inspection, output_path)
    finally:
        verify_workbook.close()

    warnings: list[str] = list(header_warnings)
    if duplicates:
        warnings.append(
            f"{duplicates} duplicate SERIAL # values were appended as separate records."
        )

    return MergeResult(path=output_path, inspection=inspection, warnings=warnings)
