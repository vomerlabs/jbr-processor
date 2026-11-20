"""Merge multiple JBR workbooks into one combined source workbook."""

from __future__ import annotations

import copy
import hashlib
import logging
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
from app.core.logging import log_event
from app.core.perf import phase_timer
from app.core.security import validate_xlsx_package
from app.schemas.workbook import (
    InputSheetSummary,
    ReferenceRowSummary,
    WorkbookInspection,
)
from app.workbook.external_links import count_external_link_parts, strip_external_links
from app.workbook.formula_rewriter import repair_report_formulas
from app.workbook.inspector_stream import inspect_workbook_stream
from app.workbook.io import load_workbook_safe
from app.workbook.libreoffice import inject_cached_values, recalculate_workbook
from app.workbook.records import WorkbookRecordIndex
from app.workbook.row_rebuilder import (
    CELL_REFERENCE_RE,
    CellSnapshot,
    RowSnapshot,
    index_cells,
    snapshot_row,
    trim_rows_after,
)
from app.workbook.schema import (
    EXPECTED_SHEETS,
    INPUT_SHEETS,
    NO_COLUMN,
)
from app.workbook.sources import SourceWorkbook
from app.workbook.split_plan import row_has_record
from app.workbook.splitter import rebuild_sheet_from_snapshots
from app.workbook.total_ranges import (
    describe_total_range_mismatches,
    total_range_fix_lines,
)

MAX_DATA_ROWS = 1_048_570
ERROR_PREFIXES = ("#",)
logger = logging.getLogger(__name__)


@dataclass
class MergeResult:
    path: Path
    inspection: WorkbookInspection
    record_index: WorkbookRecordIndex
    merge_fingerprints: dict[str, list[str]]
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


def _total_range_message(
    source: SourceWorkbook,
    total_sources: int,
    summaries: list[tuple[str, InputSheetSummary]],
) -> str:
    sections = [
        f"Workbook {source.position} of {total_sources} "
        f'("{source.filename}") cannot be merged because these total formulas '
        "do not match their data."
    ]
    for sheet_name, summary in summaries:
        if summary.total_range_mismatch_details:
            sections.append(
                "\n".join(
                    describe_total_range_mismatches(
                        sheet_name,
                        summary.total_range_mismatch_details,
                        data_start_row=summary.data_start_row,
                        data_end_row=summary.data_end_row,
                        grand_total_row=summary.grand_total_row,
                    )
                )
            )
        else:
            count = summary.total_range_mismatches
            noun = "formula" if count == 1 else "formulas"
            verb = "does" if count == 1 else "do"
            sections.append(
                f'Sheet "{sheet_name}" has {count} total {noun} that {verb} '
                "not match its data (re-inspect the workbook to list the cells)."
            )
    sections.append("\n".join(total_range_fix_lines()))
    return "\n\n".join(sections)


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

        summaries = {
            sheet_name: _summary_for(inspection, sheet_name)
            for sheet_name in INPUT_SHEETS
        }
        mismatched = [
            (sheet_name, summary)
            for sheet_name, summary in summaries.items()
            if summary.total_range_mismatches
        ]
        if mismatched:
            raise WorkbookStructureError(
                _total_range_message(source, len(sources), mismatched)
            )

        for sheet_name in INPUT_SHEETS:
            summary = summaries[sheet_name]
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


def _values_outside_base_columns(
    base_worksheet: Worksheet,
    source_worksheet: Worksheet,
    rows: list[int],
) -> list[str]:
    """Coordinates of source values beyond the base workbook's columns."""

    base_last_column = base_worksheet.max_column
    source_last_column = source_worksheet.max_column
    if source_last_column <= base_last_column:
        return []

    coordinates: list[str] = []
    for row in rows:
        for column in range(base_last_column + 1, source_last_column + 1):
            value = source_worksheet.cell(row=row, column=column).value
            if value not in (None, ""):
                coordinates.append(f"{get_column_letter(column)}{row}")
    return coordinates


def _outside_columns_warning(
    source: SourceWorkbook,
    sheet_name: str,
    coordinates: list[str],
) -> str:
    shown = ", ".join(coordinates[:10])
    remaining = len(coordinates) - 10
    if remaining > 0:
        shown += f" and {remaining} more"
    noun = "value" if len(coordinates) == 1 else "values"
    ending = (
        "it is kept as-is and is not used by the template."
        if len(coordinates) == 1
        else "they are kept as-is and are not used by the template."
    )
    return (
        f'Workbook {source.position} ("{source.filename}") has '
        f"{len(coordinates)} {noun} outside the first workbook's columns on "
        f'sheet "{sheet_name}": {shown}; {ending}'
    )


def _validate_headers_and_columns(
    base_worksheet: Worksheet,
    source_worksheet: Worksheet,
    base_summary: InputSheetSummary,
    summary: InputSheetSummary,
    source: SourceWorkbook,
    report_columns: set[str],
) -> list[str]:
    warnings: list[str] = []
    if source_worksheet.max_column > base_worksheet.max_column:
        rows = list(range(1, summary.data_start_row)) + list(
            range(summary.data_start_row, summary.data_end_row + 1)
        )
        extra = _values_outside_base_columns(
            base_worksheet, source_worksheet, rows
        )
        if extra:
            warnings.append(
                _outside_columns_warning(source, summary.name, extra)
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
        warnings.append(
            f"Workbook {source.position} has header label differences on sheet "
            f"'{summary.name}' in columns "
            f"{', '.join(sorted(allowed_differences))}; the first workbook's "
            "labels are kept."
        )
    return warnings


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
    worksheet: Worksheet,
    data_start_row: int,
    cells: list,
) -> tuple[RowSnapshot, CellSnapshot]:
    prototype = snapshot_row(worksheet, data_start_row, cells)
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


def _snapshot_sheet(
    base_workbook: Workbook,
    source_workbooks: dict[int, Workbook],
    sources: list[SourceWorkbook],
    sheet_name: str,
    base_summary: InputSheetSummary,
    report_columns: set[str],
) -> tuple[list[RowSnapshot], int, list[str]]:
    """Snapshot one input sheet from every source.

    Returning one sheet at a time keeps only a single sheet of row snapshots
    alive during the rebuild, instead of holding every sheet from every source
    at once.
    """

    snapshots: list[RowSnapshot] = []
    serial_counts: Counter[tuple[str, str]] = Counter()
    warnings: list[str] = []
    base_worksheet = base_workbook[sheet_name]
    base_cells = index_cells(base_worksheet)
    prototype, default_cell = _template_prototype(
        base_worksheet,
        base_summary.data_start_row,
        base_cells.get(base_summary.data_start_row, []),
    )

    for source in sources:
        if source.inspection is None:
            raise WorkbookStructureError(
                f"Workbook {source.position} has not been inspected."
            )
        workbook = (
            base_workbook
            if source.position == 1
            else source_workbooks[source.position]
        )
        source_worksheet = workbook[sheet_name]
        summary = _summary_for(source.inspection, sheet_name)
        if source.position != 1:
            warnings.extend(
                _validate_headers_and_columns(
                    base_worksheet,
                    source_worksheet,
                    base_summary,
                    summary,
                    source,
                    report_columns,
                )
            )

        row_cells = index_cells(source_worksheet)
        for row in range(summary.data_start_row, summary.data_end_row + 1):
            if not row_has_record(source_worksheet, row):
                continue
            snapshot = snapshot_row(
                source_worksheet, row, row_cells.get(row, [])
            )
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
            snapshots.append(snapshot)

    duplicates = sum(
        count - 1 for count in serial_counts.values() if count > 1
    )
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
        if cell.column == NO_COLUMN:
            # The display-only NO column is renumbered in filtered output and
            # is intentionally excluded from validator fingerprints too.
            continue
        value = cell.value
        if isinstance(value, str) and value.startswith("="):
            continue
        if value is None:
            continue
        parts.append(f"{cell.column}:{_normalise_value(value)}")
    return hashlib.sha256("\x1f".join(parts).encode("utf-8")).hexdigest()


def _verify_combined(
    expected_fingerprints: dict[str, list[str]],
    inspection: WorkbookInspection,
    output_path: Path,
) -> None:
    summaries = {summary.name: summary for summary in inspection.input_sheets}
    report_formulas: dict[str, set[str]] = {}

    workbook = load_workbook_safe(output_path, data_only=False, read_only=True)
    try:
        for sheet_name in INPUT_SHEETS:
            summary = summaries[sheet_name]
            expected = expected_fingerprints[sheet_name]
            expected_count = len(expected)
            if summary.records != expected_count:
                raise ProcessingError(
                    f"The combined workbook has an unexpected record count on "
                    f"sheet '{sheet_name}'."
                )
            if (
                expected_count
                and summary.data_end_row
                != summary.data_start_row + expected_count - 1
            ):
                raise ProcessingError(
                    f"The combined workbook has an unexpected data boundary on "
                    f"sheet '{sheet_name}'."
                )
            actual: list[str] = []
            worksheet = workbook[sheet_name]
            if expected_count:
                for row in worksheet.iter_rows(
                    min_row=summary.data_start_row,
                    max_row=summary.data_end_row,
                ):
                    parts: list[str] = []
                    for column, cell in enumerate(row, start=1):
                        if column == NO_COLUMN:
                            continue
                        value = cell.value
                        if value is None:
                            continue
                        if isinstance(value, str) and value.startswith("="):
                            continue
                        parts.append(f"{column}:{_normalise_value(value)}")
                    actual.append(
                        hashlib.sha256(
                            "\x1f".join(parts).encode("utf-8")
                        ).hexdigest()
                    )
            if actual != expected:
                raise ProcessingError(
                    f"The combined workbook records do not match on sheet "
                    f"'{sheet_name}'."
                )

        for sheet_name in inspection.expected_sheets:
            if sheet_name in INPUT_SHEETS:
                continue
            worksheet = workbook[sheet_name]
            coordinates: set[str] = set()
            for row_number, row in enumerate(worksheet.iter_rows(), start=1):
                for column, cell in enumerate(row, start=1):
                    value = cell.value
                    if isinstance(value, str) and value.startswith("="):
                        coordinates.add(
                            f"{get_column_letter(column)}{row_number}"
                        )
            report_formulas[sheet_name] = coordinates
    finally:
        workbook.close()

    values = load_workbook_safe(output_path, data_only=True, read_only=True)
    try:
        for sheet_name in INPUT_SHEETS:
            for row in values[sheet_name].iter_rows():
                for cell in row:
                    if isinstance(cell.value, str) and cell.value.startswith(
                        ERROR_PREFIXES
                    ):
                        raise ProcessingError(
                            f"The combined workbook contains a formula error on "
                            f"sheet '{sheet_name}'."
                        )

        for sheet_name, coordinates in report_formulas.items():
            found: dict[str, object] = {}
            worksheet = values[sheet_name]
            for row_number, row in enumerate(worksheet.iter_rows(), start=1):
                for column, cell in enumerate(row, start=1):
                    coordinate = f"{get_column_letter(column)}{row_number}"
                    if coordinate in coordinates:
                        found[coordinate] = cell.value
            for coordinate in coordinates:
                value = found.get(coordinate)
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


def _retarget_reference_rows(
    rows: list[ReferenceRowSummary],
    summaries: dict[str, InputSheetSummary],
) -> list[ReferenceRowSummary]:
    """Move base reference coordinates onto the rebuilt reference rows."""

    def move(coordinate: str, new_row: int) -> str:
        column = "".join(
            character for character in coordinate if character.isalpha()
        )
        return f"{column}{new_row}"

    retargeted: list[ReferenceRowSummary] = []
    for row in rows:
        summary = summaries.get(row.sheet)
        if summary is None:
            retargeted.append(row)
            continue
        new_row = summary.reference_row
        retargeted.append(
            row.model_copy(
                update={
                    "reference_row": new_row,
                    "dynamic_static_cells": [
                        move(cell, new_row) for cell in row.dynamic_static_cells
                    ],
                    "intentional_zero_cells": [
                        move(cell, new_row) for cell in row.intentional_zero_cells
                    ],
                    "static_other_cells": [
                        move(cell, new_row) for cell in row.static_other_cells
                    ],
                }
            )
        )
    return retargeted


def merge_workbooks(
    sources: list[SourceWorkbook],
    output_path: Path,
    work_dir: Path,
    profile_root: Path,
    *,
    settings: Settings,
    lo_binary: str = "soffice",
    lo_timeout_seconds: int = 300,
    job_id: str | None = None,
) -> MergeResult:
    """Build and recalculate one combined workbook from the uploaded sources."""

    _validate_sources(sources)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    work_dir.mkdir(parents=True, exist_ok=True)

    base_inspection = sources[0].inspection
    assert base_inspection is not None
    base_summaries = {summary.name: summary for summary in base_inspection.input_sheets}
    reference_summaries = {
        summary.sheet: summary for summary in base_inspection.reference_rows
    }
    base_reference_columns = {
        summary.sheet: {
            column.upper() for column in summary.referenced_columns
        }
        for summary in base_inspection.reference_rows
    }

    extra_workbooks = {
        source.position: load_workbook_safe(source.path, data_only=False)
        for source in sources[1:]
    }
    formula_workbook = load_workbook_safe(sources[0].path, data_only=False)
    expected_fingerprints: dict[str, list[str]] = {}
    duplicates = 0
    header_warnings: list[str] = []
    try:
        old_to_new_rows: dict[str, dict[int, int]] = {}
        reference_rows: dict[str, int] = {}
        for sheet_name in INPUT_SHEETS:
            base_summary = base_summaries[sheet_name]
            snapshots, sheet_duplicates, sheet_warnings = _snapshot_sheet(
                formula_workbook,
                extra_workbooks,
                sources,
                sheet_name,
                base_summary,
                base_reference_columns.get(sheet_name, set()),
            )
            duplicates += sheet_duplicates
            header_warnings.extend(sheet_warnings)
            if len(snapshots) > MAX_DATA_ROWS:
                raise WorkbookStructureError(
                    f"Sheet '{sheet_name}' would exceed the supported record limit "
                    "after merging."
                )
            expected_fingerprints[sheet_name] = [
                _fingerprint_snapshot(snapshot) for snapshot in snapshots
            ]
            rebuilt = rebuild_sheet_from_snapshots(
                formula_workbook,
                None,
                base_summary,
                snapshots,
                reference_summary=reference_summaries.get(sheet_name),
            )
            old_to_new_rows[sheet_name] = {
                base_summary.reference_row: rebuilt.reference_row,
                base_summary.grand_total_row: rebuilt.grand_total_row,
            }
            reference_rows[sheet_name] = rebuilt.reference_row
            removed = trim_rows_after(
                formula_workbook[sheet_name], rebuilt.reference_row
            )
            log_event(
                logger,
                "trimmed_unused_rows",
                job_id=job_id,
                sheet=sheet_name,
                count=removed,
            )
            del snapshots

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
        for workbook in extra_workbooks.values():
            workbook.close()

    os.chmod(output_path, 0o600)
    strip_external_links(output_path)
    if count_external_link_parts(output_path) != 0:
        raise WorkbookStructureError(
            "External workbook links could not be removed from the combined source."
        )
    validate_xlsx_package(output_path, settings)

    with phase_timer(logger, "merge_recalculate", job_id=job_id):
        recalculated = recalculate_workbook(
            output_path,
            work_dir,
            profile_root,
            binary=lo_binary,
            timeout_seconds=lo_timeout_seconds,
        )
    try:
        with phase_timer(logger, "merge_inject", job_id=job_id):
            inject_cached_values(output_path, recalculated)
    finally:
        recalculated.unlink(missing_ok=True)
        shutil.rmtree(recalculated.parent, ignore_errors=True)
        shutil.rmtree(work_dir, ignore_errors=True)

    with phase_timer(logger, "merge_inspect", job_id=job_id):
        inspection, record_index = inspect_workbook_stream(
            output_path,
            reference_rows_override=_retarget_reference_rows(
                base_inspection.reference_rows, base_summaries
            ),
            load_cached_values=False,
        )

    with phase_timer(logger, "merge_verify", job_id=job_id):
        _verify_combined(expected_fingerprints, inspection, output_path)

    warnings: list[str] = list(header_warnings)
    for warning in base_inspection.warnings:
        if warning not in warnings:
            warnings.append(warning)
    if duplicates:
        warnings.append(
            f"{duplicates} duplicate SERIAL # "
            f"{'value was' if duplicates == 1 else 'values were'} appended as "
            f"separate {'record' if duplicates == 1 else 'records'}."
        )

    return MergeResult(
        path=output_path,
        inspection=inspection,
        record_index=record_index,
        merge_fingerprints=expected_fingerprints,
        warnings=warnings,
    )
