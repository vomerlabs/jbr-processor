"""Build a deterministic split plan from inspection metadata and record dates."""

from __future__ import annotations

from collections.abc import Iterable
from dataclasses import dataclass, field
from datetime import date

from openpyxl.workbook.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet

from app.core.errors import FilterError, WorkbookStructureError
from app.schemas.workbook import WorkbookInspection
from app.workbook.classifier import (
    RecordDisposition,
    classify_record,
    validate_range,
)
from app.workbook.date_parser import InvalidDateError, parse_date_detailed
from app.workbook.icd10 import (
    MAX_SELECTED_CODES,
    normalize_selected_codes,
    parse_codes,
)
from app.workbook.records import WorkbookRecordIndex
from app.workbook.schema import DATE_COLUMN, ICD10_COLUMN, INPUT_SHEETS


def row_has_record(worksheet: Worksheet, row: int) -> bool:
    return worksheet.cell(row=row, column=1).value not in (None, "") or worksheet.cell(
        row=row, column=DATE_COLUMN
    ).value not in (None, "")


@dataclass
class SheetSplitPlan:
    sheet: str
    original_rows: list[int] = field(default_factory=list)
    included_rows: list[int] = field(default_factory=list)
    not_selected_rows: list[int] = field(default_factory=list)
    code_excluded_rows: list[int] = field(default_factory=list)
    uncoded_rows: list[int] = field(default_factory=list)
    undated_rows: list[int] = field(default_factory=list)
    invalid_rows: list[int] = field(default_factory=list)

    @property
    def original_count(self) -> int:
        return len(self.original_rows)

    @property
    def included_count(self) -> int:
        return len(self.included_rows)

    @property
    def not_selected_count(self) -> int:
        return len(self.not_selected_rows)

    @property
    def code_excluded_count(self) -> int:
        return len(self.code_excluded_rows)

    @property
    def uncoded_count(self) -> int:
        return len(self.uncoded_rows)

    @property
    def undated_count(self) -> int:
        return len(self.undated_rows)

    @property
    def invalid_count(self) -> int:
        return len(self.invalid_rows)


@dataclass
class SplitPlan:
    start_date: date
    end_date: date
    selected_codes: tuple[str, ...] = ()
    sheets: list[SheetSplitPlan] = field(default_factory=list)

    @property
    def original_total(self) -> int:
        return sum(sheet.original_count for sheet in self.sheets)

    @property
    def included_total(self) -> int:
        return sum(sheet.included_count for sheet in self.sheets)

    @property
    def not_selected_total(self) -> int:
        return sum(sheet.not_selected_count for sheet in self.sheets)

    @property
    def code_excluded_total(self) -> int:
        return sum(sheet.code_excluded_count for sheet in self.sheets)

    @property
    def uncoded_total(self) -> int:
        return sum(sheet.uncoded_count for sheet in self.sheets)

    @property
    def undated_total(self) -> int:
        return sum(sheet.undated_count for sheet in self.sheets)

    @property
    def invalid_total(self) -> int:
        return sum(sheet.invalid_count for sheet in self.sheets)

    @property
    def code_filter_active(self) -> bool:
        return bool(self.selected_codes)

    def sheet(self, name: str) -> SheetSplitPlan:
        for sheet in self.sheets:
            if sheet.sheet == name:
                return sheet
        raise KeyError(name)


def validate_selected_codes(
    inspection: WorkbookInspection,
    values: Iterable[str] | None,
) -> tuple[str, ...]:
    """Normalize and validate an ICD-10 selection against the inspection."""

    selected = normalize_selected_codes(values)
    if not selected:
        return ()

    if len(selected) > MAX_SELECTED_CODES:
        raise FilterError(
            f"Select at most {MAX_SELECTED_CODES} ICD-10 codes at a time."
        )
    if not inspection.icd10.available:
        raise FilterError("ICD-10 code filtering is not available for this workbook.")

    known = {item.code for item in inspection.icd10.codes}
    if any(code not in known for code in selected):
        raise FilterError(
            "One or more selected ICD-10 codes are not present in the uploaded workbook."
        )
    return selected


def build_split_plan(
    workbook: Workbook,
    inspection: WorkbookInspection,
    *,
    start_date: date,
    end_date: date,
    selected_codes: Iterable[str] | None = None,
) -> SplitPlan:
    validate_range(start_date, end_date)
    normalized_codes = validate_selected_codes(inspection, selected_codes)
    selected_set = frozenset(normalized_codes)

    summaries = {summary.name: summary for summary in inspection.input_sheets}
    plan = SplitPlan(
        start_date=start_date,
        end_date=end_date,
        selected_codes=normalized_codes,
    )

    for sheet_name in INPUT_SHEETS:
        summary = summaries[sheet_name]
        worksheet = workbook[sheet_name]
        sheet_plan = SheetSplitPlan(sheet=sheet_name)
        included_dates: dict[int, date] = {}

        for row in range(summary.data_start_row, summary.data_end_row + 1):
            if not row_has_record(worksheet, row):
                continue

            sheet_plan.original_rows.append(row)
            raw_date = worksheet.cell(row=row, column=DATE_COLUMN).value
            invalid = False
            try:
                parsed = parse_date_detailed(raw_date)
            except InvalidDateError:
                parsed = None
                invalid = True

            if parsed is None:
                sheet_plan.undated_rows.append(row)
                if invalid:
                    sheet_plan.invalid_rows.append(row)
                continue

            disposition = classify_record(parsed.value, start_date, end_date)
            if disposition != RecordDisposition.INCLUDED:
                sheet_plan.not_selected_rows.append(row)
                continue

            if selected_set:
                codes = set(
                    parse_codes(
                        worksheet.cell(row=row, column=ICD10_COLUMN).value
                    )
                )
                if not codes:
                    sheet_plan.uncoded_rows.append(row)
                    sheet_plan.code_excluded_rows.append(row)
                    continue
                if not codes & selected_set:
                    sheet_plan.code_excluded_rows.append(row)
                    continue

            sheet_plan.included_rows.append(row)
            included_dates[row] = parsed.value

        sheet_plan.included_rows.sort(
            key=lambda row: (included_dates[row], row)
        )
        plan.sheets.append(sheet_plan)

    return plan


def build_split_plan_from_index(
    index: WorkbookRecordIndex,
    inspection: WorkbookInspection,
    *,
    start_date: date,
    end_date: date,
    selected_codes: Iterable[str] | None = None,
) -> SplitPlan:
    """Build the same plan from the compact record index.

    The result is identical to :func:`build_split_plan` for the same workbook
    and filters; no workbook load is required.
    """

    validate_range(start_date, end_date)
    normalized_codes = validate_selected_codes(inspection, selected_codes)
    selected_set = frozenset(normalized_codes)

    plan = SplitPlan(
        start_date=start_date,
        end_date=end_date,
        selected_codes=normalized_codes,
    )

    for sheet_name in INPUT_SHEETS:
        if sheet_name not in index.sheets:
            raise WorkbookStructureError(
                f"The record index is missing sheet '{sheet_name}'."
            )
        sheet_index = index.sheet(sheet_name)
        sheet_plan = SheetSplitPlan(sheet=sheet_name)
        included_dates: dict[int, date] = {}

        for record in sheet_index.records:
            row = record.row
            sheet_plan.original_rows.append(row)

            if record.parsed_date is None:
                sheet_plan.undated_rows.append(row)
                if record.invalid_date:
                    sheet_plan.invalid_rows.append(row)
                continue

            disposition = classify_record(
                record.parsed_date, start_date, end_date
            )
            if disposition != RecordDisposition.INCLUDED:
                sheet_plan.not_selected_rows.append(row)
                continue

            if selected_set:
                codes = set(record.codes)
                if not codes:
                    sheet_plan.uncoded_rows.append(row)
                    sheet_plan.code_excluded_rows.append(row)
                    continue
                if not codes & selected_set:
                    sheet_plan.code_excluded_rows.append(row)
                    continue

            sheet_plan.included_rows.append(row)
            included_dates[row] = record.parsed_date

        sheet_plan.included_rows.sort(
            key=lambda row: (included_dates[row], row)
        )
        plan.sheets.append(sheet_plan)

    return plan
