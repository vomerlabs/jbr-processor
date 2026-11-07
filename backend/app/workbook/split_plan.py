"""Build a deterministic split plan from inspection metadata and record dates."""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date

from openpyxl.workbook.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet

from app.core.errors import UndatedRecordsError
from app.schemas.workbook import WorkbookInspection
from app.workbook.classifier import (
    FilterMode,
    RecordDisposition,
    UndatedPolicy,
    classify_record,
    resolve_undated,
    validate_range,
)
from app.workbook.date_parser import InvalidDateError, parse_date_detailed
from app.workbook.schema import DATE_COLUMN, INPUT_SHEETS


def row_has_record(worksheet: Worksheet, row: int) -> bool:
    return worksheet.cell(row=row, column=1).value not in (None, "") or worksheet.cell(
        row=row, column=DATE_COLUMN
    ).value not in (None, "")


@dataclass
class SheetSplitPlan:
    sheet: str
    original_rows: list[int] = field(default_factory=list)
    included_rows: list[int] = field(default_factory=list)
    excluded_rows: list[int] = field(default_factory=list)
    undated_rows: list[int] = field(default_factory=list)
    invalid_rows: list[int] = field(default_factory=list)

    @property
    def original_count(self) -> int:
        return len(self.original_rows)

    @property
    def included_count(self) -> int:
        return len(self.included_rows)

    @property
    def excluded_count(self) -> int:
        return len(self.excluded_rows)

    @property
    def undated_count(self) -> int:
        return len(self.undated_rows)

    @property
    def invalid_count(self) -> int:
        return len(self.invalid_rows)


@dataclass
class SplitPlan:
    mode: FilterMode
    start_date: date
    end_date: date
    undated_policy: UndatedPolicy
    sheets: list[SheetSplitPlan] = field(default_factory=list)

    @property
    def original_total(self) -> int:
        return sum(sheet.original_count for sheet in self.sheets)

    @property
    def included_total(self) -> int:
        return sum(sheet.included_count for sheet in self.sheets)

    @property
    def excluded_total(self) -> int:
        return sum(sheet.excluded_count for sheet in self.sheets)

    @property
    def undated_total(self) -> int:
        return sum(sheet.undated_count for sheet in self.sheets)

    @property
    def invalid_total(self) -> int:
        return sum(sheet.invalid_count for sheet in self.sheets)

    @property
    def requires_review(self) -> bool:
        return self.undated_policy == UndatedPolicy.REQUIRE_REVIEW and (
            self.undated_total > 0
        )

    def sheet(self, name: str) -> SheetSplitPlan:
        for sheet in self.sheets:
            if sheet.sheet == name:
                return sheet
        raise KeyError(name)


def build_split_plan(
    workbook: Workbook,
    inspection: WorkbookInspection,
    *,
    mode: FilterMode,
    start_date: date,
    end_date: date,
    undated_policy: UndatedPolicy,
) -> SplitPlan:
    validate_range(start_date, end_date)

    summaries = {summary.name: summary for summary in inspection.input_sheets}
    plan = SplitPlan(
        mode=mode,
        start_date=start_date,
        end_date=end_date,
        undated_policy=undated_policy,
    )

    undated_disposition = resolve_undated(undated_policy)

    for sheet_name in INPUT_SHEETS:
        summary = summaries[sheet_name]
        worksheet = workbook[sheet_name]
        sheet_plan = SheetSplitPlan(sheet=sheet_name)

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

                if undated_policy == UndatedPolicy.STOP:
                    raise UndatedRecordsError(
                        "Undated or invalid records must be corrected or assigned "
                        "a disposition before processing."
                    )
                if undated_disposition == RecordDisposition.INCLUDED:
                    sheet_plan.included_rows.append(row)
                elif undated_disposition == RecordDisposition.EXCLUDED:
                    sheet_plan.excluded_rows.append(row)
                continue

            disposition = classify_record(
                parsed.value, start_date, end_date, mode
            )
            if disposition == RecordDisposition.INCLUDED:
                sheet_plan.included_rows.append(row)
            else:
                sheet_plan.excluded_rows.append(row)

        plan.sheets.append(sheet_plan)

    return plan
