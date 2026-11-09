"""Pydantic models for workbook inspection responses."""

from __future__ import annotations

from datetime import date
from enum import StrEnum

from pydantic import BaseModel, Field


class SheetRole(StrEnum):
    INPUT = "input"
    REPORT = "report"


class SheetCheck(BaseModel):
    name: str
    role: SheetRole | None
    present: bool
    position: int | None = None


class InputSheetSummary(BaseModel):
    name: str
    header_row: int
    data_start_row: int
    data_end_row: int
    grand_total_row: int
    helper_row: int
    reference_row: int
    records: int
    unique_dates: int
    earliest_date: date | None = None
    latest_date: date | None = None
    undated: int = 0
    invalid_dates: int = 0
    total_range_mismatches: int = 0
    unexpected_column_values: int = 0


class ReferenceRowSummary(BaseModel):
    sheet: str
    reference_row: int
    referenced_cells: int
    formula_cells: int
    dynamic_cells: int
    referenced_columns: list[str] = Field(default_factory=list)
    intentional_zero_cells: list[str] = Field(default_factory=list)
    static_other_cells: list[str] = Field(default_factory=list)


class ExternalReference(BaseModel):
    sheet: str
    cell: str
    formula: str
    category: str


class FormulaInventorySummary(BaseModel):
    total: int
    input_sheets: int
    report_sheets: int
    external_formula_cells: int
    external_link_count: int


class WorkbookInspection(BaseModel):
    sheet_order_ok: bool
    expected_sheets: list[str]
    actual_sheets: list[str]
    sheets: list[SheetCheck]
    input_sheets: list[InputSheetSummary]
    formula_inventory: FormulaInventorySummary
    external_references: list[ExternalReference]
    reference_rows: list[ReferenceRowSummary]
    warnings: list[str] = Field(default_factory=list)
