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


class Icd10CodeCount(BaseModel):
    code: str
    records: int


class TotalRangeMismatch(BaseModel):
    cell: str
    formula: str
    expected: str
    reason: str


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
    total_range_mismatch_details: list[TotalRangeMismatch] = Field(
        default_factory=list
    )
    unexpected_column_values: int = 0
    icd10_available: bool = False
    icd10_header_row: int | None = None
    icd10_coded: int = 0
    icd10_uncoded: int = 0
    icd10_distinct_codes: int = 0
    icd10_reason: str | None = None
    icd10_codes: list[Icd10CodeCount] = Field(default_factory=list)


class Icd10Summary(BaseModel):
    available: bool = False
    reason: str | None = None
    column: str = "C"
    header: str = "ICD-10 CODE"
    distinct_codes: int = 0
    coded_records: int = 0
    uncoded_records: int = 0
    codes: list[Icd10CodeCount] = Field(default_factory=list)


class ReferenceRowSummary(BaseModel):
    sheet: str
    reference_row: int
    referenced_cells: int
    formula_cells: int
    dynamic_cells: int
    referenced_columns: list[str] = Field(default_factory=list)
    dynamic_static_cells: list[str] = Field(default_factory=list)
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
    icd10: Icd10Summary = Field(default_factory=Icd10Summary)
    warnings: list[str] = Field(default_factory=list)
