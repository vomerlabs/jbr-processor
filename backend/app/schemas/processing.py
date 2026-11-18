"""Preview and processing request/response models."""

from __future__ import annotations

from datetime import date

from pydantic import BaseModel, Field


class PreviewRequest(BaseModel):
    start_date: date
    end_date: date
    icd10_codes_by_sheet: dict[str, list[str]] | None = None


class SheetPreview(BaseModel):
    name: str
    original: int
    included: int
    not_selected: int
    code_excluded: int = 0
    uncoded: int = 0
    undated: int
    invalid: int
    selected_codes: list[str] = Field(default_factory=list)


class PreviewTotals(BaseModel):
    original: int
    included: int
    not_selected: int
    code_excluded: int = 0
    uncoded: int = 0
    undated: int
    invalid: int


class PreviewResponse(BaseModel):
    start_date: date
    end_date: date
    code_filter_active: bool = False
    sheets: list[SheetPreview]
    totals: PreviewTotals
