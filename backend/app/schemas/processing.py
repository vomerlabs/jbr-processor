"""Preview and processing request/response models."""

from __future__ import annotations

from datetime import date

from pydantic import BaseModel

from app.workbook.classifier import FilterMode, UndatedPolicy


class PreviewRequest(BaseModel):
    mode: FilterMode
    start_date: date
    end_date: date
    undated_policy: UndatedPolicy = UndatedPolicy.REQUIRE_REVIEW


class SheetPreview(BaseModel):
    name: str
    original: int
    included: int
    excluded: int
    undated: int
    invalid: int


class PreviewTotals(BaseModel):
    original: int
    included: int
    excluded: int
    undated: int
    invalid: int


class PreviewResponse(BaseModel):
    mode: FilterMode
    start_date: date
    end_date: date
    undated_policy: UndatedPolicy
    requires_review: bool
    sheets: list[SheetPreview]
    totals: PreviewTotals
