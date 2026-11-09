"""Preview and processing request/response models."""

from __future__ import annotations

from datetime import date

from pydantic import BaseModel


class PreviewRequest(BaseModel):
    start_date: date
    end_date: date


class SheetPreview(BaseModel):
    name: str
    original: int
    included: int
    not_selected: int
    undated: int
    invalid: int


class PreviewTotals(BaseModel):
    original: int
    included: int
    not_selected: int
    undated: int
    invalid: int


class PreviewResponse(BaseModel):
    start_date: date
    end_date: date
    sheets: list[SheetPreview]
    totals: PreviewTotals
