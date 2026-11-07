"""Validation result models."""

from __future__ import annotations

from enum import StrEnum

from pydantic import BaseModel, Field


class ValidationCheckStatus(StrEnum):
    PASS = "pass"
    WARNING = "warning"
    FAIL = "fail"


class ValidationStatus(StrEnum):
    PASS = "pass"
    WARNING = "warning"
    FAIL = "fail"


class ValidationCheck(BaseModel):
    name: str
    status: ValidationCheckStatus
    message: str
    details: dict | None = None


class ValidationReport(BaseModel):
    status: ValidationStatus
    checks: list[ValidationCheck] = Field(default_factory=list)
    summary: dict = Field(default_factory=dict)

    @property
    def download_allowed(self) -> bool:
        return self.status in (ValidationStatus.PASS, ValidationStatus.WARNING)
