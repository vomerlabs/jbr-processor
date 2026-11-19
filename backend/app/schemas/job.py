"""Pydantic models for job API responses."""

from __future__ import annotations

from datetime import date, datetime
from enum import StrEnum

from pydantic import BaseModel, Field

from app.schemas.validation import ValidationReport
from app.schemas.workbook import WorkbookInspection


class JobStatus(StrEnum):
    UPLOADED = "uploaded"
    INSPECTING = "inspecting"
    READY = "ready"
    PROCESSING = "processing"
    RECALCULATING = "recalculating"
    VALIDATING = "validating"
    COMPLETED = "completed"
    REJECTED = "rejected"
    FAILED = "failed"
    VALIDATION_FAILED = "validation_failed"
    EXPIRED = "expired"


class SourceFileSummary(BaseModel):
    position: int
    filename: str
    size_bytes: int
    records: int
    earliest_date: date | None = None
    latest_date: date | None = None
    undated: int = 0
    invalid_dates: int = 0
    warnings: list[str] = Field(default_factory=list)


class UploadResponse(BaseModel):
    job_id: str
    status: JobStatus
    filename: str
    filenames: list[str] = Field(default_factory=list)
    source_count: int = 1


class JobResponse(BaseModel):
    job_id: str
    status: JobStatus
    filename: str
    created_at: datetime
    expires_at: datetime
    sources: list[SourceFileSummary] = Field(default_factory=list)
    source_count: int = 1
    inspection: WorkbookInspection | None = None
    warnings: list[str] = Field(default_factory=list)
    error: str | None = None
    process_summary: dict | None = None
    validation: ValidationReport | None = None


class JobStatusResponse(BaseModel):
    job_id: str
    status: JobStatus
    warnings: list[str] = Field(default_factory=list)
    error: str | None = None
    download_available: bool = False
    process_summary: dict | None = None
    validation: ValidationReport | None = None


class HealthResponse(BaseModel):
    status: str
    service: str
    version: str
    libreoffice_available: bool = True
    temp_root_writable: bool = True
