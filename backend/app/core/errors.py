"""Typed application errors.

Errors carry a stable machine-readable code and a safe user-facing message.
Tracebacks, filesystem paths, and cell values must never leak through these
objects.
"""

from __future__ import annotations

from typing import Any


class AppError(Exception):
    code = "app_error"
    status_code = 400

    def __init__(
        self,
        message: str | None = None,
        *,
        details: dict[str, Any] | None = None,
    ) -> None:
        self.message = message or "The request could not be completed."
        self.details = details or {}
        super().__init__(self.message)


class UploadValidationError(AppError):
    code = "invalid_upload"
    status_code = 400


class UploadTooLargeError(AppError):
    code = "upload_too_large"
    status_code = 413


class WorkbookStructureError(AppError):
    code = "workbook_structure"
    status_code = 422


class InvalidDateValueError(AppError):
    code = "invalid_date"
    status_code = 422


class FilterError(AppError):
    code = "invalid_filter"
    status_code = 422


class UndatedRecordsError(AppError):
    code = "undated_records"
    status_code = 422


class JobNotFoundError(AppError):
    code = "job_not_found"
    status_code = 404


class JobExpiredError(AppError):
    code = "job_expired"
    status_code = 410


class JobStateError(AppError):
    code = "job_state"
    status_code = 409


class ProcessingError(AppError):
    code = "processing_error"
    status_code = 500
