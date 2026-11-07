"""Workbook upload and inspection route."""

from __future__ import annotations

import logging
import os
from pathlib import Path

from fastapi import APIRouter, File, Request, UploadFile
from fastapi.concurrency import run_in_threadpool

from app.core.errors import AppError, ProcessingError, UploadTooLargeError
from app.core.logging import log_event
from app.core.security import (
    sha256_file,
    validate_upload_metadata,
    validate_xlsx_package,
)
from app.schemas.job import JobStatus, UploadResponse
from app.workbook.inspector import inspect_workbook

router = APIRouter(prefix="/workbooks", tags=["workbooks"])
logger = logging.getLogger(__name__)


async def _save_upload(upload: UploadFile, destination: Path, max_bytes: int) -> int:
    total = 0
    try:
        with destination.open("wb") as handle:
            while True:
                chunk = await upload.read(1024 * 1024)
                if not chunk:
                    break
                total += len(chunk)
                if total > max_bytes:
                    raise UploadTooLargeError(
                        "The workbook exceeds the supported upload size limit."
                    )
                handle.write(chunk)
        os.chmod(destination, 0o600)
    finally:
        await upload.close()
    return total


@router.post("", response_model=UploadResponse, status_code=202)
async def upload_workbook(
    request: Request,
    file: UploadFile = File(...),
) -> UploadResponse:
    settings = request.app.state.settings
    store = request.app.state.job_store

    filename = validate_upload_metadata(file.filename, file.content_type, settings)
    job = store.create(filename)

    try:
        size_bytes = await _save_upload(file, job.source_path, settings.max_upload_bytes)
        validate_xlsx_package(job.source_path, settings)

        checksum_before = sha256_file(job.source_path)
        store.update(job.job_id, status=JobStatus.INSPECTING)
        inspection = await run_in_threadpool(inspect_workbook, job.source_path)
        checksum_after = sha256_file(job.source_path)

        if checksum_before != checksum_after:
            raise ProcessingError("The uploaded workbook changed during inspection.")

        store.update(
            job.job_id,
            status=JobStatus.READY,
            inspection=inspection,
            warnings=inspection.warnings,
        )
        log_event(
            logger,
            "workbook_inspected",
            job_id=job.job_id,
            status=JobStatus.READY.value,
            size_bytes=size_bytes,
        )
        return UploadResponse(
            job_id=job.job_id,
            status=JobStatus.READY,
            filename=filename,
        )
    except AppError:
        store.delete(job.job_id)
        raise
    except Exception as exc:
        store.delete(job.job_id)
        logger.exception("workbook_inspection_failed")
        raise ProcessingError("The workbook could not be inspected.") from exc
