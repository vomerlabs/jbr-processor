"""Workbook upload and inspection route."""

from __future__ import annotations

import logging
import os
from pathlib import Path

from fastapi import APIRouter, File, Request, UploadFile
from fastapi.concurrency import run_in_threadpool

from app.core.errors import (
    AppError,
    ProcessingError,
    UploadTooLargeError,
    UploadValidationError,
)
from app.core.logging import log_event
from app.core.perf import phase_timer
from app.core.security import (
    sha256_file,
    validate_upload_metadata,
    validate_xlsx_package,
)
from app.schemas.job import JobStatus, UploadResponse
from app.workbook.inspector_stream import inspect_workbook_stream
from app.workbook.merge import merge_workbooks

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


def _source_error(exc: AppError, position: int, total: int) -> AppError:
    return type(exc)(f"Workbook {position} of {total}: {exc.message}")


@router.post("", response_model=UploadResponse, status_code=202)
async def upload_workbooks(
    request: Request,
    files: list[UploadFile] | None = File(default=None),
    file: UploadFile | None = File(default=None),
) -> UploadResponse:
    settings = request.app.state.settings
    store = request.app.state.job_store

    uploads = [*(files or []), *([file] if file is not None else [])]
    if not uploads:
        raise UploadValidationError("Choose at least one .xlsx workbook to upload.")
    if len(uploads) > settings.max_merge_files:
        raise UploadValidationError(
            f"Upload at most {settings.max_merge_files} workbooks at a time."
        )

    job_id: str | None = None
    try:
        filenames: list[str] = []
        for position, upload in enumerate(uploads, start=1):
            try:
                filenames.append(
                    validate_upload_metadata(
                        upload.filename, upload.content_type, settings
                    )
                )
            except AppError as exc:
                raise _source_error(exc, position, len(uploads)) from exc

        job = store.create(filenames)
        job_id = job.job_id

        total_bytes = 0
        for source, upload in zip(job.sources, uploads, strict=True):
            size_bytes = await _save_upload(
                upload, source.path, settings.max_upload_bytes
            )
            total_bytes += size_bytes
            if total_bytes > settings.max_total_upload_bytes:
                raise UploadTooLargeError(
                    "The combined upload exceeds the supported total size limit."
                )
            source.size_bytes = size_bytes
            source.checksum = sha256_file(source.path)
            validate_xlsx_package(source.path, settings)

        store.update(job.job_id, status=JobStatus.INSPECTING)

        for source in job.sources:
            with phase_timer(
                logger,
                "inspect_source",
                job_id=job.job_id,
                count=source.position,
                size_bytes=source.size_bytes,
            ):
                async with request.app.state.job_semaphore:
                    inspection, record_index = await run_in_threadpool(
                        inspect_workbook_stream, source.path
                    )
            if sha256_file(source.path) != source.checksum:
                raise ProcessingError(
                    f"Workbook {source.position} changed during inspection."
                )
            source.inspection = inspection
            source.record_index = record_index

        if len(job.sources) == 1:
            source = job.sources[0]
            assert source.inspection is not None
            store.update(
                job.job_id,
                status=JobStatus.READY,
                combined_path=source.path,
                inspection=source.inspection,
                record_index=source.record_index,
                warnings=list(source.inspection.warnings),
            )
            log_event(
                logger,
                "workbook_inspected",
                job_id=job.job_id,
                status=JobStatus.READY.value,
                size_bytes=total_bytes,
            )
        else:
            with phase_timer(
                logger,
                "merge_workbooks",
                job_id=job.job_id,
                count=len(job.sources),
                size_bytes=total_bytes,
            ):
                async with request.app.state.job_semaphore:
                    merge_result = await run_in_threadpool(
                        merge_workbooks,
                        job.sources,
                        job.directory / "combined.xlsx",
                        job.directory / "merge-work",
                        settings.libreoffice_profile_root,
                        settings=settings,
                        lo_binary=settings.lo_binary,
                        lo_timeout_seconds=settings.lo_timeout_seconds,
                        job_id=job.job_id,
                    )
            records = sum(
                summary.records for summary in merge_result.inspection.input_sheets
            )
            store.update(
                job.job_id,
                status=JobStatus.READY,
                combined_path=merge_result.path,
                inspection=merge_result.inspection,
                record_index=merge_result.record_index,
                merge_fingerprints=merge_result.merge_fingerprints,
                warnings=list(
                    dict.fromkeys(
                        [
                            *merge_result.inspection.warnings,
                            *merge_result.warnings,
                        ]
                    )
                ),
            )
            log_event(
                logger,
                "workbooks_merged",
                job_id=job.job_id,
                status=JobStatus.READY.value,
                count=records,
                size_bytes=total_bytes,
            )

        return UploadResponse(
            job_id=job.job_id,
            status=JobStatus.READY,
            filename=job.filename,
            filenames=[source.filename for source in job.sources],
            source_count=job.source_count,
        )
    except AppError:
        if job_id is not None:
            store.delete(job_id)
        raise
    except Exception as exc:
        if job_id is not None:
            store.delete(job_id)
        logger.exception("workbook_inspection_failed")
        raise ProcessingError("The workbook could not be inspected.") from exc
    finally:
        for upload in uploads:
            await upload.close()
