"""Asynchronous processing endpoint."""

from __future__ import annotations

import asyncio
import logging

from fastapi import APIRouter, Request
from fastapi.concurrency import run_in_threadpool

from app.core.errors import AppError, JobStateError, ProcessingError
from app.core.logging import log_event
from app.core.security import sha256_file
from app.schemas.job import JobStatus, JobStatusResponse
from app.schemas.processing import PreviewRequest
from app.schemas.validation import (
    ValidationCheck,
    ValidationCheckStatus,
    ValidationReport,
    ValidationStatus,
)
from app.workbook.classifier import validate_range
from app.workbook.io import load_workbook_safe
from app.workbook.pipeline import process_workbook
from app.workbook.split_plan import build_split_plan
from app.workbook.validator import validate_outputs

router = APIRouter(prefix="/jobs", tags=["processing"])
logger = logging.getLogger(__name__)


def _process_summary(plan, result, validation: ValidationReport) -> dict:
    return {
        "mode": plan.mode.value,
        "start_date": plan.start_date.isoformat(),
        "end_date": plan.end_date.isoformat(),
        "undated_policy": plan.undated_policy.value,
        "validation_status": validation.status.value,
        "totals": {
            "original": plan.original_total,
            "included": plan.included_total,
            "excluded": plan.excluded_total,
            "undated": plan.undated_total,
            "invalid": plan.invalid_total,
        },
        "sheets": [
            {
                "name": sheet.sheet,
                "original": sheet.original_count,
                "included": sheet.included_count,
                "excluded": sheet.excluded_count,
                "undated": sheet.undated_count,
                "invalid": sheet.invalid_count,
            }
            for sheet in plan.sheets
        ],
        "included": {
            "report_formula_rewrites": result.build.included.report_formula_rewrites,
            "external_replacements": result.build.included.external_replacements,
            "external_link_parts_removed": result.build.included.external_link_parts_removed,
            "injected_cells": result.included.injected_cells,
        },
        "excluded": {
            "report_formula_rewrites": result.build.excluded.report_formula_rewrites,
            "external_replacements": result.build.excluded.external_replacements,
            "external_link_parts_removed": result.build.excluded.external_link_parts_removed,
            "injected_cells": result.excluded.injected_cells,
        },
    }


async def _run_processing(app, job_id: str, payload: PreviewRequest) -> None:
    store = app.state.job_store
    settings = app.state.settings

    try:
        job = store.get(job_id)

        def _work():
            checksum_before = sha256_file(job.source_path)
            workbook = load_workbook_safe(job.source_path, data_only=False)
            try:
                plan = build_split_plan(
                    workbook,
                    job.inspection,
                    mode=payload.mode,
                    start_date=payload.start_date,
                    end_date=payload.end_date,
                    undated_policy=payload.undated_policy,
                )
            finally:
                workbook.close()

            result = process_workbook(
                job.source_path,
                job.inspection,
                plan,
                job.directory / "outputs",
                settings.libreoffice_profile_root,
                lo_binary=settings.lo_binary,
                lo_timeout_seconds=settings.lo_timeout_seconds,
            )

            try:
                validation = validate_outputs(
                    job.source_path,
                    job.inspection,
                    plan,
                    result.build,
                    checksum_before,
                    numeric_tolerance=settings.validation_numeric_tolerance,
                )
            except Exception:
                logger.exception("output_validation_failed")
                validation = ValidationReport(
                    status=ValidationStatus.FAIL,
                    checks=[
                        ValidationCheck(
                            name="validation_error",
                            status=ValidationCheckStatus.FAIL,
                            message="Output validation could not be completed.",
                        )
                    ],
                    summary={"checks": 1, "failed": 1, "warnings": 0},
                )

            return plan, result, validation

        plan, result, validation = await run_in_threadpool(_work)

        if validation.status == ValidationStatus.FAIL:
            store.update(
                job_id,
                status=JobStatus.VALIDATION_FAILED,
                included_path=result.included.path,
                excluded_path=result.excluded.path,
                process_summary=_process_summary(plan, result, validation),
                validation=validation,
                error="Output validation failed. Downloads are blocked.",
            )
            log_event(
                logger,
                "validation_failed",
                job_id=job_id,
                status=JobStatus.VALIDATION_FAILED.value,
                count=plan.included_total,
            )
        else:
            store.update(
                job_id,
                status=JobStatus.COMPLETED,
                included_path=result.included.path,
                excluded_path=result.excluded.path,
                process_summary=_process_summary(plan, result, validation),
                validation=validation,
                error=None,
            )
            log_event(
                logger,
                "processing_completed",
                job_id=job_id,
                status=JobStatus.COMPLETED.value,
                count=plan.included_total,
            )
    except AppError as exc:
        store.update(job_id, status=JobStatus.FAILED, error=exc.message)
        log_event(
            logger,
            "processing_failed",
            job_id=job_id,
            status=JobStatus.FAILED.value,
            error_type=type(exc).__name__,
        )
    except Exception:
        logger.exception("processing_failed")
        store.update(job_id, status=JobStatus.FAILED, error="Processing failed.")


@router.post(
    "/{job_id}/process",
    response_model=JobStatusResponse,
    status_code=202,
)
async def process_job(
    job_id: str,
    payload: PreviewRequest,
    request: Request,
) -> JobStatusResponse:
    store = request.app.state.job_store
    job = store.get(job_id)

    if job.inspection is None:
        raise ProcessingError("The workbook has not been inspected yet.")
    if job.status not in {
        JobStatus.READY,
        JobStatus.FAILED,
        JobStatus.VALIDATION_FAILED,
    }:
        raise JobStateError("The job is not ready for processing.")

    validate_range(payload.start_date, payload.end_date)

    store.update(
        job_id,
        status=JobStatus.PROCESSING,
        filter_mode=payload.mode.value,
        start_date=payload.start_date.isoformat(),
        end_date=payload.end_date.isoformat(),
        undated_policy=payload.undated_policy.value,
        included_path=None,
        excluded_path=None,
        process_summary=None,
        validation=None,
        error=None,
    )

    task = asyncio.create_task(_run_processing(request.app, job_id, payload))
    tasks: set[asyncio.Task] = request.app.state.tasks
    tasks.add(task)
    task.add_done_callback(tasks.discard)

    return JobStatusResponse(
        job_id=job_id,
        status=JobStatus.PROCESSING,
        warnings=job.warnings,
        error=None,
        download_available=False,
        process_summary=None,
    )
