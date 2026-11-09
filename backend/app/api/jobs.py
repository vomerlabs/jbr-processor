"""Job inspection and status routes."""

from __future__ import annotations

from fastapi import APIRouter, Request

from app.schemas.job import (
    JobResponse,
    JobStatus,
    JobStatusResponse,
    SourceFileSummary,
)
from app.storage.job_store import Job
from app.workbook.sources import SourceWorkbook

router = APIRouter(prefix="/jobs", tags=["jobs"])


def _source_summary(source: SourceWorkbook) -> SourceFileSummary:
    inspection = source.inspection
    if inspection is None:
        return SourceFileSummary(
            position=source.position,
            filename=source.filename,
            size_bytes=source.size_bytes,
        )

    dates = [
        value
        for summary in inspection.input_sheets
        for value in (summary.earliest_date, summary.latest_date)
        if value is not None
    ]
    return SourceFileSummary(
        position=source.position,
        filename=source.filename,
        size_bytes=source.size_bytes,
        records=sum(summary.records for summary in inspection.input_sheets),
        earliest_date=min(dates) if dates else None,
        latest_date=max(dates) if dates else None,
        undated=sum(summary.undated for summary in inspection.input_sheets),
        invalid_dates=sum(summary.invalid_dates for summary in inspection.input_sheets),
        warnings=list(inspection.warnings),
    )


def _to_response(job: Job) -> JobResponse:
    return JobResponse(
        job_id=job.job_id,
        status=job.status,
        filename=job.filename,
        created_at=job.created_at,
        expires_at=job.expires_at,
        sources=[_source_summary(source) for source in job.sources],
        source_count=job.source_count,
        inspection=job.inspection,
        warnings=job.warnings,
        error=job.error,
        process_summary=job.process_summary,
        validation=job.validation,
    )


@router.get("/{job_id}", response_model=JobResponse)
def get_job(job_id: str, request: Request) -> JobResponse:
    store = request.app.state.job_store
    return _to_response(store.get(job_id))


@router.get("/{job_id}/status", response_model=JobStatusResponse)
def get_job_status(job_id: str, request: Request) -> JobStatusResponse:
    store = request.app.state.job_store
    job = store.get(job_id)
    return JobStatusResponse(
        job_id=job.job_id,
        status=job.status,
        warnings=job.warnings,
        error=job.error,
        download_available=(
            job.status == JobStatus.COMPLETED
            and job.validation is not None
            and job.validation.download_allowed
        ),
        process_summary=job.process_summary,
        validation=job.validation,
    )
