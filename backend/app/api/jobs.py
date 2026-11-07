"""Job inspection and status routes."""

from __future__ import annotations

from fastapi import APIRouter, Request

from app.schemas.job import JobResponse, JobStatus, JobStatusResponse
from app.storage.job_store import Job

router = APIRouter(prefix="/jobs", tags=["jobs"])


def _to_response(job: Job) -> JobResponse:
    return JobResponse(
        job_id=job.job_id,
        status=job.status,
        filename=job.filename,
        created_at=job.created_at,
        expires_at=job.expires_at,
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
