"""Protected output downloads."""

from __future__ import annotations

from pathlib import Path

from fastapi import APIRouter, Request
from fastapi.responses import FileResponse

from app.core.errors import JobStateError, ProcessingError
from app.core.security import XLSX_CONTENT_TYPE, ensure_within, sanitize_filename
from app.schemas.job import JobStatus

router = APIRouter(prefix="/jobs", tags=["downloads"])


def _download(request: Request, job_id: str, kind: str) -> FileResponse:
    store = request.app.state.job_store
    settings = request.app.state.settings
    job = store.get(job_id)

    if (
        job.status != JobStatus.COMPLETED
        or job.validation is None
        or not job.validation.download_allowed
    ):
        raise JobStateError(
            "Downloads are available only after output validation passes."
        )

    path = job.included_path if kind == "included" else job.excluded_path
    if path is None or not path.exists():
        raise ProcessingError("The requested output is not available.")

    ensure_within(path, job.directory)

    stem = sanitize_filename(
        f"{Path(job.filename).stem}.xlsx", settings.max_filename_length
    )
    if stem.lower().endswith(".xlsx"):
        stem = stem[:-5]
    start = job.start_date or "start"
    end = job.end_date or "end"
    filename = sanitize_filename(
        f"{stem}_{kind}_{start}_{end}.xlsx", settings.max_filename_length
    )

    return FileResponse(
        path=path,
        media_type=XLSX_CONTENT_TYPE,
        filename=filename,
    )


@router.get("/{job_id}/downloads/included", response_class=FileResponse)
def download_included(job_id: str, request: Request) -> FileResponse:
    return _download(request, job_id, "included")


@router.get("/{job_id}/downloads/excluded", response_class=FileResponse)
def download_excluded(job_id: str, request: Request) -> FileResponse:
    return _download(request, job_id, "excluded")
