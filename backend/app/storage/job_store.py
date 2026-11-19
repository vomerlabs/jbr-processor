"""Ephemeral in-memory job metadata and per-job storage."""

from __future__ import annotations

import shutil
import threading
from collections.abc import Sequence
from dataclasses import dataclass, field
from datetime import UTC, datetime, timedelta
from pathlib import Path

from app.core.config import Settings
from app.core.errors import JobExpiredError, JobNotFoundError
from app.core.security import JOB_ID_RE, new_job_id, validate_job_id
from app.schemas.job import JobStatus
from app.schemas.validation import ValidationReport
from app.schemas.workbook import WorkbookInspection
from app.workbook.records import WorkbookRecordIndex
from app.workbook.sources import SourceWorkbook


@dataclass
class Job:
    job_id: str
    filename: str
    directory: Path
    status: JobStatus
    created_at: datetime
    updated_at: datetime
    expires_at: datetime
    sources: list[SourceWorkbook] = field(default_factory=list)
    combined_path: Path | None = None
    inspection: WorkbookInspection | None = None
    record_index: WorkbookRecordIndex | None = None
    merge_fingerprints: dict[str, list[str]] | None = None
    warnings: list[str] = field(default_factory=list)
    error: str | None = None
    start_date: str | None = None
    end_date: str | None = None
    included_path: Path | None = None
    process_summary: dict | None = None
    validation: ValidationReport | None = None

    @property
    def source_count(self) -> int:
        return len(self.sources)

    @property
    def source_paths(self) -> list[Path]:
        return [source.path for source in self.sources]

    @property
    def source_path(self) -> Path:
        if self.combined_path is not None:
            return self.combined_path
        if not self.sources:
            raise RuntimeError("The job has no source workbook.")
        return self.sources[0].path


class JobStore:
    """Thread-safe job registry backed by temporary directories."""

    def __init__(self, settings: Settings) -> None:
        self.settings = settings
        self.root = settings.temp_root
        self.root.mkdir(parents=True, exist_ok=True)
        self._jobs: dict[str, Job] = {}
        self._lock = threading.RLock()

    def create(self, filenames: str | Sequence[str]) -> Job:
        normalized = [filenames] if isinstance(filenames, str) else list(filenames)
        if not normalized:
            raise ValueError("At least one filename is required.")

        job_id = new_job_id()
        directory = self.root / job_id
        directory.mkdir(mode=0o700, parents=False, exist_ok=False)

        sources_dir = directory / "sources"
        sources_dir.mkdir(mode=0o700, parents=False, exist_ok=False)
        sources = [
            SourceWorkbook(
                position=index,
                filename=filename,
                path=sources_dir / f"source-{index:03d}.xlsx",
            )
            for index, filename in enumerate(normalized, start=1)
        ]

        now = datetime.now(UTC)
        job = Job(
            job_id=job_id,
            filename=normalized[0],
            directory=directory,
            status=JobStatus.UPLOADED,
            created_at=now,
            updated_at=now,
            expires_at=now + timedelta(seconds=self.settings.job_ttl_seconds),
            sources=sources,
        )
        with self._lock:
            self._jobs[job_id] = job
        return job

    def get(self, job_id: str) -> Job:
        validate_job_id(job_id)
        with self._lock:
            job = self._jobs.get(job_id)
            if job is None:
                raise JobNotFoundError("The job was not found. Upload the workbook again.")
            if job.expires_at <= datetime.now(UTC):
                job.status = JobStatus.EXPIRED
                raise JobExpiredError("This job has expired. Upload the workbook again.")
            return job

    def update(self, job_id: str, **fields) -> Job:
        with self._lock:
            job = self.get(job_id)
            for key, value in fields.items():
                if not hasattr(job, key):
                    raise AttributeError(f"Unknown job field: {key}")
                setattr(job, key, value)
            job.updated_at = datetime.now(UTC)
            return job

    def delete(self, job_id: str) -> None:
        with self._lock:
            job = self._jobs.pop(job_id, None)
        if job is not None:
            shutil.rmtree(job.directory, ignore_errors=True)

    def cleanup_expired(self) -> int:
        now = datetime.now(UTC)
        with self._lock:
            expired = [
                job.job_id
                for job in self._jobs.values()
                if job.expires_at <= now or job.status == JobStatus.EXPIRED
            ]
        for job_id in expired:
            self.delete(job_id)
        return len(expired)

    def cleanup_orphans(self) -> int:
        """Remove job directories left behind by a previous process.

        Job metadata is in-memory, so after a restart every directory under the
        temp root is orphaned. Only names that match the generated job-id shape
        are removed; unrelated directories and symlinks are left alone.
        """

        removed = 0
        with self._lock:
            active = set(self._jobs)
        for entry in self.root.iterdir():
            if entry.name in active or entry.is_symlink():
                continue
            if entry.name == "libreoffice-profiles" and entry.is_dir():
                for profile in entry.iterdir():
                    if (
                        profile.is_dir()
                        and not profile.is_symlink()
                        and profile.name.startswith("lo-profile-")
                    ):
                        shutil.rmtree(profile, ignore_errors=True)
                        removed += 1
                continue
            if entry.is_dir() and JOB_ID_RE.fullmatch(entry.name):
                shutil.rmtree(entry, ignore_errors=True)
                removed += 1
        return removed

    def count(self) -> int:
        with self._lock:
            return len(self._jobs)
