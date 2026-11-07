"""Unit tests for ephemeral job storage."""

from __future__ import annotations

from datetime import UTC, datetime, timedelta
from pathlib import Path

import pytest

from app.core.config import Settings
from app.core.errors import JobExpiredError, JobNotFoundError
from app.storage.job_store import JobStore


def test_job_expiry_and_cleanup(tmp_path: Path) -> None:
    settings = Settings(temp_root=tmp_path / "jobs")
    store = JobStore(settings)

    job = store.create("workbook.xlsx")
    assert job.directory.exists()
    assert store.count() == 1

    job.expires_at = datetime.now(UTC) - timedelta(seconds=1)
    with pytest.raises(JobExpiredError):
        store.get(job.job_id)

    assert store.cleanup_expired() == 1
    assert store.count() == 0
    assert not job.directory.exists()


def test_unknown_job(tmp_path: Path) -> None:
    store = JobStore(Settings(temp_root=tmp_path / "jobs"))
    with pytest.raises(JobNotFoundError):
        store.get("a" * 32)
