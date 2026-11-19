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

    job = store.create(["workbook.xlsx"])
    assert job.directory.exists()
    assert job.source_count == 1
    assert job.sources[0].path == job.directory / "sources" / "source-001.xlsx"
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


def test_job_multiple_sources(tmp_path: Path) -> None:
    store = JobStore(Settings(temp_root=tmp_path / "jobs"))
    job = store.create(["first.xlsx", "second.xlsx"])

    assert job.source_count == 2
    assert [source.position for source in job.sources] == [1, 2]
    assert [source.filename for source in job.sources] == ["first.xlsx", "second.xlsx"]
    assert job.source_paths == [
        job.directory / "sources" / "source-001.xlsx",
        job.directory / "sources" / "source-002.xlsx",
    ]


def test_cleanup_orphans_removes_old_jobs_and_profiles(tmp_path: Path) -> None:
    store = JobStore(Settings(temp_root=tmp_path / "jobs"))

    orphan = store.root / ("a" * 32)
    orphan.mkdir()
    profile = store.root / "libreoffice-profiles" / "lo-profile-old"
    profile.mkdir(parents=True)
    unrelated = store.root / "not-a-job"
    unrelated.mkdir()
    outside = tmp_path / "outside"
    outside.mkdir()
    link = store.root / ("b" * 32)
    link.symlink_to(outside, target_is_directory=True)

    assert store.cleanup_orphans() == 2
    assert not orphan.exists()
    assert not profile.exists()
    assert unrelated.exists()
    assert link.is_symlink()
