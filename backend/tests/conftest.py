"""Shared pytest fixtures."""

from __future__ import annotations

import os
from pathlib import Path

import openpyxl
import pytest
from fastapi.testclient import TestClient

from app.core.config import Settings
from app.main import create_app
from app.workbook.inspector import inspect_workbook

REPO_ROOT = Path(__file__).resolve().parents[2]
DEFAULT_REFERENCE = REPO_ROOT / "reference" / "JBR_WORKBOOK.xlsx"


@pytest.fixture(scope="session")
def reference_workbook_path() -> Path:
    configured = os.environ.get("JBR_REFERENCE_WORKBOOK")
    path = Path(configured) if configured else DEFAULT_REFERENCE
    if not path.exists():
        pytest.skip(f"Reference workbook not found at {path}")
    return path


@pytest.fixture(scope="session")
def reference_inspection(reference_workbook_path: Path):
    return inspect_workbook(reference_workbook_path)


@pytest.fixture
def total_range_mismatch_workbook(
    reference_workbook_path: Path, tmp_path: Path
) -> Path:
    """A reference copy whose compact REGULAR total ends too early."""

    path = tmp_path / "total-range-mismatch.xlsx"
    workbook = openpyxl.load_workbook(reference_workbook_path)
    try:
        workbook["REGULAR '21"]["L239"] = "=SUM(L4:L5)"
        workbook.save(path)
    finally:
        workbook.close()
    return path


@pytest.fixture
def grand_total_row_subtotal_workbook(
    reference_workbook_path: Path, tmp_path: Path
) -> Path:
    """A reference copy with a valid row subtotal on the grand-total row."""

    path = tmp_path / "grand-total-row-subtotal.xlsx"
    workbook = openpyxl.load_workbook(reference_workbook_path)
    try:
        workbook["REGULAR '21"]["AO239"] = "=SUM(AE239:AN239)"
        workbook.save(path)
    finally:
        workbook.close()
    return path


@pytest.fixture
def settings(tmp_path: Path) -> Settings:
    return Settings(
        temp_root=tmp_path / "jobs",
        cleanup_interval_seconds=3600,
        job_ttl_hours=4,
    )


@pytest.fixture
def client(settings: Settings):
    app = create_app(settings)
    with TestClient(app, raise_server_exceptions=False) as test_client:
        yield test_client


@pytest.fixture(scope="session")
def real_job(tmp_path_factory, reference_workbook_path: Path):
    """Upload the real workbook once and reuse the inspected job."""

    temp_root = tmp_path_factory.mktemp("real-jobs")
    settings = Settings(temp_root=temp_root, cleanup_interval_seconds=3600)
    app = create_app(settings)
    content_type = (
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
    with TestClient(app, raise_server_exceptions=False) as test_client:
        with reference_workbook_path.open("rb") as handle:
            response = test_client.post(
                "/api/v1/workbooks",
                files={"file": ("../../evil name.xlsx", handle, content_type)},
            )
        assert response.status_code == 202, response.text
        yield test_client, response.json(), settings
