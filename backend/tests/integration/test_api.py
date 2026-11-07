"""API tests for upload, inspection, and job lookup."""

from __future__ import annotations

import json
from pathlib import Path

import pytest
from openpyxl import Workbook

from app.core.security import sha256_file

XLSX_CONTENT_TYPE = (
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
)


def test_health(client) -> None:
    response = client.get("/api/v1/health")
    assert response.status_code == 200
    assert response.json()["status"] == "ok"


def test_unknown_job_returns_safe_404(client) -> None:
    response = client.get("/api/v1/jobs/aaaaaaaaaaaaaaaaaaaaaaaa")
    assert response.status_code == 404
    body = response.json()
    assert body["error"]["code"] == "job_not_found"
    assert "path" not in json.dumps(body).lower()


def test_invalid_extension_is_rejected(client) -> None:
    response = client.post(
        "/api/v1/workbooks",
        files={"file": ("report.txt", b"not excel", "text/plain")},
    )
    assert response.status_code == 400
    assert response.json()["error"]["code"] == "invalid_upload"


def test_corrupt_zip_is_rejected(client) -> None:
    response = client.post(
        "/api/v1/workbooks",
        files={"file": ("report.xlsx", b"not a zip", XLSX_CONTENT_TYPE)},
    )
    assert response.status_code == 400
    assert response.json()["error"]["code"] == "invalid_upload"


def test_missing_expected_sheets_are_rejected(client, tmp_path: Path) -> None:
    workbook_path = tmp_path / "wrong.xlsx"
    workbook = Workbook()
    workbook.active.title = "Sheet1"
    workbook.save(workbook_path)

    with workbook_path.open("rb") as handle:
        response = client.post(
            "/api/v1/workbooks",
            files={"file": ("wrong.xlsx", handle, XLSX_CONTENT_TYPE)},
        )

    assert response.status_code == 422
    body = response.json()
    assert body["error"]["code"] == "workbook_structure"
    assert "missing expected sheets" in body["error"]["message"]


@pytest.mark.integration
@pytest.mark.slow
def test_upload_and_inspect_real_workbook(real_job, reference_workbook_path: Path) -> None:
    client, body, settings = real_job

    assert body["status"] == "ready"
    assert body["filename"] == "evil name.xlsx"
    assert "/" not in body["filename"]
    assert ".." not in body["filename"]

    job_id = body["job_id"]
    job_response = client.get(f"/api/v1/jobs/{job_id}")
    assert job_response.status_code == 200
    job = job_response.json()
    assert job["status"] == "ready"
    assert job["inspection"]["formula_inventory"]["total"] == 121_800
    assert job["inspection"]["formula_inventory"]["external_formula_cells"] == 13

    status_response = client.get(f"/api/v1/jobs/{job_id}/status")
    assert status_response.status_code == 200
    assert status_response.json()["download_available"] is False

    # The stored source is byte-identical to the upload and the original.
    stored = settings.temp_root / job_id / "source.xlsx"
    assert stored.exists()
    assert sha256_file(stored) == sha256_file(reference_workbook_path)

    serialized = job_response.text
    assert "Serrano" not in serialized
    assert "Desktop" not in serialized
    assert "/home/" not in serialized
    assert "C:\\" not in serialized


@pytest.mark.integration
def test_preview_counts(real_job) -> None:
    client, body, _ = real_job
    job_id = body["job_id"]

    response = client.post(
        f"/api/v1/jobs/{job_id}/preview",
        json={
            "mode": "include_range",
            "start_date": "2026-09-01",
            "end_date": "2026-09-01",
            "undated_policy": "require_review",
        },
    )
    assert response.status_code == 200, response.text
    preview = response.json()
    assert preview["requires_review"] is False
    assert preview["totals"] == {
        "original": 1_188,
        "included": 47,
        "excluded": 1_141,
        "undated": 0,
        "invalid": 0,
    }
    for sheet in preview["sheets"]:
        assert sheet["included"] + sheet["excluded"] == sheet["original"]

    response = client.post(
        f"/api/v1/jobs/{job_id}/preview",
        json={
            "mode": "exclude_range",
            "start_date": "2026-09-01",
            "end_date": "2026-09-30",
            "undated_policy": "require_review",
        },
    )
    assert response.status_code == 200
    excluded_preview = response.json()
    assert excluded_preview["totals"]["included"] == 0
    assert excluded_preview["totals"]["excluded"] == 1_188

    response = client.post(
        f"/api/v1/jobs/{job_id}/preview",
        json={
            "mode": "include_range",
            "start_date": "2026-09-30",
            "end_date": "2026-09-01",
            "undated_policy": "require_review",
        },
    )
    assert response.status_code == 422
    assert response.json()["error"]["code"] == "invalid_filter"
