"""API tests for upload, inspection, and job lookup."""

from __future__ import annotations

import json
from pathlib import Path

import pytest
from fastapi.testclient import TestClient
from openpyxl import Workbook

from app.core.config import Settings
from app.core.security import sha256_file
from app.main import create_app

XLSX_CONTENT_TYPE = (
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
)


def test_health(client) -> None:
    response = client.get("/api/v1/health")
    assert response.status_code == 200
    body = response.json()
    assert body["status"] == "ok"
    assert isinstance(body["libreoffice_available"], bool)
    assert isinstance(body["temp_root_writable"], bool)


def test_heavy_work_semaphore_is_configured(client) -> None:
    assert client.app.state.job_semaphore is not None


def test_default_merge_file_limit_is_six(client) -> None:
    assert client.app.state.settings.max_merge_files == 6


def test_require_libreoffice_fails_startup(tmp_path: Path) -> None:
    settings = Settings(
        temp_root=tmp_path / "jobs",
        require_libreoffice=True,
        lo_binary="jbr-definitely-missing-soffice",
    )
    app = create_app(settings)
    with pytest.raises(RuntimeError):
        with TestClient(app):
            pass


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
    stored = settings.temp_root / job_id / "sources" / "source-001.xlsx"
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
            "start_date": "2026-09-01",
            "end_date": "2026-09-01",
        },
    )
    assert response.status_code == 200, response.text
    preview = response.json()
    assert preview["totals"] == {
        "original": 1_188,
        "included": 47,
        "not_selected": 1_141,
        "code_excluded": 0,
        "uncoded": 0,
        "undated": 0,
        "invalid": 0,
    }
    for sheet in preview["sheets"]:
        assert (
            sheet["included"]
            + sheet["not_selected"]
            + sheet["code_excluded"]
            + sheet["undated"]
            == sheet["original"]
        )

    response = client.post(
        f"/api/v1/jobs/{job_id}/preview",
        json={
            "start_date": "2026-09-30",
            "end_date": "2026-09-01",
        },
    )
    assert response.status_code == 422
    assert response.json()["error"]["code"] == "invalid_filter"


ALL_INPUT_SHEETS = ("REGULAR '21", "POS '21", "NHTS'21", "LIFETIME '21")


@pytest.mark.integration
def test_preview_per_sheet_icd10_filters(real_job) -> None:
    client, body, _ = real_job
    job_id = body["job_id"]

    response = client.post(
        f"/api/v1/jobs/{job_id}/preview",
        json={
            "start_date": "2026-09-01",
            "end_date": "2026-09-30",
            "icd10_codes_by_sheet": {
                name: ["A09.9"] for name in ALL_INPUT_SHEETS
            },
        },
    )
    assert response.status_code == 200, response.text
    preview = response.json()
    assert preview["code_filter_active"] is True
    assert preview["totals"] == {
        "original": 1_188,
        "included": 100,
        "not_selected": 0,
        "code_excluded": 1_088,
        "uncoded": 0,
        "undated": 0,
        "invalid": 0,
    }
    sheets = {sheet["name"]: sheet for sheet in preview["sheets"]}
    for name in ALL_INPUT_SHEETS:
        assert sheets[name]["selected_codes"] == ["A09.9"]

    response = client.post(
        f"/api/v1/jobs/{job_id}/preview",
        json={
            "start_date": "2026-09-01",
            "end_date": "2026-09-30",
            "icd10_codes_by_sheet": {"REGULAR '21": ["A09.9"]},
        },
    )
    assert response.status_code == 200, response.text
    preview = response.json()
    assert preview["totals"] == {
        "original": 1_188,
        "included": 976,
        "not_selected": 0,
        "code_excluded": 212,
        "uncoded": 0,
        "undated": 0,
        "invalid": 0,
    }
    sheets = {sheet["name"]: sheet for sheet in preview["sheets"]}
    assert sheets["REGULAR '21"]["included"] == 23
    assert sheets["REGULAR '21"]["code_excluded"] == 212
    assert sheets["REGULAR '21"]["selected_codes"] == ["A09.9"]
    assert sheets["POS '21"]["included"] == 626
    assert sheets["POS '21"]["selected_codes"] == []

    response = client.post(
        f"/api/v1/jobs/{job_id}/preview",
        json={
            "start_date": "2026-09-01",
            "end_date": "2026-09-30",
            "icd10_codes_by_sheet": {
                "REGULAR '21": ["A09.9"],
                "POS '21": ["J18.92"],
            },
        },
    )
    assert response.status_code == 200, response.text
    assert response.json()["totals"] == {
        "original": 1_188,
        "included": 419,
        "not_selected": 0,
        "code_excluded": 769,
        "uncoded": 0,
        "undated": 0,
        "invalid": 0,
    }

    response = client.post(
        f"/api/v1/jobs/{job_id}/preview",
        json={
            "start_date": "2026-09-01",
            "end_date": "2026-09-01",
            "icd10_codes_by_sheet": {
                name: ["A09.9"] for name in ALL_INPUT_SHEETS
            },
        },
    )
    assert response.status_code == 200, response.text
    assert response.json()["totals"] == {
        "original": 1_188,
        "included": 5,
        "not_selected": 1_141,
        "code_excluded": 42,
        "uncoded": 0,
        "undated": 0,
        "invalid": 0,
    }

    response = client.post(
        f"/api/v1/jobs/{job_id}/preview",
        json={
            "start_date": "2026-09-01",
            "end_date": "2026-09-30",
            "icd10_codes_by_sheet": {"REGULAR '21": ["not-a-code"]},
        },
    )
    assert response.status_code == 422
    assert response.json()["error"]["code"] == "invalid_filter"

    response = client.post(
        f"/api/v1/jobs/{job_id}/preview",
        json={
            "start_date": "2026-09-01",
            "end_date": "2026-09-30",
            "icd10_codes_by_sheet": {"REGULAR '21": ["11043"]},
        },
    )
    assert response.status_code == 422
    assert response.json()["error"]["code"] == "invalid_filter"

    response = client.post(
        f"/api/v1/jobs/{job_id}/preview",
        json={
            "start_date": "2026-09-01",
            "end_date": "2026-09-30",
            "icd10_codes_by_sheet": {"PHIC SUM": ["A09.9"]},
        },
    )
    assert response.status_code == 422
    assert response.json()["error"]["code"] == "invalid_filter"


@pytest.mark.integration
def test_process_rejects_unknown_icd10_code(real_job) -> None:
    client, body, _ = real_job
    response = client.post(
        f"/api/v1/jobs/{body['job_id']}/process",
        json={
            "start_date": "2026-09-01",
            "end_date": "2026-09-30",
            "icd10_codes_by_sheet": {"REGULAR '21": ["not-a-code"]},
        },
    )
    assert response.status_code == 422
    assert response.json()["error"]["code"] == "invalid_filter"


def test_excluded_download_route_is_removed(client) -> None:
    response = client.get(
        "/api/v1/jobs/aaaaaaaaaaaaaaaaaaaaaaaa/downloads/excluded"
    )
    assert response.status_code == 404


def test_legacy_undated_policy_field_is_ignored(real_job) -> None:
    client, body, _ = real_job
    response = client.post(
        f"/api/v1/jobs/{body['job_id']}/preview",
        json={
            "start_date": "2026-09-01",
            "end_date": "2026-09-01",
            "undated_policy": "included",
        },
    )
    assert response.status_code == 200, response.text
    assert "undated_policy" not in response.json()


@pytest.mark.integration
@pytest.mark.slow
def test_preview_uses_record_index(
    client,
    reference_workbook_path: Path,
    monkeypatch,
) -> None:
    with reference_workbook_path.open("rb") as handle:
        response = client.post(
            "/api/v1/workbooks",
            files={"file": ("workbook.xlsx", handle, XLSX_CONTENT_TYPE)},
        )
    assert response.status_code == 202, response.text
    job_id = response.json()["job_id"]

    import app.api.preview as preview_api

    def _unexpected(*args, **kwargs):
        raise AssertionError("preview must not load the workbook when an index exists")

    monkeypatch.setattr(preview_api, "load_workbook_safe", _unexpected)
    monkeypatch.setattr(preview_api, "build_split_plan", _unexpected)

    response = client.post(
        f"/api/v1/jobs/{job_id}/preview",
        json={"start_date": "2026-09-01", "end_date": "2026-09-30"},
    )
    assert response.status_code == 200, response.text
    assert response.json()["totals"]["original"] == 1_188
