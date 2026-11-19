"""Integration tests for multi-workbook upload and merge."""

from __future__ import annotations

import time
from pathlib import Path

import openpyxl
import pytest
from fastapi.testclient import TestClient

from app.core.config import Settings
from app.main import create_app

XLSX_CONTENT_TYPE = (
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
)

pytestmark = [pytest.mark.integration, pytest.mark.slow]


def _upload_two(client: TestClient, path: Path):
    with path.open("rb") as first, path.open("rb") as second:
        return client.post(
            "/api/v1/workbooks",
            files=[
                ("files", ("first.xlsx", first, XLSX_CONTENT_TYPE)),
                ("files", ("second.xlsx", second, XLSX_CONTENT_TYPE)),
            ],
        )


@pytest.mark.lo
def test_merge_upload_preview_and_process(
    client: TestClient,
    reference_workbook_path: Path,
    tmp_path: Path,
    settings,
) -> None:
    response = _upload_two(client, reference_workbook_path)
    assert response.status_code == 202, response.text
    body = response.json()
    assert body["source_count"] == 2
    assert body["filenames"] == ["first.xlsx", "second.xlsx"]

    job_id = body["job_id"]
    job = client.get(f"/api/v1/jobs/{job_id}").json()
    assert job["source_count"] == 2
    assert len(job["sources"]) == 2
    assert sum(source["records"] for source in job["sources"]) == 2_376
    records = {
        summary["name"]: summary["records"]
        for summary in job["inspection"]["input_sheets"]
    }
    assert records == {
        "REGULAR '21": 470,
        "POS '21": 1_252,
        "NHTS'21": 300,
        "LIFETIME '21": 354,
    }
    assert any("duplicate SERIAL" in warning for warning in job["warnings"])

    combined = settings.temp_root / job_id / "combined.xlsx"
    combined_workbook = openpyxl.load_workbook(combined, data_only=False)
    try:
        for summary in job["inspection"]["input_sheets"]:
            worksheet = combined_workbook[summary["name"]]
            assert worksheet.max_row == summary["reference_row"]
            assert all(
                row <= summary["reference_row"] for row, _column in worksheet._cells
            )
    finally:
        combined_workbook.close()

    payload = {
        "start_date": "2026-09-01",
        "end_date": "2026-09-01",
    }
    response = client.post(f"/api/v1/jobs/{job_id}/preview", json=payload)
    assert response.status_code == 200, response.text
    preview = response.json()
    assert preview["totals"] == {
        "original": 2_376,
        "included": 94,
        "not_selected": 2_282,
        "code_excluded": 0,
        "uncoded": 0,
        "undated": 0,
        "invalid": 0,
    }

    response = client.post(f"/api/v1/jobs/{job_id}/process", json=payload)
    assert response.status_code == 202, response.text

    deadline = time.time() + 300
    status = None
    while time.time() < deadline:
        status = client.get(f"/api/v1/jobs/{job_id}/status").json()
        if status["status"] in {"completed", "validation_failed", "failed"}:
            break
        time.sleep(1)

    assert status is not None
    assert status["status"] == "completed", status
    assert status["validation"]["status"] == "pass"
    assert status["process_summary"]["totals"] == {
        "original": 2_376,
        "included": 94,
        "not_selected": 2_282,
        "code_excluded": 0,
        "uncoded": 0,
        "undated": 0,
        "invalid": 0,
    }

    response = client.get(f"/api/v1/jobs/{job_id}/downloads/included")
    assert response.status_code == 200, response.text
    assert "combined" in response.headers["content-disposition"]
    assert "filtered" in response.headers["content-disposition"]

    downloaded = tmp_path / "combined.xlsx"
    downloaded.write_bytes(response.content)
    workbook = openpyxl.load_workbook(downloaded, data_only=True)
    try:
        assert workbook["REGULAR '21"]["A4"].value is not None
        assert workbook["PHIC SUM"]["C10"].value is not None
    finally:
        workbook.close()

    assert client.get(f"/api/v1/jobs/{job_id}/downloads/excluded").status_code == 404


def test_incompatible_header_is_rejected(
    reference_workbook_path: Path,
    tmp_path: Path,
) -> None:
    modified_path = tmp_path / "modified.xlsx"
    workbook = openpyxl.load_workbook(reference_workbook_path)
    try:
        workbook["REGULAR '21"]["L3"] = "DIFFERENT HEADER"
        workbook.save(modified_path)
    finally:
        workbook.close()

    settings = Settings(
        temp_root=tmp_path / "jobs",
        cleanup_interval_seconds=3600,
    )
    with TestClient(create_app(settings), raise_server_exceptions=False) as client:
        with (
            reference_workbook_path.open("rb") as first,
            modified_path.open("rb") as second,
        ):
            response = client.post(
                "/api/v1/workbooks",
                files=[
                    ("files", ("first.xlsx", first, XLSX_CONTENT_TYPE)),
                    ("files", ("second.xlsx", second, XLSX_CONTENT_TYPE)),
                ],
            )

    assert response.status_code == 422, response.text
    assert response.json()["error"]["code"] == "workbook_structure"
    assert str(tmp_path) not in response.text
    assert not (tmp_path / "jobs").exists() or not list((tmp_path / "jobs").iterdir())


def test_incompatible_total_formula_reports_the_cell(
    reference_workbook_path: Path,
    total_range_mismatch_workbook: Path,
    tmp_path: Path,
) -> None:
    settings = Settings(
        temp_root=tmp_path / "jobs",
        cleanup_interval_seconds=3600,
    )
    with TestClient(create_app(settings), raise_server_exceptions=False) as client:
        with (
            reference_workbook_path.open("rb") as first,
            total_range_mismatch_workbook.open("rb") as second,
        ):
            response = client.post(
                "/api/v1/workbooks",
                files=[
                    ("files", ("first.xlsx", first, XLSX_CONTENT_TYPE)),
                    ("files", ("second.xlsx", second, XLSX_CONTENT_TYPE)),
                ],
            )

    assert response.status_code == 422, response.text
    body = response.json()
    assert body["error"]["code"] == "workbook_structure"
    message = body["error"]["message"]
    assert 'Workbook 2 of 2 ("second.xlsx")' in message
    assert 'Sheet "REGULAR \'21"' in message
    assert "L239" in message
    assert "=SUM(L4:L5)" in message
    assert "expected range L4:L238" in message
    assert "GRAND TOTAL row 239" in message
    assert "Errors:" in message
    assert "How to fix:" in message
    assert "Edit only the range inside SUM(...)" in message
    assert "\n" in message
    assert str(tmp_path) not in response.text
    assert not (tmp_path / "jobs").exists() or not list(
        (tmp_path / "jobs").iterdir()
    )


def test_too_many_files_are_rejected(tmp_path: Path) -> None:
    settings = Settings(
        temp_root=tmp_path / "jobs",
        max_merge_files=1,
        cleanup_interval_seconds=3600,
    )
    with TestClient(create_app(settings), raise_server_exceptions=False) as client:
        response = client.post(
            "/api/v1/workbooks",
            files=[
                ("files", ("first.xlsx", b"x", XLSX_CONTENT_TYPE)),
                ("files", ("second.xlsx", b"x", XLSX_CONTENT_TYPE)),
            ],
        )

    assert response.status_code == 400
    assert response.json()["error"]["code"] == "invalid_upload"


def test_total_upload_size_is_enforced(
    reference_workbook_path: Path,
    tmp_path: Path,
) -> None:
    settings = Settings(
        temp_root=tmp_path / "jobs",
        max_upload_mb=25,
        max_total_upload_mb=4,
        cleanup_interval_seconds=3600,
    )
    with TestClient(create_app(settings), raise_server_exceptions=False) as client:
        response = _upload_two(client, reference_workbook_path)

    assert response.status_code == 413
    assert response.json()["error"]["code"] == "upload_too_large"
    assert not (tmp_path / "jobs").exists() or not list((tmp_path / "jobs").iterdir())


@pytest.mark.lo
def test_merge_workdir_is_cleaned(
    reference_workbook_path: Path,
    tmp_path: Path,
) -> None:
    settings = Settings(
        temp_root=tmp_path / "jobs",
        cleanup_interval_seconds=3600,
    )
    with TestClient(create_app(settings), raise_server_exceptions=False) as client:
        response = _upload_two(client, reference_workbook_path)
        assert response.status_code == 202, response.text
        job_id = response.json()["job_id"]
        job_dir = settings.temp_root / job_id
        assert (job_dir / "combined.xlsx").exists()
        assert not (job_dir / "merge-work").exists()
