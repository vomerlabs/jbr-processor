"""End-to-end process API test."""

from __future__ import annotations

import shutil
import time
from pathlib import Path

import openpyxl
import pytest

from app.core.security import sha256_file
from app.workbook.icd10 import parse_codes
from app.workbook.schema import REPORT_PERIOD_CELL, REPORT_SHEETS

XLSX_CONTENT_TYPE = (
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
)

pytestmark = [pytest.mark.integration, pytest.mark.slow, pytest.mark.lo]


@pytest.mark.skipif(
    shutil.which("soffice") is None,
    reason="LibreOffice is not installed",
)
def test_process_endpoint_one_day(
    client,
    reference_workbook_path: Path,
    settings,
    tmp_path: Path,
) -> None:
    with reference_workbook_path.open("rb") as handle:
        response = client.post(
            "/api/v1/workbooks",
            files={"file": ("workbook.xlsx", handle, XLSX_CONTENT_TYPE)},
        )
    assert response.status_code == 202, response.text
    job_id = response.json()["job_id"]

    response = client.post(
        f"/api/v1/jobs/{job_id}/process",
        json={
            "start_date": "2026-09-01",
            "end_date": "2026-09-01",
        },
    )
    assert response.status_code == 202, response.text
    assert response.json()["status"] == "processing"

    deadline = time.time() + 240
    status = None
    while time.time() < deadline:
        status = client.get(f"/api/v1/jobs/{job_id}/status").json()
        if status["status"] in {
            "completed",
            "validation_failed",
            "failed",
        }:
            break
        time.sleep(1)

    assert status is not None
    assert status["status"] == "completed", status
    assert status["download_available"] is True
    assert status["validation"]["status"] == "pass"
    summary = status["process_summary"]
    assert summary["totals"] == {
        "original": 1_188,
        "included": 47,
        "not_selected": 1_141,
        "code_excluded": 0,
        "uncoded": 0,
        "undated": 0,
        "invalid": 0,
    }
    assert summary["output"]["external_link_parts_removed"] == 4
    assert summary["output"]["injected_cells"] > 0

    assert sha256_file(
        settings.temp_root / job_id / "sources" / "source-001.xlsx"
    ) == sha256_file(reference_workbook_path)

    included_path = settings.temp_root / job_id / "outputs" / "included.xlsx"
    excluded_path = settings.temp_root / job_id / "outputs" / "excluded.xlsx"
    assert included_path.exists()
    assert not excluded_path.exists()

    response = client.get(f"/api/v1/jobs/{job_id}/downloads/included")
    assert response.status_code == 200, response.text
    assert response.headers["content-type"].startswith(
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
    assert "attachment" in response.headers["content-disposition"]
    assert "filtered" in response.headers["content-disposition"]
    assert len(response.content) > 10_000

    downloaded = tmp_path / "included.xlsx"
    downloaded.write_bytes(response.content)
    workbook = openpyxl.load_workbook(downloaded, data_only=True)
    try:
        assert workbook["PHIC SUM"]["C10"].value is not None
        assert workbook["CONSO SUM"]["C80"].value == workbook["NBB SUM"][
            "C91"
        ].value
        for sheet_name in REPORT_SHEETS:
            assert (
                workbook[sheet_name][REPORT_PERIOD_CELL].value
                == "FOR THE PERIOD OF SEPTEMBER 1, 2026"
            )
    finally:
        workbook.close()

    response = client.get(f"/api/v1/jobs/{job_id}/downloads/excluded")
    assert response.status_code == 404

    # A completed job can be reprocessed with a different date range.
    second_payload = {
        "start_date": "2026-09-02",
        "end_date": "2026-09-02",
    }
    preview = client.post(
        f"/api/v1/jobs/{job_id}/preview", json=second_payload
    ).json()
    response = client.post(f"/api/v1/jobs/{job_id}/process", json=second_payload)
    assert response.status_code == 202, response.text

    deadline = time.time() + 240
    second_status = None
    while time.time() < deadline:
        second_status = client.get(f"/api/v1/jobs/{job_id}/status").json()
        if second_status["status"] in {
            "completed",
            "validation_failed",
            "failed",
        }:
            break
        time.sleep(1)

    assert second_status is not None
    assert second_status["status"] == "completed", second_status
    assert second_status["process_summary"]["totals"] == preview["totals"]

    response = client.get(f"/api/v1/jobs/{job_id}/downloads/included")
    assert response.status_code == 200

    second_download = tmp_path / "included-second.xlsx"
    second_download.write_bytes(response.content)
    workbook = openpyxl.load_workbook(second_download, data_only=True)
    try:
        for sheet_name in REPORT_SHEETS:
            assert (
                workbook[sheet_name][REPORT_PERIOD_CELL].value
                == "FOR THE PERIOD OF SEPTEMBER 2, 2026"
            )
    finally:
        workbook.close()


@pytest.mark.skipif(
    shutil.which("soffice") is None,
    reason="LibreOffice is not installed",
)
def test_process_endpoint_with_icd10_filter(
    client,
    reference_workbook_path: Path,
    tmp_path: Path,
) -> None:
    with reference_workbook_path.open("rb") as handle:
        response = client.post(
            "/api/v1/workbooks",
            files={"file": ("workbook.xlsx", handle, XLSX_CONTENT_TYPE)},
        )
    assert response.status_code == 202, response.text
    job_id = response.json()["job_id"]

    payload = {
        "start_date": "2026-09-01",
        "end_date": "2026-09-30",
        "icd10_codes_by_sheet": {"REGULAR '21": ["A09.9"]},
    }
    response = client.post(f"/api/v1/jobs/{job_id}/process", json=payload)
    assert response.status_code == 202, response.text

    deadline = time.time() + 240
    status = None
    while time.time() < deadline:
        status = client.get(f"/api/v1/jobs/{job_id}/status").json()
        if status["status"] in {"completed", "validation_failed", "failed"}:
            break
        time.sleep(1)

    assert status is not None
    assert status["status"] == "completed", status
    assert status["validation"]["status"] == "pass"
    summary = status["process_summary"]
    assert summary["code_filter_active"] is True
    assert summary["totals"] == {
        "original": 1_188,
        "included": 976,
        "not_selected": 0,
        "code_excluded": 212,
        "uncoded": 0,
        "undated": 0,
        "invalid": 0,
    }
    sheets = {sheet["name"]: sheet for sheet in summary["sheets"]}
    assert sheets["REGULAR '21"]["selected_codes"] == ["A09.9"]
    assert sheets["REGULAR '21"]["included"] == 23
    assert sheets["POS '21"]["selected_codes"] == []
    assert sheets["POS '21"]["included"] == 626

    response = client.get(f"/api/v1/jobs/{job_id}/downloads/included")
    assert response.status_code == 200, response.text
    downloaded = tmp_path / "included.xlsx"
    downloaded.write_bytes(response.content)
    workbook = openpyxl.load_workbook(downloaded, data_only=False)
    try:
        regular = workbook["REGULAR '21"]
        for offset in range(sheets["REGULAR '21"]["included"]):
            value = regular.cell(row=4 + offset, column=3).value
            assert "A09.9" in set(parse_codes(value))
        pos = workbook["POS '21"]
        assert pos["A4"].value is not None
        assert pos["B4"].value is not None
    finally:
        workbook.close()


@pytest.mark.skipif(
    shutil.which("soffice") is None,
    reason="LibreOffice is not installed",
)
def test_downloads_blocked_before_processing(
    client,
    reference_workbook_path: Path,
) -> None:
    with reference_workbook_path.open("rb") as handle:
        response = client.post(
            "/api/v1/workbooks",
            files={"file": ("workbook.xlsx", handle, XLSX_CONTENT_TYPE)},
        )
    assert response.status_code == 202, response.text
    job_id = response.json()["job_id"]

    response = client.get(f"/api/v1/jobs/{job_id}/downloads/included")
    assert response.status_code == 409
    assert response.json()["error"]["code"] == "job_state"
