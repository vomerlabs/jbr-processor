"""Integration tests for the July/August 2026 monthly workbooks."""

from __future__ import annotations

import time
from datetime import date
from pathlib import Path

import pytest

from app.workbook.inspector_stream import inspect_workbook_stream
from app.workbook.io import load_workbook_safe
from app.workbook.merge import _validate_sources
from app.workbook.schema import REPORT_PERIOD_CELL, REPORT_SHEETS
from app.workbook.sources import SourceWorkbook
from app.workbook.split_plan import build_split_plan_from_index
from app.workbook.splitter import build_filtered_workbook

REFERENCE_DIR = Path(__file__).resolve().parents[3] / "reference" / "test"
JULY = REFERENCE_DIR / "07 july jbr 2026(1).xlsx"
AUGUST = REFERENCE_DIR / "08 august jbr 2026(2).xlsx"

XLSX_CONTENT_TYPE = (
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
)

pytestmark = [pytest.mark.integration, pytest.mark.slow]


def _require_fixtures() -> None:
    if not JULY.exists() or not AUGUST.exists():
        pytest.skip("July/August monthly workbooks are not present")


def _sources(first: Path, second: Path) -> list[SourceWorkbook]:
    sources: list[SourceWorkbook] = []
    for position, path in enumerate((first, second), start=1):
        inspection, _index = inspect_workbook_stream(path)
        sources.append(
            SourceWorkbook(
                position=position,
                filename=path.name,
                path=path,
                inspection=inspection,
            )
        )
    return sources


def test_monthly_workbooks_accept_row_subtotals() -> None:
    _require_fixtures()

    for path in (JULY, AUGUST):
        inspection, _index = inspect_workbook_stream(path)
        assert all(
            summary.total_range_mismatches == 0
            for summary in inspection.input_sheets
        )
        assert not any("total formula" in warning for warning in inspection.warnings)


def test_monthly_workbooks_merge_validation_passes_in_either_order() -> None:
    _require_fixtures()

    _validate_sources(_sources(JULY, AUGUST))
    _validate_sources(_sources(AUGUST, JULY))


def test_monthly_workbook_replaces_stale_period_label(tmp_path: Path) -> None:
    _require_fixtures()

    inspection, index = inspect_workbook_stream(AUGUST)
    plan = build_split_plan_from_index(
        index,
        inspection,
        start_date=date(2026, 9, 30),
        end_date=date(2026, 10, 29),
    )
    result = build_filtered_workbook(
        AUGUST, inspection, plan, tmp_path / "outputs"
    )

    workbook = load_workbook_safe(result.path, data_only=False)
    try:
        expected = "FOR THE PERIOD OF SEPTEMBER 30 - OCTOBER 29, 2026"
        for sheet_name in REPORT_SHEETS:
            assert workbook[sheet_name][REPORT_PERIOD_CELL].value == expected
    finally:
        workbook.close()


def _upload(client, first: Path, second: Path):
    with first.open("rb") as one, second.open("rb") as two:
        return client.post(
            "/api/v1/workbooks",
            files=[
                ("files", ("first.xlsx", one, XLSX_CONTENT_TYPE)),
                ("files", ("second.xlsx", two, XLSX_CONTENT_TYPE)),
            ],
        )


@pytest.mark.lo
@pytest.mark.parametrize(
    ("first", "second"),
    [(JULY, AUGUST), (AUGUST, JULY)],
    ids=["july-first", "august-first"],
)
def test_monthly_workbooks_merge(client, first: Path, second: Path) -> None:
    _require_fixtures()

    response = _upload(client, first, second)
    assert response.status_code == 202, response.text

    job = client.get(
        f"/api/v1/jobs/{response.json()['job_id']}"
    ).json()
    assert job["status"] == "ready"
    assert all(
        summary["total_range_mismatches"] == 0
        for summary in job["inspection"]["input_sheets"]
    )
    if first == AUGUST:
        assert any(
            "outside the first workbook's columns" in warning
            and "NM111" in warning
            for warning in job["warnings"]
        )
        regular = next(
            summary
            for summary in job["inspection"]["input_sheets"]
            if summary["name"] == "REGULAR '21"
        )
        assert regular["unexpected_column_values"] == 1


@pytest.mark.lo
def test_monthly_workbooks_process_and_validate(client) -> None:
    _require_fixtures()

    response = _upload(client, JULY, AUGUST)
    assert response.status_code == 202, response.text
    job_id = response.json()["job_id"]

    job = client.get(f"/api/v1/jobs/{job_id}").json()
    dates = [
        value
        for summary in job["inspection"]["input_sheets"]
        for value in (summary["earliest_date"], summary["latest_date"])
        if value is not None
    ]
    payload = {"start_date": min(dates), "end_date": max(dates)}

    response = client.post(f"/api/v1/jobs/{job_id}/process", json=payload)
    assert response.status_code == 202, response.text

    deadline = time.time() + 420
    status = None
    while time.time() < deadline:
        status = client.get(f"/api/v1/jobs/{job_id}/status").json()
        if status["status"] in {"completed", "validation_failed", "failed"}:
            break
        time.sleep(1)

    assert status is not None
    assert status["status"] == "completed", status
    assert status["validation"]["status"] == "pass"
