"""Integration tests for the padded June/July template variant."""

from __future__ import annotations

import time
from datetime import date, datetime
from pathlib import Path

import openpyxl
import pytest

from app.workbook.inspector import inspect_workbook

REFERENCE_DIR = Path(__file__).resolve().parents[3] / "reference"
JUNE = REFERENCE_DIR / "06 JBR HOSPITAL BILL JUNE 2026.xlsx"
JULY = REFERENCE_DIR / "07 JBR HOSPITAL BILL JULY 2026.xlsx"

XLSX_CONTENT_TYPE = (
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
)

pytestmark = [pytest.mark.integration, pytest.mark.slow]


def _as_date(value: object) -> date:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, str):
        for fmt in ("%m/%d/%y", "%m/%d/%Y"):
            try:
                return datetime.strptime(value.strip(), fmt).date()
            except ValueError:
                continue
    raise AssertionError(f"Unexpected DATE TRANSMITTED value: {value!r}")


def _require_fixtures() -> None:
    if not JUNE.exists() or not JULY.exists():
        pytest.skip("June/July padded workbooks are not present")


def test_padded_workbooks_are_accepted_by_inspection() -> None:
    _require_fixtures()

    june = inspect_workbook(JUNE)
    july = inspect_workbook(JULY)

    assert all(
        summary.total_range_mismatches == 0 for summary in june.input_sheets
    )
    assert all(
        summary.total_range_mismatches == 0 for summary in july.input_sheets
    )
    assert not any("total formulas that do not match" in w for w in june.warnings)
    assert not any("total formulas that do not match" in w for w in july.warnings)
    assert not any("unsupported rows" in w for w in june.warnings)
    assert not any("unsupported rows" in w for w in july.warnings)

    regular_july = next(s for s in july.input_sheets if s.name == "REGULAR '21")
    assert regular_july.unexpected_column_values == 0


@pytest.mark.lo
def test_padded_merge_and_process(
    client,
    tmp_path: Path,
) -> None:
    _require_fixtures()

    with JUNE.open("rb") as june, JULY.open("rb") as july:
        response = client.post(
            "/api/v1/workbooks",
            files=[
                ("files", ("june.xlsx", june, XLSX_CONTENT_TYPE)),
                ("files", ("july.xlsx", july, XLSX_CONTENT_TYPE)),
            ],
        )
    assert response.status_code == 202, response.text
    job_id = response.json()["job_id"]

    job = client.get(f"/api/v1/jobs/{job_id}").json()
    assert job["source_count"] == 2
    records = {
        summary["name"]: summary["records"]
        for summary in job["inspection"]["input_sheets"]
    }
    assert records == {
        "REGULAR '21": 635,
        "POS '21": 1_468,
        "NHTS'21": 379,
        "LIFETIME '21": 507,
    }

    payload = {
        "start_date": "2026-08-01",
        "end_date": "2026-08-31",
    }
    preview = client.post(f"/api/v1/jobs/{job_id}/preview", json=payload).json()
    assert (
        preview["totals"]["included"]
        + preview["totals"]["not_selected"]
        + preview["totals"]["code_excluded"]
        + preview["totals"]["undated"]
        == preview["totals"]["original"]
    )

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

    response = client.get(f"/api/v1/jobs/{job_id}/downloads/included")
    assert response.status_code == 200, response.text
    downloaded = tmp_path / "padded-output.xlsx"
    downloaded.write_bytes(response.content)

    formulas = openpyxl.load_workbook(downloaded, data_only=False)
    values = openpyxl.load_workbook(downloaded, data_only=True)
    try:
        assert formulas["CONSO SUM"]["C80"].value == "='NBB SUM'!C93"
        assert values["PHIC SUM"]["C20"].value is not None
        assert values["NBB SUM"]["C93"].value is not None

        for sheet_name in ["REGULAR '21", "POS '21", "NHTS'21", "LIFETIME '21"]:
            worksheet = values[sheet_name]
            grand_total_row = None
            for row in range(1, worksheet.max_row + 1):
                for column in range(1, 15):
                    value = worksheet.cell(row=row, column=column).value
                    if (
                        isinstance(value, str)
                        and value.strip().casefold() == "grand total"
                    ):
                        grand_total_row = row
                        break
                if grand_total_row is not None:
                    break
            assert grand_total_row is not None
            dates = [
                _as_date(worksheet.cell(row=row, column=2).value)
                for row in range(4, grand_total_row)
            ]
            assert dates == sorted(dates)
            nos = [
                worksheet.cell(row=row, column=7).value
                for row in range(4, grand_total_row)
            ]
            assert nos == list(range(1, grand_total_row - 3))
    finally:
        formulas.close()
        values.close()
