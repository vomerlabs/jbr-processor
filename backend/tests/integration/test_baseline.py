"""The checked-in Phase 0 baseline must describe the actual fixture."""

from __future__ import annotations

import json
from pathlib import Path

import pytest

from app.core.security import sha256_file

pytestmark = pytest.mark.integration

BASELINE_PATH = Path(__file__).resolve().parents[1] / "fixtures" / "baseline.json"


def test_baseline_matches_reference_workbook(reference_workbook_path: Path) -> None:
    baseline = json.loads(BASELINE_PATH.read_text())

    assert baseline["source"]["sha256"] == sha256_file(reference_workbook_path)
    assert baseline["source"]["size_bytes"] == reference_workbook_path.stat().st_size
    assert baseline["sheet_order_ok"] is True

    summaries = baseline["input_sheets"]
    assert summaries["REGULAR '21"]["records"] == 235
    assert summaries["POS '21"]["records"] == 626
    assert summaries["NHTS'21"]["records"] == 150
    assert summaries["LIFETIME '21"]["records"] == 177

    inventory = baseline["formula_inventory"]
    assert inventory["total"] == 121_800
    assert inventory["input_sheets"] == 120_604
    assert inventory["report_sheets"] == 1_196
    assert inventory["external_formula_cells"] == 13
    assert inventory["external_link_count"] == 2

    assert baseline["reference_rows"]["REGULAR '21"]["intentional_zero_cells"] == [
        "FY241",
        "GJ241",
        "GK241",
        "GL241",
        "GM241",
    ]
