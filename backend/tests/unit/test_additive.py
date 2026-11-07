"""Unit tests for additive report-cell analysis."""

from __future__ import annotations

from openpyxl import Workbook

from app.workbook.additive import additive_report_cells
from app.workbook.schema import REPORT_SHEETS


def _workbook() -> Workbook:
    workbook = Workbook()
    workbook.remove(workbook.active)
    for name in REPORT_SHEETS:
        workbook.create_sheet(name)

    sheet = workbook["PHIC SUM"]
    sheet["A1"] = 1
    sheet["A2"] = "=A1+0"
    sheet["B1"] = "='POS ''21'!L1"
    sheet["B2"] = "=B1+B1"
    sheet["B3"] = "=B1*1"
    sheet["B4"] = "=B1+1"
    sheet["B5"] = "=IF(B1>0,1,0)"
    sheet["B6"] = "=SUM(B1:B2)"
    sheet["B7"] = "=SUM(B1:B3)"
    return workbook


def test_additive_cells_follow_linear_sum_rules() -> None:
    additive = additive_report_cells(_workbook())
    coordinates = {coordinate for sheet, coordinate in additive if sheet == "PHIC SUM"}

    assert "B1" in coordinates
    assert "B2" in coordinates
    assert "B6" in coordinates

    # Static non-zero values, multiplication, constants, conditionals, and
    # ranges containing non-additive cells are excluded.
    assert "A1" not in coordinates
    assert "A2" not in coordinates
    assert "B3" not in coordinates
    assert "B4" not in coordinates
    assert "B5" not in coordinates
    assert "B7" not in coordinates
