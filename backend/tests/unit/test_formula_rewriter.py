"""Unit tests for report formula repair."""

from __future__ import annotations

from openpyxl import Workbook

from app.workbook.formula_rewriter import (
    find_external_formulas,
    repair_report_formulas,
)
from app.workbook.schema import REPORT_SHEETS


def _workbook() -> Workbook:
    workbook = Workbook()
    workbook.remove(workbook.active)
    for name in REPORT_SHEETS:
        workbook.create_sheet(name)

    workbook["PHIC SUM"]["C10"] = "='REGULAR ''21'!L241"
    workbook["PHIC SUM"]["D10"] = "='POS ''21'!L632"
    workbook["SC SUM"]["C10"] = "='NHTS''21'!L156"
    workbook["MSS SUM"]["C10"] = "='LIFETIME ''21'!L183"

    workbook["NBB SUM"]["D15"] = "='[2]POS ''21'!GC547"
    workbook["NBB SUM"]["E15"] = "='[2]NHTS''21'!GC431"
    workbook["NBB SUM"]["F15"] = "='[2]LIFETIME ''21'!GC469"

    workbook["CONSO SUM"]["C80"] = "='[1]NBB SUM'!C93"
    workbook["NBB SUM"]["B91"] = "TOTAL PACKAGE"
    return workbook


def test_repair_rewrites_reports_and_external_cells() -> None:
    workbook = _workbook()
    old_to_new = {
        "REGULAR '21": {241: 53},
        "POS '21": {632: 100},
        "NHTS'21": {156: 40},
        "LIFETIME '21": {183: 60},
    }
    reference_rows = {
        "REGULAR '21": 53,
        "POS '21": 100,
        "NHTS'21": 40,
        "LIFETIME '21": 60,
    }

    rewrites, replacements = repair_report_formulas(
        workbook, old_to_new, reference_rows
    )

    assert rewrites == 4
    assert replacements == 4
    assert workbook["PHIC SUM"]["C10"].value == "='REGULAR ''21'!L53"
    assert workbook["PHIC SUM"]["D10"].value == "='POS ''21'!L100"
    assert workbook["SC SUM"]["C10"].value == "='NHTS''21'!L40"
    assert workbook["MSS SUM"]["C10"].value == "='LIFETIME ''21'!L60"

    assert workbook["NBB SUM"]["D15"].value == "='POS ''21'!GC100"
    assert workbook["NBB SUM"]["E15"].value == "='NHTS''21'!GC40"
    assert workbook["NBB SUM"]["F15"].value == "='LIFETIME ''21'!GC60"
    assert workbook["CONSO SUM"]["C80"].value == "='NBB SUM'!C91"
    assert workbook["NBB SUM"]["D16"].value is None

    assert find_external_formulas(workbook) == []


def test_padded_layout_leaves_internal_nbb_cells_untouched() -> None:
    workbook = _workbook()
    # Simulate the padded layout: no external NBB cells, shifted total package.
    workbook["NBB SUM"]["D15"] = None
    workbook["NBB SUM"]["E15"] = None
    workbook["NBB SUM"]["F15"] = None
    workbook["NBB SUM"]["B91"] = None
    workbook["NBB SUM"]["B93"] = "TOTAL PACKAGE"
    workbook["NBB SUM"]["D17"] = "='POS ''21'!GC922"
    workbook["PHIC SUM"]["C10"] = "='REGULAR ''21'!L395"
    workbook["PHIC SUM"]["D10"] = "='POS ''21'!L922"
    workbook["SC SUM"]["C10"] = "='NHTS''21'!L431"
    workbook["MSS SUM"]["C10"] = "='LIFETIME ''21'!L469"

    rewrites, replacements = repair_report_formulas(
        workbook,
        {
            "REGULAR '21": {395: 53},
            "POS '21": {922: 100},
            "NHTS'21": {431: 40},
            "LIFETIME '21": {469: 60},
        },
        {
            "REGULAR '21": 53,
            "POS '21": 100,
            "NHTS'21": 40,
            "LIFETIME '21": 60,
        },
    )

    assert rewrites == 5
    assert replacements == 1
    assert workbook["NBB SUM"]["D17"].value == "='POS ''21'!GC100"
    assert workbook["CONSO SUM"]["C80"].value == "='NBB SUM'!C93"
    assert find_external_formulas(workbook) == []
