"""Unit tests for validation helpers."""

from __future__ import annotations

from openpyxl import Workbook

from app.workbook.row_rebuilder import index_cells
from app.workbook.validator import _fingerprint


def test_fingerprint_ignores_formulas_and_float_noise() -> None:
    workbook = Workbook()
    worksheet = workbook.active

    worksheet["A1"] = 1.0000000001
    worksheet["B1"] = "=A1"
    worksheet["C1"] = "text"
    worksheet["A2"] = 1.0
    worksheet["B2"] = "=A1+1"
    worksheet["C2"] = "text"

    cells = index_cells(worksheet)
    assert _fingerprint(worksheet, 1, cells) == _fingerprint(worksheet, 2, cells)

    worksheet["C2"] = "different"
    assert _fingerprint(worksheet, 1, cells) != _fingerprint(worksheet, 2, cells)
