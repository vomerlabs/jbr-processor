"""LibreOffice recalculation and cached-value injection tests."""

from __future__ import annotations

import shutil
from datetime import date
from pathlib import Path

import openpyxl
import pytest
from openpyxl import Workbook

from app.core.security import sha256_file
from app.workbook.classifier import FilterMode, UndatedPolicy
from app.workbook.external_links import count_external_link_parts
from app.workbook.formula_rewriter import find_external_formulas
from app.workbook.io import load_workbook_safe
from app.workbook.libreoffice import inject_cached_values, recalculate_workbook
from app.workbook.pipeline import process_workbook
from app.workbook.schema import REPORT_SHEETS
from app.workbook.split_plan import build_split_plan

pytestmark = [pytest.mark.integration, pytest.mark.lo]

if shutil.which("soffice") is None:
    pytest.skip("LibreOffice is not installed", allow_module_level=True)


def test_small_workbook_recalculation_round_trip(tmp_path: Path) -> None:
    path = tmp_path / "small.xlsx"
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Data"
    worksheet["A1"] = 1
    worksheet["A2"] = 2
    worksheet["A3"] = "=SUM(A1:A2)"
    worksheet["B1"] = "=A3*2"
    worksheet["C1"] = '=IF(A1>0,"yes","no")'
    workbook.calculation.fullCalcOnLoad = True
    workbook.save(path)

    recalculated = recalculate_workbook(
        path, tmp_path / "work", tmp_path / "profiles"
    )
    injected = inject_cached_values(path, recalculated)
    assert injected == 3

    values = openpyxl.load_workbook(path, data_only=True)["Data"]
    formulas = openpyxl.load_workbook(path, data_only=False)["Data"]
    assert values["A3"].value == 3
    assert values["B1"].value == 6
    assert values["C1"].value == "yes"
    assert formulas["A3"].value == "=SUM(A1:A2)"
    assert formulas["B1"].value == "=A3*2"


@pytest.mark.slow
def test_full_range_recalculation_matches_original(
    reference_workbook_path: Path,
    reference_inspection,
    tmp_path: Path,
) -> None:
    source_hash = sha256_file(reference_workbook_path)

    source_workbook = load_workbook_safe(reference_workbook_path, data_only=False)
    try:
        plan = build_split_plan(
            source_workbook,
            reference_inspection,
            mode=FilterMode.INCLUDE_RANGE,
            start_date=date(2026, 9, 1),
            end_date=date(2026, 9, 30),
            undated_policy=UndatedPolicy.REQUIRE_REVIEW,
        )
    finally:
        source_workbook.close()

    assert plan.included_total == 1_188
    assert plan.excluded_total == 0

    result = process_workbook(
        reference_workbook_path,
        reference_inspection,
        plan,
        tmp_path / "outputs",
        tmp_path / "profiles",
    )
    assert sha256_file(reference_workbook_path) == source_hash
    assert result.included.injected_cells > 0
    assert count_external_link_parts(result.included.path) == 0

    original = load_workbook_safe(reference_workbook_path, data_only=True)
    output = load_workbook_safe(result.included.path, data_only=True)
    output_formulas = load_workbook_safe(result.included.path, data_only=False)
    try:
        max_difference = 0.0
        compared = 0
        for sheet_name in REPORT_SHEETS:
            for row in original[sheet_name].iter_rows():
                for cell in row:
                    original_value = cell.value
                    if not isinstance(original_value, (int, float)):
                        continue
                    output_value = output[sheet_name][cell.coordinate].value
                    assert isinstance(output_value, (int, float)), (
                        sheet_name,
                        cell.coordinate,
                        original_value,
                        output_value,
                    )
                    difference = abs(float(original_value) - float(output_value))
                    max_difference = max(max_difference, difference)
                    compared += 1

        assert compared > 1_000
        assert max_difference <= 0.05

        assert find_external_formulas(output_formulas) == []
        assert output_formulas["CONSO SUM"]["C80"].value == "='NBB SUM'!C91"
        assert output_formulas["PHIC SUM"]["C10"].value.startswith("='REGULAR")
    finally:
        original.close()
        output.close()
        output_formulas.close()
