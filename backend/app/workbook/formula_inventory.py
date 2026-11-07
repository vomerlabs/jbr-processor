"""Formula inventory and reference extraction."""

from __future__ import annotations

import re
from dataclasses import dataclass, field

from openpyxl import Workbook
from openpyxl.formula import Tokenizer
from openpyxl.formula.tokenizer import TokenizerError

from app.workbook.schema import INPUT_SHEETS, REPORT_SHEETS

REFERENCE_RE = re.compile(
    r"^(?:(?P<sheet>'(?:[^']|'')+'|[^!]+)!)?"
    r"(?P<start>\$?[A-Za-z]{1,3}\$?\d+)"
    r"(?::(?P<end>\$?[A-Za-z]{1,3}\$?\d+))?$"
)
CELL_ROW_RE = re.compile(r"[A-Za-z]+(\d+)")
CELL_COL_RE = re.compile(r"([A-Za-z]+)")


@dataclass(frozen=True)
class Reference:
    sheet: str | None
    start: str
    end: str | None
    external: bool
    raw: str


@dataclass(frozen=True)
class ExternalFormula:
    sheet: str
    cell: str
    formula: str


@dataclass
class FormulaScan:
    total: int = 0
    input_sheets: int = 0
    report_sheets: int = 0
    external_cells: list[ExternalFormula] = field(default_factory=list)
    report_input_dependencies: dict[str, set[str]] = field(default_factory=dict)
    formulas_by_sheet: dict[str, int] = field(default_factory=dict)


def _unquote_sheet(value: str) -> str:
    sheet = value.strip()
    if sheet.startswith("'") and sheet.endswith("'"):
        sheet = sheet[1:-1].replace("''", "'")
    return sheet


def _clean_cell(value: str) -> str:
    return value.replace("$", "").upper()


def _reference_from_token(raw: str) -> Reference | None:
    match = REFERENCE_RE.match(raw.strip())
    if not match:
        return None
    sheet = match.group("sheet")
    return Reference(
        sheet=_unquote_sheet(sheet) if sheet else None,
        start=_clean_cell(match.group("start")),
        end=_clean_cell(match.group("end")) if match.group("end") else None,
        external="[" in raw,
        raw=raw,
    )


def extract_references(formula: str) -> list[Reference]:
    """Extract cell/range references from a formula."""

    references: list[Reference] = []
    try:
        tokens = Tokenizer(formula).items
    except (TokenizerError, ValueError):
        tokens = []

    for token in tokens:
        if token.type != "OPERAND" or token.subtype != "RANGE":
            continue
        reference = _reference_from_token(token.value)
        if reference is not None:
            references.append(reference)

    if references:
        return references

    # Fallback for formulas the tokenizer rejects. This is intentionally
    # conservative and only matches explicit A1-style references.
    for match in re.finditer(
        r"(?:(?:'[^']*(?:''[^']*)*'|[A-Za-z_][A-Za-z0-9_. ]*)!)?"
        r"\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?",
        formula,
    ):
        reference = _reference_from_token(match.group(0))
        if reference is not None:
            references.append(reference)
    return references


def cell_row(coordinate: str) -> int:
    match = CELL_ROW_RE.fullmatch(coordinate)
    if not match:
        raise ValueError(f"Invalid cell coordinate: {coordinate!r}")
    return int(match.group(1))


def cell_column(coordinate: str) -> str:
    match = CELL_COL_RE.match(coordinate)
    if not match:
        raise ValueError(f"Invalid cell coordinate: {coordinate!r}")
    return match.group(1).upper()


def scan_workbook(workbook: Workbook) -> FormulaScan:
    """Count formulas and collect report-to-input dependencies in one pass."""

    scan = FormulaScan()
    input_names = set(INPUT_SHEETS)
    report_names = set(REPORT_SHEETS)

    for worksheet in workbook.worksheets:
        sheet_name = worksheet.title
        sheet_formulas = 0
        is_input = sheet_name in input_names
        is_report = sheet_name in report_names

        # Materialized cells are enough for formula inventory and avoid
        # creating every empty cell in the 400+ column template.
        for cell in worksheet._cells.values():
            value = cell.value
            if not (isinstance(value, str) and value.startswith("=")):
                continue

            sheet_formulas += 1
            scan.total += 1
            if is_input:
                scan.input_sheets += 1
            elif is_report:
                scan.report_sheets += 1

            if "[" in value:
                scan.external_cells.append(
                    ExternalFormula(
                        sheet=sheet_name,
                        cell=cell.coordinate,
                        formula=value,
                    )
                )

            if is_report:
                for reference in extract_references(value):
                    if reference.sheet in input_names:
                        dependencies = scan.report_input_dependencies.setdefault(
                            reference.sheet, set()
                        )
                        dependencies.add(reference.start)
                        if reference.end:
                            dependencies.add(reference.end)

        scan.formulas_by_sheet[sheet_name] = sheet_formulas

    return scan
