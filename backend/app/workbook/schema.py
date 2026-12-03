"""Expected workbook contract for the supported JBR template.

These values describe the verified JBR workbook. They are structural
expectations, not runtime counts: record counts, dates, and summary row numbers
must always be discovered from the uploaded workbook.
"""

from __future__ import annotations

from dataclasses import dataclass
from enum import StrEnum

EXPECTED_SHEETS = [
    "REGULAR '21",
    "POS '21",
    "NHTS'21",
    "LIFETIME '21",
    "PHIC SUM",
    "SC SUM",
    "MSS SUM",
    "NBB SUM",
    "CONSO SUM",
]

INPUT_SHEETS = [
    "REGULAR '21",
    "POS '21",
    "NHTS'21",
    "LIFETIME '21",
]

REPORT_SHEETS = [
    "PHIC SUM",
    "SC SUM",
    "MSS SUM",
    "NBB SUM",
    "CONSO SUM",
]

DATE_HEADER = "DATE TRANSMITTED"
DATE_COLUMN = 2
ICD10_HEADER = "ICD-10 CODE"
ICD10_HEADER_LABELS = (
    "ICD-10 CODE",
    "ICD 10 CODE",
    "ICD10 CODE",
    "ICD-10",
)
ICD10_COLUMN = 3
NO_COLUMN = 7

# The report title "FOR THE PERIOD OF ..." is the merged top-left cell A5:G5.
REPORT_PERIOD_CELL = "A5"

GRAND_TOTAL_LABEL = "GRAND TOTAL"

# Summary block is always the three rows immediately following the last record.
GRAND_TOTAL_OFFSET = 1
HELPER_OFFSET = 2
REFERENCE_OFFSET = 3


class SheetRole(StrEnum):
    INPUT = "input"
    REPORT = "report"


@dataclass(frozen=True)
class SheetSpec:
    name: str
    role: SheetRole


WORKBOOK_SCHEMA: tuple[SheetSpec, ...] = tuple(
    [SheetSpec(name=name, role=SheetRole.INPUT) for name in INPUT_SHEETS]
    + [SheetSpec(name=name, role=SheetRole.REPORT) for name in REPORT_SHEETS]
)

SHEET_ROLES = {spec.name: spec.role for spec in WORKBOOK_SCHEMA}


def normalize_label(value: object) -> str:
    """Normalize a label for header/summary matching."""

    return " ".join(str(value).split()).casefold()
