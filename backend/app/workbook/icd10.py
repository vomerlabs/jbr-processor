"""ICD-10 code extraction and normalization for input-sheet column C.

The workbook stores one or more codes in a single text cell. Values are
normalized conservatively so the inspection option list and the filter plan use
exactly the same matching rules.
"""

from __future__ import annotations

import re
from collections import Counter
from collections.abc import Iterable, Mapping
from dataclasses import dataclass, field

from openpyxl.worksheet.worksheet import Worksheet

from app.schemas.workbook import Icd10CodeCount, Icd10Summary
from app.workbook.schema import (
    DATE_COLUMN,
    ICD10_COLUMN,
    ICD10_HEADER,
    ICD10_HEADER_LABELS,
    INPUT_SHEETS,
    normalize_label,
)

MAX_CODE_LENGTH = 64
MAX_DISTINCT_CODES = 2_000
MAX_SELECTED_CODES = 2_000

_CODE_SEPARATOR_RE = re.compile(r"[/+;,|\s]+")
_ERROR_VALUE_RE = re.compile(
    r"#(?:N/A|REF!|VALUE!|NAME\?|DIV/0!|NUM!|NULL!)", re.IGNORECASE
)
_REJECTED_PREFIXES = ("=", "#")


@dataclass(frozen=True)
class SheetCodeStats:
    available: bool
    header_row: int | None
    coded_records: int
    uncoded_records: int
    distinct_codes: int
    counts: Counter[str] = field(default_factory=Counter)
    invalid_cells: int = 0


def _cell_text(value: object) -> str | None:
    if isinstance(value, bool):
        return None
    if isinstance(value, int):
        return str(value)
    if isinstance(value, float):
        if value != value:
            return None
        return str(int(value)) if value.is_integer() else str(value)
    if isinstance(value, str):
        return value
    return None


def _normalized_text(value: object) -> str | None:
    text = _cell_text(value)
    if text is None:
        return None
    text = " ".join(_ERROR_VALUE_RE.sub(" ", text).split()).upper()
    if not text or text.startswith(_REJECTED_PREFIXES):
        return None
    return text


def normalize_code(value: object) -> str | None:
    """Normalize a single code value, returning None when it is unusable."""

    text = _normalized_text(value)
    if text is None or len(text) > MAX_CODE_LENGTH:
        return None
    if _CODE_SEPARATOR_RE.search(text):
        return None
    return text


def parse_codes(value: object) -> tuple[str, ...]:
    """Split a cell into normalized, deduplicated codes."""

    text = _normalized_text(value)
    if text is None:
        return ()

    codes: dict[str, None] = {}
    for part in _CODE_SEPARATOR_RE.split(text):
        if not part or len(part) > MAX_CODE_LENGTH:
            continue
        if part.startswith(_REJECTED_PREFIXES):
            continue
        codes.setdefault(part, None)
    return tuple(codes)


def normalize_selected_codes(values: Iterable[object] | None) -> tuple[str, ...]:
    """Normalize and deduplicate a user selection, preserving first-seen order."""

    if values is None:
        return ()
    if isinstance(values, str):
        values = [values]

    codes: dict[str, None] = {}
    for value in values:
        for code in parse_codes(value):
            codes.setdefault(code, None)
    return tuple(codes)


def _find_header_row(worksheet: Worksheet, data_start_row: int) -> int | None:
    labels = {normalize_label(label) for label in ICD10_HEADER_LABELS}
    for row in range(1, data_start_row):
        value = worksheet.cell(row=row, column=ICD10_COLUMN).value
        if isinstance(value, str) and normalize_label(value) in labels:
            return row
    return None


def _row_has_record(worksheet: Worksheet, row: int) -> bool:
    return worksheet.cell(row=row, column=1).value not in (None, "") or worksheet.cell(
        row=row, column=DATE_COLUMN
    ).value not in (None, "")


def extract_sheet_codes(
    worksheet: Worksheet,
    *,
    data_start_row: int,
    data_end_row: int,
) -> SheetCodeStats:
    """Extract distinct ICD-10 codes from one input sheet's record rows."""

    header_row = _find_header_row(worksheet, data_start_row)
    if header_row is None:
        return SheetCodeStats(
            available=False,
            header_row=None,
            coded_records=0,
            uncoded_records=0,
            distinct_codes=0,
        )

    counts: Counter[str] = Counter()
    coded = 0
    uncoded = 0
    invalid = 0

    for row in range(data_start_row, data_end_row + 1):
        if not _row_has_record(worksheet, row):
            continue
        raw = worksheet.cell(row=row, column=ICD10_COLUMN).value
        codes = parse_codes(raw)
        if codes:
            coded += 1
            counts.update(set(codes))
            continue

        uncoded += 1
        if raw not in (None, "") and not (
            isinstance(raw, str) and not raw.strip()
        ):
            invalid += 1

    return SheetCodeStats(
        available=True,
        header_row=header_row,
        coded_records=coded,
        uncoded_records=uncoded,
        distinct_codes=len(counts),
        counts=counts,
        invalid_cells=invalid,
    )


def build_icd10_summary(
    stats_by_sheet: Mapping[str, SheetCodeStats],
) -> tuple[Icd10Summary, list[str]]:
    """Aggregate per-sheet stats into the inspection summary and warnings."""

    warnings: list[str] = []
    missing = [
        name
        for name in INPUT_SHEETS
        if name not in stats_by_sheet or not stats_by_sheet[name].available
    ]

    counts: Counter[str] = Counter()
    coded = 0
    uncoded = 0
    for name in INPUT_SHEETS:
        stats = stats_by_sheet.get(name)
        if stats is None:
            continue
        counts.update(stats.counts)
        coded += stats.coded_records
        uncoded += stats.uncoded_records
        if stats.available and stats.invalid_cells:
            warnings.append(
                f"Sheet '{name}' has {stats.invalid_cells} ICD-10 cells that are "
                "formulas, errors, or too long; they are treated as records "
                "without a code."
            )

    available = not missing
    reason: str | None = None
    if missing:
        for name in missing:
            warnings.append(
                f"Sheet '{name}' is missing the {ICD10_HEADER} header in column C; "
                "ICD-10 code filtering is disabled."
            )
        reason = (
            f"The {ICD10_HEADER} header is missing on: "
            + ", ".join(missing)
            + ". ICD-10 code filtering is disabled."
        )

    if available and len(counts) > MAX_DISTINCT_CODES:
        available = False
        reason = (
            f"The workbook has more than {MAX_DISTINCT_CODES} distinct ICD-10 "
            "values; ICD-10 code filtering is disabled."
        )
        warnings.append(reason)

    codes = [
        Icd10CodeCount(code=code, records=count)
        for code, count in sorted(counts.items(), key=lambda item: (-item[1], item[0]))
    ]
    if not available:
        codes = []

    return (
        Icd10Summary(
            available=available,
            reason=reason,
            distinct_codes=len(counts),
            coded_records=coded,
            uncoded_records=uncoded,
            codes=codes,
        ),
        warnings,
    )
