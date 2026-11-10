"""Compact per-record index extracted during inspection.

The index keeps only the data needed to build a filter plan: the source row,
the parsed transmission date, and the normalized ICD-10 codes. It deliberately
does not keep cell styles, formulas, or other workbook data, so it stays small
and can be reused by preview and process without reopening the workbook.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date

from app.workbook.schema import INPUT_SHEETS


@dataclass(frozen=True)
class RecordRef:
    """One input-sheet record row."""

    row: int
    parsed_date: date | None
    invalid_date: bool
    codes: tuple[str, ...] = ()


@dataclass
class SheetRecordIndex:
    """The record rows for one input sheet, in source order."""

    sheet: str
    data_start_row: int
    records: list[RecordRef] = field(default_factory=list)


@dataclass
class WorkbookRecordIndex:
    """Record indexes for all input sheets of one workbook."""

    sheets: dict[str, SheetRecordIndex] = field(default_factory=dict)

    def sheet(self, name: str) -> SheetRecordIndex:
        try:
            return self.sheets[name]
        except KeyError as exc:
            raise KeyError(f"No record index for sheet '{name}'.") from exc

    def is_complete(self) -> bool:
        return all(name in self.sheets for name in INPUT_SHEETS)

    @property
    def record_count(self) -> int:
        return sum(len(sheet.records) for sheet in self.sheets.values())
