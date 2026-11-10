"""Uploaded workbook source metadata."""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path

from app.schemas.workbook import WorkbookInspection
from app.workbook.records import WorkbookRecordIndex


@dataclass
class SourceWorkbook:
    """One uploaded workbook belonging to a job."""

    position: int
    filename: str
    path: Path
    size_bytes: int = 0
    checksum: str = ""
    inspection: WorkbookInspection | None = None
    record_index: WorkbookRecordIndex | None = None
