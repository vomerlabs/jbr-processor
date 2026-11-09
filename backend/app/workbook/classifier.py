"""Record classification for date-range filtering."""

from __future__ import annotations

from datetime import date
from enum import StrEnum

from app.core.errors import FilterError


class RecordDisposition(StrEnum):
    INCLUDED = "included"
    NOT_SELECTED = "not_selected"
    UNDATED = "undated"


def validate_range(start_date: date, end_date: date) -> None:
    if start_date > end_date:
        raise FilterError("The start date must not be after the end date.")


def classify_record(
    record_date: date | None,
    start_date: date,
    end_date: date,
) -> RecordDisposition:
    if record_date is None:
        return RecordDisposition.UNDATED

    in_range = start_date <= record_date <= end_date
    return RecordDisposition.INCLUDED if in_range else RecordDisposition.NOT_SELECTED
