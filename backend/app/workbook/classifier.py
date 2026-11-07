"""Record classification for date-range filtering."""

from __future__ import annotations

from datetime import date
from enum import StrEnum

from app.core.errors import FilterError


class FilterMode(StrEnum):
    INCLUDE_RANGE = "include_range"
    EXCLUDE_RANGE = "exclude_range"


class UndatedPolicy(StrEnum):
    REQUIRE_REVIEW = "require_review"
    INCLUDED = "included"
    EXCLUDED = "excluded"
    STOP = "stop"


class RecordDisposition(StrEnum):
    INCLUDED = "included"
    EXCLUDED = "excluded"
    UNDATED = "undated"


def validate_range(start_date: date, end_date: date) -> None:
    if start_date > end_date:
        raise FilterError("The start date must not be after the end date.")


def classify_record(
    record_date: date | None,
    start_date: date,
    end_date: date,
    mode: FilterMode,
) -> RecordDisposition:
    if record_date is None:
        return RecordDisposition.UNDATED

    in_range = start_date <= record_date <= end_date

    if mode == FilterMode.INCLUDE_RANGE:
        return RecordDisposition.INCLUDED if in_range else RecordDisposition.EXCLUDED
    if mode == FilterMode.EXCLUDE_RANGE:
        return RecordDisposition.EXCLUDED if in_range else RecordDisposition.INCLUDED

    raise FilterError("Unsupported filter mode.")


def resolve_undated(policy: UndatedPolicy) -> RecordDisposition | None:
    """Return the destination for undated rows, or ``None`` for review."""

    if policy == UndatedPolicy.REQUIRE_REVIEW:
        return None
    if policy == UndatedPolicy.INCLUDED:
        return RecordDisposition.INCLUDED
    if policy == UndatedPolicy.EXCLUDED:
        return RecordDisposition.EXCLUDED
    return None
