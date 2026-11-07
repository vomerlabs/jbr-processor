"""Date normalization for the DATE TRANSMITTED column.

The supported workbook stores transmission dates as text in ``MM/DD/YY`` form.
Native Excel dates arrive from openpyxl as ``date``/``datetime`` objects. Text
is parsed only with the formats declared here; anything else is reported as an
invalid date rather than guessed.
"""

from __future__ import annotations

from dataclasses import dataclass
from datetime import date, datetime
from typing import Literal

TEXT_DATE_FORMATS = ("%m/%d/%y", "%m/%d/%Y")


class InvalidDateError(ValueError):
    """Raised when a non-blank value cannot be interpreted as a date."""


@dataclass(frozen=True)
class ParsedDate:
    value: date
    source: Literal["native", "text"]
    format: str | None = None


def parse_date_detailed(value: object) -> ParsedDate | None:
    """Parse a cell value.

    Returns ``None`` for blank values and raises :class:`InvalidDateError` for
    values that cannot be interpreted unambiguously.
    """

    if value is None:
        return None

    if isinstance(value, datetime):
        return ParsedDate(value=value.date(), source="native")

    if isinstance(value, date):
        return ParsedDate(value=value, source="native")

    if isinstance(value, str):
        text = value.strip()
        if not text:
            return None
        for date_format in TEXT_DATE_FORMATS:
            try:
                parsed = datetime.strptime(text, date_format).date()
            except ValueError:
                continue
            return ParsedDate(value=parsed, source="text", format=date_format)
        raise InvalidDateError("Unrecognized date value.")

    # A bare number means the cell has no date number format. Do not guess an
    # Excel serial date; report it as invalid so a human can review it.
    raise InvalidDateError("Numeric date serial is not supported.")


def parse_date(value: object) -> date | None:
    parsed = parse_date_detailed(value)
    return parsed.value if parsed else None
