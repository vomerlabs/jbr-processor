"""Privacy-safe structured logging.

Only operational metadata is logged. Cell values, row values, filenames beyond
the sanitized display name, and local filesystem paths must not be passed to
these helpers.
"""

from __future__ import annotations

import json
import logging
import sys
from datetime import UTC, datetime
from typing import Any

_SAFE_FIELDS = (
    "job_id",
    "stage",
    "phase",
    "sheet",
    "count",
    "duration_ms",
    "peak_rss_mb",
    "child_peak_rss_mb",
    "status",
    "mode",
    "error_type",
    "size_bytes",
)


class JsonFormatter(logging.Formatter):
    def format(self, record: logging.LogRecord) -> str:
        payload: dict[str, Any] = {
            "timestamp": datetime.fromtimestamp(record.created, UTC)
            .isoformat(timespec="milliseconds")
            .replace("+00:00", "Z"),
            "level": record.levelname,
            "logger": record.name,
            "event": record.getMessage(),
        }
        for field in _SAFE_FIELDS:
            value = getattr(record, field, None)
            if value is not None:
                payload[field] = value
        if record.exc_info:
            payload["error_type"] = record.exc_info[0].__name__
        return json.dumps(payload, separators=(",", ":"), default=str)


def configure_logging(level: str = "INFO") -> None:
    handler = logging.StreamHandler(sys.stdout)
    handler.setFormatter(JsonFormatter())
    root = logging.getLogger()
    root.handlers.clear()
    root.addHandler(handler)
    root.setLevel(level.upper())


def log_event(logger: logging.Logger, event: str, **fields: Any) -> None:
    """Log an operational event using only allow-listed fields."""

    safe = {key: value for key, value in fields.items() if key in _SAFE_FIELDS}
    logger.info(event, extra=safe)
