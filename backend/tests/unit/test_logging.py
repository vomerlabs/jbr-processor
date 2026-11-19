"""Unit tests for privacy-safe structured logging."""

from __future__ import annotations

import json
import logging

from app.core.logging import JsonFormatter


def test_json_formatter_includes_timestamp_and_safe_fields() -> None:
    record = logging.LogRecord(
        name="jbr.test",
        level=logging.INFO,
        pathname=__file__,
        lineno=1,
        msg="phase_completed",
        args=(),
        exc_info=None,
    )
    record.job_id = "job-id"
    record.duration_ms = 12
    record.workbook_path = "/private/workbook.xlsx"

    payload = json.loads(JsonFormatter().format(record))

    assert payload["timestamp"].endswith("Z")
    assert payload["job_id"] == "job-id"
    assert payload["duration_ms"] == 12
    assert "workbook_path" not in payload
    assert payload["level"] == "INFO"
    assert payload["event"] == "phase_completed"
