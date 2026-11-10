"""Privacy-safe phase timing and peak-memory logging."""

from __future__ import annotations

import logging
import time
from collections.abc import Iterator
from contextlib import contextmanager

from app.core.logging import log_event

try:  # pragma: no cover - resource is unavailable on some platforms
    import resource
except ImportError:  # pragma: no cover
    resource = None  # type: ignore[assignment]


def _peak_rss_mb(child: bool = False) -> float | None:
    if resource is None:
        return None
    usage = (
        resource.getrusage(resource.RUSAGE_CHILDREN)
        if child
        else resource.getrusage(resource.RUSAGE_SELF)
    )
    # Linux reports kilobytes; macOS reports bytes. The deployment target is
    # Linux, so normalize the documented Linux unit.
    return round(usage.ru_maxrss / 1024.0, 1)


@contextmanager
def phase_timer(
    logger: logging.Logger,
    phase: str,
    **fields: object,
) -> Iterator[None]:
    """Time a phase and log its duration and peak RSS.

    Only allow-listed operational fields are emitted; callers must not pass
    cell values or filesystem paths.
    """

    started = time.perf_counter()
    try:
        yield
    finally:
        elapsed_ms = round((time.perf_counter() - started) * 1000)
        log_event(
            logger,
            "phase_completed",
            phase=phase,
            duration_ms=elapsed_ms,
            peak_rss_mb=_peak_rss_mb(),
            child_peak_rss_mb=_peak_rss_mb(child=True),
            **fields,
        )
