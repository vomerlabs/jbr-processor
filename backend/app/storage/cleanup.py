"""Expired-job cleanup."""

from __future__ import annotations

import asyncio
import contextlib
import logging

from app.core.config import Settings
from app.core.logging import log_event
from app.storage.job_store import JobStore

logger = logging.getLogger(__name__)


async def cleanup_loop(store: JobStore, settings: Settings) -> None:
    while True:
        await asyncio.sleep(settings.cleanup_interval_seconds)
        try:
            removed = store.cleanup_expired()
            if removed:
                log_event(logger, "expired_jobs_removed", count=removed)
        except Exception:
            logger.exception("expired_job_cleanup_failed")


async def stop_task(task: asyncio.Task) -> None:
    task.cancel()
    with contextlib.suppress(asyncio.CancelledError):
        await task
