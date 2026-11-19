"""FastAPI application factory."""

from __future__ import annotations

import asyncio
import logging
import os
import shutil
from contextlib import asynccontextmanager

from fastapi import FastAPI, Request
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import JSONResponse

from app import __version__
from app.api import downloads, jobs, preview, process, upload
from app.core.config import Settings, get_settings
from app.core.errors import AppError
from app.core.logging import configure_logging, log_event
from app.schemas.job import HealthResponse
from app.storage.cleanup import cleanup_loop, stop_task
from app.storage.job_store import JobStore

logger = logging.getLogger(__name__)


def _validate_runtime(settings: Settings) -> None:
    settings.temp_root.mkdir(parents=True, exist_ok=True)
    if not os.access(settings.temp_root, os.W_OK):
        raise RuntimeError("JBR_TEMP_ROOT is not writable.")
    if settings.require_libreoffice and shutil.which(settings.lo_binary) is None:
        raise RuntimeError(
            f"LibreOffice binary '{settings.lo_binary}' was not found."
        )


def create_app(settings: Settings | None = None) -> FastAPI:
    app_settings = settings or get_settings()

    @asynccontextmanager
    async def lifespan(app: FastAPI):
        configure_logging(app_settings.log_level)
        _validate_runtime(app_settings)
        app.state.settings = app_settings
        app.state.job_semaphore = asyncio.Semaphore(
            app_settings.max_concurrent_jobs
        )
        app.state.job_store = JobStore(app_settings)
        orphaned = app.state.job_store.cleanup_orphans()
        if orphaned:
            log_event(logger, "orphaned_jobs_removed", count=orphaned)
        app.state.tasks: set[asyncio.Task] = set()
        cleanup_task = asyncio.create_task(
            cleanup_loop(app.state.job_store, app_settings)
        )
        try:
            yield
        finally:
            for task in list(app.state.tasks):
                task.cancel()
            if app.state.tasks:
                await asyncio.gather(*app.state.tasks, return_exceptions=True)
            await stop_task(cleanup_task)

    app = FastAPI(
        title="JBR Workbook Processor",
        version=__version__,
        lifespan=lifespan,
    )

    app.add_middleware(
        CORSMiddleware,
        allow_origins=[app_settings.frontend_origin],
        allow_credentials=False,
        allow_methods=["GET", "POST"],
        allow_headers=["*"],
    )

    app.include_router(upload.router, prefix="/api/v1")
    app.include_router(jobs.router, prefix="/api/v1")
    app.include_router(preview.router, prefix="/api/v1")
    app.include_router(process.router, prefix="/api/v1")
    app.include_router(downloads.router, prefix="/api/v1")

    @app.get("/api/v1/health", response_model=HealthResponse, tags=["health"])
    def health() -> HealthResponse:
        return HealthResponse(
            status="ok",
            service="jbr-workbook-processor",
            version=__version__,
            libreoffice_available=shutil.which(app_settings.lo_binary) is not None,
            temp_root_writable=os.access(app_settings.temp_root, os.W_OK),
        )

    @app.exception_handler(AppError)
    async def handle_app_error(request: Request, exc: AppError) -> JSONResponse:
        return JSONResponse(
            status_code=exc.status_code,
            content={"error": {"code": exc.code, "message": exc.message}},
        )

    @app.exception_handler(Exception)
    async def handle_unexpected(request: Request, exc: Exception) -> JSONResponse:
        logger.exception("unhandled_request_error")
        return JSONResponse(
            status_code=500,
            content={
                "error": {
                    "code": "internal_error",
                    "message": "The request could not be completed.",
                }
            },
        )

    return app


app = create_app()
