"""End-to-end processing pipeline: split, repair, recalculate, inject values."""

from __future__ import annotations

import logging
import shutil
from dataclasses import dataclass
from pathlib import Path

from app.core.perf import phase_timer
from app.schemas.workbook import WorkbookInspection
from app.workbook.libreoffice import inject_cached_values, recalculate_workbook
from app.workbook.split_plan import SplitPlan
from app.workbook.splitter import OutputBuildResult, build_filtered_workbook

logger = logging.getLogger(__name__)


@dataclass
class RecalculatedOutput:
    path: Path
    injected_cells: int


@dataclass
class ProcessResult:
    build: OutputBuildResult
    output: RecalculatedOutput


def process_workbook(
    source_path: Path,
    inspection: WorkbookInspection,
    plan: SplitPlan,
    output_dir: Path,
    profile_root: Path,
    *,
    lo_binary: str = "soffice",
    lo_timeout_seconds: int = 300,
    job_id: str | None = None,
) -> ProcessResult:
    """Build the filtered workbook and inject recalculated formula results."""

    with phase_timer(logger, "build_filtered_workbook", job_id=job_id):
        build = build_filtered_workbook(
            source_path, inspection, plan, output_dir
        )
    lo_work_dir = output_dir / "_libreoffice"

    try:
        with phase_timer(logger, "recalculate_workbook", job_id=job_id):
            recalculated_path = recalculate_workbook(
                build.path,
                lo_work_dir,
                profile_root,
                binary=lo_binary,
                timeout_seconds=lo_timeout_seconds,
            )
        try:
            with phase_timer(
                logger, "inject_cached_values", job_id=job_id
            ):
                injected = inject_cached_values(build.path, recalculated_path)
        finally:
            recalculated_path.unlink(missing_ok=True)
            shutil.rmtree(recalculated_path.parent, ignore_errors=True)
    finally:
        shutil.rmtree(lo_work_dir, ignore_errors=True)

    return ProcessResult(
        build=build,
        output=RecalculatedOutput(path=build.path, injected_cells=injected),
    )
