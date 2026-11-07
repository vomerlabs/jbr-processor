"""End-to-end processing pipeline: split, repair, recalculate, inject values."""

from __future__ import annotations

import shutil
from dataclasses import dataclass
from pathlib import Path

from app.schemas.workbook import WorkbookInspection
from app.workbook.libreoffice import inject_cached_values, recalculate_workbook
from app.workbook.split_plan import SplitPlan
from app.workbook.splitter import SplitBuildResult, build_split_workbooks


@dataclass
class RecalculatedOutput:
    kind: str
    path: Path
    injected_cells: int


@dataclass
class ProcessResult:
    build: SplitBuildResult
    included: RecalculatedOutput
    excluded: RecalculatedOutput


def process_workbook(
    source_path: Path,
    inspection: WorkbookInspection,
    plan: SplitPlan,
    output_dir: Path,
    profile_root: Path,
    *,
    lo_binary: str = "soffice",
    lo_timeout_seconds: int = 300,
) -> ProcessResult:
    """Build both outputs and inject recalculated formula results."""

    build = build_split_workbooks(source_path, inspection, plan, output_dir)
    lo_work_dir = output_dir / "_libreoffice"

    try:
        recalculated_outputs: list[RecalculatedOutput] = []
        for output in (build.included, build.excluded):
            recalculated_path = recalculate_workbook(
                output.path,
                lo_work_dir,
                profile_root,
                binary=lo_binary,
                timeout_seconds=lo_timeout_seconds,
            )
            try:
                injected = inject_cached_values(output.path, recalculated_path)
            finally:
                recalculated_path.unlink(missing_ok=True)
                shutil.rmtree(recalculated_path.parent, ignore_errors=True)

            recalculated_outputs.append(
                RecalculatedOutput(
                    kind=output.kind,
                    path=output.path,
                    injected_cells=injected,
                )
            )
    finally:
        shutil.rmtree(lo_work_dir, ignore_errors=True)

    return ProcessResult(
        build=build,
        included=recalculated_outputs[0],
        excluded=recalculated_outputs[1],
    )
