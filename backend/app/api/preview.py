"""Preview endpoint for date-range filtering."""

from __future__ import annotations

from fastapi import APIRouter, Request
from fastapi.concurrency import run_in_threadpool

from app.core.errors import ProcessingError
from app.schemas.processing import (
    PreviewRequest,
    PreviewResponse,
    PreviewTotals,
    SheetPreview,
)
from app.workbook.classifier import validate_range
from app.workbook.io import load_workbook_safe
from app.workbook.split_plan import (
    build_split_plan,
    build_split_plan_from_index,
    validate_selected_codes_by_sheet,
)

router = APIRouter(prefix="/jobs", tags=["processing"])


@router.post("/{job_id}/preview", response_model=PreviewResponse)
async def preview_job(
    job_id: str,
    payload: PreviewRequest,
    request: Request,
) -> PreviewResponse:
    store = request.app.state.job_store
    job = store.get(job_id)
    if job.inspection is None:
        raise ProcessingError("The workbook has not been inspected yet.")

    validate_range(payload.start_date, payload.end_date)
    selected_codes_by_sheet = validate_selected_codes_by_sheet(
        job.inspection, payload.icd10_codes_by_sheet
    )

    workbook = None
    try:
        if job.record_index is not None:
            plan = build_split_plan_from_index(
                job.record_index,
                job.inspection,
                start_date=payload.start_date,
                end_date=payload.end_date,
                selected_codes_by_sheet=selected_codes_by_sheet,
            )
        else:
            workbook = await run_in_threadpool(
                load_workbook_safe, job.source_path, data_only=False
            )
            plan = await run_in_threadpool(
                build_split_plan,
                workbook,
                job.inspection,
                start_date=payload.start_date,
                end_date=payload.end_date,
                selected_codes_by_sheet=selected_codes_by_sheet,
            )
    finally:
        if workbook is not None:
            await run_in_threadpool(workbook.close)

    sheets = [
        SheetPreview(
            name=sheet.sheet,
            original=sheet.original_count,
            included=sheet.included_count,
            not_selected=sheet.not_selected_count,
            code_excluded=sheet.code_excluded_count,
            uncoded=sheet.uncoded_count,
            undated=sheet.undated_count,
            invalid=sheet.invalid_count,
            selected_codes=list(
                plan.selected_codes_by_sheet.get(sheet.sheet, ())
            ),
        )
        for sheet in plan.sheets
    ]

    return PreviewResponse(
        start_date=plan.start_date,
        end_date=plan.end_date,
        code_filter_active=plan.code_filter_active,
        sheets=sheets,
        totals=PreviewTotals(
            original=plan.original_total,
            included=plan.included_total,
            not_selected=plan.not_selected_total,
            code_excluded=plan.code_excluded_total,
            uncoded=plan.uncoded_total,
            undated=plan.undated_total,
            invalid=plan.invalid_total,
        ),
    )
