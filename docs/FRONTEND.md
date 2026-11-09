# Frontend

The frontend is an Astro application using the Node adapter and plain CSS. It
does not parse workbooks in the browser; all inspection, merging, and processing
run in the FastAPI backend.

## Pages

- `/` — upload one or more workbooks and inspect them.
- `/jobs/{job_id}` — source summaries, inspection summary, date filter, preview,
  processing confirmation, validation report, and the filtered download.

## Components

| Component | Responsibility |
|---|---|
| `UploadPanel.astro` | Multiple file selection, drag-and-drop, selected-file list |
| `WorkbookSummary.astro` | Source list, sheet checks, input counts, date coverage, warnings |
| `DateFilterForm.astro` | Inclusive start/end dates |
| `RecordPreview.astro` | Per-sheet original/included/not-selected/undated counts |
| `ProcessingStatus.astro` | Job state, progress, processing summary |
| `ValidationReport.astro` | Pass/warning/fail checks and details |
| `DownloadPanel.astro` | Filtered workbook download link |

## API integration

`src/scripts/api.ts` contains typed wrappers for the backend endpoints. The API
base is configured at build time:

```bash
PUBLIC_API_BASE_URL=http://localhost:8000/api/v1
```

The backend must allow the frontend origin through `JBR_FRONTEND_ORIGIN`.

## Workflow behavior

1. Upload validates extension, per-file size, total size, and file count in the
   browser, then uploads the selected files in order.
2. A single file bypasses merging. Multiple files are merged by the backend; the
   first file supplies the template.
3. The job page loads the inspection and fills the date range from detected
   coverage.
4. There is no filter-mode selector. The date range is always an inclusive
   include filter.
5. Preview counts are requested only on demand. Changing a date invalidates the
   preview and disables processing until a new preview is requested.
6. Processing requires a confirmation dialog showing the dates and the
   included/not-selected/undated counts.
7. The page polls the status endpoint every two seconds while processing.
8. Completed jobs show the validation report and the filtered download. The
   filter form stays visible so the user can change the dates and process
   another range.
9. Validation failure and processing failure show the safe error and allow the
   user to re-preview and retry.
10. Expired jobs show a message and a link to upload again.

## Merged uploads

- The selected-file list is ordered; the first file is the template base.
- Duplicates are appended; the UI shows the backend warning count.
- Padded workbooks with different padding-row counts can be merged.
- Label-only header differences in columns not used by the reports are shown as
  job warnings; the first workbook's labels are kept.
- Extra-column values are shown as warnings; source data outside the first
  workbook's columns is rejected before merge.
- Filtered rows are sorted by `DATE TRANSMITTED` ascending; the `NO` column is
  renumbered.
- The job page shows a source table when more than one workbook was uploaded.
- The confirmation dialog states how many workbooks will be merged.

## Undated records

Records with a blank or invalid date are counted as undated/invalid and omitted
from the filtered workbook automatically. There is no policy selector and no
review step. The preview notice reports how many rows were omitted.

## Downloads

The download link is rendered only when the job is `completed` and validation
allows downloads. The backend generates the filename and enforces the same gate.
Only the filtered workbook is available.

## Verification

Automated checks:

```bash
cd frontend
npm run check
npm run build
```

Manual end-to-end verification:

- upload one workbook and confirm the single filtered download
- upload two copies and confirm the doubled counts and source table
- preview a date range and confirm included plus not-selected plus undated equals the total
- confirm and process
- receive a passing validation report
- download the filtered workbook
- reprocess with a different range and download the new result
