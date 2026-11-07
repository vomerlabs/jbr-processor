# Frontend

The frontend is an Astro application using the Node adapter and plain CSS. It
does not parse workbooks in the browser; all inspection and processing runs in
the FastAPI backend.

## Pages

- `/` — upload and inspect a workbook.
- `/jobs/{job_id}` — inspection summary, date filter, preview, processing
  confirmation, validation report, and downloads.

## Components

| Component | Responsibility |
|---|---|
| `UploadPanel.astro` | File selection, drag-and-drop, upload progress |
| `WorkbookSummary.astro` | Sheet checks, input counts, date coverage, warnings |
| `DateFilterForm.astro` | Filter mode, inclusive dates, undated policy |
| `RecordPreview.astro` | Per-sheet included/excluded/undated counts |
| `ProcessingStatus.astro` | Job state, progress, processing summary |
| `ValidationReport.astro` | Pass/warning/fail checks and details |
| `DownloadPanel.astro` | Included and excluded download links |

## API integration

`src/scripts/api.ts` contains typed wrappers for the backend endpoints. The API
base is configured at build time:

```bash
PUBLIC_API_BASE_URL=http://localhost:8000/api/v1
```

The backend must allow the frontend origin through `JBR_FRONTEND_ORIGIN`.

## Workflow behavior

1. Upload validates extension and size in the browser, then uploads to the API.
2. The job page loads the inspection and fills the date range from detected
   coverage.
3. Preview counts are requested only on demand. Changing any filter invalidates
   the preview and disables processing until a new preview is requested.
4. Processing requires a confirmation dialog showing the filter, dates, policy,
   and counts.
5. The page polls the status endpoint every two seconds while processing.
6. Completed jobs show the validation report and downloads.
7. Validation failure and processing failure show the safe error and allow the
   user to re-preview and retry.
8. Expired jobs show a message and a link to upload again.

## Undated records

When undated or invalid records exist, the policy selector is shown. The
default `require_review` policy disables processing until the user chooses
`included`, `excluded`, or `stop`.

## Downloads

Download links are rendered only when the job is `completed` and validation
allows downloads. The backend generates the filename and enforces the same gate.

## Verification

Automated checks:

```bash
cd frontend
npm run check
npm run build
```

Manual end-to-end verification was run with Playwright against the live backend
and frontend:

- upload the reference workbook from the UI
- inspect the detected records
- preview a sample date range and confirm the included and excluded counts sum
  to the total
- confirm and process
- receive a passing validation report
- download both workbooks successfully

The page remains usable on narrow screens; tables scroll horizontally and the
stats grid collapses to a single column.
