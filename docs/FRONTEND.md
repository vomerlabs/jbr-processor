# Frontend

The frontend is an Astro application using the Node adapter and plain CSS. It
does not parse workbooks in the browser; all inspection, merging, and processing
run in the FastAPI backend.

## Pages

- `/` — upload one or more workbooks, inspect them, and read the template
  constraints.
- `/jobs/{job_id}` — workbook summary, date and ICD-10 filters, record preview,
  processing confirmation, validation report, and the filtered download.

## Components

| Component | Responsibility |
|---|---|
| `UploadPanel.astro` | Multiple file selection, drag-and-drop, selected-file list |
| `WorkbookSummary.astro` | Source list, sheet checks, input counts, date coverage, ICD-10 coverage, warnings |
| `DateFilterForm.astro` | Inclusive start/end dates and filter controls |
| `Icd10Filter.astro` | Per-sheet accordion of searchable ICD-10 checkbox lists |
| `RecordPreview.astro` | Per-sheet counts, preview notices, and the build action |
| `ProcessingStatus.astro` | Job state, build steps, progress, and the change-filter action |
| `ValidationReport.astro` | Pass/warning/fail banner and collapsible checks |
| `DownloadPanel.astro` | Filtered workbook download link |

## API integration

`src/scripts/api.ts` contains typed wrappers for the backend endpoints. The API
base is configured at build time.

Local development (backend port `8528`):

```bash
PUBLIC_API_BASE_URL=http://localhost:8528/api/v1
```

Production (same origin through the gateway):

```bash
PUBLIC_API_BASE_URL=/api/v1
```

The container build sets the production value. Changing it requires rebuilding
the frontend. The backend also allows `JBR_FRONTEND_ORIGIN` for direct
cross-origin calls, but the normal deployment path is same-origin.

## Production build

The Astro server listens on port `8529` inside the container. The Docker gateway
on `8527` proxies `/api/*` to the backend on `8528` and everything else to the
frontend.

`astro.config.mjs` sets `session: false`. The app does not use sessions, and
Astro otherwise enables a filesystem session driver using a build-machine path.
CI fails if that driver is bundled.

## Workflow behavior

1. Upload validates extension, per-file size, total size, and file count in the
   browser, then uploads the selected files in order.
2. A single file bypasses merging. Multiple files are merged by the backend; the
   first file supplies the template.
3. The job page loads the inspection, fills the date range from detected
   coverage, and renders one collapsible ICD-10 section per input sheet.
4. There is no filter-mode selector. The date range is always an inclusive
   include filter and applies to every sheet. Each sheet's ICD-10 selection is
   optional and ANDed with the date range only for that sheet.
5. Preview counts are requested only on demand. Changing a date or toggling a
   code invalidates the preview, hides the preview panel, and removes the build
   action until a new preview is requested. Searching a sheet's code list does
   not invalidate the preview.
6. The build action sits in the preview panel and requires a confirmation dialog
   showing the dates, each filtered sheet's selection, and the
   included/outside-range/code-excluded/undated counts.
7. The page polls the status endpoint every two seconds while processing.
8. Completed jobs hide the filter card and show the build summary, download, and
   validation report. The `Change filter` action clears the visible result panels
   and reopens the filter for another subset.
9. Passing validation checks are collapsed behind a `checks passed` disclosure.
   Warning and failure reports open the check list automatically.
10. Validation failure and processing failure show the safe error and allow the
    user to re-preview and retry. Multi-line safe errors, such as total-formula
    diagnostics, preserve their line breaks in alert boxes.
11. Expired jobs show a message and a link to upload again.

## Merged uploads

- The selected-file list is ordered; the first file is the template base.
- Duplicates are appended; the UI shows the backend warning count.
- Padded workbooks with different padding-row counts can be merged.
- Label-only header differences in columns not used by the reports are shown as
  job warnings; the first workbook's labels are kept.
- Extra-column values are shown as warnings. Values outside the first
  workbook's columns are kept as-is with a warning; merge order does not change
  acceptance.
- Filtered rows are sorted by `DATE TRANSMITTED` ascending; the `NO` column is
  renumbered.
- The job page shows a source table when more than one workbook was uploaded.
- The confirmation dialog states how many workbooks will be merged.

## Per-sheet ICD-10 filters

The filter card contains one collapsible section per input sheet. Each section
has its own searchable, scrollable checkbox list sorted by record count, with
`Select visible` and `Clear`. The section summary shows the sheet name, code
count, and a badge (`All codes`, `N selected`, or `Unavailable`). A global
`Clear all sheets` action resets every sheet.

- A sheet with zero selected codes has no code filter and keeps all of its dated
  records, including uncoded rows.
- A sheet with selected codes keeps only its records whose column C contains at
  least one of that sheet's selected codes; its uncoded rows are omitted and
  counted.
- Selections are independent. Selecting a code on one sheet does not affect
  another sheet.
- A record with multiple codes counts once under each code.
- If extraction is unavailable for a sheet (missing header or too many distinct
  values for that sheet), that section shows a notice; other sheets remain
  filterable.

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
PUBLIC_API_BASE_URL=/api/v1 npm run build
```

Manual end-to-end verification:

- upload one workbook and confirm the single filtered download
- upload two copies and confirm the doubled counts and source table
- confirm each sheet has its own ICD-10 section with codes and record counts,
  search within one sheet, and toggle a code
- preview a date range and confirm included plus outside-range plus
  code-excluded plus undated equals the total
- filter only one sheet and confirm the other sheets still include all of their
  dated records
- filter two sheets differently and confirm each sheet's exclusions are
  independent
- confirm and build
- receive a passing validation banner and open the checks disclosure
- download the filtered workbook and confirm column C matches each filtered
  sheet's selection
- choose `Change filter`, reprocess with different per-sheet selections, and
  download the new result
