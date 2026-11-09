# Frontend

The frontend is an Astro application using the Node adapter and plain CSS. It
does not parse workbooks in the browser; all inspection, merging, and processing
run in the FastAPI backend.

## Pages

- `/` — upload one or more workbooks and inspect them.
- `/jobs/{job_id}` — source summaries, inspection summary, date and ICD-10
  filters, preview, processing confirmation, validation report, and the
  filtered download.

## Components

| Component | Responsibility |
|---|---|
| `UploadPanel.astro` | Multiple file selection, drag-and-drop, selected-file list |
| `WorkbookSummary.astro` | Source list, sheet checks, input counts, date coverage, ICD-10 coverage, warnings |
| `DateFilterForm.astro` | Inclusive start/end dates and filter controls |
| `Icd10Filter.astro` | Searchable checkbox list of extracted ICD-10 codes |
| `RecordPreview.astro` | Per-sheet original/included/outside-range/code-excluded/undated counts |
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
3. The job page loads the inspection, fills the date range from detected
   coverage, and renders the ICD-10 code list with record counts.
4. There is no filter-mode selector. The date range is always an inclusive
   include filter; ICD-10 codes are optional and ANDed with the date range.
5. Preview counts are requested only on demand. Changing a date or toggling a
   code invalidates the preview and disables processing until a new preview is
   requested. Searching the code list does not invalidate the preview.
6. Processing requires a confirmation dialog showing the dates, selected codes,
   included/outside-range/code-excluded/undated counts.
7. The page polls the status endpoint every two seconds while processing.
8. Completed jobs show the validation report and the filtered download. The
   filter form stays visible so the user can change the dates or codes and
   process another subset.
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

## ICD-10 filter

The code list is a searchable, scrollable checkbox list sorted by record count.
Each row shows the code and how many records contain it. `Select visible` selects
the rows matching the current search; `Clear` removes every selection.

- Zero selected codes means no code filter.
- One or more selected codes keep only records whose column C contains at least
  one selected code.
- A record with multiple codes counts once under each code.
- Records with no code are omitted and counted only while a code filter is
  active.
- If extraction is unavailable (missing header or too many distinct values),
  the list is replaced by a notice and date-only filtering still works.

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
- confirm the ICD-10 list shows codes and record counts, search for a code, and
  toggle it
- preview a date range and confirm included plus outside-range plus
  code-excluded plus undated equals the total
- preview with a code filter and confirm only matching records are included
- confirm and process
- receive a passing validation report
- download the filtered workbook and confirm column C matches the selection
- reprocess with a different range or code selection and download the new result
