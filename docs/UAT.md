# User Acceptance Testing

Run this checklist against a staging deployment, not production, using a copy of
the real JBR workbook. The workbook is sensitive: never commit it, attach it to a
ticket, or include cell values in screenshots and logs.

## Preconditions

- Staging deployment is healthy (`/api/v1/health` returns `ok`).
- A current JBR workbook is available locally.
- The tester can open the downloaded workbook in Excel.
- The date range and ICD-10 selections to verify are agreed in advance.

## Test cases

### 1. Single workbook inspection

1. Open `/` and upload one workbook.
2. Confirm all nine sheets are recognized and the source summary appears.
3. Confirm record counts, unique dates, earliest/latest dates, undated counts,
   and ICD-10 coverage match the source workbook.

Expected: no structural errors; warnings are explained.

### 2. Date-only filtering

1. Choose an inclusive start and end date.
2. Preview.
3. Confirm `included + outside-range + undated == original` for each sheet.
4. Process and wait for validation.
5. Download the filtered workbook.

Expected: only records within the date range, sorted ascending by `DATE
TRANSMITTED`, with `NO` renumbered `1..N`.

### 3. Per-sheet ICD-10 filtering

1. Select one or more codes on one sheet and leave another sheet unfiltered.
2. Preview and confirm the per-sheet excluded/uncoded counts.
3. Process and download.
4. Open column C on each sheet and confirm the filtered sheet contains only the
   selected codes, while the unfiltered sheet still contains all dated records.

Expected: selections are independent per sheet and ANDed only with the global
date range.

### 4. Multiple workbook merge

1. Upload two workbooks in a known order.
2. Confirm the source table lists both, the counts are additive, and the first
   workbook supplied the template.
3. Check warnings for label-only header differences or extra columns.
4. Process and download.

Expected: records are appended in order, duplicates are kept, and each sheet's
ICD-10 list is the union of its sources.

### 5. Validation gate and download

1. Confirm a passing job shows the validation banner, the `checks passed`
   disclosure, and an enabled download.
2. Confirm a failed job blocks the download and shows a safe error.
3. Confirm no filesystem path, cell value, name, or serial appears in the UI
   error.

### 6. Excel verification

Open the filtered workbook in Excel and confirm:

- All nine worksheets are present in the original order.
- The five report sheets retain formulas, cached values, and formatting.
- `A5` on each report sheet reads `FOR THE PERIOD OF <selected range>`, for
  example `FOR THE PERIOD OF SEPTEMBER 1-30, 2026`.
- No `#REF!`, `#VALUE!`, `#NAME?`, `#DIV/0!`, or `#N/A` values remain.
- Print areas, orientation, page breaks, headers/footers, and merged cells are
  unchanged.
- Input totals end at the filtered last record or `GRAND TOTAL - 1`.
- The report totals match an independently checked calculation.

### 7. Reprocessing

On a completed job, choose `Change filter`, change the dates or per-sheet ICD
selections, preview again, build, and download a second file.

Expected: a new validated workbook is produced from the same upload without
re-uploading.

### 8. Expiry and restart behavior

1. Note a job URL.
2. Wait past `JBR_JOB_TTL_HOURS` or restart the backend.
3. Open the URL again.

Expected: the job is gone or expired; the UI asks for a new upload. After a
restart, no stale job directories remain in the volume.

### 9. Deployment smoke test

Run:

```bash
scripts/smoke_api.sh https://<staging-domain> /path/to/workbook.xlsx
```

Expected: upload, preview, process, and download complete; the downloaded file
is a valid XLSX.

## Sign-off

| Date | Tester | Workbook | Date range | ICD selections | Result | Notes |
|---|---|---|---|---|---|---|
| | | | | | | |
| | | | | | | |

Release is approved only when all critical cases pass and any warnings are
documented as accepted.
