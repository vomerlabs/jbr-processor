# JBR Workbook Processor

Workbook-aware processing for the JBR Excel template. The application accepts
the supported `.xlsx` workbook, lets the user split records by
`DATE TRANSMITTED`, and produces included and excluded workbooks that retain all
nine sheets, report layout, and calculation behavior.

This repository contains the backend, workbook processing engine, validation
gates, and Astro frontend. Deployment and user acceptance testing remain.

## Status

- Phase 0: workbook contract, formula dependency map, external-reference map,
  validation rules.
- Phase 1: upload validation, read-only inspector, job storage, inspection API.
- Phase 2: split planning, preview counts, row-rebuild and output generation.
- Phase 3: report reference repair, external-link replacement, LibreOffice
  recalculation, cached-value injection, asynchronous process endpoint.
- Phase 4: validation gates, job completion states, protected downloads.
- Phase 5: Astro frontend for upload, inspection, preview, processing,
  validation, and downloads.
- Later phases: deployment and user acceptance testing.

## Quick start

### Requirements

- Python 3.12 or newer
- Node.js 22 or newer
- LibreOffice with `soffice` on `PATH`
- The supported JBR workbook at `reference/JBR_WORKBOOK.xlsx`

### One-time setup

From the repository root:

```bash
python3 -m venv .venv
.venv/bin/pip install -e "backend[dev]"

cd frontend
npm install
cp .env.example .env   # optional; defaults to http://localhost:8000/api/v1
```

### Start the backend

Terminal 1:

```bash
cd backend
../.venv/bin/uvicorn app.main:app --reload --port 8000
```

Health check: <http://localhost:8000/api/v1/health>

### Start the frontend

Terminal 2:

```bash
cd frontend
npm run dev
```

Open <http://localhost:4321>.

The backend defaults to `JBR_FRONTEND_ORIGIN=http://localhost:4321`. If you use
a different frontend origin, set that variable and restart the backend.

### Browser workflow

1. Upload the workbook.
2. Review the inspection: sheets, counts, date coverage, and warnings.
3. Choose include or exclude mode and the start/end dates. Boundaries are
   inclusive.
4. Preview the included and excluded counts.
5. Confirm and process the workbooks.
6. Wait for validation to finish.
7. Download the included and excluded workbooks.

Processing uses LibreOffice and may take one to two minutes. Downloads are
available only when the job is `completed` and validation passes or returns
warnings.

### API-only quick start

```bash
# Upload
curl -s -F "file=@reference/JBR_WORKBOOK.xlsx;type=application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" \
  http://localhost:8000/api/v1/workbooks

# Use the returned job_id
JOB=your-job-id

curl -s -X POST "http://localhost:8000/api/v1/jobs/$JOB/preview" \
  -H 'Content-Type: application/json' \
  -d '{"mode":"include_range","start_date":"YYYY-MM-DD","end_date":"YYYY-MM-DD","undated_policy":"require_review"}'

curl -s -X POST "http://localhost:8000/api/v1/jobs/$JOB/process" \
  -H 'Content-Type: application/json' \
  -d '{"mode":"include_range","start_date":"YYYY-MM-DD","end_date":"YYYY-MM-DD","undated_policy":"require_review"}'

curl -s "http://localhost:8000/api/v1/jobs/$JOB/status"

curl -OJ "http://localhost:8000/api/v1/jobs/$JOB/downloads/included"
curl -OJ "http://localhost:8000/api/v1/jobs/$JOB/downloads/excluded"
```

Replace `YYYY-MM-DD` with dates from the inspection result.

### Tests

Backend full suite, including LibreOffice integration:

```bash
cd backend
../.venv/bin/pytest
```

Faster subsets:

```bash
../.venv/bin/pytest -m "not slow"
../.venv/bin/pytest -m "not lo"
```

Frontend checks:

```bash
cd frontend
npm run check
npm run build
```

### Test fixture

Integration tests use `reference/JBR_WORKBOOK.xlsx` by default. Set
`JBR_REFERENCE_WORKBOOK` to use a different path. The workbook is untracked and
must never be committed.

### Troubleshooting

| Symptom | Fix |
|---|---|
| CORS error | Set `JBR_FRONTEND_ORIGIN` to the exact frontend origin and restart the backend. |
| `soffice` not found | Install LibreOffice or set `JBR_LO_BINARY`. |
| Port conflict | Change the backend port and `PUBLIC_API_BASE_URL`, then restart both. |
| Upload rejected | Use `.xlsx` (not `.xlsm`) and stay under the size limit. |
| Job expired | Upload again; default retention is 4 hours. |
| Temporary files | Stored under `JBR_TEMP_ROOT` (`/tmp/jbr-processor` by default). |

## Frontend reference

The frontend is an Astro application using the Node adapter and plain CSS. See
**Quick start** for development setup.

Production build:

```bash
cd frontend
npm run build
npm run start
```

The frontend uses:

- `/` for upload and inspection.
- `/jobs/{job_id}` for inspection, preview, processing, validation, and
  downloads.

## API

| Method | Path | Purpose |
|---|---|---|
| `GET` | `/api/v1/health` | Service readiness |
| `POST` | `/api/v1/workbooks` | Upload and inspect an `.xlsx` |
| `GET` | `/api/v1/jobs/{job_id}` | Inspection result and job status |
| `GET` | `/api/v1/jobs/{job_id}/status` | Lightweight status |
| `POST` | `/api/v1/jobs/{job_id}/preview` | Included/excluded/undated counts |
| `POST` | `/api/v1/jobs/{job_id}/process` | Start asynchronous processing |
| `GET` | `/api/v1/jobs/{job_id}/downloads/included` | Download the included workbook |
| `GET` | `/api/v1/jobs/{job_id}/downloads/excluded` | Download the excluded workbook |

See **Quick start** for a complete preview/process request example.

The process endpoint accepts the same body and returns `202` with status
`processing`. Poll `/api/v1/jobs/{job_id}/status` until `completed`,
`validation_failed`, or `failed`.

A job becomes `completed` only when validation passes (or produces non-critical
warnings). Downloads are blocked for every other state. `validation_failed`
means the outputs were produced but at least one critical check failed.

### Validation

The validation report is included in `GET /api/v1/jobs/{job_id}` and the status
endpoint. It contains:

- structural checks for both outputs,
- record fingerprint reconciliation against the source,
- formula-error and cached-value checks,
- additive numeric reconciliation for report cells,
- report print-layout and merged-cell checks,
- external-link and package-integrity checks.

Validation messages contain sheet names, cell addresses, counts, and
differences only. They never include cell values or filesystem paths.

### Downloads

Downloads are protected by the unguessable job ID and are available only after
validation passes. Responses use the XLSX content type and a generated
`Content-Disposition` filename based on the original upload name and selected
date range.

## Configuration

All settings use the `JBR_` environment prefix.

| Variable | Default | Purpose |
|---|---|---|
| `JBR_TEMP_ROOT` | `/tmp/jbr-processor` | Ephemeral job directory root |
| `JBR_MAX_UPLOAD_MB` | `25` | Maximum upload size |
| `JBR_MAX_ZIP_UNCOMPRESSED_MB` | `250` | ZIP-bomb guard |
| `JBR_MAX_ZIP_ENTRIES` | `2000` | ZIP entry-count guard |
| `JBR_JOB_TTL_HOURS` | `4` | Temporary file retention |
| `JBR_CLEANUP_INTERVAL_SECONDS` | `300` | Expired-job sweep interval |
| `JBR_FRONTEND_ORIGIN` | `http://localhost:4321` | CORS origin |
| `JBR_LOG_LEVEL` | `INFO` | Log level |
| `JBR_LO_BINARY` | `soffice` | LibreOffice executable |
| `JBR_LO_TIMEOUT_SECONDS` | `300` | Recalculation timeout |
| `JBR_VALIDATION_NUMERIC_TOLERANCE` | `0.1` | Additive reconciliation tolerance |

## Privacy

Workbook contents are sensitive. The inspector never returns row-level values,
never logs cell values, and never sends workbook data to external services.
