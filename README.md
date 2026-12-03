# JBR Workbook Processor

Workbook-aware processing for the JBR Excel template. The application accepts
one or more supported `.xlsx` workbooks, merges multiple uploads in selection
order, lets the user filter records by `DATE TRANSMITTED` and optional ICD-10
codes extracted from column C, and produces one filtered workbook that retains
all nine sheets, the report layout, and the calculation behavior.

To extract another subset, reprocess the same job with different dates or
ICD-10 codes. The excluded/complement workbook is not produced.

This repository contains the backend, workbook processing engine, validation
gates, Astro frontend, Docker Compose deployment stack, and CI. User acceptance
testing and release remain.

## Status

- Phase 0: workbook contract, formula dependency map, external-reference map,
  validation rules.
- Phase 1: upload validation, read-only inspector, job storage, inspection API.
- Phase 2: filter planning, preview counts, row-rebuild and filtered output
  generation.
- Phase 3: report reference repair, external-link replacement, LibreOffice
  recalculation, cached-value injection, asynchronous process endpoint.
- Phase 4: validation gates, job completion states, protected downloads.
- Phase 5: Astro frontend for upload, inspection, preview, processing,
  validation, and download.
- Phase 6: merged multi-workbook upload and single filtered output.
- Per-sheet ICD-10 code extraction from column C and independent searchable
  filters combined with the global date range.
- Deployment: Docker Compose stack, container health checks, CI, generic
  deployment guide below, and a separate Dokploy/Traefik guide.
- Later phases: user acceptance testing and release.

## Quick start

### Requirements

**Local development**

- Python 3.12 or newer (`requires-python` in `backend/pyproject.toml`)
- Node.js 22.23.4 or newer with npm 9.6.5 or newer (Astro 7 engine requirement)
- LibreOffice with `soffice` on `PATH`
- The supported JBR workbook at `reference/JBR_WORKBOOK.xlsx` for tests and UAT

LibreOffice is required locally for processing and multi-workbook uploads,
because openpyxl does not calculate formulas and the merged source is
recalculated before inspection.

**Docker / Dokploy deployment**

- Docker Engine and Docker Compose v2 on the build host
- At least 2 vCPU, 8 GB RAM, and 20 GB free disk; increase these for large
  workbooks or concurrent users
- No host Python, Node.js, or LibreOffice installation is required

The images pin Python 3.13, Node.js 24, LibreOffice 25.2, and the report fonts.
The application containers do not need outbound network access at runtime;
Dokploy/build hosts need it only while pulling and building images.

### One-time setup

From the repository root:

```bash
python3 -m venv .venv
.venv/bin/pip install -e "backend[dev]"

cd frontend
npm install
cp .env.example .env   # optional; defaults to http://localhost:8528/api/v1
```

### Start the backend

Terminal 1:

```bash
cd backend
../.venv/bin/uvicorn app.main:app --reload --port 8528
```

Health check: <http://localhost:8528/api/v1/health>

### Start the frontend

Terminal 2:

```bash
cd frontend
npm run dev
```

Open <http://localhost:8529>.

The backend defaults to `JBR_FRONTEND_ORIGIN=http://localhost:8529`. If you use
a different frontend origin, set that variable and restart the backend.

### Browser workflow

1. Upload one workbook, or select several workbooks to merge.
2. Review the inspection: sources, sheets, counts, date coverage, per-sheet
   ICD-10 codes extracted from column C, and warnings.
3. Choose the inclusive start and end dates. The date range applies to every
   input sheet.
4. Optionally open an input sheet's ICD-10 section and select one or more of its
   codes. Each sheet has its own filter; leave a sheet's list unchecked to keep
   all of its dated records.
5. Preview the per-sheet included, outside-range, code-excluded, no-code, and
   undated counts; undated/invalid rows are counted and omitted.
6. Confirm and process the filtered workbook.
7. Wait for validation to finish.
8. Download the filtered workbook.
9. To extract another subset, process the job again with different dates or
   per-sheet code selections.

Multiple uploads are merged in selection order. The first workbook supplies the
template, headers, report sheets, formatting, and print settings. Duplicate
records are appended as separate records; they are never silently removed.
Records with a blank or unparseable `DATE TRANSMITTED` are counted as undated
or invalid and omitted automatically; there is no disposition step. ICD-10
values are extracted from column C for each input sheet, split on `/`, `+`,
`;`, `,`, `|`, and whitespace, and exposed as that sheet's filter options. A
sheet with selected codes keeps only dated records containing one of that
sheet's selected codes; its dated records with no code are counted as uncoded
and omitted. A sheet with no selected codes stays date-only, including uncoded
records. Filtered rows are sorted by `DATE TRANSMITTED` ascending, and the `NO`
column is renumbered `1..N` in each input sheet.

Processing uses LibreOffice and may take a minute or two. Merged uploads take
longer because the combined source is recalculated during upload. Downloads are
available only when the job is `completed` and validation passes or returns
warnings.

### Performance and memory

Inspection is a read-only streaming pass. It does not materialize the whole
workbook twice, and it builds a compact record index (row, parsed date,
ICD-10 codes) for preview and processing. On the 4.2 MB reference workbook this
reduced inspection from roughly 36 s and 730 MB to roughly 5–7 s and 40–50 MB.

Other phases are kept memory-bounded:

- Preview and plan building use the record index and do not reopen the
  workbook.
- Merge snapshots one input sheet at a time instead of holding every sheet from
  every source; record fingerprints are retained for validation.
- Cached-value injection reads formulas and values in read-only mode instead of
  loading two full workbooks.
- Combined-source verification streams rows and formula values instead of
  loading the combined workbook twice.
- Validation collects report coordinates and total columns, then closes the
  formula workbook before loading the value-only copy.
- Empty trailing rows below each input sheet's summary/reference block are
  removed before recalculation and download. Used rows keep their numbers, so
  print areas, defined names, and report formulas stay valid.

Structured logs include `phase_completed` events with `duration_ms`,
`peak_rss_mb`, and `child_peak_rss_mb`. Use these to identify whether
inspection, merge, LibreOffice recalculation, injection, or validation is the
dominant cost for a particular workbook.

openpyxl memory scales with the number of cells, not the compressed file size.
Building the final workbook still requires one full workbook copy, so very
large workbooks remain memory-heavy. A two-workbook merge additionally holds
the base workbook and the secondary source workbook while its rows are
snapshotted. For memory-constrained deployments run the backend with a single
worker, avoid concurrent uploads/processing, and keep
`JBR_MAX_TOTAL_UPLOAD_MB` and `JBR_MAX_MERGE_FILES` sized to available RAM.

### API-only quick start

```bash
# Single workbook upload
curl -s -F "file=@reference/JBR_WORKBOOK.xlsx;type=application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" \
  http://localhost:8528/api/v1/workbooks

# Multiple workbook upload (merged in order)
curl -s \
  -F "files=@first.xlsx;type=application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" \
  -F "files=@second.xlsx;type=application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" \
  http://localhost:8528/api/v1/workbooks

# Use the returned job_id
JOB=your-job-id

cat > payload.json <<'JSON'
{
  "start_date": "YYYY-MM-DD",
  "end_date": "YYYY-MM-DD",
  "icd10_codes_by_sheet": {
    "REGULAR '21": ["A09.9"]
  }
}
JSON

curl -s -X POST "http://localhost:8528/api/v1/jobs/$JOB/preview" \
  -H 'Content-Type: application/json' \
  -d @payload.json

curl -s -X POST "http://localhost:8528/api/v1/jobs/$JOB/process" \
  -H 'Content-Type: application/json' \
  -d @payload.json

curl -s "http://localhost:8528/api/v1/jobs/$JOB/status"

curl -OJ "http://localhost:8528/api/v1/jobs/$JOB/downloads/included"
```

Replace `YYYY-MM-DD` with dates from the inspection result.
`icd10_codes_by_sheet` is optional; omit it, pass `null`, or pass `{}` to filter
by date only. Each key is an exact input sheet name and each value is that
sheet's code list. Codes must come from
`GET /api/v1/jobs/{job_id}` (`inspection.input_sheets[].icd10_codes`). The
single remaining download is the filtered workbook. To extract a different
subset, call preview and process again with different dates or per-sheet
selections.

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
PUBLIC_API_BASE_URL=/api/v1 npm run build
```

CI (`.github/workflows/ci.yml`) runs backend lint/tests on Python 3.12 and 3.13,
the frontend check/build, and a Docker Compose smoke test on pushes and pull
requests.

### Test fixture

Integration tests use `reference/JBR_WORKBOOK.xlsx` by default. Set
`JBR_REFERENCE_WORKBOOK` to use a different path. The workbook is untracked and
must never be committed.

### Troubleshooting

| Symptom | Fix |
|---|---|
| CORS error | Set `JBR_FRONTEND_ORIGIN` to the exact frontend origin and restart the backend. |
| `soffice` not found | Install LibreOffice or set `JBR_LO_BINARY`. |
| Port conflict | Local dev uses backend `8528`, frontend `8529`, and Docker gateway `8527`. Change the matching value and `PUBLIC_API_BASE_URL`/`GATEWAY_PORT`, then restart. |
| Upload rejected | Use `.xlsx` (not `.xlsm`) and stay under the per-file and total size limits. |
| Multi-upload rejected | Use at most 6 files, 25 MB each, and 100 MB total by default. |
| Column total mismatch | Edit only the `SUM` range in the listed `GRAND TOTAL` cells; end at the last record or the row above `GRAND TOTAL`, keeping any rounding adjustment. |
| Job expired | Upload again; default retention is 4 hours. |
| Container unhealthy | Check `docker compose logs backend`; the healthcheck requires `soffice` and a writable `/data/jobs`. |
| Volume permission denied | Ensure `/data/jobs` is writable by uid `10001`, or recreate the `jbr-data` volume. |
| 502 from the gateway | Check that backend/frontend are healthy and on the internal network. |
| 413 upload error | Raise the gateway `client_max_body_size` and any upstream proxy limit above `JBR_MAX_TOTAL_UPLOAD_MB`. |
| Temporary files | Stored under `JBR_TEMP_ROOT` (`/tmp/jbr-processor` locally, `/data/jobs` in Docker). |

## Deployment

The container stack uses app-specific ports rather than the usual framework
defaults:

| Component | Port | Exposure |
|---|---|---|
| `gateway` (nginx) | `8527` | Loopback for a generic host; Traefik target in Dokploy |
| `backend` (FastAPI) | `8528` | Internal only |
| `frontend` (Astro) | `8529` | Internal only |

Only `8527` should be reachable from outside the Docker network. Never publish
`8528` or `8529`.

### Docker Compose on a generic host

Requirements: Docker Engine, Docker Compose v2, 2+ vCPU, 8 GB RAM, and about
20 GB of disk. The backend image installs LibreOffice; the host does not need
it.

1. Create the environment file:

   ```bash
   cp .env.compose.example .env
   ```

   Set `JBR_FRONTEND_ORIGIN` to the public origin. For a local smoke test,
   `http://localhost:8527` is sufficient.

2. Build and start the stack. The base compose file publishes no host ports;
   the local override binds the gateway to loopback on `8527`:

   ```bash
   docker compose -f docker-compose.yml -f docker-compose.local.yml up -d --build
   ```

3. Check health:

   ```bash
   curl -fsS http://127.0.0.1:8527/api/v1/health
   ```

   The response must report `status`, `libreoffice_available: true`, and
   `temp_root_writable: true`.

4. Run an end-to-end smoke test with a test workbook:

   ```bash
   scripts/smoke_api.sh http://127.0.0.1:8527 /path/to/test-workbook.xlsx
   ```

5. Put an HTTPS reverse proxy and access control in front of
   `127.0.0.1:8527`. The application has no built-in authentication. For
   Dokploy and Traefik, follow
   [docs/DOKPLOY_DEPLOYMENT.md](docs/DOKPLOY_DEPLOYMENT.md). For the acceptance
   checklist, see [docs/UAT.md](docs/UAT.md).

### Operations

```bash
# Logs
docker compose -f docker-compose.yml -f docker-compose.local.yml logs -f backend

# Rebuild after an update
git pull
docker compose -f docker-compose.yml -f docker-compose.local.yml up -d --build

# Stop
docker compose -f docker-compose.yml -f docker-compose.local.yml down
```

- Job metadata is held in memory. A restart or redeploy invalidates existing
  job links; the startup sweep removes stale job directories from the volume.
- The named volume `jbr-data` stores temporary uploads and outputs. Jobs expire
  after `JBR_JOB_TTL_HOURS` (4 hours by default); there is no database and no
  backup requirement.
- Run one backend worker. Do not scale the backend service: the job store and
  cleanup sweep assume a single process.
- Keep `BACKEND_MEMORY` (default `4g`) sized for the largest workbook. The
  backend serializes heavy work with `JBR_MAX_CONCURRENT_JOBS=1` by default.
- Closing the browser does not cancel a job, but a container restart does.

## Frontend reference

The frontend is an Astro application using the Node adapter and plain CSS. See
**Quick start** for development setup.

Production build:

```bash
cd frontend
PUBLIC_API_BASE_URL=/api/v1 npm run build
npm run start
```

`PUBLIC_API_BASE_URL` is baked in at build time. Production uses the
same-origin `/api/v1` path through the gateway; changing it requires rebuilding
the frontend.

The frontend uses:

- `/` for upload, merge selection, and inspection.
- `/jobs/{job_id}` for inspection, source summaries, date and ICD-10 filters,
  preview, processing, validation, and the filtered download.

## API

| Method | Path | Purpose |
|---|---|---|
| `GET` | `/api/v1/health` | Service readiness |
| `POST` | `/api/v1/workbooks` | Upload one or more `.xlsx` workbooks and inspect them |
| `GET` | `/api/v1/jobs/{job_id}` | Inspection result, source summaries, and job status |
| `GET` | `/api/v1/jobs/{job_id}/status` | Lightweight status |
| `POST` | `/api/v1/jobs/{job_id}/preview` | Included/outside-range/code-excluded/undated counts |
| `POST` | `/api/v1/jobs/{job_id}/process` | Start asynchronous processing |
| `GET` | `/api/v1/jobs/{job_id}/downloads/included` | Download the filtered workbook |

The upload endpoint accepts a repeated `files` field. The legacy single `file`
field remains supported. The preview and process endpoints accept the same body:

```json
{
  "start_date": "YYYY-MM-DD",
  "end_date": "YYYY-MM-DD",
  "icd10_codes_by_sheet": {
    "REGULAR '21": ["A09.9"],
    "POS '21": ["J18.92"]
  }
}
```

`icd10_codes_by_sheet` is optional. An omitted, `null`, or empty object means no
ICD-10 filters. Keys must be exact input sheet names; an empty list for a sheet
means that sheet stays unfiltered. When a sheet has selected codes, its dated
records must contain at least one of that sheet's selected codes. Codes are
matched only against the values extracted for that sheet. Sheets without a
selection keep all of their dated records, including uncoded ones. The date
range remains global. Records with a blank or unparseable `DATE TRANSMITTED`
are counted as undated/invalid and omitted from the filtered workbook.
The process endpoint returns `202` with status `processing`. Poll
`/api/v1/jobs/{job_id}/status` until `completed`, `validation_failed`, or
`failed`.

A job becomes `completed` only when validation passes (or produces non-critical
warnings). The download is blocked for every other state. `validation_failed`
means the output was produced but at least one critical check failed.

### Merge behavior

- Files are merged in upload order; per-sheet row order is preserved.
- The first workbook supplies the template. Sources may use the compact or
  padded nine-sheet variant.
- Padded totals ending at `GRAND TOTAL - 1` are accepted and rewritten to the
  filtered last record.
- Grand-total row subtotals such as `=SUM(AE406:AN406)` are accepted and
  preserved.
- An unsupported column-total range is rejected with the workbook, sheet, cell,
  detected `SUM` range, expected range, and the correction to make.
- The number of padded rows may differ between sources.
- Report-referenced headers must match. Label-only differences in non-report
  columns are allowed and reported as a warning.
- Records are appended. There is no deduplication.
- Values outside the template columns are reported as warnings. Values outside
  the first workbook's columns are kept as-is with a warning, so merge order
  does not change acceptance.
- The combined source is recalculated before inspection, so multi-file upload
  requires LibreOffice.
- ICD-10 codes are re-extracted from column C of the combined records after
  merge, so each sheet's filter list is the union of that sheet's uploaded
  sources.
- Single-file upload bypasses the merge step.
- The combined source and all uploads expire with the job.

### Validation

The validation report is included in `GET /api/v1/jobs/{job_id}` and the status
endpoint. It contains:

- structural checks for the filtered output,
- record fingerprint reconciliation against the combined source,
- Per-sheet ICD-10 filter consistency: every included record on a filtered
  sheet contains one of that sheet's selected codes,
- formula-error and cached-value checks,
- input total reconciliation for plain `SUM` total columns,
- full-range report identity when the filter selects every record,
- report print-layout and merged-cell checks,
- report period label (`FOR THE PERIOD OF ...` on `A5` of the five report
  sheets) matching the processed date range,
- external-link and package-integrity checks,
- for merged jobs, source checksum and combined-record integrity checks.

Partial-range report values are not numerically reconciled against the source,
because the excluded/complement workbook is no longer produced. They are still
checked structurally, for formula errors, and for correct reference rows.

Validation messages contain sheet names, cell addresses, counts, and
differences only. They never include cell values or filesystem paths.

### Template notes

The compact fixture is `reference/JBR_WORKBOOK.xlsx`. The June/July fixtures use
the padded variant, where actual records end before `GRAND TOTAL` and pre-filled
template rows continue to the row above it. Their headers differ in some
provider-specific columns (`ROYMED` vs `PIMA`); because those columns are not
referenced by the five reports, the merge keeps the first workbook's labels and
reports a warning. The compact fixture has a stray value at `REGULAR '21!NM96`,
which is reported as a warning. If a workbook contains values outside the first
workbook's columns, the merge rejects that source because the data cannot be
represented in the base template.

### Downloads

Downloads are protected by the unguessable job ID and are available only after
validation passes. Responses use the XLSX content type and a generated
`Content-Disposition` filename based on the first upload name, the combined
source count, and the selected date range. For example:

```text
JBR_WORKBOOK_filtered_2026-09-01_2026-09-30.xlsx
JBR_WORKBOOK_combined_3_workbooks_filtered_2026-09-01_2026-09-30.xlsx
```

## Configuration

All settings use the `JBR_` environment prefix.

| Variable | Default | Purpose |
|---|---|---|
| `JBR_TEMP_ROOT` | `/tmp/jbr-processor` | Ephemeral job directory root |
| `JBR_MAX_UPLOAD_MB` | `25` | Maximum size per upload |
| `JBR_MAX_TOTAL_UPLOAD_MB` | `100` | Maximum combined upload size |
| `JBR_MAX_MERGE_FILES` | `6` | Maximum files in one merged upload |
| `JBR_MAX_ZIP_UNCOMPRESSED_MB` | `250` | ZIP-bomb guard per workbook |
| `JBR_MAX_ZIP_ENTRIES` | `2000` | ZIP entry-count guard |
| `JBR_JOB_TTL_HOURS` | `4` | Temporary file retention |
| `JBR_CLEANUP_INTERVAL_SECONDS` | `300` | Expired-job sweep interval |
| `JBR_FRONTEND_ORIGIN` | `http://localhost:8529` | CORS origin |
| `JBR_LOG_LEVEL` | `INFO` | Log level |
| `JBR_LO_BINARY` | `soffice` | LibreOffice executable |
| `JBR_LO_TIMEOUT_SECONDS` | `300` | Recalculation timeout |
| `JBR_VALIDATION_NUMERIC_TOLERANCE` | `0.1` | Input-total and full-range numeric tolerance |
| `JBR_REQUIRE_LIBREOFFICE` | `false` | Fail startup when `soffice` is missing; enabled in the Compose stack |
| `JBR_MAX_CONCURRENT_JOBS` | `1` | Serialize heavy inspection/merge/processing work; raise only with enough RAM |

In the container stack, `JBR_TEMP_ROOT` is fixed to `/data/jobs`, which is the
`jbr-data` volume. The dev default remains `/tmp/jbr-processor`.

## Privacy

Workbook contents are sensitive. The inspector returns distinct per-sheet
ICD-10 code values and aggregate counts solely as filter options; it never
returns row-level values, names, serials, or paths, never logs cell values, and
never sends workbook data to external services.
