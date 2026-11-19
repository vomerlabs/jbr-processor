#!/usr/bin/env bash
# End-to-end API smoke test: upload, inspect, preview, process, download.
#
# Usage:
#   scripts/smoke_api.sh [base_url] /path/to/workbook.xlsx [start_date] [end_date]
#
# The download is kept in a temporary directory and its path is printed.
set -euo pipefail

BASE_URL="${1:-http://127.0.0.1:8527}"
WORKBOOK="${2:-}"
START_DATE="${3:-}"
END_DATE="${4:-}"

if [[ -z "$WORKBOOK" ]]; then
  echo "usage: $0 [base_url] /path/to/workbook.xlsx [start_date] [end_date]" >&2
  exit 2
fi
if [[ ! -f "$WORKBOOK" ]]; then
  echo "workbook not found: $WORKBOOK" >&2
  exit 2
fi

for command in curl python3; do
  if ! command -v "$command" >/dev/null 2>&1; then
    echo "required command not found: $command" >&2
    exit 2
  fi
done

BASE_URL="${BASE_URL%/}"
WORKBOOK="$(cd "$(dirname "$WORKBOOK")" && pwd)/$(basename "$WORKBOOK")"
XLSX_CONTENT_TYPE="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
TMP_DIR="$(mktemp -d)"

UPLOAD_JSON="$TMP_DIR/upload.json"
JOB_JSON="$TMP_DIR/job.json"
PAYLOAD_JSON="$TMP_DIR/payload.json"
STATUS_JSON="$TMP_DIR/status.json"
OUTPUT_XLSX="$TMP_DIR/filtered.xlsx"

echo "Uploading $(basename "$WORKBOOK") to $BASE_URL ..."
curl -fsS \
  -F "files=@${WORKBOOK};type=${XLSX_CONTENT_TYPE}" \
  "${BASE_URL}/api/v1/workbooks" \
  -o "$UPLOAD_JSON"

JOB_ID="$(python3 -c 'import json,sys; print(json.load(open(sys.argv[1]))["job_id"])' "$UPLOAD_JSON")"
echo "Job: $JOB_ID"

curl -fsS "${BASE_URL}/api/v1/jobs/${JOB_ID}" -o "$JOB_JSON"

if [[ -z "$START_DATE" || -z "$END_DATE" ]]; then
  DATES="$(python3 -c '
import json
import sys
data = json.load(open(sys.argv[1]))
dates = [
    value
    for sheet in data["inspection"]["input_sheets"]
    for value in (sheet["earliest_date"], sheet["latest_date"])
    if value
]
if not dates:
    raise SystemExit("no dated records found")
print(min(dates), max(dates))
' "$JOB_JSON")"
  read -r START_DATE END_DATE <<< "$DATES"
fi

echo "Date range: $START_DATE to $END_DATE"
python3 -c '
import json
import sys
json.dump(
    {"start_date": sys.argv[1], "end_date": sys.argv[2]},
    open(sys.argv[3], "w"),
)
' "$START_DATE" "$END_DATE" "$PAYLOAD_JSON"

echo "Previewing ..."
curl -fsS \
  -X POST \
  -H "Content-Type: application/json" \
  --data-binary "@${PAYLOAD_JSON}" \
  "${BASE_URL}/api/v1/jobs/${JOB_ID}/preview" \
  -o "$TMP_DIR/preview.json"

echo "Processing ..."
curl -fsS \
  -X POST \
  -H "Content-Type: application/json" \
  --data-binary "@${PAYLOAD_JSON}" \
  "${BASE_URL}/api/v1/jobs/${JOB_ID}/process" \
  -o "$TMP_DIR/process.json"

STATUS="processing"
for _ in $(seq 1 180); do
  curl -fsS "${BASE_URL}/api/v1/jobs/${JOB_ID}/status" -o "$STATUS_JSON"
  STATUS="$(python3 -c 'import json,sys; print(json.load(open(sys.argv[1]))["status"])' "$STATUS_JSON")"
  case "$STATUS" in
    completed)
      break
      ;;
    failed|validation_failed|expired|rejected)
      echo "job ended in state: $STATUS" >&2
      cat "$STATUS_JSON" >&2
      exit 1
      ;;
  esac
  sleep 5
done

if [[ "$STATUS" != "completed" ]]; then
  echo "timed out waiting for completion; last status: $STATUS" >&2
  exit 1
fi

echo "Downloading filtered workbook ..."
curl -fsS \
  "${BASE_URL}/api/v1/jobs/${JOB_ID}/downloads/included" \
  -o "$OUTPUT_XLSX"

python3 -c '
import sys
import zipfile

path = sys.argv[1]
with zipfile.ZipFile(path) as archive:
    assert archive.testzip() is None, "corrupt XLSX zip"
    assert "xl/workbook.xml" in archive.namelist(), "missing workbook part"
' "$OUTPUT_XLSX"

echo "Completed successfully."
echo "Job:      $JOB_ID"
echo "Download: $OUTPUT_XLSX"
