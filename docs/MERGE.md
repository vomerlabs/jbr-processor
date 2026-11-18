# Merged Workbook Upload

The application accepts one or more `.xlsx` workbooks. When more than one is
uploaded, the backend merges them into one combined source before filtering.

## Semantics

- Files are processed in upload/selection order.
- Within each input sheet, each workbook's record order is preserved.
- The first workbook supplies the template: headers, report sheets, formatting,
  print settings, and workbook-level structure.
- Records from all workbooks, including the first, are appended into the
  combined input sheets.
- The combined source is recalculated with LibreOffice, inspected, and then used
  for preview and processing.
- Snapshots are collected one input sheet at a time and discarded after that
  sheet is rebuilt. Per-record fingerprints are retained so validation can
  verify the combined records without reopening every source.
- The base workbook's reference-row classification is reused, so merge does not
  load a second data-only copy of the first workbook.
- ICD-10 codes are re-extracted from column C of the combined records, so each
  sheet's filter list is the union of that sheet's uploaded sources.
- The job produces one filtered workbook. To extract another subset,
  reprocess the job with different dates or ICD-10 codes, including after a
  completed run.
- Records with a blank or invalid `DATE TRANSMITTED` from any source are counted
  and omitted by the filter.

## Duplicate records

There is no deduplication. If the same `SERIAL #` appears in more than one
workbook, both rows are kept and counted. The UI shows a count-only warning when
duplicate serial numbers are detected. This keeps the merge deterministic and
avoids silently changing totals.

## Template compatibility

Every source must use one of the supported nine-sheet JBR variants:

- exactly the expected sheets, in the expected order;
- the same header rows, date header, and data start row;
- helper and reference rows at `GRAND TOTAL + 1` and `+2`;
- totals ending at the last actual record or `GRAND TOTAL - 1`;
- record formulas limited to same-row relative references;
- no record data outside the first workbook's supported columns;
- identical headers in columns referenced by the five report sheets.

The number of padded template rows between the last record and `GRAND TOTAL` may
differ between sources. Label-only header differences in columns not referenced
by the reports are allowed; the first workbook's labels are kept and a warning is
added. Values outside the template columns are reported as warnings; a source is
rejected only when it contains data outside the first workbook's columns, since
that data cannot be represented in the base template. Incompatible sources are rejected with a safe error before any combined
file is produced.

## Appended row formatting

Values, formulas, hyperlinks, and comments come from the source row. Cell
styles, number formats, and row dimensions come from the first workbook's
data-row prototype. This avoids copying style-table indices from a different
workbook and keeps the merged output visually consistent with the template.

## Limits

Defaults, configurable with `JBR_` settings:

- 12 files per upload (`JBR_MAX_MERGE_FILES`)
- 25 MB per file (`JBR_MAX_UPLOAD_MB`)
- 100 MB total (`JBR_MAX_TOTAL_UPLOAD_MB`)

The combined record count per sheet must stay below Excel's row limit after
reserving the three summary rows.

## Failure modes

| Failure | Result |
|---|---|
| Missing, extra, or reordered sheets | 422 `workbook_structure` |
| Report-referenced header or data-layout mismatch | 422 `workbook_structure` |
| Total formulas outside the supported boundaries | 422 `workbook_structure` |
| Non-translatable record formula | 422 `workbook_structure` |
| Record data outside supported columns | 422 `workbook_structure` |
| Source data outside the first workbook's columns | 422 `workbook_structure` |
| Combined record limit exceeded | 422 `workbook_structure` |
| LibreOffice missing, timeout, or recalculation failure | 500 `processing_error` |
| Combined verification failure | 500 `processing_error` |

A failed merge deletes the job directory. No partial job is exposed.

## Validation

For merged jobs the validator checks:

- every uploaded source checksum is unchanged;
- the combined records match the concatenated source records, per sheet, in
  upload order;
- the filtered records match the combined source;
- the standard structural, formula, reference, input-total, report-layout, and
  per-sheet ICD-10 filter-consistency checks.

When the filter selects every record, full-range report values are also compared
against the combined source. Partial-range report values are not numerically
reconciled against the source because no excluded/complement workbook is built.

## Privacy

Merge errors and logs never include cell values or filesystem paths. They may
include sanitized filenames, source positions, sheet names, counts, and cell
addresses where needed.
