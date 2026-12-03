# Validation Rules

Validation is a release gate. The download is enabled only when all critical
checks pass.

## Structural checks

- All nine expected sheets exist.
- Sheet order is preserved.
- The five report sheets retain their layouts, merged cells, and print areas.
- Every input sheet has:
  - `DATE TRANSMITTED` in column B,
  - a detected data region,
  - a `GRAND TOTAL` row,
  - helper and report-reference rows at `total + 1` and `total + 2`.
- Total formulas start at row 4 and end at the output's last record row.
- No `xl/externalLinks` part remains.
- No formula contains an external `[n]` token.

## Record reconciliation

For each input sheet:

```text
original records = included records
                 + not-selected records (outside the date range)
                 + code-excluded records (per-sheet ICD-10 filter)
                 + undated records
```

`not-selected` means dated records outside the range. `code-excluded` means
dated in-range records that do not contain one of that sheet's selected ICD-10
codes; `uncoded` is the subset with no usable code. `undated` means blank or
unparseable dates.
Undated records are always omitted from the output; `invalid` is a subset of
`undated`.

Additional checks:

- Undated rows are never included and never duplicated.
- No record is in more than one of included, not selected, code-excluded, or
  undated; `uncoded` is a subset of `code-excluded`.
- Every eligible record appears exactly once in the filtered output.
- Every included record on a filtered sheet contains at least one of that
  sheet's selected ICD-10 codes. Unfiltered sheets are not code-checked.
- Original relative row order is preserved.
- Preview counts match output counts.
- Each record has a stable source identity (source row index plus normalized
  key values).
- The effective source workbook checksum is unchanged.
- For merged jobs, every uploaded source checksum is unchanged and the combined
  records match the per-record fingerprints captured during merge in upload
  order.

## Reference-row checks

- Dynamic reference cells point at the output's total row.
- Intentional zeros reported by the source inspection remain zero. The compact
  fixture reports `FY241`, `GJ241`, `GK241`, `GL241`, and `GM241` on
  `REGULAR '21`; the padded variant reports none.
- No reference-row cell is classified as unresolved.
- Report formulas reference only the output's reference row or grand-total row;
  both are remapped during filtering.

## Numeric checks

- Recalculate input totals independently and compare with the grand total row
  for plain `SUM` total columns.
- When the filter selects every record, compare all numeric report values
  against the source within the configured tolerance.
- Scan cached values for `#REF!`, `#VALUE!`, `#NAME?`, `#DIV/0!`, and `#N/A`.
- Partial-range report values are not numerically reconciled against the
  source, because the excluded/complement workbook is no longer produced.

### Implemented automated checks

- `source_unchanged` — the effective/combined source checksum is unchanged.
- `uploaded_sources_unchanged` — every original upload checksum is unchanged
  (merged jobs).
- `merge_integrity` — combined records match the uploaded sources in order
  (merged jobs).
- `package_integrity` — the output is a valid XLSX package with no external-link
  parts.
- `sheet_structure` — all nine sheets exist in the original order.
- `input_structure` — header, record boundary, total, helper, and reference rows
  are correctly positioned.
- `total_formulas` — column totals use the output's record boundary, including
  padded-source totals rewritten from `GRAND TOTAL - 1`; grand-total row
  subtotals such as `=SUM(AE406:AN406)` are accepted as-is.
- `reference_rows` — reference-row cells point at the new total row; source-
  reported intentional zeros are preserved.
- `report_references` — no report formula points at an old reference row,
  old grand-total row, or external workbook.
- `record_partition` — every record is included, outside the date range,
  code-excluded, or undated exactly once; the four sets are disjoint and cover
  the original.
- `code_filter_consistency` — every included output row on a filtered sheet
  contains at least one of that sheet's selected codes; unfiltered sheets are
  skipped.
- `record_reconciliation` — output records match the selected source rows by
  fingerprint and order.
- `report_formula_errors` — no error values or missing cached results in the five
  report sheets.
- `input_formula_errors` — warning-only scan of input sheets.
- `included_totals` — plain `SUM` total columns match the sum of included
  record values.
- `full_range_identity` — when the filter selects every record, numeric report
  values match the source.
- `report_print_layout` — report print areas and page setup are preserved.
- `report_merge_layout` — warning-only merged-cell comparison.
- `report_dimension_layout` — warning-only column-width and row-height comparison.
- `report_period_label` — warning-only check that `A5` on every report sheet
  matches the `FOR THE PERIOD OF ...` label for the processed date range.

## Input total reconciliation

For each total cell whose formula is exactly
`=SUM(<col>4:<col><last>)`, the validator sums the cached values of the included
data rows in that column and compares the result with the cached total. The
tolerance is `JBR_VALIDATION_NUMERIC_TOLERANCE` (default `0.1`). Adjusted totals
such as `=SUM(...)+0.01` are covered by the range check but not this numeric
check.

## Full-range identity

When `included_total == original_total`, `not_selected_total == 0`, and
`code_excluded_total == 0`, every numeric report cell in the filtered output is
compared with the source. This preserves the old full-range regression
guarantee. For partial filters, no equivalent source comparison is possible
without the excluded workbook.

## Record fingerprints

Fingerprints hash non-formula cell values only and ignore the display-only `NO`
column, which is renumbered in the filtered output. Numeric values are
normalized to six decimal places because openpyxl can round-trip floats with
tiny representation differences. Output fingerprints are compared to the source
fingerprints in original order for every sheet.

## Download gate

The download is enabled only when the report status is `pass` or `warning`.
Critical failures set the job to `validation_failed`; processing errors set it to
`failed`. Both block the download and expose only privacy-safe details.

## Formula checks

- Data-row formulas retain the same structure, translated to the new row.
- Total ranges use the output's data boundary.
- Helper formulas reference the output's total row.
- The 12 NBB cells are internal.
- `CONSO SUM!C80` is `'NBB SUM'!C<TOTAL PACKAGE row>` (`C91` compact,
  `C93` padded).
- Report sheets contain the expected number of formula cells.
- No stale reference to a previous reference row remains.

## Visual and print checks

Automated validation compares the five report sheets against the source:

- print area,
- orientation and paper size,
- scaling and fit-to-page settings,
- print title rows and columns,
- merged-cell ranges,
- column widths and row heights.

These checks catch structural print-layout regressions. PDF/image rendering and
page-count comparison remain part of final user acceptance testing with Microsoft
Excel and LibreOffice.

## Outcomes

- **Pass:** all critical checks pass; download enabled.
- **Warning:** non-critical issue; show details and apply the documented policy.
- **Fail:** critical check fails; download blocked.

## Privacy checks

- No cell values in logs.
- No server paths in API responses.
- No workbook contents sent to external services.
- Temporary files expire according to the configured retention window.
