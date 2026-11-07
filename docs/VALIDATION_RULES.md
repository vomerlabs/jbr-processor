# Validation Rules

Validation is a release gate. Downloads are enabled only when all critical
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
original dated records = included dated records + excluded dated records
```

Additional checks:

- Undated rows are assigned according to the confirmed policy and never
  duplicated.
- No record appears in both outputs.
- Every eligible record appears exactly once.
- Original relative row order is preserved.
- Preview counts match output counts.
- Each record has a stable source identity (source row index plus normalized
  key values).
- The original uploaded workbook checksum is unchanged.

## Reference-row checks

- Dynamic reference cells point at the output's total row.
- The five intentional NBB zeros on `REGULAR '21` remain zero:
  `FY241`, `GJ241`, `GK241`, `GL241`, `GM241` (positions shift with the new
  reference row).
- No reference-row cell is classified as unresolved.
- Report formulas reference only the output's reference row.

## Numeric checks

- Recalculate input totals independently and compare with the grand total row.
- Recalculate additive report metrics where possible.
- For each dynamic metric, compare included plus excluded against the original.
- Preserve intentional zeros and the known non-additive cells.
- Scan cached values for `#REF!`, `#VALUE!`, `#NAME?`, `#DIV/0!`, and `#N/A`.
- Compare the full-range output against the original cached report values.

### Implemented automated checks

The validator runs these checks against both outputs:

- `source_unchanged` — the original upload checksum is unchanged.
- `package_integrity` — both files are valid XLSX packages with no external-link
  parts.
- `sheet_structure` — all nine sheets exist in the original order.
- `input_structure` — header, record boundary, total, helper, and reference rows
  are correctly positioned.
- `total_formulas` — total ranges use the output's record boundary.
- `reference_rows` — reference-row cells point at the new total row; the five
  intentional NBB zeros are preserved.
- `report_references` — no report formula points at an old reference row or an
  external workbook.
- `record_partition` — every source record is assigned exactly once.
- `record_reconciliation` — output records match source rows by fingerprint and
  order.
- `report_formula_errors` — no error values or missing cached results in the five
  report sheets.
- `input_formula_errors` — warning-only scan of input sheets.
- `numeric_reconciliation` — additive report cells reconcile.
- `report_print_layout` — report print areas and page setup are preserved.
- `report_merge_layout` — warning-only merged-cell comparison.
- `report_dimension_layout` — warning-only column-width and row-height comparison.

## Additive numeric reconciliation

Not every report cell is additive. The validator builds the additive set from
report formulas:

- formulas built only from `SUM`, `+`, and `-`,
- inputs that are input reference-row cells or other additive report cells,
- no non-zero numeric constants,
- no multiplication, division, exponentiation, percentages, or other functions.

In the supported fixture this yields 761 additive report cells. The validator
checks:

```text
included_value + excluded_value ≈ original_value
```

within the configured tolerance (default `0.1`). The largest observed difference
for the fixture is under `0.05`. Non-additive static, ratio, conditional, and
percentage cells are excluded rather than guessed.

## Record fingerprints

Fingerprints hash non-formula cell values only. Numeric values are normalized to
six decimal places because openpyxl can round-trip floats with tiny
representation differences. Output fingerprints are compared to the source
fingerprints in original order for every sheet and every output.

## Download gate

Downloads are enabled only when the report status is `pass` or `warning`.
Critical failures set the job to `validation_failed`; processing errors set it to
`failed`. Both block downloads and expose only privacy-safe details.

## Full-range identity test

Process the earliest through latest date across the entire fixture. The five
report sheets must match the original cached values within `0.05`. The tolerance
is required because LibreOffice and Excel round intermediate values slightly
differently; the largest observed difference in the fixture is under `0.05`
and most cells match exactly. This proves that filtering logic, reference-row
normalization, report repair, and recalculation do not change baseline
behavior.

## Formula checks

- Data-row formulas retain the same structure, translated to the new row.
- Total ranges use the output's data boundary.
- Helper formulas reference the output's total row.
- The 12 NBB cells are internal.
- `CONSO SUM!C80` is `'NBB SUM'!C91`.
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

A workbook that passes formula checks but materially changes report
presentation is not fully validated.

## Outcomes

- **Pass:** all critical checks pass; downloads enabled.
- **Warning:** non-critical issue; show details and apply the documented
  policy.
- **Fail:** critical check fails; downloads blocked.

## Privacy checks

- No cell values in logs.
- No server paths in API responses.
- No workbook contents sent to external services.
- Temporary files expire according to the configured retention window.
