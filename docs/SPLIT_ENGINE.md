# Split Engine

Phase 2 builds the included and excluded workbooks. It does not perform report
formula repair or LibreOffice recalculation yet; those are Phase 3.

## Plan

`build_split_plan` reads every record row in the detected data region and
classifies it:

- Dated records use the inclusive start/end range.
- `include_range` puts matching records in the included output.
- `exclude_range` puts matching records in the excluded output.
- Blank or invalid dates are reported separately and require an explicit
  `undated_policy`.

Policies:

| Policy | Behavior |
|---|---|
| `require_review` | Leave undated rows unassigned and set `requires_review` |
| `included` | Assign undated rows to the included workbook |
| `excluded` | Assign undated rows to the excluded workbook |
| `stop` | Reject processing until dates are corrected |

The plan keeps source row numbers in ascending order. It also verifies that
every original record is in exactly one set once undated rows are assigned.

## Rebuild

Each output is created from an independent `openpyxl` load of the original
source. The source file is never written.

For each input sheet:

1. Snapshot the selected source rows and the three summary rows.
2. Clear values, hyperlinks, and comments at and below the data start row.
   Styles, column widths, and row dimensions are retained.
3. Write selected rows contiguously from row 4 in their original order.
4. Translate data-row formulas by the row delta. Data-row formulas reference
   only their own row, so this is deterministic.
5. Write the grand-total row at `new_last + 1`:
   - column `SUM` ranges keep start row 4 and use `new_last`;
   - if no records are selected, column sums become literal `0` to avoid an
     invalid reversed range such as `L4:L3`.
6. Write the helper row at `new_last + 2`, mapping old summary rows to new ones.
7. Write the report-reference row at `new_last + 3`.

## Reference-row normalization

For every reference-row cell:

- Formula cells are rewritten to the new total row.
- Static values within 0.011 of the original total row become live references
  to the new total row.
- Static zero values while the total row is non-zero are preserved as
  intentional zeros.
- All other static values are preserved.

This is an identity when the full date range is processed. The five intentional
NBB zeros on `REGULAR '21` remain zero.

## Sheet metadata

- Autofilter is updated to `A1:<last_column><new_reference_row>`.
- Freeze panes are set to `L4`; the original positions near the bottom of the
  data were accidental and invalid for smaller filtered outputs.
- Stray debris below the summary block is cleared.
- Print areas, print titles, page setup, headers/footers, column widths, and
  report sheets are left untouched.

## Reconciliation guarantees

After a build:

- Both output files contain all nine sheets in the original order.
- Each input sheet's records are the selected source rows in original order.
- `included + excluded + unassigned undated = original`.
- Total formulas use the new data boundary.
- Reference-row formulas use the new total row.
- The original source checksum is unchanged.

## Report repair and recalculation

Phase 3 completes the output pipeline:

- Report formulas are rewritten to the output's reference rows.
- The 12 NBB external cells are replaced with internal references.
- `CONSO SUM!C80` is replaced with `'NBB SUM'!C91`.
- External-link parts and relationships are removed from the package.
- `fullCalcOnLoad` is set, LibreOffice recalculates in an isolated profile,
  and the recalculated values are injected back into the openpyxl-built file.
- The openpyxl file remains the delivered artifact so defined names, print
  settings, headers/footers, and styles are preserved.

## Validation and downloads

Phase 4 adds validation and download gating:

- structural and package checks,
- record fingerprint reconciliation,
- formula-error and cached-value checks,
- additive numeric reconciliation,
- report print-layout checks,
- external-link checks.

A job becomes `completed` only when validation passes or returns warnings.
Critical failures set `validation_failed` and block downloads. The download
endpoints serve the generated files only for completed jobs.
