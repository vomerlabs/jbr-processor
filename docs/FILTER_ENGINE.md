# Filter Engine

The filter engine builds one filtered workbook from the combined source. It does
not build the excluded/complement workbook. To extract another subset,
reprocess the job with different dates or per-sheet ICD-10 selections.

## Plan

`build_split_plan` classifies every record row in the detected data region. For
jobs created by the upload endpoint, the plan is built from the record index
extracted during streaming inspection, so preview and processing do not reopen
the workbook just to read dates and codes. The workbook-based implementation
remains as a fallback for synthetic or legacy jobs. Both paths classify:

- Dated records use the inclusive start/end range.
- Matching records are included.
- Non-matching dated records are tracked as `not_selected` (outside the date
  range) for preview and partition checks, but are not written to the output.
- Each input sheet has an independent optional ICD-10 selection. On a sheet
  with selected codes, dated in-range records whose column C contains none of
  that sheet's selected codes are tracked as `code_excluded`; the subset with
  no usable code is also tracked as `uncoded`. Both are omitted from the output.
  Sheets with no selection do not exclude anything by code.
- Blank or invalid dates are tracked as `undated` (with invalid dates also
  counted in `invalid_rows`) and are always omitted from the output. There is
  no policy, review, or stop step.

The plan keeps source row numbers in ascending order. It verifies that every
original record is included, not selected, code-excluded, or undated, and that
the four sets are disjoint. `uncoded` is a subset of `code_excluded`.

Included rows are sorted by parsed `DATE TRANSMITTED` ascending. Ties keep their
combined-source order. The filtered output renumbers the display-only `NO`
column `1..N`; the combined source itself is not reordered.

## Per-sheet ICD-10 code filters

- The option list for each sheet comes from that sheet's inspection of the
  combined source. Codes are matched exactly after trimming, whitespace
  collapsing, and uppercasing.
- A cell with multiple codes matches when any one of its codes is selected for
  that sheet.
- A sheet with no selected codes has no code filter; all of its dated records
  pass the code step, including records with no code.
- A sheet with selected codes applies an AND within that sheet: the record must
  be in range and contain at least one of that sheet's selected codes. That
  sheet's records with no code are omitted and counted in `uncoded`.
- Selections are independent. The same code can be selected on one sheet and
  left unselected on another.
- Unknown sheet names, wrong-sheet codes, unavailable sheets, and selections
  over the per-sheet cap are rejected with `invalid_filter` before the workbook
  is processed.

## Rebuild

The output is created from an independent `openpyxl` load of the source. The
source file is never written.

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

The inspection records which static reference-row cells track the grand total
and which zeros are intentional. The rebuild uses that metadata directly, so it
does not need to reload the workbook in data-only mode.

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

- Empty trailing rows below the new reference row are removed before the
  workbook is saved. Row numbers are not shifted, so print areas, defined
  names, and report formulas remain valid. Report sheets are untouched.
- Autofilter is updated to `A1:<last_column><new_reference_row>`.
- Freeze panes are set to `L4`.
- Stray debris below the summary block is cleared.
- Print areas, print titles, page setup, headers/footers, column widths, and
  report sheets are left untouched.

## Reconciliation guarantees

After a build:

- The output contains all nine sheets in the original order.
- Each input sheet's records are the selected source rows in original order.
- `included + not_selected + code_excluded + undated = original`;
  `invalid` is a subset of `undated`, and `uncoded` is a subset of
  `code_excluded`.
- Totals ending at `GRAND TOTAL - 1` in a padded template are rewritten to the
  filtered last record.
- Report formulas referencing the old reference row or grand-total row are
  remapped to the new rows.
- Total formulas use the new data boundary.
- Reference-row formulas use the new total row.
- The original source checksum is unchanged.
- For merged jobs, the combined source still matches every uploaded source in
  order.

## Report repair and recalculation

- Report formulas are rewritten to the output's reference rows.
- The 12 NBB external cells are replaced with internal references.
- `CONSO SUM!C80` is replaced with the `NBB SUM` `TOTAL PACKAGE` row
  (`C91` compact, `C93` padded).
- External-link parts and relationships are removed from the package.
- `fullCalcOnLoad` is set, LibreOffice recalculates in an isolated profile, and
  the recalculated values are injected back into the openpyxl-built file.
- The openpyxl file remains the delivered artifact so defined names, print
  settings, headers/footers, and styles are preserved.

## Validation and downloads

- Structural and package checks.
- Record fingerprint reconciliation against the combined source.
- Formula-error and cached-value checks.
- Input total reconciliation for plain `SUM` total columns.
- Full-range report identity when the filter selects every record.
- Report print-layout checks.
- External-link checks.
- Merged-source checksum and combined-record integrity checks.

Partial-range report values are not numerically reconciled against the source
because no complement workbook is built. A job becomes `completed` only when
validation passes or returns warnings. Critical failures set
`validation_failed` and block the download.
