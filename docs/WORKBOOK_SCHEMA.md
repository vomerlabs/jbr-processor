# Workbook Schema

Source fixtures: the compact `JBR_WORKBOOK.xlsx` and the padded June/July
workbooks.

This document records the supported contract. The fixture counts and row
numbers are **fixture expectations only**. The inspector must discover records,
dates, and summary rows from every upload.

## Worksheets

| Order | Name | Role |
|---:|---|---|
| 1 | `REGULAR '21` | Input |
| 2 | `POS '21` | Input |
| 3 | `NHTS'21` | Input |
| 4 | `LIFETIME '21` | Input |
| 5 | `PHIC SUM` | Report |
| 6 | `SC SUM` | Report |
| 7 | `MSS SUM` | Report |
| 8 | `NBB SUM` | Report |
| 9 | `CONSO SUM` | Consolidated report |

Missing sheets or a different sheet order are template deviations. Missing
sheets are rejected. Extra sheets are preserved and reported as a warning.

## Input sheet layout

- Header rows are 1-3 and contain merged labels.
- `DATE TRANSMITTED` is in column B. In this fixture it is at `B2`, merged
  through `B3`.
- Data begins at row 4.
- Records are contiguous through the last record row.
- Column B is stored as text in `MM/DD/YY` form, for example `09/01/26`.
- Native Excel dates are accepted if openpyxl returns a `date`/`datetime`.
- Bare numeric serial dates are rejected and flagged for review.

### Verified baseline

| Sheet | Records | Unique dates | Data rows | Total row | Helper row | Reference row |
|---|---:|---:|---|---:|---:|---:|
| `REGULAR '21` | 235 | 22 | 4-238 | 239 | 240 | 241 |
| `POS '21` | 626 | 22 | 4-629 | 630 | 631 | 632 |
| `NHTS'21` | 150 | 22 | 4-153 | 154 | 155 | 156 |
| `LIFETIME '21` | 177 | 21 | 4-180 | 181 | 182 | 183 |
| **Total** | **1,188** | **22** | | | | |

Date coverage in the fixture spans the detected transmission period. There are
no blank or invalid transmission dates in the fixture.

## ICD-10 code column (C)

- The header label `ICD-10 CODE` is at `C3`. The accepted variants are
  `ICD-10 CODE`, `ICD 10 CODE`, `ICD10 CODE`, and `ICD-10`.
- Column C is hidden on input sheets and is read from the detected data start
  row through the last actual record row. Padded template rows are ignored.
- Values are literal text or numbers. Formula, error (`#...`), and overlong
  values are treated as records without a code and reported as a warning.
- Normalization trims and collapses whitespace and uppercases the value.
  Punctuation is preserved, so distinct spellings remain distinct options.
- A cell is split into codes on `/`, `+`, `;`, `,`, `|`, and whitespace.
  Duplicate values inside one cell are counted once. A record with multiple
  codes counts once under each code, so code counts can sum above the record
  count.
- Every record is either coded (at least one usable value) or uncoded.
  `coded + uncoded = records` per sheet.
- A missing header disables ICD-10 filtering for that sheet but does not reject
  the upload; other sheets remain filterable and date-only processing still
  works.
- More than 2,000 distinct values on a sheet disables code filtering for that
  sheet rather than returning an unbounded option list; other sheets remain
  filterable.
- Each `InputSheetSummary` exposes `icd10_codes`, `icd10_available`, and
  `icd10_reason`. The global `WorkbookInspection.icd10` is an aggregate
  overview; filtering uses the per-sheet lists.

The verified fixture has 156 distinct codes across the workbook, 1,188 coded
records, and 0 uncoded records. Distinct codes per sheet are 65
(`REGULAR '21`), 111 (`POS '21`), 60 (`NHTS'21`), and 65 (`LIFETIME '21`).
Per-sheet counts for `A09.9` are 23, 59, 13, and 5; for `J18.92` they are 28,
69, 21, and 13. `99460` appears on the first three sheets (33, 77, 14) but not
on `LIFETIME '21`.

## Summary block

The three rows after the last record are structural:

1. `last_record + 1` in the compact variant: grand total. Label `GRAND TOTAL`
   appears in column J. Each numeric column uses
   `=SUM(<col>4:<col>{last_record})`, sometimes with a `+0.01` or `-0.01`
   rounding adjustment.
2. `last_record + 2`: helper/difference row. Formulas reference the grand total
   row and are not used by the five report sheets.
3. `last_record + 3`: report-reference row. The five reports read this row.

### Padded variant

The padded variant keeps pre-filled template rows between the last actual
record and `GRAND TOTAL`. Those rows have no serial/date in columns A/B but may
contain `NO` and formula values. Totals end at `GRAND TOTAL - 1`, for example
`=SUM(L4:L392)`. The number of padded rows may differ between workbooks.

The app accepts totals ending at either the last actual record or
`GRAND TOTAL - 1`, and rewrites them to the filtered last record. Helper and
reference rows remain `GRAND TOTAL + 1` and `+2`.

Some totals are **row subtotals** across other grand-total cells, for example
`=SUM(AE406:AN406)` or `=SUM(L432:AC432)`. These are part of the supported
monthly variant: they are preserved and rebased to the new total row, not
treated as column totals.

A **column total** is valid only when it starts at the first data row, covers a
single column, and ends at one of those two rows. Each invalid column total is
reported in `InputSheetSummary.total_range_mismatch_details` with its cell
address, detected `SUM(...)` range, expected range, and reason. The inspection
warning repeats those details so the workbook can be corrected before processing
or merge; only the structural `SUM(...)` expression is shown, never record
values.

The report-reference row is a snapshot. The compact variant mixes live formulas,
static values copied from the total row, and intentional zeros. The padded
variant uses formulas for the reference row. See `FORMULA_DEPENDENCY_MAP.md`.

## Report dependencies

The five report sheets normally reference the report-reference row of each
input sheet. References are single cells, never ranges or data rows. A report
formula may also reference the input grand-total row; the app remaps both the
reference row and the grand-total row during filtering. The padded variant's
`PHIC SUM!C20` references the grand-total row.

Each `ReferenceRowSummary` exposes the report-referenced columns so merge can
distinguish structural header changes from label-only differences.

Referenced-cell counts in the fixture:

| Sheet | Referenced cells | Formula cells | Dynamic total (formula + static copy) | Intentional zeros |
|---|---:|---:|---:|---:|
| `REGULAR '21` | 123 | 23 | 118 | 5 |
| `POS '21` | 149 | 40 | 149 | 0 |
| `NHTS'21` | 150 | 49 | 150 | 0 |
| `LIFETIME '21` | 148 | 40 | 148 | 0 |

The compact fixture's five intentional zeros are `FY241`, `GJ241`, `GK241`,
`GL241`, and `GM241` on `REGULAR '21`. They correspond to NBB metrics that the
report intentionally leaves at zero. The padded variant has no intentional
zeros; those reference-row cells are formulas. Validation uses the intentional
zeros reported by the source inspection rather than a hard-coded list.

### Report period label

Each report sheet carries a literal title in the merged cell `A5:G5`, for
example `FOR THE PERIOD OF SEPTEMBER 1-30, 2026`. Uploads can carry a stale label
from an earlier month, so the filtered output rewrites `A5` from the job's
selected date range:

- same day: `SEPTEMBER 1, 2026`
- same month: `SEPTEMBER 1-30, 2026`
- same year, different months: `SEPTEMBER 30 - OCTOBER 29, 2026`
- different years: `DECEMBER 1, 2025 - JANUARY 31, 2026`

The writer replaces a blank `A5` or one that already starts with
`FOR THE PERIOD OF `; any other content is left untouched, so a template
deviation is reported by validation instead of overwritten. Month names are
uppercase English and do not depend on the server locale. The merge, bold
centered style, and row/column dimensions are preserved.

## Structural features to preserve

- Worksheet names, order, visibility, and tab properties.
- Merged cells in header and report areas.
- Hidden columns (for example `C`, `E`, and `F` on input sheets).
- Column widths and custom row heights.
- Autofilter and `_FilterDatabase` defined name.
- Print area, print titles, page orientation, scaling, margins, and
  headers/footers.
- Number formats and cell styles on retained rows.
- The five report sheet layouts, except the `A5` period label, which is
  refreshed from the processed date range.

## Known source anomalies

These are present in the fixture and must not be mistaken for requirements:

- Stray debris cells exist below the summary block, for example `CB358` and
  `CB396` on `REGULAR '21`, `BU646` and `BU648` on `POS '21`, and
  `BU219`/`BU221` on `LIFETIME '21`.
- Freeze panes are set near the bottom of the data (`L228`, `L620`, `L144`,
  `L178`), which appears accidental.
- Input print areas are oversized (`$A$1:$NL$905` on `REGULAR '21`,
  `$A$1:$PI$11617` on `POS '21`) or absent.
- `LIFETIME '21!AQ183` contains `8905520.30` while its total row is
  `890520.30`. The cell is not referenced by any report; preserve it as-is.
- Header/footer text is present on input sheets and must not be rewritten by
  LibreOffice during final delivery.

## Processing rules

- Never hard-code the fixture counts, dates, or row numbers.
- Discover the header row by matching `DATE TRANSMITTED` in column B.
- Discover the `ICD-10 CODE` header in column C above the data region. If it is
  missing, keep the workbook but disable ICD-10 code filtering for that sheet.
- Discover the grand total row by the `GRAND TOTAL` label.
- Derive helper and reference rows as `grand_total + 1` and `grand_total + 2`.
- Verify every total `SUM` range ends at the discovered last record row or at `GRAND TOTAL - 1`.
- Reject the workbook if the data region or summary block cannot be identified.
- Preserve all nine sheets in the filtered output.

## Merge compatibility

When multiple workbooks are uploaded together, the first workbook supplies the
template. Every source must:

- contain exactly the nine expected sheets in the expected order, with no
  unexpected sheets,
- use the same header rows, `DATE TRANSMITTED` location, and data start row,
- keep helper and reference rows at `GRAND TOTAL + 1` and `+2`; the number of
  padded rows between the last record and `GRAND TOTAL` may differ,
- have total `SUM` ranges that end at the last record or `GRAND TOTAL - 1`,
- keep record formulas to same-row relative references only (no absolute row
  references, cross-row references, or cross-sheet references),
- keep record data inside the base workbook's supported columns,
- keep report-referenced header columns identical; label-only differences in
  non-report-referenced columns are allowed and reported as a warning.

Records from all sources are appended in upload order. Blank separator rows and
padded template rows are skipped; row order within each sheet is preserved in
the combined source. The filtered output reorders included rows by
`DATE TRANSMITTED` ascending, keeps ties stable, and renumbers the display-only
`NO` column `1..N`.
Duplicate serial numbers are allowed and are appended as separate records.
Values outside the base template columns are rejected. Values inside the base
but outside the first data row's template columns are reported as warnings.
