# Workbook Schema

Source fixture: the supported JBR workbook (`JBR_WORKBOOK.xlsx`).

This document records the verified contract of the supported JBR workbook. The
fixture counts and row numbers are **fixture expectations only**. The
inspector must discover records, dates, and summary rows from every upload.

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

## Summary block

The three rows after the last record are structural:

1. `last_record + 1`: grand total. Label `GRAND TOTAL` appears in column J.
   Each numeric column uses `=SUM(<col>4:<col>{last_record})`, sometimes with
   a `+0.01` or `-0.01` rounding adjustment.
2. `last_record + 2`: helper/difference row. Formulas reference the grand total
   row and are not used by the five report sheets.
3. `last_record + 3`: report-reference row. The five reports read this row.

The report-reference row is a snapshot. It mixes live formulas, static values
copied from the total row, and intentional zeros. See
`FORMULA_DEPENDENCY_MAP.md`.

## Report dependencies

The five report sheets reference only the report-reference row of each input
sheet. References are single cells, never ranges or data rows.

Referenced-cell counts in the fixture:

| Sheet | Referenced cells | Formula cells | Dynamic total (formula + static copy) | Intentional zeros |
|---|---:|---:|---:|---:|
| `REGULAR '21` | 123 | 23 | 118 | 5 |
| `POS '21` | 149 | 40 | 149 | 0 |
| `NHTS'21` | 150 | 49 | 150 | 0 |
| `LIFETIME '21` | 148 | 40 | 148 | 0 |

The five intentional zeros are `FY241`, `GJ241`, `GK241`, `GL241`, and
`GM241` on `REGULAR '21`. They correspond to NBB metrics that the report
intentionally leaves at zero.

## Structural features to preserve

- Worksheet names, order, visibility, and tab properties.
- Merged cells in header and report areas.
- Hidden columns (for example `C`, `E`, and `F` on input sheets).
- Column widths and custom row heights.
- Autofilter and `_FilterDatabase` defined name.
- Print area, print titles, page orientation, scaling, margins, and
  headers/footers.
- Number formats and cell styles on retained rows.
- The five report sheet layouts.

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
- Discover the grand total row by the `GRAND TOTAL` label.
- Derive helper and reference rows as `grand_total + 1` and `grand_total + 2`.
- Verify every total `SUM` range ends at the discovered last record row.
- Reject the workbook if the data region or summary block cannot be identified.
- Preserve all nine sheets in both outputs.
