# External Reference Mapping

The workbook contains 13 external workbook formula cells and two external-link
relationships. The user approved replacing them with internal references. The
targets below were derived from report structure, adjacent formulas, and input
sheet column labels. They were not inferred from similar row numbers alone.

## NBB SUM: 12 external cells

All 12 cells are in rows 15, 16, 19, and 20, columns D, E, and F. They refer to
the old workbook's report-reference rows for `POS '21`, `NHTS'21`, and
`LIFETIME '21`.

| NBB cell | Original external formula | Replacement internal formula |
|---|---|---|
| D15 | `'[2]POS ''21'!GC547` | `'POS ''21'!GC632` |
| E15 | `'[2]NHTS''21'!GC431` | `'NHTS''21'!GC156` |
| F15 | `'[2]LIFETIME ''21'!GC469` | `'LIFETIME ''21'!GC183` |
| D16 | `'[2]POS ''21'!GD547` | `'POS ''21'!GD632` |
| E16 | `'[2]NHTS''21'!GD431` | `'NHTS''21'!GD156` |
| F16 | `'[2]LIFETIME ''21'!GD469` | `'LIFETIME ''21'!GD183` |
| D19 | `'[2]POS ''21'!GG547` | `'POS ''21'!GG632` |
| E19 | `'[2]NHTS''21'!GG431` | `'NHTS''21'!GG156` |
| F19 | `'[2]LIFETIME ''21'!GG469` | `'LIFETIME ''21'!GG183` |
| D20 | `'[2]POS ''21'!GB547` | `'POS ''21'!GB632` |
| E20 | `'[2]NHTS''21'!GB431` | `'NHTS''21'!GB156` |
| F20 | `'[2]LIFETIME ''21'!GB469` | `'LIFETIME ''21'!GB183` |

### Derivation evidence

- NBB rows 10, 24, 26, 30, 32, 81, and 82 already reference the current
  report-reference row in the same column, for example
  `'POS ''21'!FY632` and `'LIFETIME ''21'!GJ183`.
- Input sheet row 3 identifies the columns:
  - `GB` = `GF LABS.`
  - `GC` = `XRAY`
  - `GD` = `ECG`
  - `GG` = `NBS`
- The NBB labels are `Laboratory Tests`, `X-ray`, `ECG`, and
  `Newborn Screening`, in the same order.
- Old rows 547, 431, and 469 correspond to the previous workbook's
  report-reference rows; current rows are 632, 156, and 183.
- The external cache values are all zero, and the current target cells are all
  zero, so the replacement preserves current behavior.

## CONSO SUM: 1 external cell

| Cell | Original formula | Replacement |
|---|---|---|
| `C80` | `'[1]NBB SUM'!C93` | `'NBB SUM'!C91` |

### Derivation evidence

- `CONSO SUM` row 80 is `Excess NBB`.
- The adjacent columns already use the NBB report:
  - `D80 = 'NBB SUM'!D91`
  - `E80 = 'NBB SUM'!E91`
  - `F80 = 'NBB SUM'!F91`
- `NBB SUM` row 91 is `TOTAL PACKAGE`.
- `NBB SUM` row 93 is the `Prepared by:` signature block, not a value.
- Therefore `C80` must be `'NBB SUM'!C91`.

## Link cleanup

After formula replacement:

1. Save the output with openpyxl.
2. Remove `xl/externalLinks/*` and their relationship parts from the package.
3. Remove `<externalReferences>` from `xl/workbook.xml`.
4. Remove the external-link relationships from `xl/_rels/workbook.xml.rels`.
5. Scan every formula for `[1]` or `[2]` tokens.
6. Confirm no local absolute paths remain.
7. Recalculate only after the package no longer contains external links.

## Validation

- No formula may contain `[`.
- No `xl/externalLinks` part may remain.
- The 12 NBB cells must point at the corresponding output reference row.
- `CONSO SUM!C80` must equal `'NBB SUM'!C91`.
- Full-range output values for these cells must match the original.
