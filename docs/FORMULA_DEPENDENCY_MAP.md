# Formula Dependency Map

This map was derived from the actual workbook, not from row/column guesses.

## Inventory

| Area | Formula cells |
|---|---:|
| `REGULAR '21` | 21,284 |
| `POS '21` | 63,389 |
| `NHTS'21` | 15,438 |
| `LIFETIME '21` | 20,493 |
| Input sheets total | 120,604 |
| Five report sheets | 1,196 |
| **Workbook total** | **121,800** |

External workbook formula cells: 13 (12 in `NBB SUM`, 1 in `CONSO SUM`).

## Data-row formulas

Every formula in rows 4 through the last record row references only its own
row. Verified for all four input sheets:

- no cross-row references,
- no absolute references,
- no multi-row ranges.

Examples:

```text
AD4  = SUM(L4:AC4)
AF4  = 921.6/1.2
BM4  = SUM(BL4-BH4)
CV4  = SUM(CE4:CU4)
```

This means a record row can be copied to a new row position by translating all
row references by a single delta. No column or cross-row remapping is needed.

## Grand total row

Each column uses a full-column sum over the data region:

```text
L239 = SUM(L4:L238)
AR239 = SUM(AR4:AR238)
```

Some columns apply a rounding adjustment:

```text
AO154 = SUM(AO4:AO153)+0.01
AP154 = SUM(AP4:AP153)-0.01
BC154 = SUM(BC4:BC153)+0.01
BD154 = SUM(BD4:BD153)-0.01
```

When records are filtered, only the range end changes:

```text
L<new_total> = SUM(L4:L<new_last>)
```

The start row stays 4. Never shift both endpoints by the summary-block delta.

## Helper row

`grand_total + 1` contains difference checks such as:

```text
AQ240 = AQ239-AP239-AO239
BI240 = BI239-DZ239
BS240 = BS239-FW239
```

These reference the grand total row. They are not referenced by the five report
sheets, but they must move with the summary block and be rewritten to the new
total row.

## Report-reference row

`grand_total + 2` is the normal input-sheet row read by the report sheets. The
padded variant also has at least one report formula that reads the grand-total
row directly. The reference row contains three kinds of cells:

1. **Formula cells** such as `L241 = L239`.
2. **Static copies** of the total row, for example `AE241` equals `AE239`
   within two-decimal rounding.
3. **Intentional zeros** where the total row is non-zero.

The fixture classification is recorded in
`backend/tests/fixtures/baseline.json`.

### Normalization rule for filtered outputs

For each referenced reference-row cell:

- Formula cell: rewrite to the new total row, for example `=L<new_total>`.
- Static value within 0.011 of the total row: replace with a live reference to
  the new total row.
- Static zero while the total row is non-zero: preserve zero and document the
  cell as an intentional exclusion.
- Any other static value: preserve it and raise a warning. None occur in the
  fixture.

The 0.011 tolerance is required because snapshots are rounded to two decimals
(for example `BB241 = 23207.93` versus total `23207.925`).

This rule is an identity when the full date range is processed, and makes the
reports respond to filtering for every metric that is not intentionally zero.

## Report references

The report sheets reference reference-row cells by quoted sheet name and single
cell address, for example:

```text
'REGULAR ''21'!L241
'POS ''21'!L632
'NHTS''21'!L156
'LIFETIME ''21'!L183
```

There are 125, 151, 152, and 151 formula references to the four input sheets
respectively (some cells are referenced more than once). No report formula
references an input data row or a range.

### Rewrite strategy

- Build an old-to-new mapping per input sheet after row rebuilding. It maps
  both the old reference row and the old grand-total row.
- Rewrite only references whose sheet is an input sheet and whose row equals
  one of those mapped rows.
- Never perform a global row-number string replacement.
- Recalculate and compare the full-range output against the original cached
  values before enabling downloads.

## External references

The 12 `NBB SUM` and one `CONSO SUM` external formulas in the compact template
are documented in `EXTERNAL_REFERENCE_MAPPING.md`. Replacement is conditional:
only cells that actually contain external formulas are changed. The padded
variant has no external NBB cells, and its CONSO target is the shifted
`TOTAL PACKAGE` row. All replacements happen before LibreOffice recalculation.

## Validation

- Data-row formulas in each output must retain the same structure, translated
  to the new row number.
- Total ranges must start at row 4 and end at the output's last record row.
- Helper formulas must reference the output's total row.
- Reference-row dynamic cells must reference the output's total row.
- Report formulas must reference the output's reference row or grand-total
  row.
- Full-range output values must match the original cached report values.
