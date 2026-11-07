# Processing Pipeline

The process endpoint runs the full Phase 3 pipeline asynchronously.

## Stages

1. Build a split plan from the inspected workbook and the requested filter.
2. Reject undated or invalid rows when the policy requires review.
3. Build independent included and excluded workbooks from the source.
4. Rebuild input regions and summary blocks.
5. Rewrite report references to the new input reference rows.
6. Replace the 12 NBB external formulas and the CONSO external formula.
7. Remove `xl/externalLinks` parts and relationships from each package.
8. Set `fullCalcOnLoad` and save the openpyxl-built file.
9. Recalculate each output with LibreOffice in a unique profile.
10. Inject the recalculated cached values into the openpyxl-built file.
11. Validate both outputs for structure, records, formulas, errors, numeric
    reconciliation, and report print layout.
12. Set the job to `completed` on pass/warning, or `validation_failed` on a
    critical failure.
13. Enable downloads only for `completed` jobs whose validation allows them.

Downloads are never enabled before validation finishes.

## Why values are injected

A direct LibreOffice save is not used as the delivered file. In testing,
LibreOffice:

- renumbered external-link indices,
- dropped defined names such as print areas and print titles,
- rewrote headers and footers.

Instead, the openpyxl-built package is retained and only the cached `<v>`
values of formula cells are replaced from the LibreOffice calculation. This
preserves the report layout while still providing recalculated results.

## LibreOffice isolation

- One unique `UserInstallation` profile per recalculation.
- One unique output directory per recalculation.
- Timeout and return-code checks.
- Process-group kill on timeout.
- External links are removed before LibreOffice sees the file.
- Macros are not executed.

## Full-range identity

Processing the entire original date range must reproduce the original report
values. The verified fixture comparison allows a maximum difference of `0.05`
because LibreOffice and Excel round intermediate values slightly differently.
The largest observed difference in the fixture is under `0.05`; most cells match
exactly.

## External references

The replacement tables are in `EXTERNAL_REFERENCE_MAPPING.md`. The code uses the
output-specific reference rows, so the formulas remain correct for any filtered
subset.
