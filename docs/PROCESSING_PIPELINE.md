# Processing Pipeline

The process endpoint runs the full pipeline asynchronously and produces one
filtered workbook.

## Stages

1. For multi-workbook jobs, merge the uploaded sources in order into one
   combined workbook, repair report references, recalculate it, and inspect it.
2. Build a filter plan from the inspected source, the requested dates, and the
   optional per-sheet ICD-10 selections.
3. Omit records outside the date range, records excluded by a sheet's ICD-10
   selection, and records with blank or invalid dates; count each in the
   preview. Padded template rows are not records and are omitted by the
   rebuild.
4. Build one filtered workbook from an independent copy of the combined source.
5. Rebuild input regions and summary blocks, writing the included rows in
   ascending `DATE TRANSMITTED` order, renumbering the `NO` column, and
   rewriting totals that ended at `GRAND TOTAL - 1` to the filtered last record.
6. Rewrite report references to the new input reference rows and grand-total
   rows.
7. Write the processed period label (`FOR THE PERIOD OF ...`) to `A5` on the
   five report sheets, derived from the selected start and end dates.
8. Remove empty trailing rows below each input sheet's summary/reference block.
   Row numbers are not shifted, so print areas, defined names, and report
   formulas remain valid.
9. Replace the 12 NBB external formulas and the CONSO external formula.
10. Remove `xl/externalLinks` parts and relationships from the package.
11. Set `fullCalcOnLoad` and save the openpyxl-built file.
12. Recalculate the output with LibreOffice in a unique profile.
13. Inject the recalculated cached values into the openpyxl-built file.
14. Validate structure, records, per-sheet ICD-10 filter consistency, formulas,
    errors, input totals, report layout, the period label, and — when the filter
    selects every record — full-range report identity.
15. Set the job to `completed` on pass/warning, or `validation_failed` on a
    critical failure.
16. Enable the download only for `completed` jobs whose validation allows it.

The download is never enabled before validation finishes. A completed job can
be processed again with different dates; the previous output is replaced and
the download gate resets while the new run is processing.

## Merge stage

For multi-file uploads, the first workbook supplies the template. Sources must
use the same nine-sheet layout, headers, data start row, and summary-block
offsets. Records are appended in upload order; duplicates are kept. Appended
rows take their values, formulas, hyperlinks, and comments from their source,
but use the base workbook's data-row styles and dimensions to avoid
cross-workbook style-index corruption.

The combined source is recalculated with LibreOffice before inspection because
inspection and processing rely on current cached report values. Single-file
uploads skip the merge stage.

Inspection is a read-only streaming pass. It builds a compact per-record index
(row, parsed transmission date, ICD-10 codes) used by preview and processing, so
those endpoints do not reload the workbook just to evaluate filters.

Merge snapshots one input sheet at a time and retains only record fingerprints
for post-save verification. Validation uses those stored fingerprints for the
merged-record integrity check instead of reopening every uploaded source.

## Memory behavior

The final output still requires one full openpyxl workbook copy to preserve
styles, print settings, and defined names. The pipeline avoids additional full
copies:

- cached-value injection reads formulas and values in read-only mode;
- reference-row normalization uses inspection metadata rather than a data-only
  workbook load;
- combined-source verification streams rows and formula values;
- validation collects report coordinates and total columns, closes the formula
  workbook, and then loads the value-only copy.

Phase logs include duration and peak RSS so the dominant cost can be identified
per workbook.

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
values. When the filter selects every record, the validator compares all numeric
report cells in the filtered output against the source. The verified fixture
comparison allows a maximum difference of `0.05`; the configured tolerance is
`0.1`.

For partial filters, there is no second output to support the old
`included + excluded ≈ original` comparison. Partial-range report values are
validated structurally and for formula errors, and input totals are reconciled
against the included records.

## External references

The replacement tables are in `EXTERNAL_REFERENCE_MAPPING.md`. The code uses the
output-specific reference rows, so the formulas remain correct for any filtered
subset.
