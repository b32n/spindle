# The frozen oracle of the differential reader test

`reader-differential.test.ts` compares the own reader (`importXlsx`) with what the `exceljs` reader it replaced (4.4.0) read from the same
files. `exceljs` was removed from the repository in S14 (SD2), so what its reader produced is kept here, taken once from the last commit that
had it (`86fb501c`, master before S14), and the test compares against that.

- `exceljs-reader-4.4.0.json`: for each file of the XLSX corpus (`fixtures/xlsx`, committed ones), `e2e/fixtures/styled-multisheet.xlsx` and
  the three files in this folder, the `SpreadsheetImportResult` the `exceljs` reader gave (`result`, Maps as `{ "$map": [[key, value]...] }`,
  Sets as `{ "$set": [...] }`) or the code of the `ImportError` it threw (`error`). Keys are `corpus/<file>`, `e2e/<file>`, `oracle/<file>`.
- `exceljs-frozen.xlsx`: the e2e fixture of that name as `exceljs` wrote it (the fixture itself is now written by `scripts/testing/make-fixtures.mjs`
  with no `exceljs`); `e2e-formats.xlsx` and `e2e-features.xlsx`: the two workbooks `e2e/sheets/number-formats.spec.ts` and
  `e2e/sheets/import-loss.spec.ts` build in the test, as `exceljs` wrote them.

A fixture added to the corpus after the freeze (`formula-too-long` and `filters-icons-x14`, S14) has no entry and is not compared (`AFTER_THE_ORACLE` in the test: it is
held to its own goldens, and the test checks the oracle has no entry for exactly those files).

The data cannot be regenerated (the reader it came from is gone): a change of it is a change of what the own reader is held against, and
needs the reason in the commit. Original content authored for this repository (MIT, same as the repo).
