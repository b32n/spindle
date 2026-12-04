# Real-app checks of what Spindle writes (D8 of the fidelity plan, ledger A4)

**Nothing in this ledger has been checked in Excel, Google Sheets or Numbers.** The XLSX package writer (S14) is own code on `jszip`; the
checks that exist are the structural validator (`packages/io/src/xlsx/validate-package.ts`, run by every writer test and every fixture round trip)
and a local LibreOffice open check (`scripts/xlsx-fidelity/lo-check.mjs`). Excel is stricter than both: a file it repairs ("We found a problem with some
content...") is the failure mode CI cannot see. The people who can run Excel fill the table below; until a row says otherwise it is **not verified**.

## How to get the ten files

```
npm run build
node scripts/xlsx-fidelity/lo-check.mjs --artifacts <dir>          # also runs the LibreOffice comparison of every fixture
```

`<dir>` gets the ten files below (`1-styles-theme.xlsx` ... `9-names-scopes.xlsx`, and the generated `10-generated-20k-x-10.xlsx`, which is never committed).
Each is a fixture of `fixtures/xlsx` read by the editor and **written again by Spindle**, so it is the writer's output that is checked, not the fixture.

## The ledger (to be filled in by hand)

| # | File | What it exercises | App and version | Opens cleanly (y/n) | Repair prompt (y/n) | Values and formats as the fixture (y/n) | Notes |
|---|------|-------------------|-----------------|---------------------|---------------------|-----------------------------------------|-------|
| 1 | `1-styles-theme.xlsx` | fonts, fills, borders (all line styles), alignment, sparse fonts (no size or name) | | | | | |
| 2 | `2-number-formats.xlsx` | about 60 number format codes: built-in ids, custom ids from 164, escapes | | | | | |
| 3 | `3-formulas-modern.xlsx` | `_xlfn.` prefixes, dynamic arrays (`cm="1"` and `xl/metadata.xml`), array formulas, cached values | | | | | |
| 4 | `4-comments.xlsx` | legacy notes (VML), a threaded comment with a reply (`threadedComments`, `persons`, the `tc=` placeholder note) | | | | | |
| 5 | `5-filters-sort.xlsx` | `autoFilter` with criteria, `sortState`, the hidden `_xlnm._FilterDatabase` name | | | | | |
| 6 | `6-links.xlsx` | external hyperlinks with relationships, internal `location` links, tooltips | | | | | |
| 7 | `7-layout.xlsx` | column widths, row heights, hidden rows and columns, frozen panes, merged cells, zoom, gridlines | | | | | |
| 8 | `8-sheet-properties.xlsx` | hidden and very hidden sheets, tab colours, the active tab, right-to-left | | | | | |
| 9 | `9-names-scopes.xlsx` | defined names (workbook and sheet scope), print areas and titles | | | | | |
| 10 | `10-generated-20k-x-10.xlsx` | 200,000 cells: shared strings, formulas with cached values, booleans, size | | | | | |

What to look for: the repair prompt (and the "Removed Records" or "Repaired Records" text it shows), a sheet that is missing or reordered, a threaded
comment that opens as a note, a filter button that is missing, a dynamic array shown with `@` or `{}`, a number format shown as `General`, the file
opening on the wrong tab. Google Sheets and Numbers: the same files can be uploaded or opened; no tool in this repository does it.

## What is known without Excel

- LibreOffice 7.x opens all of the above and shows the same text in every cell as for the fixture (`lo-check.mjs`; the run is in the pull request that
  introduced the writer).
- The structural validator accepts every package the writer makes for every fixture of `fixtures/xlsx` and `e2e/fixtures`.
- The package says `Application` is `Spindle` and has no `AppVersion`; Excel does not need either (a file from another producer says its own).
