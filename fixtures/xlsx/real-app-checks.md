# Real-app checks of what Spindle writes (D8 of the fidelity plan, ledger A4)

**Nothing in this ledger has been checked in Excel, Google Sheets or Numbers.** The XLSX package writer (S14) is own code on `jszip`; the
checks that exist are the structural validator (`packages/io/src/xlsx/validate-package.ts`, run by every writer test and every fixture round trip)
and a local LibreOffice open check (`scripts/xlsx-fidelity/lo-check.mts`). Excel is stricter than both: a file it repairs ("We found a problem with some
content...") is the failure mode CI cannot see. The people who can run Excel fill the table below; until a row says otherwise it is **not verified**.

## How to get the files (the ten, and an eleventh added later)

```
npm run build
npx tsx scripts/xlsx-fidelity/lo-check.mts --artifacts <dir>          # also runs the LibreOffice comparison of every fixture
```

`<dir>` gets the files below (`1-styles-theme.xlsx` ... `9-names-scopes.xlsx`, the generated `10-generated-20k-x-10.xlsx`, which is never committed, `11-filters-icons-x14.xlsx`, `12` to `21` for the kept content of S15, and `22` to `26`, a fixture opened, **edited** (rows and columns inserted or deleted) and written again).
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
| 10 | `10-generated-20k-x-10.xlsx` | 200,000 cells: shared strings, formulas with cached values, booleans, size; the format of whole columns (`style` on `<col>`) and of one row (`s` with `customFormat` on `<row>`) | | | | | |
| 11 | `11-filters-icons-x14.xlsx` | filters by the Excel 2010 icon sets `3Stars`, `3Triangles` and `5Boxes` (x14 `mc:AlternateContent` with a `customFilters` Fallback) and the `NoIcons` record (the x14 `Choice` alone, no Fallback: UNVERIFIED) of [MS-XLSX] 2.2.4, beside a base `iconFilter` (hand-authored from the specification, never saved by Excel); added after the first ten | | | | | |
| 12 | `12-charts.xlsx` | S15: five charts in a drawing, kept as written with the drawing's relationships (the parts are byte for byte the fixture's) | | | | | |
| 13 | `13-images.xlsx` | S15: pictures in one-cell, two-cell and absolute anchors (PNG, JPEG, GIF, SVG with a PNG fallback, EMF): the drawing and the media kept | | | | | |
| 14 | `14-pivots-slicers.xlsx` | S15: a pivot table with its cache and records, a slicer and its cache (`pivotCaches` and the extension list of the workbook, the sheet's slicer list) | | | | | |
| 15 | `15-sparklines.xlsx` | S15: two sparkline groups in the extension list of a sheet, kept as written | | | | | |
| 16 | `16-tables.xlsx` | S15: a table (with a totals row and a calculated column) kept as a `tableParts` element and its part; the cells are plain cells. After opening, also try: change a header cell and save (the table must be left out, no repair prompt) | | | | | |
| 17 | `17-print-setup.xlsx` | S15: page setup (landscape, A4, fit to page), print options, margins, header and footer, a manual row and column break (the breaks are written by the editor from the rows they are at) | | | | | |
| 18 | `18-protection.xlsx` | S15: sheet protection with a legacy hash, a SHA-512 hash and none, and workbook structure protection (kept, **not enforced**: the editor does not lock cells) | | | | | |
| 19 | `19-references.xlsx` | S15: an external link part with an external relationship (a path, never fetched), `externalReferences`, and the formulas that use it | | | | | |
| 20 | `20-cf-x14.xlsx` | S15: Excel 2010 data bars and icon sets in the extension list **without** their base conditional formats (those are not imported until S17): to see whether Excel opens it without a repair prompt | | | | | |
| 21 | `21-opaque-extras.xlsx` | S15: a form control (the legacy drawing is renamed `vmlDrawing1-2.vml` only when the writer makes one of that name), an embedded object, custom XML with its properties part, ignored errors, a protected range, a custom sheet view with the workbook's custom view, the OLE size | | | | | |
| 22 | `22-sparklines-shifted.xlsx` | S15: `sparklines.xlsx` with two rows inserted above the sparklines and a column before them: the sparklines and their data must be one column right and two rows down, in the same cells as the numbers they draw | | | | | |
| 23 | `23-tables-shifted.xlsx` | S15: `tables.xlsx` with three rows inserted above the table and two columns before it: the table (range, filter, totals row) must be at C4 and cover its cells, no repair prompt | | | | | |
| 24 | `24-pivots-shifted.xlsx` | S15: `pivots-slicers.xlsx` with two rows inserted above the pivot table and three rows and a column above and before its source data: the location is A5:B9 and the cache's source B4:E9; after "Refresh all" the pivot table must still be built from the data | | | | | |
| 25 | `25-charts-shifted.xlsx` | S15: `charts.xlsx` with two rows and a column inserted before the data: the series of the charts follow the data (`Charts!$B$4:$B$8`...) and the charts stay where the file had them (plan S16 moves them); the export says so (`xlsx.package.keptAnchor`) | | | | | |
| 26 | `26-sparklines-deleted.xlsx` | S15: `sparklines.xlsx` with row 3 deleted (its sparklines are not written) and column B deleted (the first column of the data of the others: the data shrinks to the columns that stay, `Sparks!B3:D3`, as Excel shrinks a range; the editor's reading, not Excel-verified): to see whether Excel opens it without a repair prompt and whether the sparklines draw the numbers that stay | | | | | |

What to look for: the repair prompt (and the "Removed Records" or "Repaired Records" text it shows), a sheet that is missing or reordered, a threaded
comment that opens as a note, a filter button that is missing, a dynamic array shown with `@` or `{}`, a number format shown as `General`, the file
opening on the wrong tab. Google Sheets and Numbers: the same files can be uploaded or opened; no tool in this repository does it.

## What is known without Excel

- LibreOffice 7.x opens all of the above and shows the same text in every cell as for the fixture (`lo-check.mts`; the run is in the pull request that
  introduced the writer).
- The structural validator, with the allow-list of elements, attributes and values made from the ECMA-376 schemas (`packages/io/src/xlsx/schema/README.md`), accepts every package the writer makes for every fixture of `fixtures/xlsx` and `e2e/fixtures` and for 120 seeded hostile models. It is a check against the schema as data and against the validator's own rules: it is not Excel, and a package that passes may still be one Excel repairs.
- A local run of the schemas themselves (`scripts/xlsx-fidelity/xsd-check.mts`, needs the schema files and `python3` with `lxml`; not part of CI) over every fixture's re-export, the ten files above and 3,000 hostile models finds nothing but the `xml:space` on `<t>` that the schema does not list. It reads an `mc:AlternateContent` the way a reader that does not know x14 does (the Fallback replaces it) and checks each Choice against the `iconFilter` types of Microsoft's x14 schema.
- The package says `Application` is `Spindle` and has no `AppVersion`; Excel does not need either (a file from another producer says its own).

## Not verified in Excel: to check when a file is opened there

None of these has been seen in Excel; each is a decision the writer makes without evidence from it, and the file is valid by the structural validator and opens in LibreOffice.

- **Filters by the Excel 2010 icon sets `3Stars`, `3Triangles` and `5Boxes`, and by `NoIcons` (file 11).** The base `iconFilter` (`ST_IconSetType`, 17 values) does not have them, so the writer never puts them there (the validator, the schema allow-list and `xsd-check.mts` refuse them in it). It writes the form [MS-XLSX] 2.2.4 Worksheet extensions (https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/07d607af-5618-4ca2-b683-6a78dc0d9627), 2.4.29 iconFilter (https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/1938fcf8-d1c5-4e18-972d-54c3a7511a77) and ST_IconSetType (https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/bfdf00a5-4e49-4b00-8803-32250e1683c2) give: the `filterColumn` holds an `mc:AlternateContent` whose `mc:Choice` Requires the x14 namespace and holds the x14 `iconFilter`, and whose `mc:Fallback` holds `customFilters`. The namespaces are declared on the `mc:AlternateContent` element. What is the writer's own choice and not the specification's: the content of the Fallback of the three sets (one `customFilter` "not equal to the empty text") and where the namespaces are declared. The fixture sheet is hand-authored from that text and `sml-2009-9-main.xsd`; **no file with this form saved by Excel was available** and nothing here is checked in Excel. To check: does the file open with no repair prompt, does the filter button of the three columns show the icon filter as set (the rows 4 and 6 of the sheet hidden by it), and does Excel write its own file back with the same `iconSet` and `iconId`? Whether Excel needs `mc:Ignorable` or the namespaces on the root is not known. `NoIcons` ("No icon set") is in the x14 `ST_IconSetType`, and [MS-XLSX] CT_IconFilter (https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/1938fcf8-d1c5-4e18-972d-54c3a7511a77) says: "If iconSet is 'NoIcons', this value MUST be 0 and this record does not specify a filter and MUST be ignored." So `iconId="0"` for it and the ids 0 to n-1 for an n-icon set (the page bounds 3-, 4- and 5-icon sets at 2, 3 and 4) are the specification's rule, not the writer's reading, and `NoIcons` is not a filter on cells with no icon: a conforming reader ignores that record. **The `NoIcons` column (UNVERIFIED), by the owner's ruling of 2026-12-05:** the editor keeps the record as preserved, inert data (never a filter criterion) and the writer re-emits the x14 `Choice` exactly (`iconSet="NoIcons" iconId="0"`) with **no `customFilters` Fallback**, so a reader that does not know x14 applies no invented filter; a `Choice` alone is valid markup compatibility ([ISO/IEC 29500-3] 7.5: `mc:Fallback` is optional) and passes the validator, the schema allow-list, `xsd-check.mts`, openpyxl and LibreOffice, but whether Excel opens it without a repair prompt, shows no filter on the column and writes the same record back is **not known**. To check for the `NoIcons` column (the sixth, `No icon`): does the file open with no repair prompt, does the filter button of that column show no filter and hide no row (rows 4 and 6 stay hidden, as the file says, by hand), and does Excel save a `NoIcons` record back with `iconId` 0? A follow-up PR handles any difference this run shows (`documentation/import-loss.md`). The reader accepts any unsigned `iconId`; the writer writes only ids a set has.
- **The format of a whole column and of a row.** A column's format is a `style` on `<col>` (a `<col>` has no `customFormat`: the first version of the writer wrote one, which the schema does not allow and the allow-list now rejects); a row's is `s` with `customFormat="1"` on `<row>`. File 10 has both; Excel has not opened it.
- **Numbers outside Excel's range.** A magnitude under 2.2250738585072014E-308 is written as `0` and one over 9.99999999999999E+307 as `t="e"` `#NUM!`, with a counted warning. How Excel treats the rest of the range it does not store (a subnormal `<v>5e-324</v>` written as it is, which was the previous behaviour) is not known: check whether it opens, repairs or shows 0.
- **`docProps/core.xml` with no metadata.** When the caller gives no metadata, the part is an empty `<cp:coreProperties>` (no title, no dates: the writer reads no clock, and dates are written only when the caller injects them). It is valid; whether Excel opens it without comment is not known.
- **No `xl/theme/theme1.xml`.** The package has no theme part; colours are written as RGB. Excel opens workbooks without a theme, to the best of the specification, but a theme was not added without evidence that it is needed.
- **An error literal in a plain cell** (`#DIV/0!` typed as text) is written as a shared string, not as `t="e"`: the editor's model cannot tell a typed text from an error. A formula's error result is written as an error.
- **Lone surrogate halves** in a text are left out (counted); a text with a control character is written with the `_x0001_` escape.
- **Threaded comments** (`threadedComments`, `persons`, the placeholder note and its `tc=` author): the highest repair-prompt risk of the package, checked in the same way as file 4 above.
