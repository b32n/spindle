# Real-app checks of what Spindle writes (D8 of the fidelity plan, ledger A4)

**Nothing in this ledger has been checked in Excel, Google Sheets or Numbers.** The XLSX package writer (S14) is own code on `jszip`; the
checks that exist are the structural validator (`packages/io/src/xlsx/validate-package.ts`, run by every writer test and every fixture round trip)
and a local LibreOffice open check (`scripts/xlsx-fidelity/lo-check.mts`). Excel is stricter than both: a file it repairs ("We found a problem with some
content...") is the failure mode CI cannot see. The people who can run Excel fill the table below; until a row says otherwise it is **not verified**.

## How to get the ten files

```
npm run build
npx tsx scripts/xlsx-fidelity/lo-check.mts --artifacts <dir>          # also runs the LibreOffice comparison of every fixture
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
| 10 | `10-generated-20k-x-10.xlsx` | 200,000 cells: shared strings, formulas with cached values, booleans, size; the format of whole columns (`style` on `<col>`) and of one row (`s` with `customFormat` on `<row>`) | | | | | |

What to look for: the repair prompt (and the "Removed Records" or "Repaired Records" text it shows), a sheet that is missing or reordered, a threaded
comment that opens as a note, a filter button that is missing, a dynamic array shown with `@` or `{}`, a number format shown as `General`, the file
opening on the wrong tab. Google Sheets and Numbers: the same files can be uploaded or opened; no tool in this repository does it.

## What is known without Excel

- LibreOffice 7.x opens all of the above and shows the same text in every cell as for the fixture (`lo-check.mts`; the run is in the pull request that
  introduced the writer).
- The structural validator, with the allow-list of elements, attributes and values made from the ECMA-376 schemas (`packages/io/src/xlsx/schema/README.md`), accepts every package the writer makes for every fixture of `fixtures/xlsx` and `e2e/fixtures` and for 120 seeded hostile models. It is a check against the schema as data and against the validator's own rules: it is not Excel, and a package that passes may still be one Excel repairs.
- A local run of the schemas themselves (`scripts/xlsx-fidelity/xsd-check.mts`, needs the schema files and `python3` with `lxml`; not part of CI) over every fixture's re-export, the ten files above and 300 hostile models finds nothing but the `xml:space` on `<t>` that the schema does not list and the three icon sets below.
- The package says `Application` is `Spindle` and has no `AppVersion`; Excel does not need either (a file from another producer says its own).

## Not verified in Excel: to check when a file is opened there

None of these has been seen in Excel; each is a decision the writer makes without evidence from it, and the file is valid by the structural validator and opens in LibreOffice.

- **Three icon sets in `iconFilter`** (`3Stars`, `3Triangles`, `5Boxes`): the editor model keeps them (the reader accepts them), but the transitional schema's `ST_IconSetType` has 17 values and not these, so the writer does NOT write a filter column by one of them (the export warning names it under `xlsx.autoFilter` with the sheet and the column's header cell; the rows the filter hid stay hidden) and the structural validator and `xsd-check.mts` refuse them. Microsoft's x14 schema on the box (`sml-2009-9-main.xsd`) defines `x14:iconFilter` with the 21-value list that has the three, but the `ext` Excel puts it in (uri, parent) is not on the box, so no x14 form is written. Nothing of this is checked in Excel: what Excel does with such a filter in a file from elsewhere, and whether it keeps its own x14 icon filters, is not known.
- **The format of a whole column and of a row.** A column's format is a `style` on `<col>` (a `<col>` has no `customFormat`: the first version of the writer wrote one, which the schema does not allow and the allow-list now rejects); a row's is `s` with `customFormat="1"` on `<row>`. File 10 has both; Excel has not opened it.
- **Numbers outside Excel's range.** A magnitude under 2.2250738585072014E-308 is written as `0` and one over 9.99999999999999E+307 as `t="e"` `#NUM!`, with a counted warning. How Excel treats the rest of the range it does not store (a subnormal `<v>5e-324</v>` written as it is, which was the previous behaviour) is not known: check whether it opens, repairs or shows 0.
- **`docProps/core.xml` with no metadata.** When the caller gives no metadata, the part is an empty `<cp:coreProperties>` (no title, no dates: the writer reads no clock, and dates are written only when the caller injects them). It is valid; whether Excel opens it without comment is not known.
- **No `xl/theme/theme1.xml`.** The package has no theme part; colours are written as RGB. Excel opens workbooks without a theme, to the best of the specification, but a theme was not added without evidence that it is needed.
- **An error literal in a plain cell** (`#DIV/0!` typed as text) is written as a shared string, not as `t="e"`: the editor's model cannot tell a typed text from an error. A formula's error result is written as an error.
- **Lone surrogate halves** in a text are left out (counted); a text with a control character is written with the `_x0001_` escape.
- **Threaded comments** (`threadedComments`, `persons`, the placeholder note and its `tc=` author): the highest repair-prompt risk of the package, checked in the same way as file 4 above.
