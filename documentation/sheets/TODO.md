# Spindle Sheets — remaining work

Gaps between the current spreadsheet and the feature set users expect from
Excel / Google Sheets. **Formula coverage is essentially complete** — the bulk
of the remaining work is **feature parity** in the non-formula feature set.

## Formula engine — shipped

The engine ships **229 functions** across math, logical, text, lookup,
statistical, date/time, information, financial, reference and array categories
(`packages/sheets-core/src/formula-parser/functions/`).

- [x] **Standard function library** — all categories above (229 in `catalog.ts`)
- [x] **Excel-grade recalculation** — topological dirty-propagation (each cell
      computed once per pass), volatile functions, complete range-rectangle
      dependency tracking (`formula-graph.ts`, `workbook.ts`)
- [x] **Dynamic arrays / spill** — `SEQUENCE`, `UNIQUE`, `SORT`, `SORTBY`,
      `FILTER`, `SPLIT`; a spilling formula fills a block, with `#SPILL!` on a
      blocked target (`spill.ts`)
- [x] **Formula autocomplete + parameter help** while editing a formula
- [x] **Reference syntax** — whole-column and whole-row references (`A:A`, `1:3`,
      bounded to the used range, one rectangle in the dependency graph), postfix
      `%`, array constants (`{1,2;3,4}`), 3D references (`Sheet1:Sheet3!A1`),
      ranges ending in `INDEX` / `OFFSET` / `INDIRECT`, union `(A1,B1)`,
      intersection (space), `@`, the spill operator `A1#` and the `#NULL!` literal
      (`formula-parser/tokenizer.ts`, `syntax.ts`; semantics in
      [`core/formulas.md`](core/formulas.md#formula-syntax)). A formula that does
      not parse now shows `#ERROR! <message>` instead of being read as text.

### Remaining formula items

- [ ] **Defined names and table references** — `Quarter1` evaluates to `#NAME?` and
      `Sales[Q1]` does not parse (the text of an imported formula is kept; plan S8).
- [ ] **3D references and structural edits** — a 3D reference (`Sheet1:Sheet3!A1`) is
      positional and does not follow row or column edits on its sheets (normal and
      cached-only formulas alike); sheet names inside it are matched exactly, not
      case-insensitively (a 3D span and its sheet-delete shrinking).

- [ ] **Hidden rows and nested subtotals in `AGGREGATE` / `SUBTOTAL`** — `AGGREGATE`
      (all 19 functions, both forms) skips errors for options 2, 3, 6 and 7, but
      options 1, 3, 5 and 7 (ignore hidden rows, nested `SUBTOTAL`/`AGGREGATE`) and
      `SUBTOTAL` 101-111 act like their visible-everything counterparts: the
      evaluation context does not expose row visibility or which cells hold
      subtotals (`functions/aggregate.ts`).
- [ ] **Range versus direct arguments in the statistics functions** — eager
      functions receive values, not references, so `strictNumbers` treats a range
      and a typed argument alike: numeric text inside a range counts as a number
      (Excel ignores it), and a typed `"a"` or `TRUE` is dropped (Excel gives
      `#VALUE!` and 1). Affects the whole SUM / STDEV / SUMSQ / GEOMEAN /
      FREQUENCY family and `MIRR` (numeric text inside a reference counts as a flow), not just batch A; fixing it needs argument provenance in
      the evaluator.
- [ ] **`ARRAYFORMULA`** — not implemented at all (no catalog entry, zero
      references); needs full elementwise scalar broadcast.
- [ ] **Custom date codes in the formula bar and editor** — an imported date whose code has no structured type (`d-mmm-yy`, `dddd, mmmm d, yyyy`) is a
      `custom` format; the formula bar and cell editor show its serial number and no date picker opens (the `date` type shows a date and a picker).
      Autofill already treats it as a date.
- [ ] **Number formats: locale and the reader's limits** — month and day names are English whatever `[$-LCID]` says, separators are `.` and `,`,
      `*x` fill is not repeated to the cell width, non-Gregorian calendars and `[DBNum1]` are invalid. The XLSX reader library drops the backslashes
      of a code and returns no code for some built-in ids (see `documentation/sheets/core/number-formats.md`); both go away with plan S2.
- [x] **`TEXT()` date format codes** — `TEXT()` uses the Excel number-format
      engine (`number-format/`): date and time codes, sections, conditions,
      scaling commas, fractions. Remaining gaps are listed in
      `documentation/sheets/core/number-formats.md` (en-US names only, no
      locale separators, no non-Gregorian calendars, `*x` fill not repeated).
- [ ] **`#SPILL!` auto-recovery** — a blocked anchor does not re-spill when the
      blocking cell is cleared; the anchor isn't a dependency of the blocker, so
      it's never marked dirty. The formula must be re-entered (`workbook.ts`).
- [ ] **`TEXTBEFORE`, `TEXTAFTER`, `TEXTSPLIT`** — deferred until Excel-computed files exist (plan S12, D8): LibreOffice 25.2 has no
      such function, so there is no trustworthy oracle. Their probe rows are in `KNOWN_FAILING`. (`omittable.ts` is where
      `TEXTSPLIT(a,,";")` would need its blank argument kept.)
- [ ] **Missing functions** — `HSTACK`, `VSTACK`, `TAKE`, `DROP`, `CHOOSECOLS`, `CHOOSEROWS`, `EXPAND`, `TOCOL`, `TOROW`, `WRAPROWS`,
      `WRAPCOLS`, `ARRAYTOTEXT`, `VALUETOTEXT` (no LibreOffice oracle and outside plan S12: S13 / post-launch); `LET` and `LAMBDA`
      with its helpers need names in scope in the evaluator (post-launch). The unprefixed names work; the `_xlfn.` spellings
      Excel writes into files are mapped on import and export (plan S4), and a formula the engine cannot evaluate keeps its saved
      result (`cachedOnly`) until its function exists.
- [x] **Text and date, batch B** — `CLEAN`, `NUMBERVALUE`, `UNICHAR`, `UNICODE`, `T`,
      `FIXED`, `DOLLAR`, `BASE`, `DECIMAL`, `ROMAN`, `ARABIC`, `ISNONTEXT`, `DAYS`, `DAYS360`,
      `YEARFRAC` (all five bases), `ISOWEEKNUM`, `WORKDAY.INTL`, `NETWORKDAYS.INTL`, and `INDEX(range,0,col)` /
      `INDEX(range,row,0)` (whole column or row, plan S12). Rows where LibreOffice differs from Excel are
      Excel-documented and unverified until real Excel files confirm them (D8). Date functions use Excel's
      1900 calendar (29 February 1900 is serial 60; `YEARFRAC` basis 1 on 1900 dates is unverified).
- [ ] **Excel's `DAYS360` at the end of February** — the US method treats the last day of February at both ends as the 30th
      (equal dates are 0 days apart); LibreOffice says -2 for 28 February to 28 February. The two rows are Excel-documented
      and unverified (`functions/date-ext.ts`).
- [x] **Array, finance and math, batch B** — `TRANSPOSE`, `XNPV`, `XIRR` (Newton with a bracketed fallback: a deliberate superset
      of Excel, which gives up in some cases), `MIRR`, `SLN`, `SYD`, `DDB`, `EFFECT`, `NOMINAL`, `RRI`, `PDURATION`, `ISPMT`,
      `FVSCHEDULE`, `QUOTIENT`, `SQRTPI`, `SUMX2MY2`, `SUMX2PY2` and `SUMXMY2` (plan S12). Where LibreOffice reports `#VALUE!` for an
      argument out of range (most finance functions) the rows carry Excel's `#NUM!` / `#DIV/0!`, tagged unverified. In the
      `formulas-core` fixture each dynamic-array probe has a column of its own, so its spill is not blocked (SA-gap).
- [x] **Math, trigonometry and statistics, batch A** — `SIN` to `ATANH`, `PI`,
      `RADIANS`, `DEGREES`, `FACT`, `FACTDOUBLE`, `COMBIN`, `PERMUT`, `SUMSQ`,
      `EVEN`, `ODD`, `ISEVEN`, `ISODD`, `CEILING.MATH`, `FLOOR.MATH`, `MAXIFS`,
      `MINIFS`, `AGGREGATE`, the dotted statistics names (`STDEV.S`, `VAR.P`,
      `PERCENTILE.INC` / `.EXC`, `QUARTILE.INC` / `.EXC`, `RANK.EQ`, `MODE.SNGL`),
      `SLOPE`, `INTERCEPT`, `RSQ`, `FORECAST` / `FORECAST.LINEAR`, `GEOMEAN` and
      `FREQUENCY` (plan S11). The conformance suite
      (`formula-conformance-oracle.json`) checks them against LibreOffice values.

## Known limitations — import

- [ ] **Filter criteria the editor does not evaluate** (S10; unowned: no later plan entry covers it). Top 10, colour, icon, dynamic date rules, date groups (the month and year groups of a date column), wildcards other than a leading or trailing `*`, and an `or` of two comparisons are kept as the file had them and written back (a colour filter is not; an icon filter by `3Stars`, `3Triangles` or `5Boxes` (Excel 2010's sets, which the base `iconFilter` does not hold) is written in the x14 `mc:AlternateContent` form of [MS-XLSX] 2.2.4, hand-authored from the specification and not saved by Excel: to be opened in Excel under D8, `fixtures/xlsx/real-app-checks.md`; [MS-XLSX] CT_IconFilter says of `NoIcons` "If iconSet is 'NoIcons', this value MUST be 0 and this record does not specify a filter and MUST be ignored." so it is no filter: **by the owner's ruling of 2026-12-05 the editor keeps the `NoIcons` record as preserved, inert data (not a criterion: not evaluated, not in the drop-down, not an extra, not counted in `xlsx.autoFilter`, and the rows the file hid stay as the file says) and writes the x14 `Choice` back exactly (`iconSet` `NoIcons`, `iconId` 0) with no `customFilters` Fallback, so a reader that does not know x14 applies no invented filter. UNVERIFIED: not opened in Excel; a follow-up PR handles any difference the real-Excel run of file 11 shows**), but the editor does not apply the other criteria, so the rows the file hid stay hidden by hand and clearing the filter does not show them. Reported as `xlsx.autoFilter` (`approximated`). Repro: open `fixtures/xlsx/filters-sort.xlsx`, sheet `Extras`: rows 3, 5 and 7 are hidden and no filter button or dialog can show them.
- [ ] **The grid draws no filter buttons, and the filter dialog sets no filter range** (S10; unowned: no later plan entry covers it). An imported filter's range is kept and written, but the header cells have no drop-down arrows; a filter made with the Filter column command has no range of its own (it applies to the data rows, the first row with data being the header) and Download writes a range derived from the data. Repro: open `filters-sort.xlsx`, sheet `Filters`: the header row shows no buttons.
- [ ] **Deleting the first or last row or column of a filter range removes the filter's range** (S10; unowned: no later plan entry covers it). The range is anchored by the ids of its corner rows and columns, like a merged region, and the filters stay but apply to the data rows as a filter without a range; Excel shrinks the range. Repro: open `filters-sort.xlsx`, delete row 6 of `Filters`.
- [ ] **A sort by colour, icon or custom list, a sort across columns, and the case-sensitive flag are not kept** (S10; unowned: no later plan entry covers it). Counted in `xlsx.autoFilter`. Repro: `filters-sort.xlsx`, sheet `Extras`.
- [ ] **A hyperlink on a cell with no value is not imported, and a hyperlink has no hover tooltip on the canvas** (S10; unowned: no later plan entry covers it). The tooltip is in the link bar (it is text, reachable by Tab) and the selected cell's link is followed with Alt+Enter, Ctrl/Cmd+click or the bar's button; there is no hover text and no pointer cursor on the canvas. The link dialog replaces a link and its tooltip (it has no tooltip field), and an internal link to a range moves the selection to the range's first cell. Repro: open `fixtures/xlsx/links.xlsx`; select B2 and hover.
- [ ] **A link's `display` text differing from the cell value is not kept** (S10; unowned: no later plan entry covers it). The text shown is the cell's value; the `display` attribute is read and dropped. A location link on a name that refers to a formula or constant says it does not refer to a cell.
- [ ] **Arrow keys do not skip rows the filters (or hand) hide** (S10; pre-existing for hidden rows; unowned: no later plan entry covers it). Repro: open `filters-sort.xlsx`, go to sheet `Recomputed`, select A2 and press Down: the selection lands on row 3, which the filters hide.
- [ ] **Link opening in a real browser tab and the link bar with a screen reader are not verified** (S10; deferred real-app check D8). The filters, sorts and links the writer produces are part of the package validated and listed in the item above.
- [ ] **A filter checks at most 5,000,000 cells per pass: data rows times filtered columns** (S10; unowned: no later plan entry covers it). That is 5,000,000 rows with one filtered column, 1,000,000 with five, 305 with all 16,384 columns. The count does not depend on the data (an early hide costs the same as a pass). Rows past the limit are not checked and stay visible; Download writes only the rows that were checked as hidden by the filter, and a row the file hid past the limit stays hidden by hand. It is user-visible in two places: the import report has a counted `xlsx.package.sizeLimit` item (`filtered row(s) past the limit of the editor's filter, not filtered`, `approximated`, with the number of rows) when a file's filter is over it, and the editor shows a polite status line (`filter-limit-notice`) while the active sheet's filter is over it. The pass is made once per change of the sheet, not per frame. Measured (`tsx` over a `SheetImpl`, every row passing every list filter, three passes each; before this round's change 1,000,000 x 1 took 0.9 to 1.5 s and x 5 4.1 to 4.8 s): 1,000,000 rows x 1 column 0.9 to 1.1 s, x 5 columns 4.3 to 4.7 s, 1,200,000 rows x 5 columns 4.7 to 4.8 s (the last 200,000 rows are past the limit and not read); evaluating the cheap criteria first and a memo of the answers per value measured no faster (the reads of the cells cost most), so the cap is the bound. Repro: a filter over A1:XFD1048576 with thousands of filtered columns. The pass runs on the main thread: at the limit it blocks it for about 1.2 s (1,000,000 x 1) and 4.7 to 5.3 s (1,200,000 x 5) on every edit of the filter range (measured under box load in review). After the per-code-point fold of S10 review 3 (plain ASCII text takes a one-call fast path; other text is folded letter by letter, about 4 times slower per text, which is small beside the cell reads) the same pass measured 1.05 to 1.19 s (1,000,000 x 1) and 4.9 to 5.6 s (1,000,000 x 5, the same 5,000,000 checks as 1,200,000 x 5) on a real `SheetImpl`, three passes each. Chunking the pass or yielding between chunks (so the editor stays responsive) is an improvement nobody owns: unowned: no later plan entry covers it.
- [ ] **A sort in the editor of a sheet with neither a filter nor a file sort range writes no `sortState`, and a new sort order drops the range the file recorded** (S10; unowned: no later plan entry covers it). The `sortState` written after a sort names the rows the sort ran over (the filter's data rows when it ran over them), so a file's old range is never kept for other rows; with no filter there is no range to write. Tests: `xlsx-sort-region.test.ts`.

- [ ] **Two threads, or a thread and a note, on one cell are joined into one note** (S9/S14; unowned: no later plan entry covers it). A file has one note or one threaded comment a cell, so the writer joins
      the comments of every thread on a cell into one legacy note (each comment naming its author) and reports it on export through `onWarning` (`N comment thread(s) were saved as notes`); the dates and the
      resolved state of those threads are not kept. A thread (with replies, dates and its resolved state) on a cell of its own is written as a threaded comment since S14. Repro: add two threads to one cell
      with the comments panel, Download, open the file: one note holds both.
- [ ] **A workbook with more than 64,000 distinct cell formats or 200 custom number formats loses the rest on export** (S14; unowned: no later plan entry covers it). Excel's limits (64,000 cell formats; 200 to 250 number
      formats depending on the language): a cell past them is written with the default format, or without its number format, and each is reported on export through `onWarning`. Repro: a workbook of 200,000 cells with a
      different fill each (`packages/io/src/xlsx/write/hostile/shapes.ts`, `styles-100k`).
- [ ] **A font a cell sets only in part is written as only that part** (S14; deferred real-app check D8). A cell that is bold and sets no size or name gets a `font` with `<b/>` and nothing else (as the old writer did, so
      the file reads back with no size or name of its own); Excel is expected to fill what is missing from its default font, which has not been checked in Excel.
- [ ] **A workbook whose sheets are all hidden is written with its active sheet shown** (S14; unowned: no later plan entry covers it). Excel refuses a workbook with no visible sheet, so the sheet it opens on is
      shown and the export says so through `onWarning`. Repro: `fixtures/xlsx/all-sheets-hidden.xlsx`: Download, open the file in Excel: the first sheet is visible.
- [ ] **Downloaded files carry no creation or modification date and no author** (S14; unowned: no later plan entry covers it). The writer reads no clock (the same workbook gives the same bytes); a host that wants the dates
      passes `metadata` to `exportToXlsx` (`created`, `modified`, `creator`, `title`, `application`). The Download of the demo does not, so Excel shows no "Created" date. The `Application` is `Spindle`.

- [ ] **The grid draws no mark on a cell that has a comment** (S9; unowned: no later plan entry covers it). Notes and threads are only in the comments panel (This cell, All); Excel's red corner and
      the hover text are not drawn. Repro: open `fixtures/xlsx/comments.xlsx`: A2, B3 and C4 look like any cell.
- [ ] **A note's formatting, size, place and visibility are not kept** (S9; unowned: no later plan entry covers it). The text is imported plain (`xlsx.comments.richFormatting`), and the box Excel
      draws for a note (its size, its place, and whether Excel shows it all the time) is not read: every note is written hidden at a default size and place. The bold `Author:` line Excel puts first
      in a note stays in the text. No loss item names this (the plan has none for plain notes). Repro: a note with a bold run, resized and set to "Show comment" in Excel, opened and saved.
- [ ] **Nothing the writer produces has been opened in Excel** (S9, S10, S14; deferred real-app check D8). The package writer (S14) is checked by the structural validator (`packages/io/src/xlsx/validate-package.ts`: the
      zip, content types, relationships, workbook, styles, shared strings, the order of every worksheet child, cells, notes and threaded comments, filters and links) and, since the second review, by an allow-list of
      the elements, attributes (required ones too) and values each element may have, made from the ECMA-376 transitional schemas (`packages/io/src/xlsx/schema/README.md`), on every package the writer tests, every fixture
      round trip and 120 seeded hostile models make; a local run against the schema files themselves (`scripts/xlsx-fidelity/xsd-check.mts`, needs `python3` with `lxml`) is not part of CI. What is NOT checked: the
      order and the number of the children other than for the workbook and the worksheet, the references between parts beyond the validator's own, and everything Excel does that the schema does not say (the allow-list
      found a `customFormat` the writer wrote on `<col>`, which no file may have; Excel would be stricter or looser elsewhere). LibreOffice opens the re-export of every fixture and shows what it shows for the original
      (`scripts/xlsx-fidelity/lo-check.mts`), but Excel, Google Sheets and Numbers have not opened one, so no claim is made that Excel opens any file without a repair prompt. The ten files to open and the table to fill are in
      `fixtures/xlsx/real-app-checks.md`, which also lists the decisions made without evidence from Excel (numbers outside its range, the empty `docProps/core.xml`, no theme part, error literals as text,
      threaded comments).
- [ ] **The editor accepts a formula of up to 10,000 characters, a file holds 8,192, and the app does not say so on Download** (S14; unowned: no later plan entry covers it). A formula of 8,193 to 10,000 characters typed or
      pasted works in the editor and is written as its value only on Download. The export reports it to `onWarning` (one line for each of the first ten formulas: `xlsx.package.sizeLimit: the formula of cell A2 on the sheet "Sheet1" has 8,193 characters ...`,
      then a count), but the only one who sees that is a host that sets the `onExportWarning` prop of `WorkbookCanvas` (or the `onWarning` option of `exportWorkbookFile`): the editor shows nothing of its own, and neither the
      sheets demo nor the website sets the prop, so there the formula is silently written as its value. A file's formula over 8,192 is imported as its value and reported as `xlsx.package.sizeLimit`. The limits agree on the file,
      not in the editor. Next owner and decision (the supervisor decides, not decided here): show `onExportWarning` in the app (a notice after Download), and/or lower `MAX_FORMULA_LENGTH` (the editor's limit) to 8,192 so the
      editor never holds a formula the file cannot. Repro: type `=SUM(1,1,...)` of 9,000 characters, Download, open the file: the cell holds the value and the app said nothing.
- [ ] **A file open keeps at most 10,000 threads, 20,000 comments and 4,000,000 characters of comments, and 100 comments in a thread, in a shared workbook** (S9, S15; unowned: no later plan entry covers it). A file opened into a shared workbook replaces the room's document (S15: the file's sheets, cells, names, notes and kept content, for everyone); what the limits leave out is reported (`xlsx.package.sizeLimit`: `comment thread(s) over the limit of a shared workbook, left out of the shared workbook`, `comment(s) cut from long threads, over the limit of a shared workbook`), counted from nothing (what the room held is replaced, not counted). The limits were written for the cost of a note in the shared state (about 340 to 390 bytes; 8.5 MB at the limits); attaching collaboration to a workbook that already holds comments writes all of them, and the users' own comments are not limited. Repro: open a file with 10,001 notes in a shared workbook.
- [ ] **The toolbar's "More tools" menu cannot be operated from the keyboard** (found in the S9 review; unowned: no later plan entry covers it). The menu is `ResponsiveToolbar` (`packages/shared`, used by sheets, docs and slides): it is
      portaled to the end of the page, Tab from its button does not enter it, and its rows hold whole controls (some open popups of their own), so arrow-key movement over them (as `menuKeys.ts` does for the tab
      strip's menus) is a change to a shared component and to the three apps, not a small one. S9 gives the comments panel its own way in, at any width of the window: Shift+F2 on the grid opens it (documented in
      `components.md`, S-CMT-05 at 1,280 px); the other buttons that are in the menu at a narrow window have none. Repro: window 1280 px wide, Tab from the Open button: the focus reaches "More tools" and then the
      grid; Enter on "More tools" opens a menu no key reaches.

- [ ] **Loading a formula-heavy file into the editor is slow** (found in the S2b review; engine code, outside the reader, so not fixed there;
      candidate owner S20, the scale and worker work). `importFromXlsx` reads a file in 0.1 to 0.2 s in these shapes, then `setData`'s
      recalculation takes: 20,000 array formulas, each `<f t="array" ref="A{i}:Z{i+999}">` (a 276 KB zip), 110 s (5,000 took 5.8 s: quadratic;
      the time is in `getCell` and `collectDependencies`); 1,000,000 ordinary formulas (a 7 MB zip) 82 s and 2.1 GB of process memory; 1,000
      sheets each with one formula naming the next sheet's cell 33 s (400 took 4.6 s; `applyOperator` and `getSheetIdByName`). Until then a
      host should lower `maxTotalCells` and `maxSheets` and/or import in a worker (`documentation/import-loss.md`). Related, not a defect: a table of
      two million shared strings peaks at 2.8 GB of process memory in the reader (five million took 1.17 GB).

- [ ] **The UNVERIFIED argument positions of the implicit-intersection classes wait for a real-Excel check** (S8b; unowned: no plan entry covers it). On Bharat's decision of 2026-12-03 (option a) no `@` is added at these positions, as before S8b: `AGGREGATE` (arguments 2 and on), `CONCAT`, `TEXTJOIN`, `IFS`, `SWITCH`, `MAXIFS`, `MINIFS`, `SEQUENCE`, `UNIQUE`, `SORT`, `SORTBY` (every argument), `FILTER` (1st, 3rd), `XLOOKUP` (all but the 2nd), `XMATCH` (all but the 2nd), `TRANSPOSE` (LibreOffice says a value; reverted to the safe side in round 4, see `formulas.md`), `SPLIT`.
      Not yet run in Excel; the same check is to cover the add-in `{ RR }` functions that pass a bare range through (`EDATE`, `EOMONTH`, `WEEKNUM`, `YEARFRAC`, `MROUND`, `QUOTIENT`, `RANDBETWEEN`, `FACTDOUBLE`, `SQRTPI`, `ISEVEN`, `ISODD`, `EFFECT`, `NOMINAL`, `NETWORKDAYS`, `WORKDAY`, `XNPV`, `XIRR`, `FVSCHEDULE`) and the `IF`/`CHOOSE` derivation (the doubtful sourced groups; `TRANSPOSE` is in the list above). Fix: a follow-up PR adjusts `arg-classes.ts` (and its oracle rows) if Excel shows an `@` at any of them. Repro: `=TEXTJOIN(",",1,A1:A3)` in a legacy cell in Excel 365.
- [ ] **A legacy file formula of about 8,000 to 10,000 characters with a range the `@` rule intersects is not recalculated** (S8b; unowned: no later plan entry covers it). The formula parser takes at most 10,000 characters and the `@` the import adds counts; when the saved text fits but the text with its `@` does not (`=CONCATENATE(A:A,A:A,...)` with 2,040 operands, 8,172 characters), the import keeps the formula as saved (cachedOnly, SD4: the text and the saved value are written back, counted in `xlsx.formulas.cachedOnly`) because the engine would calculate it with array semantics where Excel intersects each operand. The value does not follow edits. Fix: raise the parser limit (or measure it without the `@`). Repro: 2,040 `A:A` operands in `CONCATENATE` in a file without the array mark, then change A1.
- [ ] **A call that returns a range is not intersected where a value is needed, in a legacy formula** (S8b; unowned: no later plan entry covers it). The S8b rule puts `@` before range operands and names; a call that returns a
      range (`INDEX(A1:A3,0)`, `OFFSET(A1,0,0,3,1)`, a name defined by one) is left as it is, so `=ROUND(INDEX(A1:A3,0),0)` in a file without the array mark gives the engine's `#VALUE!` where Excel is expected to take the cell of
      the range in the formula's row (the top-level `=INDEX(A1:A3,0)*2` too). For a formula that uses a name the import compares the result with the saved one and keeps the saved value where they differ (S8); a literal one has no such net.
      Repro: `F2 = ROUND(INDEX(A1:A3,0),0)` with A1:A3 = 1, 2, 3, saved 2, then change A1.
- [ ] **The engine does not lift a scalar function over a range in an array context** (S8b; unowned). `=SUMPRODUCT(LEN(A1:A3))` (an array parameter) gives 5 (the length of the range's text) where the plan's reading of Excel gives 3 (not run in Excel here), and a typed `=LEN(A1:A3)` is one value where Excel 365
      spills `1, 1, 1`: the functions of the catalog take a range as one value. S8b leaves array-context arguments as they are (nothing is intersected there), so the result is the engine's, as before. Repro: A1:A3 = 1, 2, 3, `=SUMPRODUCT(LEN(A1:A3))`.
- [ ] **A formula typed with array semantics inside a call is written as a legacy formula** (S8b; unowned). `=SUM(A1:A3*2)` typed in the editor sums the array (12) and does not spill, so the export writes it without `t="array"` and `cm`; Excel reads that file as a
      legacy formula and intersects the range (4 in a row of the data, `#VALUE!` outside), and a re-import now adds the `@` (`SUM(@A1:A3*2)`), so the value changes on the round trip. Before S8b the re-import kept 12 and Excel showed 4 on open (so this is not a loss and Excel's reading did not change: only the app's own round trip does, approved behaviour recorded in PR #278: the order says the export applies the bare-range rule at the top level only and writes no `_xlfn.SINGLE` for an `@` the import added). Fix (not in S8b): write a formula that has a
      range in a value context without `@` as a one-cell dynamic array (`t="array"` over its own cell with `cm`). Repro: type `=SUM(A1:A3*2)`, export, re-open.
- [ ] **Blank cells in spills that are not a plain reference** (S8b; unowned). Only a result that is a plain reference (`=A1:A3`, a name that is a range) shows blank as 0. `SORT(A1:A3)`, `UNIQUE(A1:A3)` and `FILTER(A1:A3,...)` still spill a blank source cell as blank,
      and `=A1:A3&""` gives empty text for it; what Excel shows for each of these was not established (S8b was asked to leave the functions alone). Repro: A1 = 1, A2 empty, A3 = 3, `=SORT(A1:A3)`.
- [ ] **Calculation settings are stored, not applied** (S7; unowned: no later plan entry covers it). `calcPr` is kept and written back (`WorkbookImpl.calcSettings`),
      but manual calculation, iterative calculation (`iterate`, `iterateCount`, `iterateDelta`), precision as displayed and R1C1 references are not applied: a
      circular reference always takes the circular value (0 by default: `circularReferenceMode`), as `settleCircularMarkers` does. Repro: a file with
      `<calcPr iterate="1" iterateCount="100"/>` and `A1: =A1+1` opens with A1 = 0, Excel shows 100 after a recalculation.
- [ ] **Built-in names other than the print area and titles are dropped** (S8; unowned: no later plan entry covers it). `_xlnm._FilterDatabase` (belongs to the auto-filter, which is not kept),
      `_xlnm.Criteria`, `.Extract`, `.Consolidate_Area`, `.Database` and `.Sheet_Title` are neither read into the model nor reported by the detector. Repro: `filters-sort.xlsx`.
- [ ] **Names with relative references are kept as text, not calculated** (S8; unowned: no later plan entry covers it). Excel reads the relative references of a name relative to the active cell
      (the cell a formula using the name is on). The editor has no such cell for a name, so it never makes them absolute: a definition with one (`Sheet1!A1`, `$A1`, `Sheet1!A:A`) is kept as
      text only, reported as `xlsx.definedNames` (`approximated`, counted separately), written back as the file had it, and a formula that uses it keeps its saved value. The print area and titles are the exception (read as absolute, not reported). Typing such a name in
      the name manager is refused. Repro: a file with `<definedName name="Rel">Data!A1</definedName>` (written on a sheet with `Data!A1` as the active cell) and `F3 = Rel+0` with the saved value 42:
      the editor shows 42 and does not update it, Excel shows the value of the cell that is placed relative to F3 as `Data!A1` was to the cell the name was written on. Implementing it means evaluating the name once per formula cell.
- [ ] **`INDIRECT` with a sheet-qualified name** (S8; unowned: no later plan entry covers it). `INDIRECT("Total")` reads a name that is a reference (the sheet's own name first, then the workbook's);
      `INDIRECT("Sheet2!Total")` (a name written with its scope) is `#REF!`, where Excel reads Sheet2's name. Repro: a name `Total` local to Sheet2 and `=INDIRECT("Sheet2!Total")` on Sheet1.
- [ ] **An error as an operand gives `#VALUE!`, so a name that refers to a deleted sheet in `=Name+1` does too** (found in the S8 round 1, not caused by it; unowned). `=#REF!+1` gives `#VALUE!`
      (the engine reads an error literal as text in arithmetic); Excel gives `#REF!`. `=Name` alone gives `#REF!`. Repro: delete the sheet a name refers to, then `=Name+1`.
- [ ] **A name that refers to a chart sheet is read as `#REF!`** (S8; unowned). A chart sheet is not in the model, so a definition that names it (`Chart1!$A$1`) refers to a sheet that is not
      there, is `#REF!` and is written back so (reported as `xlsx.definedNames`, approximated, like a name of a sheet the file does not have). Repro: a workbook with a chart sheet `Chart1` and `<definedName name="C">Chart1!$A$1</definedName>`.
- [ ] **Typed values are lost when keys come before the grid has its focus back after an Enter (worst on WebKit); the grid can also be left unable to take keys** (pre-existing on master, found in S8 round 5; owner: **S23, a proposed new plan entry
      "grid editing focus and keyboard input", not yet in the plan**: no existing entry covers the editor's keyboard path). `commitEdit` in `WorkbookCanvas.tsx` gives the canvas the focus back in a `requestAnimationFrame`;
      until it runs the focus is on `body` and typed keys are lost, and if it runs after the next edit has begun it moves the focus from the edit input to the canvas, which ignores keys while a cell is being edited: the grid then
      stays in that state (the edit input is mounted, the canvas has the focus, the selection no longer advances, every later key is dropped). Measured in CI on clean master (draft probe PRs, closed; 30 iterations per test, 10 tests
      per browser per variant = 300 iterations, two runs): the plain loop (type `1`, Enter, nothing else, no waits) loses 90.3% of the values on WebKit (271/300), 6.3% on Chromium (19/300) and 6.0% on Firefox (18/300). The same loop
      that waits for the canvas to have the focus after Enter loses 0/300 on each browser. S8's name manager only makes it visible with another sequence: type, Enter, Ctrl+F3, Escape, Escape, then wait for the dialog to be
      hidden and the canvas to have the focus (the original S-NAM-04) loses 54.3% on WebKit at the PR head (326/600, 0 on Chromium and Firefox) and 13.3% with the dialog's old Escape handling (40/300), because closing the dialog
      gives the canvas the focus itself, so the wait is satisfied before the commit's frame has run; the same loop with the dialog closed by its button (60 iterations) and the loop with a harmless key instead of Ctrl+F3 (600 iterations)
      lost 0. So the loss does not come from the dialog's Escape code. Fix: the frame callback must not take the focus when an edit has begun (or the typed key must be kept until the canvas has the focus), with the test being
      the plain loop above (30 times, a deterministic check on the model). Repro: that loop on WebKit. CI runs: 46641506692, 46645510171 (master), 46641521346, 46645529488, 46654731583, 46656832688 (PR head), 46641533041,
      46645543771 (old Escape handling), all in b32n/spindle.
- [ ] **The collab names reader scans every key of the room's `names` map** (S8; the same as the other Y maps, unowned). `readNames` caps what it returns at 20,000 names, but a peer that writes millions of valid keys makes every peer
      scan and sort all of them on each remote update; the other flat Y maps behave the same. Fix: bound the keys looked at before sorting (and refuse the room past a count), for all the maps together.
- [ ] **The name box is not an input** (S8; unowned: no later plan entry covers it). It shows a defined name for the selected block, but typing a name or a reference in it does not select
      the cells, and a name cannot be made from it (the name manager is the way). Repro: click the name box and type `Total`.
- [ ] **A cached-only formula that uses a name keeps its text when the name is renamed** (S8; unowned). Cached-only formulas keep no AST, so renaming `Base` in the name manager rewrites
      the formulas the engine evaluates and the names, but not the text of a formula kept as saved. Repro: open a workbook whose cell `=LET(x,Base,x)` is kept as saved, rename `Base`.
- [ ] **Data validation does not use names yet** (S8 gives the engine the names; S18 consumes them) and the import does not read it. Conditional formatting rules use names since S17 (a name in a rule's formula works as in a cell).
- [ ] **Right-to-left sheets are not mirrored** (S7; unowned). `rightToLeft` is stored and written back; the grid, its headers and its scrolling are left to right.
- [ ] **The cell editor's time picker shows and stores the wrong time** (found in the S7 review, not caused by it; unowned: no later plan entry covers it). `pickerValueOf(text, 'time')`
      reads the serial through `excelDateToJS`, which drops the fraction of the day, and then formats it with `toTimeString()` (local time) while the date and date-time pickers use UTC; and
      `pickerSerialOf(picked, 'time')` commits today's date and ignores the time that was picked. Repro: edit a cell holding `0.25` (6:00) with a time format: the picker shows `00:00` in UTC,
      `19:00` with `TZ=America/New_York` and `09:00` with `TZ=Asia/Tokyo`; picking 13:30 commits today's date serial with no time. Fix: the picker value is the fraction of the day (`HH:MM` from
      `(serial % 1) * 1440`, in no time zone) and the committed serial is the integer part of the edited value plus the picked fraction; test it in more than one `TZ`.
- [ ] **Undo snapshots are full-workbook** (found in the S7 review; unowned: no later plan entry covers it). `recordHistory()` copies the whole workbook for each of the 50 undo steps, so any
      recorded change costs a snapshot, `setSheetVisibility` (hide and unhide are undoable) included. Measured in the review: 100 hide/unhide operations on a 100,000-cell sheet filled the undo stack
      (heap about 20 MB to 228 MB, then flat) and produced about 50 long tasks. Bounded by the stack size, not a leak; zoom and tab colour changes do not record history. Fix: record
      per-change deltas (or share unchanged sheets between snapshots) instead of copies of the workbook.
- [ ] **Peer-written values the collab reader takes without validation** (found in the S7 review; not S7 fields, they exist on master; unowned: no later plan entry covers it). `serializeSheetYMap`
      (`collab/y-schema.ts`) reads `filters`, `mergedRegions`, `cells`, the row and column order-map indices and the `hiddenRows`/`hiddenCols` keys as the peer wrote them. The review found no hang:
      the merged-region render loop is clipped to the viewport (`canvas/renderer.ts`). Fix: validate each against its type and range on read, as counts, sizes and sort keys are now.
- [ ] **A formula that names a sheet by a name another peer's change makes stale points elsewhere** (S7; unowned: no later plan entry covers it). Sheet names are a pure function of the typed
      names and the sheet order (`normaliseSheetNames`; the Y.Doc holds only the typed names, a repair is never written back), and a local rename or delete that frees a name gives it to the sheet
      that was suffixed for it and rewrites the references to the suffixed name in the same pass (`='data (2)'!A1` becomes `=data!A1`, on every peer, as the rewritten text is what is shared). What is
      not rewritten: text that referenced the repaired sheet by the name it was typed with (`=Sheet2!A1` typed on the sheet that was repaired to `Sheet2 (2)`, by a peer that did not see the other
      sheet) points at the other sheet, and a reference to a deleted sheet that a suffixed sheet later takes the name of points at that sheet; a change that reaches a peer from the network never
      rewrites text (every peer resolves the same text against the same names, so values agree). Repro: two peers add `Data` and `data` offline, one types `=data!A1` on the later one.
- [ ] **The editor accepts sheet names the file format does not** (S7; decision for review). `renameSheet` and `addSheet` check uniqueness only: a name with `[ ] : * ? / \`, an apostrophe at either end,
      an empty or blank name, or more than 31 characters is kept as typed (the export makes the name fit and reports it through `onWarning`; the editor keeps the typed name). A colon in a name also splits a
      quoted reference into a 3D span (`'a:b'!A1` is the span `a` to `b`), so formulas cannot name such a sheet. Repro: rename a sheet `a:b`, then export: the file's sheet is `a_b`. Not added here: an editor-side
      validation (refuse or sanitise on rename and on a remote name) changes what a peer's name may be and is left to review.
- [ ] **A sheet's zoom is a document setting** (S7). It lives in the sheet's `meta` Y map, so a change reaches every collaborator (Excel stores it per user in the
      view). Repro: two clients on one room, one sets the zoom to 150%, the other's grid zooms too. Decision for now: it stays a document setting (the zoom button is
      its only entry point); a per-user zoom (awareness or local state) is the better long-term design.
- [ ] **Dates copied between workbooks with different date systems keep their serial** (S7; unowned: no later plan entry covers it). Excel pastes the date; the editor's
      clipboard text carries the raw serial (`cell.value.toString()`), and a paste from the system clipboard stores it as a number with no date format, so no date system
      can be applied to it. Within one workbook the internal clipboard keeps the format and the serial, which is right. Repro: copy a date cell (`2024-03-15`, serial 45366) of a
      1900 workbook, paste it into a 1904 workbook: it holds 45366, which that workbook shows as 2028-03-16 once the cell has a date format (1462 days later). Fix: write the
      date as text (or HTML with the number format) on copy and read it back through `parseDateString` and the workbook's system on paste, and carry the number format across
      workbooks (the format ids of the internal clipboard belong to the source workbook's pool).
- [ ] **A date in a negative serial and the oracle of the date range are unverified against Excel** (S7; unowned: no later plan entry covers it). `TEXT(-1,"yyyy-mm-dd")` and a
      date number format on a negative serial show `####` in both date systems; Excel may return `#VALUE!` from `TEXT` there (unconfirmed: there is no Excel on the box).
      The expectations of `date-range-oracle.test.ts` (the range of serials, `#NUM!` outside it, `TIME` and `TIMEVALUE`) come from Microsoft's documentation and were not measured
      in Excel; `EOMONTH(0,-1)` in the 1900 system (0) is not confirmed even from the documentation. Fix: measure these cases in Excel and correct the table and `TEXT`.

- [ ] **Alignment values the editor has no model for** (found in the S6 review; pre-existing and out of scope of S6; unowned: no later plan entry covers
      them, so they need a new follow-up entry). The reader silently drops valid `<alignment>` values: horizontal `fill`, `justify`, `centerContinuous`
      and `distributed`, vertical `justify` and `distributed`, and `textRotation="255"` (vertical text); there is no loss item for them, and they are not
      written back. Repro: a cell whose xf has `<alignment horizontal="justify" vertical="distributed"/>` opens with no `horizontalAlign` and
      `verticalAlign` (`read/cell-style.ts`, the `HORIZONTAL` and `VERTICAL` tables). Fix: model them (or the nearest of left/center/right) and report
      the rest as approximated.

- [x] **Textual reference shifting for cached-only formulas** (found in the S4 review; done in S4b). Inserting or deleting rows or columns now rewrites
      the references in a cached-only formula's text (`formula-parser/ref-shift.ts`, on the lenient tokenizer), by the same rule as a normal formula.
      Repro that failed: `B1 = _xlfn.LET(_xlpm.x,A1,_xlpm.x*2)`, insert a row above row 1: B2 now reads `A2`. The review of S4b also fixed the engine's
      own stable-id path: a range with a deleted boundary was `#REF!` whole (while an interior delete shrank it); both paths now share `shiftSpan`
      (Excel: the surviving rows/columns stay, `#REF!` only when all of the range is deleted), and sheet names are case-insensitive in references
      (`sheet2!A1` is `Sheet2`). Open items: the engine has no cell-move operation (copy/fill/paste rebases through the parser and drops the
      cached-only mark); two collaborators editing the structure at once: structure sync is last writer wins and the text follows the edit that
      survives; named ranges and data validation hold no sheet references in the engine today, so nothing there follows a delete (the formulas of conditional format rules are trees in stable ids and follow it, S17).
- [ ] **Kept content is neither edited nor, for most of it, drawn** (S15, S16). Pictures of a format a browser draws are drawn read only over the grid, and so are bar, column, line and single-series pie charts from their cached values (X11c); other charts, shapes, text boxes and controls are labelled placeholders that move with their cells (S16); pivot tables, slicers, sparklines, tables, form controls and the rest are listed in the `Preserved content` list only. Moving, resizing, inserting and deleting objects is build plan 3.5 (post-launch backlog). Repro: open `fixtures/xlsx/grid-objects.xlsx`.
- [ ] **An object that follows its cells (`twoCell`) of which every row or column was deleted stays where the file had it; one that keeps its size is at the first row and column after them** (S16; a decision of the supervisor's ruling of 2026-12-06 20:05, not a gap: nothing is lost without being told). What Excel does with an object whose rows are deleted is UNVERIFIED (D8, row 29 and 38 of `fixtures/xlsx/real-app-checks.md`). Told with `xlsx.package.keptAnchor`. Repro: `grid-objects.xlsx`, delete rows 9 to 12: the metafile placeholder stays at I9:K12, the cropped picture is at D9 at its size.
- [ ] **Anchors the reader cannot use are not modelled** (S16; unowned: no later plan entry covers it). The anchors in the `Choice` of an `mc:AlternateContent` at the top of a drawing are read (the `Fallback` only when no `Choice` holds an anchor, so it does not repeat one); an anchor that is not valid (a corner or an extent that is not a whole number in range, a one-cell anchor with no extent, a two-cell one with reversed corners), past `maxObjects`, in a drawing that is not UTF-8, or in a namespace other than the spreadsheet drawing's stays where the file had it and is counted in `xlsx.package.keptAnchor`; a picture among them is also told under `xlsx.images`.
- [ ] **SLIDES-PPTX-ZIPDATES: the pptx writer's `is deterministic` test flakes (owned by the slides stream, to be fixed in a small follow-up PR before launch, not in S16)** (found by the S16 review 7; the S16 PR touches no pptx file). Cause: `packages/io/src/pptx/writer.ts:336-337` gives only `zip.file` the date `{ date: ZIP_DATE }`, and JSZip stamps the implicit folder entries (`_rels/`, `ppt/`, `docProps/`, ...) with the wall clock, so two exports that straddle a 2-second DOS-time boundary differ. Repro: `packages/io/src/pptx/writer.test.ts` `is deterministic` under CPU hogs (1 failure in 60 runs; a loop of 1,200 exports over 3 concurrent processes mismatched 4 times, every mismatch in the dates of the folder entries). Fix hint: `createFolders: false` on `zip.file` (as the XLSX writer's `FILE` does, `packages/io/src/xlsx/write/package.ts:13`, where a test fakes the clock across a 2-second boundary: `package.test.ts`, so the XLSX writer does not have the weakness) or a folder date. Not in this PR.
- [ ] **A chart is drawn only for bar, column, line and single-series pie from its cached values; every other chart is a placeholder** (X11c; the full chart engine is build plan 3.4, post-launch backlog). Not drawn: scatter, area, doughnut, radar, stock, surface, bubble, 3-D, combined, stacked and percent-stacked charts, a pie of several series, a log or reversed value axis, a chart with no cached values, one over 64 series, 2,000 points or 2 MiB of part, or beyond the 64 distinct chart parts and 8 MiB one workbook reads (told with `xlsx.charts.overBudget`). Repro: `fixtures/xlsx/grid-charts.xlsx` (scatter, stacked, no cache: placeholders with their reasons in the alt text).
- [ ] **A drawn chart is the editor's reading of the cache, not Excel's** (X11c; unowned: no later plan entry covers it). Number formats of the axis (`c:formatCode`) are not applied and a date category cache shows the serial numbers; per-point colours (`c:dPt`), data labels, secondary axes, axis titles, gridline and theme styles, the legend position and the plot-area layout of the file are not read; the renderer lays out its own title, ticks and legend. The values are the file's cache, never the cells' (stated "as saved" in the image's name). Repro: `grid-charts.xlsx`, the first chart (cells say 120, the chart 12). Not compared with Excel (D8: `/workspace/spindle-runs/s11c-d8/`).
- [ ] **A chart over the paint budget is a placeholder** (X11c; unowned: no later plan entry covers it): the S16 weights are the ones the chart is charged by, not recalibrated for charts; a sheet draws a pie of at most 12 slices (more is told under `xlsx.charts.overBudget`, the cap). The chart SVG is geometry only and measured by S-FIO-38 in CI: every one of five cold first paints per admitted family is asserted under 250 ms on Chromium, Firefox and WebKit (the WebKit median target of 166 ms is calibration, not asserted). A pie of more than 12 slices (`MAX_PIE_SLICES`) is not drawn because the 24-slice pie's first WebKit cold paint once exceeded the 250 ms bound on a CI run; the cap makes the admitted pie the 12-slice one, whose first cold paint varies by runner and can come within tens of milliseconds of the bound on a slow run. The CI runs of this change and their figures are in the pull request description. Admitting more categories than the budget does (a chart of 100 categories and 4 series is over) needs a measured case. Told with `xlsx.charts.overBudget`. Repro: `grid-charts.xlsx`, the eighth chart.
- [ ] **A picture's `svgBlip` is not drawn: the PNG fallback is** (S16; unowned: no later plan entry covers it). Only a picture whose own `blip` is an SVG is drawn as an SVG.
- [ ] **A group is one placeholder, and a drawing in a form other than UTF-8 is not modelled** (S16; unowned: no later plan entry covers it). The members of a group are not drawn or labelled; the anchors of a UTF-16 drawing stay where the file had them.
- [ ] **Sheet background pictures, pictures in cells, EMF, WMF and TIFF pictures are not drawn** (S16; unowned: no later plan entry covers it). Kept, and `xlsx.images` says so; EMF and WMF are shown as a placeholder.
- [ ] **At most 200 objects in view are drawn, and the overlay covers the active-cell ring** (S16; unowned: no later plan entry covers it). The count past 200 is told in a status line that is not a live region. Frozen rows and columns are clipped per pane (the corner, the frozen rows, the frozen columns, the cells that scroll: each its own box); an object over the active cell hides its ring, which the canvas draws below the overlay (the cell is still selected and the formula bar shows it); a box over 30,000,000 px is drawn at that size; a picture in several panes names its data URL in each element (the page holds one copy). Repro: `grid-objects.xlsx`, select a cell under the picture.
- [ ] **The object overlay is not drawn in the canvas, so a screenshot of the canvas alone has none** (S16; unowned: no later plan entry covers it).
- [ ] **A range of kept content of which all rows or columns are deleted stays where the file had it** (S15 owns it. A range with a deleted corner is shrunk as Excel shrinks a range, at deletion time: a deleted top or left corner becomes the line that takes its place, a deleted bottom or right corner the line before the deleted ones, written with the delete in a room; a range of which nothing stays is kept where the file had it and told, `xlsx.package.keptAnchor`, shared by the order maps. The shrink is the editor's reading of Excel's rule, not Excel-verified, D8). Repro: open `fixtures/xlsx/sparklines.xlsx`, delete columns B to E, download: the data stays at B2:E2 and the save tells it; delete only column B: the data is B2:D2.
- [ ] **Two edits at the same row or column index at once can lose a line, with its cells and the kept ranges on it** (pre-existing on master and not S15's; unowned: no plan entry in this repository covers it, the coordinator is asked to confirm). A sheet's order maps are one value rewritten whole by the peer that edits them, so an insert and a delete at the same index by two peers at once leave a grid that is the same on every peer and made of one of the changes in part, whatever the editors meant. Repro (found in the S15 review, round 4, by racing two peers): open `fixtures/xlsx/sparklines.xlsx` on both; one peer inserts a column and the other deletes a column at the same index at once, in both release orders, with random ids: in some runs all six sparklines are not written, in others the data range becomes `C2:F2` or `B2:D2`, and in some a column of CELL values vanishes (row 2 read `North,20,_,30`). Kept content on it is told, never lost silently (`xlsx.package.keptAnchor`: "no longer in the sheet" when nobody deleted the line, "deleted" when someone did), the cells are not. Fix: merge the order maps per key instead of rewriting them whole (the area of the sheet structure in a room); S15 does not widen to it.
- [ ] **A table is left out of the saved file when its header cells changed** (S15; table editing is plan S19, not yet merged). Excel repairs a file whose table header does not hold the column names, so the table definition is written only while the header cells match; the save says `xlsx.tables: the table "X" of the sheet "S" was not written`. Repro: open `tables.xlsx`, type in B1, download.
- [ ] **Pivot tables, slicers, sparklines and the formulas of a table go stale** (S15 owns the ranges, which follow the rows and columns; the refresh and the formulas have no plan entry, so they are unowned; the ranges of a pivot table, a table and a sparkline do follow the rows and columns now). The cache and the cells are the file's saved values; editing the source data changes neither, and the pivot table does not refresh in the editor. Repro: open `fixtures/xlsx/pivots-slicers.xlsx`, edit a source cell: the pivot values stay.
- [ ] **Deleting a corner row or column of an ignored-error range takes the range, and deleting the row a page break is above takes the break** (S15, the editor's merged-region model; Excel shrinks the range). It is told now: `xlsx.package.keptAnchor` on export and in the indicator. Repro: open `fixtures/xlsx/print-setup.xlsx` (page breaks), delete the row the row break is above, download.
- [ ] **ActiveX controls, macros and data connections are never kept** (S15, SD11; a decision, not a gap). Reported as `xlsx.objects.activeX`, `xlsx.macros` and `xlsx.workbook.externalData` (`lost`), and what depends on them (a table with a query table, a pivot cache that needs a connection) is not kept either (`xlsx.package.invalidParts`, "never kept").
- [ ] **A sheet with notes cannot keep its form controls and embedded objects** (S15; unowned: no later plan entry covers it). The editor writes the notes' legacy drawing itself, which is the one the controls' shapes are in, so they are left out and reported (`xlsx.package.invalidParts`, reason "in the way of the notes"); adding a note to a sheet that keeps controls says the same on the save. Repro: a sheet with a note and a `controls` element (see `edge-opaque-hostile` for the kinds of failure).
- [ ] **A file opened into a shared workbook replaces it for everyone, with no undo** (S15, the owner's ruling that kept content reaches peers; resolves the S9 note that a file open did not reach the room). The import dialog says so before (`xlsx.package.roomReplaced`, `lost`, also for a .csv) and the report after; the undo stack of every peer is cleared (the opener's, as `setData` always did, and each peer's when it sees the replacement) and the replacement is not an undo step, so the old content of the room cannot be brought back by undo; two simultaneous opens leave exactly one file (the generation key), the other and concurrent edits are replaced (a Y undo of a replacement that deletes every sheet of the room and the parts outside the undo scope is not safe to promise). A product decision for later, if wanted: a confirmation that names how many collaborators are in the room, or a history of the room's documents. The parts of the old content leave the room (the content of a replacement is written under a new generation and the old roots are emptied, so the room never holds more than the caps).
- [ ] **A sheet's `sheetId` is kept only when the workbook keeps content that names sheets by it** (S15; unowned: no later plan entry covers it). A kept slicer cache (`tabId`) and kept custom workbook views (`activeSheetId`) name sheets by the id the file gave; a sheet whose id is not its place (1 to n) remembers it (`SheetOpaqueData.sheetId`) and the writer gives it back when every sheet can have the id it asks for (ids that repeat fall back to the places, silently). A workbook that keeps nothing is saved with the sheets numbered 1 to n, as before. Not opened in Excel.
- [ ] **Kept content has not been opened in Excel** (S15; deferred real-app check D8). The files to open are listed in `fixtures/xlsx/real-app-checks.md` (the S15 section): a repair prompt is the failure to look for, in particular for an x14 validation kept without its base rule (not imported until S18; since S17 an x14 conditional format is kept beside its main rule, which is imported and applied), a form control whose legacy drawing was renamed, and a table or pivot table after an edit.

- [ ] **TIGHTEN-OPACITY-GROUPS: the SVG family of opacity groups is the next to tighten** (S16 follow-up; owned by this item). Its cold first paint on WebKit in CI has been observed close to the hard bound (250 ms) while the median stays under the 166 ms calibration target. Tighten if a run reaches it: admit fewer layers (`SVG_WEIGHTS.layer` in `packages/shared/src/svg-allowlist.ts`) from the E2E log of that run, with the family's S-FIO-36 box unchanged.
- [ ] **The Excel 2010 form of a data bar or icon set is kept, not drawn** (S17; unowned: no later plan entry covers it). Negative bars, the axis, the gradient or solid choice, the border and custom icons live in the `x14:conditionalFormatting` of the sheet's `extLst`: it is kept byte for byte and saved back, linked to the main rule by its GUID, and told as `xlsx.cf.dataBarExt` / `xlsx.cf.iconSetExt` (`approximated`). The editor draws the main (Excel 2007) rule only: a negative value is drawn as a short bar from the left, with no axis. Repro: `fixtures/xlsx/cf-x14.xlsx`, or the last column of the `Bars` sheet of `cf-rules.xlsx`.
- [ ] **A conditional format whose formula the engine cannot calculate is kept, not applied** (S17; unowned: no later plan entry covers it). A function the editor does not have, a reference to another workbook or a text that does not parse leaves the rule's text as written (`xlsx.conditionalFormatting`, `kept`); it formats no cell. Repro: `fixtures/xlsx/cf-kept.xlsx`, column E.
- [ ] **The `percent` attribute of an icon set is kept, not interpreted** (S17; unowned: no later plan entry covers it). `percent="0"` is stored and written back; the editor reads the type of each threshold (`percent` as the type of a threshold is a percent of the range) and nothing else of the attribute. Repro: `cf-rules.xlsx`, the `Icons` sheet, the `5Quarters` column.
- [ ] **What a conditional format does is the editor's reading, not checked in Excel** (S17; deferred real-app check D8, rows 41 to 47 of `fixtures/xlsx/real-app-checks.md`). Decided without evidence from Excel (`documentation/sheets/conditional-formatting.md`): which rule wins a property two true rules both set, `stopIfTrue`, the rounding of a percent top 10, the sample standard deviation of "above average", text rules without wildcards, weeks beginning on Sunday, a negative data bar, the look of each of the 17 icon sets, a rule's range staying on its rows when the cells under it are sorted, and the formula written for a text rule and a time period rule. A repair prompt is the failure to look for, in particular for a pivot block, a rule that keeps an unknown extension and a block of 1,000 ranges.
- [ ] **The limits of where a range goes when its rows or columns are deleted are the heirs' (S15, S16, inherited by S17)** (unowned: no later plan entry covers it). A conditional format range, like a kept range or an object, is the ids of its corner rows and columns; when a corner's line is deleted it goes to the first line after it (or before it) that stays, from the heirs the deleting peer records: eight lines at most (`MAX_HEIR_LINES`), 4,096 corners a sheet (`MAX_HEIR_ENTRIES`); several deletes at the same moment by different peers are exact only up to those eight lines, and a delete that would add more corners leaves the rule wholly deleted (not applied, not written; an undo brings it back). Repro: in a room, two peers delete two different blocks of ten rows that each end at the first row of a rule's range, at the same moment; the corner goes to a line the other peer also deleted.
- [ ] **A conditional format is evaluated for the cells in view, within a budget** (S17; unowned: no later plan entry covers it). A frame gives conditional formatting to at most 30,000 cells and spends at most 20 ms on it (one call of the engine, or the sort of a finished walk of up to 250,000 numbers, cannot be interrupted, so a frame can overrun by one of them); the statistics of a rule (top 10, average, repeats, the ends of a scale, a bar or an icon set) are walked in steps charged to the frame, so a rule over a big range appears after some frames (about twenty for 200,000 cells) and an edit inside its ranges makes it disappear and come back the same way; a rule over more than 250,000 stored cells is not applied; a formula that would cost more than about a thousand cells of a range for each cell it formats (`SUM(B:B)`, `COUNTIF($A:$A,A1)` on a sheet of thousands of cells) is not applied (`status.tooExpensive`; the estimate knows the used extent of the sheet and the size of what `SEQUENCE`, `UNIQUE`, `REPT` and a few more make, and a run measured over a frame blocks its rule, but a size read from a cell or a function it has no weight for costs one slow run first). The statistics read the stored cells only: a value that a spill shows (`=SEQUENCE(5)`) is not in them, so a top 10 rule over a spill counts the formula cell alone, and a cell-style edit inside the ranges walks them again. A painter that is held across an undo reads the sheet it was made for (the grid asks for a new one when the sheet is replaced). The cells left out in a frame are painted plain and then again on the next one; the counters are on the painter's `status`. Nothing is lost from the file. Repro: a sheet of 300,000 numbers under one `top10` rule; a rule `=SUM(B:B)>0` over a sheet with 5,000 filled cells; a `top10` rule over `A1:A5` with `A1` `=SEQUENCE(5)`.
- [ ] **Two peers deleting lines that the same conditional format rule's formula names at the same moment may leave the formula reading another line** (S17; unowned: no later plan entry covers it). A rule is one key of the room: a delete rewrites the ids inside its formulas (a range that shrinks, a relative reference that moves to the line that takes its place) and writes the rule again, and when two peers do that to the same rule at once each rewrites the rule it had, so the last write of the key wins and the formula keeps one peer's retarget and not the other's (a range may not shrink for the second delete; a reference may stay on a line the other peer deleted and read `#REF!`, and the order the writes arrive in decides which). Every peer converges to the same rule; the text it holds is order dependent. Repro: in a room, a rule `$B5>6` over `A5:A10`; peer A deletes row 5 and peer B deletes row 6 at the same moment (both held back, then released in either order): the reference ends on a line that exists or on a deleted one depending on the order. Not redesigned (the S15 heirs serve ranges, not formulas).
- [ ] **A rule's formulas change meaning when the line of its anchor is deleted** (S17; unowned: no later plan entry covers it). The anchor is the cell the formulas are relative to, held as the ids of its row and column; when one of those lines is deleted the anchor is the line after it, and a relative reference to the deleted line moves the same way, so the offset between them is kept only for what is on the line that took its place (a rule `B1>0` over `A1:A5` and `D1:D5` whose column A is deleted compares the cell with itself). Excel keeps the formulas of a rule relative to the first cell of its range (UNVERIFIED), which a model of ids cannot hold. Repro: delete column A under the rule above.

## Feature parity

Gaps against Excel / Google Sheets in the non-formula feature set.

### Fully absent (no engine, no UI)

- [ ] **Data validation** — dropdown lists, input restrictions
- [ ] **Named ranges** — and their use in formulas
- [ ] **Charts** — bar / line / pie, etc.
- [ ] **Pivot tables**
- [ ] **Sparklines**
- [ ] **Cell & sheet protection** — locked cells, protected ranges
- [ ] **Row / column grouping & outline**
- [ ] **Paste special** — values-only, formats-only, transpose (the copy/paste
      path is plain TSV only; `TRANSPOSE` exists as a function, not a paste mode)
- [ ] **XLSX fidelity gaps** — XLSX import/export shipped in 0.4.0 (implementation now lives in
      `@b32nio/spindle-io`, where fidelity work lands)
      (`exportToXlsx` / `importFromXlsx`, plus Open/Download in the toolbar), but
      charts and data validation are not carried over (charts are drawn read only from their cached values since X11c, conditional formatting is carried since S17). A corpus of test workbooks
      with a construct manifest (`fixtures/xlsx/`) now defines what "carried over" has to cover, and the full
      loss report (`inspectXlsx(bytes, { detail: 'full' })`, ids in `documentation/import-loss.md`) lists what each
      file holds that is still not carried over (print setup, theme colours, array formulas...; tab colour, zoom, hidden sheets, the date system and calculation settings are carried since S7).
      An unsafe file (encrypted, legacy `.xls`, a zip bomb, over the size limits) is refused with a named `ImportError`
      (`documentation/import-loss.md`, "Files that cannot be opened at all"); the DOCX reader does not use these limits yet.
- [ ] **Print / page setup** for sheets (PDF output)

### Engine ready, UI missing

- [ ] **Conditional formatting manager** (S17; post-launch backlog, no manager UI at launch). Rules from an opened file are applied to the grid, shared in a room and written back to XLSX, but a user cannot
      add, edit, reorder or delete one: no toolbar control, no dialog, no copy of a format with its rules. Repro: open `fixtures/xlsx/cf-rules.xlsx`; the cells are formatted and nothing in the UI lists the rules.
- [ ] **Multi-column sort UI** — the engine accepts a `SortOrder[]` and has the
      multi-column toggle-cycle logic, but the React layer only ever builds a
      single-key sort (`WorkbookCanvas.tsx`); the multi-column path is never
      exposed.

## Already shipped

Real-time collaboration, comments and comment threads, freeze panes,
single-column sort, per-column filters, cell styles (fonts, colors, borders,
alignment, wrap, rotation), number formats, hyperlinks, date-entry
auto-detection, hide/show and insert/delete rows and columns, merged cells,
multiple sheets, undo/redo, find & replace, autofill (numbers, dates,
month/weekday name lists and text patterns), **CSV and XLSX import/export** (with Open/Download in the toolbar), the
229-function formula engine with dynamic arrays, and formula autocomplete with
parameter help.
