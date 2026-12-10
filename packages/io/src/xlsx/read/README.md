# Own XLSX package reader (S2a foundation, S2b sheet reader)

Internal API (not exported from the package entry points). `importXlsx` (`../reader.ts`) is built from it (the `exceljs` reader it replaced was removed in S14; what it read is the frozen oracle in `../oracle/`). Built on `jszip` + `fast-xml-parser` through the X4 modules (`common/safe-zip`, `common/safe-xml`,
`common/import-error`), so every import limit is enforced before any part is read.

```ts
const pkg = await XlsxPackage.open(bytes, { limits });  // throws only ImportError (not-a-package, encrypted, size-limit, corrupt, legacy-binary)
const parts = await readWorkbookParts(pkg);   // { workbook, theme, styles, sharedStrings, colors, warnings }
// toImportExtras(parts): the same, as SpreadsheetImportResult's optional workbook/styles/sharedStrings/theme
const sheet = readSheet(await pkg.text(ref.part), ref, { styles, sharedStrings, colors, date1904, warn });  // one worksheet part
```

| Module | Reads | Notes |
|---|---|---|
| `package.ts` | zip, `[Content_Types].xml`, parts | case-insensitive part lookup; BOM and UTF-16 parts; a part that is absent or not well-formed is `undefined` plus a warning, never a throw |
| `content-types.ts` | defaults and overrides | read as events (the entries kept are the memory, at most `maxPartElements`); override first, then extension default |
| `limit-loss.ts` | what the limits cut | counts each cut by kind and makes the loss items (`xlsx.package.sizeLimit`) that the result carries as `limitLoss` |
| `tree.ts` | any workbook-level part | an element tree built from `sax.ts` events under an element budget (`maxPartElements`): a part over it is not read, so memory is bounded by the budget and not by the part |
| `relationships.ts` | `.rels` | read as events, the first `maxPartElements` entries read per part and `maxRelationships` over the package, and only the kinds the reader uses kept (sheets, shared strings, styles, theme, persons, hyperlinks, comments, VML and threaded comments, drawings, and what a `<sheet r:id>` names); absolute (`/xl/...`, openpyxl), relative, `./`, `..`, backslash and percent-encoded targets; external targets kept as written; type matched by last segment, case-insensitively (LibreOffice writes `officedocument`); strict-namespace types; a fragment (`#a`) is dropped from an internal target, and a target with a URI scheme (`file:`) is kept as written and counts as external |
| `workbook.ts` | `workbook.xml` | workbook part found via relationships, else content types, else `xl/workbook.xml`, read once (a tree of everything but `definedNames`, which are read as events and capped at `maxPartElements` with one warning); `sheets` (state, kind, part, relationships, comment parts), `definedNames`, `calcPr`, `workbookPr/date1904`, `bookViews`; shared parts located by relationship, content type or conventional name |
| `shared-strings.ts` | `sharedStrings.xml` | rich runs kept with their fonts, phonetic text left out, `_xHHHH_` escapes decoded; read as events, never as a tree (a run is a small tree of its own, at most 256 elements): `forEachSharedString` pushes items instead of building a list, at most `maxTotalCells` items and `maxPartElements` runs |
| `styles.ts` | `styles.xml` | number formats, fonts, fills (pattern and gradient), borders with colours, `cellStyleXfs`, `cellXfs`, named styles, `dxfs`, custom `indexedColors`; tables keep file order so ids index straight in |
| `theme.ts`, `colors.ts` | theme part, colours | theme (Excel's index order), theme slots as `srgbClr`, `sysClr`, `prstClr`, `scrgbClr` or `hslClr` resolve (anything else warns and takes the Office default), indexed (workbook palette, per index falling back to the default; 64/65 system) and tint (HLS) resolved to `#rrggbb`; the file's own attributes are kept next to `resolved` |
| `font.ts` | `<font>` and run `<rPr>` | only what is written is set |
| `sheet.ts` | one worksheet part | one forward pass (`sax.ts`): `sheetData` cell by cell, the small elements around it (`sheetPr`, `dimension`, `sheetViews`, `sheetFormatPr`, `mergeCells`, `hyperlinks`) cut out by offset and read as little trees, `extLst` kept raw; `<col>` elements are read as events (at most 16,384) and applied by a last-writer sweep. Values by cell type, shared formulas expanded (`shared-formula.ts` moves the relative references), array formulas kept with their range, 1904 dates moved to 1900 serials, cells a merge covers dropped, links applied to the cells they name (both by one sweep over the cells in row order, `cell-ranges.ts`). A damaged part gives what precedes the damage (`details.wellFormed = false`) |
| `conditional-format.ts` | `conditionalFormatting` blocks of a worksheet | the blocks and their `cfRule`s as events beside `sheetData` (S17): `sqref` through the range parser (found by hand, at most 1,024 ranges a block), each rule built as a small tree of at most 64 elements from the events of its own element and read by `parseCfRule` (also used by the loss detector) against the schema of ECMA-376 (the allow-list is `../cf-values.ts`, pinned to `schema/attributes.json`): the 18 `type`s become 12 kinds, a rule that is not valid for its type or has an unknown type is `opaque` (kept as written, not applied), a modelled rule with more than the model holds also keeps its `raw` element (standalone, namespaces copied in); the link to an Excel 2010 twin (`x14:id`) is `extId`; the x14 form in the sheet's `extLst` is not read. The `dxfId` is resolved to the editor's flat format by `cell-style.ts` (`dxfFormat`, once per index). `maxCfRules`, `maxCfRanges` (a block counts once) and `maxCfRawChars` (a rule keeps at most 16 KiB) over the package, every cut a loss item (`cfRules`, `cfRanges`, `cfRaw`) |
| `data-validation.ts` | `dataValidations` of a worksheet | the `dataValidation` rules as events beside `sheetData` (S18): `sqref` through the range parser of the conditional formats, every attribute against the lists of `dv-values.ts` (pinned to the schema), at most two formulas each, rules and ranges from the package's budgets (`maxDvRules`, `maxDvRanges`); the Excel 2010 form stays in the kept extension list |
| `comments.ts` | `comments*.xml`, `threadedComments/*.xml`, `persons` | notes and threaded comments as events into `SpreadsheetSheet.threads` (S9): the note's cell is its `ref` (the VML is not read), text plain and cut at 32,767, replies by `parentId` with loops and missing parents as threads of their own (Map lookups, linear), the `tc={id}` placeholder notes left out; `maxComments` and `maxCommentChars` over the package, each part read once, every cut a loss item (`comments`, `commentText`) |
| `sax.ts` | XML text | forward-only events (start, end, text), local names, null-prototype attribute objects, entities never expanded, depth cap, at most 1,024 attributes an element (more is damage); never throws |
| `cell-style.ts` | a `cellXfs` entry | the editor's flat cell style and number format with colours resolved, computed once per format index |
| `cell-ref.ts`, `shared-formula.ts` | A1 references | parse and format; move a formula's relative references (quoted text, sheet names, calls, structured references and error literals are left alone) |

Output types are plain JSON-like data in `@b32nio/spindle-shared/export/xlsx` (`package-types.ts`), reached additively through the
optional `workbook` and `styles` fields of `SpreadsheetImportResult` (populated by `importXlsx`) and to the sheet fields (`details`, `styleIndex`, `sharedString`, `formulaInfo`).

Hostile names: anything keyed by file text (attribute names, shared formula ids, sheet names, relationship ids) is looked up in a
`Map`/`Set`, a null-prototype object or an array by number; tests use `__proto__`, `constructor` and `toString`.

**Streaming-ready (S20):** every part reader is a pure function from a parsed part to structured-cloneable data, with no DOM and
no shared state; the package class holds nothing but the zip and small relationship lists. Workbook-level parts are events
(shared strings, relationships, content types) or an element tree under an element budget (`tree.ts`). `sheetData` is read by `readSheet` as a forward-only event stream (no tree) from `pkg.text()`; the part's text is
held as one string, so memory is at least the size of the part (a chunked feed for a worker is what S20 adds).

Limits on what a file can make the reader do (`ImportLimits`, tunable through the `limits` option of the io entry `importXlsx` and
`importFromXlsx`; the deprecated `importXlsx(bytes)` wrapper of `@b32nio/spindle-shared/export/xlsx` does not forward options):
a formula over 8192 characters (Excel's own limit) is dropped; the cells of a shared formula past a per-sheet budget
(`maxSheetFormulaChars`, 32 Mi) or the package's (`maxFormulaChars`, 64 Mi, shared by all sheets) keep their value and lose the
formula, with one warning per sheet. A formula costs its length plus 16 (its string's own weight), and an expanded formula is
one flat string, so the count is what the memory is. At most `maxTotalCells` (5,000,000) cells are kept over all sheets and
`maxSheets` (1,000) worksheets read, each with one warning when passed (a later sheet that has cells to cut is not kept, an empty one is; every cut is also a loss item, `limit-loss.ts`); `maxScannedElements` (16,777,216) cell, row and column elements scanned over all sheets, kept or not; `maxRelationships` (1,048,576) relationship entries read over the package; `maxColumns` (1,048,576) column settings (ranges read, and the columns they set up to a sheet's last cell) and `maxExtensionChars` (64 Mi) of raw `extLst` text over all sheets; the workbook's `<sheet>` entries read are capped at four
times `maxSheets`; a part is read once (a second `<sheet>` naming it is skipped). `<col>`, `<mergeCell>` and `<hyperlink>` are read
as events, never as a tree: at most 16,384 `<col>` per sheet, 1,048,576 merges and 65,530 hyperlinks per sheet, and `maxRanges`
(1,048,576) merges and hyperlinks over the package; `maxRows` (2,097,152) rows with settings over the package; `maxCfRules` (100,000) conditional format rules, `maxCfRanges` (1,000,000) conditional format ranges (a block keeps 1,024 at most, and counts once however many rules it has) and `maxDvRules` (100,000) data validation rules and `maxDvRanges` (1,000,000) data validation ranges over the package (a rule keeps 1,024 at most; each rule is also a scanned element), `maxCfRawChars` (8 Mi characters) of rules kept as written over the package (one rule keeps 16 KiB at most; each rule is also a scanned element); a rule past the first budget is not built at all; `maxPartElements`
(1,000,000) elements per workbook-level part (a tree part over it is skipped with a warning, a list part keeps its first entries; about
420 bytes per element); a sheet name is cut at 255 characters, and a warning quotes the file's own text at 64 (`capped.ts`, `abbreviate`). `sheetPr`, `dimension`, `sheetViews` and `sheetFormatPr` are read as trees only
up to 64 KiB each, and `extLst` is kept raw up to 8 MiB; every string the result keeps is a copy of its own (`capped.ts`, `flat`), so a 13-character `dimension` does not keep a 100 MB sheet part alive; a number format code over 255 characters is kept as written and never scanned; past a limit the item is left out with a warning. Warnings about single
items are given for the first 20 of a kind (`capped.ts`) and then counted. A number text over 64 characters is not a number;
sheet names are made unique with a counter per name. A cell or row without a usable address follows the previous one silently;
only a position past the sheet's last row or column is clamped, with a warning. Merges and hyperlinks are applied by one sweep
(`cell-ranges.ts`), near-linear in cells plus ranges.

Number format codes (`cell-style.ts`): the editor gets the code a file defines with the backslash dropped only before a character
Excel shows without quotes (`$ - + ( ) : / ! ^ & ' ~ { } < > =` and a space) and where that is no syntax: `/` stays escaped in a section
with a digit placeholder (`0\/0` is the text, `0/0` a fraction) and in `AM\/PM` and `A\/P`, `+` and `-` stay after an `E` (`0.00E\+00`); an escape before a letter, digit or one of
`" \ . , @ * _ % # ?` stays, as it is what keeps the character a literal, and a quoted run is never touched. `isDateFormat` reads the
code as written, in either case (`DD`, `YYYY`; escapes, quoted runs, `[...]` groups and the `_x` and `*x` pairs are not tokens), once per format.

Hostile input, audited in S2b (every `indexOf`, `slice`, regular expression and loop of this directory; each construct that scans is
timed by a test on a shape of hundreds of thousands to a million items, in `sax.test.ts`, `hostile-parts.test.ts`, `reader-hostile.test.ts`
and the tests of `values.ts`, `cell-style.ts`, `cell-ref.ts` and `workbook.ts`): in `sax.ts` the `<?...?>`, `<!--`, CDATA and `<!...>` branches (each either consumes what it
finds or ends the scan, and the `[` of a declaration is looked for only before its own `>`), unterminated forms of each, a million
attributes, attribute values of millions of characters or entities, entities in text, nesting, stray end tags and whitespace;
in `sheet.ts` the merge, hyperlink, view, extension and warning counts above; in `workbook.ts` the relationship lookup by id and the
comment-part lookup per part; in `cell-style.ts` the number format scan and the table lookup by id; in `shared-formula.ts`,
`values.ts`, `cell-ref.ts`, `relationships.ts` and `content-types.ts` the regular expressions (anchored, bounded or linear). The
workbook-level parts are bounded by element counts, not by their size: the trees of `tree.ts` (styles, theme, `workbook.xml` but its
`definedNames`) cost some tens of times the size of the part in memory and are refused over `maxPartElements`; shared strings,
relationships, content types and defined names are read as events and keep at most the entries the limits allow.

Bounds of the reader, not of the editor: every hostile shape tested here is read in seconds and within the memory the limits give (a table of two
million shared strings peaked at 2.8 GB of process memory, five million took 1.17 GB). Loading a result with very many formulas into the editor's
model (`importFromXlsx` in sheets-core: the recalculation that `setData` runs, engine code this directory does not own) can take far longer:
20,000 array formulas over blocks took 110 s, 1,000,000 formulas 82 s and 2.1 GB, 1,000 chained sheets 33 s, with the reader at 0.1 to 0.2 s of each.
A host should lower `maxTotalCells` (and `maxSheets`) and/or run the import in a worker; a faster load is a follow-up in
`documentation/sheets/TODO.md` (S20 is the candidate owner).

Tests: one file per module (malformed and producer-variety cases, an oracle table for tints), plus `index.test.ts`, which runs the
whole corpus (`fixtures/xlsx`: openpyxl, xlsxwriter, LibreOffice, hand-authored and edge files). `../reader-differential.test.ts` holds the own
reader against what the `exceljs` reader read (the frozen oracle, `../oracle/README.md`) over the corpus and the files the e2e specs open, and names every difference; over generated workbooks it holds the reader to the model the package writer wrote.
