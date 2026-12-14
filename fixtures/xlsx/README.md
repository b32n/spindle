# XLSX fidelity corpus

A set of `.xlsx` / `.xlsm` / `.xls` files that exercise what real workbooks contain, plus a manifest
that says exactly which constructs each file holds, plus the goldens that record what the importer does with
each file today (what it keeps, loses, throws on or gets wrong). The goldens describe **current behaviour, not
correctness**: a file that makes the importer throw has a golden saying so, and a later change that fixes it shows
up as a golden diff to review.

## What is here

- **Hand-authored constructs** (about thirty files): cell types, dates (1900 and 1904), styles, theme
  colours, sixty number formats, formulas (modern, syntax probe, references), layout, sheet
  properties, names, conditional formatting (classic and x14; `cf-rules` has every kind the editor applies, `cf-kept` what it keeps as written or cannot keep, `cf-hostile` awkward but valid shapes: S17), validation, comments (notes and threads),
  links, images, charts, tables, filters, a pivot table with a slicer, sparklines, protection, print
  setup, rich text and an inert `.xlsm`.
- **Probe workbooks** from the fidelity plan: 159 common formulas, 33 number-format codes x 3 values and
  23 formula-syntax forms (cached values in the syntax probe are what Excel computes).
- **Producer variety**: openpyxl (three single-feature files that made the previous reader (a third-party library) throw; the own reader imports them), xlsxwriter and
  LibreOffice headless. The tool and version are recorded in `source` in the manifest. The libraries are
  authoring tools only: they are not dependencies and are not installed in CI.
- **Edge files**: truncated zip, no workbook part, broken relationships, XML entity declarations, malformed
  XML, an encrypted-workbook OLE stub, a legacy `.xls` OLE stub, duplicate sheet names, indexes out of
  range and an empty workbook. The OLE stubs hold only a header and a directory, no content.
- **Never committed** (`generatedAtRuntime` in the manifest): `edge-zip-bomb` (300 KB that inflates to 300 MB),
  `edge-huge-dimension` (a sheet declaring 17 billion cells) and `perf-100k-x-10` (one million cells).
  Write them with `python3 fixtures/xlsx/generators/build_runtime.py --out DIR [name ...]`.

Every file is original content made by the scripts in [`generators/`](./generators). The hand-authored and edge
files use a stdlib `zipfile` builder (fixed timestamps, no randomness) and rebuild byte-identically; a Jest test
checks that. The producer-variety files are written by their library and then normalised: `docProps/core.xml`
is replaced (no author names, fixed dates), the zip is rewritten with fixed timestamps and order, and the
producer's own `Application` name in `docProps/app.xml` is kept. No file is over 300 KB. Names of people in
comments are invented.

## Manifest

[`manifest.json`](./manifest.json) has the same schema as the DOCX one (`id`, `filename`, `title`,
`source{tool, version?, os}`, `license`, `constructs[]`, `notes`, `generator`, `expectImportError?`) plus
`generatedAtRuntime?` for files that are never committed. `expectImportError` marks files that are broken
on purpose; the runner compares the importer's outcome with it and reports a disagreement on the scoreboard
(L4) instead of failing the run, because the goldens already pin what happens. The manifest is written by
`generators/build_all.py` from `generators/catalog.py`.

## Checks

The Jest suite in `packages/sheets-core/src/fidelity/` (part of `npm test`) verifies, with the construct
probes in `scripts/xlsx-fidelity/constructs.ts`:

- every construct a fixture claims is present in its package XML, and every construct in the registry is
  claimed by some fixture;
- every committed file is listed and every listed file exists (run-time files must be absent), none over 300 KB;
- licence and producer are recorded, core properties are normalised;
- structure: readable zip with content types, well-formed parts, relationships that resolve and have unique ids,
  every part typed, unique sheet names (damaged-on-purpose files are exempt);
- the run-time generators write files that hold their claims;
- the coverage matrix below is in sync with the manifest.

```bash
npm test -w @b32nio/spindle-sheets-core -- fidelity            # run the checks
XLSX_FIDELITY_UPDATE=1 npm test -w @b32nio/spindle-sheets-core -- fidelity   # also rewrite the matrix below
python3 fixtures/xlsx/generators/build_all.py                  # regenerate every file and manifest.json
python3 fixtures/xlsx/generators/build_all.py --out DIR --stdlib   # only the stdlib-built files, into DIR
```

The producer-variety files need openpyxl, xlsxwriter and LibreOffice installed locally to regenerate; their
output is committed as binaries. The LibreOffice file is normalised (chart axis ids, zip order, timestamps) so
rebuilding gives the same bytes.

## Goldens

`goldens/<id>.<kind>.json` holds five snapshots per committed file, written by the runner and compared on every
run (CI fails on any difference). They contain no timestamps, no absolute paths and no random ids, so a run is
byte-identical on Node 22 and 24. The importer never has to succeed: the harness catches everything, and an import
that throws is recorded as `importError` with the message.

| Kind | What it records |
|---|---|
| `model` | The sheets-core workbook after `importFromXlsx`, normalised: cells by address (`A1`), pooled styles and formats renumbered `s1`.. and `f1`.. in position order, row and column ids turned into positions, formula text without the stable-id AST, the conditional formats of a sheet (S17) one line a rule at the cells they are at (formulas as text with whether the engine can calculate them), binary payloads (when the model has any) as size plus SHA-256. Also `importError` and the import `warnings`. |
| `loss` | `inspectXlsx(bytes, { detail: 'full' })` sorted by id. The full level reports every loss id (the summary ids the import dialog shows plus the finer `xlsx.*` ids of the loss table in `documentation/import-loss.md`). |
| `roundtrip` | Import, export, import again, and the structured difference between the two imported models (styles inlined so pool numbering never counts): total, added, removed, changed, counts per field and the first 40 differences. `status` is `ok`, `skipped-import-error`, `export-error` or `reimport-error`. |
| `ledger` | Every part of the input package with a status, see below. |
| `values` | What the engine computes for each formula cell after import against the value the file caches for it (read from the package XML, not from the importer): counts compared, matched and mismatched, mismatches by kind (`number -> error`), and the first 20 with sheet, cell, expected and actual. Formulas without a cached value and formulas calling NOW, TODAY or RAND* are counted but not compared. Numbers match to 9 significant digits; two errors match when the code is the same (`#NAME?`). |

The cached values in `formulas-core.xlsx` are what LibreOffice 25.2.3.2 computes with recalculation forced on load
(the five functions it lacks, TEXTBEFORE, TEXTSPLIT, HSTACK, VSTACK and TAKE, carry the value Excel gives, and MODE
of distinct numbers carries Excel's `#N/A`), so `values` over that file is the plan's 159-formula measurement.
`number-format-probe.xlsx` has no display strings to compare, so the number-format measurement is not part of `values`.

### Package ledger rules

Every part (zip entry) of the input gets exactly one status, decided by the first matching rule in
`scripts/xlsx-fidelity/ledger.ts` (the rule id is recorded next to the part):

- `mapped`: the part's content flows into the model (workbook, worksheets, shared strings, styles) or it is package
  plumbing the export rebuilds (`[Content_Types].xml`, every `.rels`, `docProps/`, the calculation chain). A mapped
  part can still hold features the model lacks; those are reported through loss ids, not here.
- `opaque`: the part is kept byte for byte and written back on export (S15): the workbook's graph of kept parts names it,
  and it wins over every rule below.
- `dropped`: not imported, and the loss report covers it. A rule only applies when the file's loss report contains
  one of the rule's ids (`xlsx.charts` for charts and chart sheets, `xlsx.images` and the `xlsx.objects.*` ids for
  media and drawings; notes, threaded comments and their persons are `mapped` since S9 (as is the VML drawing of notes, unless the file reports form controls or pictures, which drop it),
  `xlsx.tables`, `xlsx.pivotTables`, `xlsx.slicers`, `xlsx.externalLinks`, `xlsx.macros`, `xlsx.print.setup` for
  printer settings, `xlsx.workbook.richData` and
  `xlsx.workbook.externalData`); the covering id is listed. A part no rule names (custom XML, dialog sheets, SmartArt)
  is covered by the detector's catch-all `xlsx.package.unaccountedParts`, which lists it.
- `unaccounted`: nothing accounts for the part. It is not read and no reported loss covers it: a printer
  settings part in a file whose reported losses do not mention it, or any part of a file the importer could not read
  (below). The number is recorded as is (launch-bar row L8 wants 0; the plan's S2, S6 and X5 take it there).
- `refused`: the importer refuses the package by design and the manifest entry expects the error (`expectImportError`:
  `edge-no-workbook`, 4 parts). Nothing was read, so the parts are counted apart from `unaccounted` and the scoreboard
  prints the refused count and the file names beside the unaccounted count. The goldens carry a `refused` total only
  for such a file.

If the import throws, nothing reached the model, so `mapped` parts count as `refused` for a file whose manifest expects
the error, and as `unaccounted` for any other file that fails (`dropped` stays: the loss report is produced independently). A package that cannot be read at all (truncated zip, OLE stub)
has an empty ledger and `package` set to `unreadable` or `ole`.

### Running and updating

```bash
npm run build                                   # the CLI runs against the built @b32nio/spindle-sheets-core
npm run sheets:xlsx-fidelity                    # compare every file with its goldens (exit 1 on drift)
npm run sheets:xlsx-fidelity:update             # rewrite the goldens and the coverage matrix, then review the diff
npm run sheets:xlsx-fidelity -- --only cell-types,links          # a subset
npm run sheets:xlsx-fidelity -- --report md --report-out summary.md --report json --report-out report.json
npm run sheets:xlsx-fidelity -- --matrix        # verify the claims and print the coverage matrix
npm run sheets:xlsx-fidelity -- --runtime       # also import the run-time files (no goldens); --timeout <seconds> per file
npm run fidelity                                # DOCX, then XLSX
XLSX_FIDELITY_UPDATE=1 npm test -w @b32nio/spindle-sheets-core -- fidelity   # same update, bound to the source
```

The report ends with a launch-bar scoreboard (plan section 7.3): L4 imports that did not end as the manifest says,
L5 formulas matching the cached values, L7 round-trip differences and L8 unaccounted parts and the per-item loss check, each with the measured
number and its target. The per-item check (`scripts/xlsx-fidelity/loss-claims.ts`, with the readers of `source-facts.ts`) finds the constructs of the loss catalogue in each source package
by rules of its own (part names, element and attribute names, the cell formats the sheets use, the function names of formulas against the editor's function catalogue, the limits the catalogue documents) and looks each up in that file's loss report: it must be there with a state word the
catalogue gives it (`lost`, `kept` or `approximated`), and an item of an exact claim with no construct behind it is a finding. Every loss id that occurs in either report of the corpus has one kind of evidence, and the row prints which: a corpus claim, or (for
`xlsx.images.svgOverBudget` and `xlsx.charts.overBudget`, decided by a paint cost model) a cited unit test that the scoreboard looks up in its file. The row reads `met` when every occurring id has evidence and nothing is missing, in the wrong state or
without a construct (today 59 of the 70 loss ids of the code are covered, 58 occur on the corpus, 56 by a claim and 2 by a cited test, and 130 of 130 constructs are in their reports). Two reports are read for each file: the inspect report (the goldens) and the import report (what `importFromXlsx` returns: the detector's dialog items and what only the import tells: `xlsx.hiddenSheets`, `xlsx.package.invalidParts`, `xlsx.package.keptAnchor` and the import cuts of `xlsx.package.sizeLimit`, which never reach a golden). The claims made for these four are read both ways against the import report, every other item of it one way, and the row says how many items (11) are read only against a candidate in the package, `not measured` when an occurring id has none or a cited test is gone, and `not met` when a claim finds a miss. The sets are read from the code and the goldens, not typed. It is measured on every run and has no golden. A row that is not met is the recorded baseline, not a failure. CI writes the markdown to the
job summary and uploads the JSON as `xlsx-fidelity-report-node<version>`. `--report md --report-out FILE` appends to
the file (as `$GITHUB_STEP_SUMMARY` requires) and never truncates it, so delete the file between local runs; JSON
reports are overwritten.

The run-time files (zip bomb, huge dimension, 100,000 x 10) are never part of the default run: `--runtime` writes
them to a temporary directory with `generators/build_runtime.py`, imports each once under the per-file time limit
and prints time, memory and outcome. Importing the bomb takes about 1 GB of memory today (plan section 2.2).

## Coverage matrix

<!-- coverage-matrix:start (generated by XLSX_FIDELITY_UPDATE=1 npm test -w @b32nio/spindle-sheets-core -- fidelity; do not edit) -->

| # | Fixture | Title | Produced by |
|--:|---|---|---|
| 1 | `cell-types` | Cell types | programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py) |
| 2 | `dates-1904` | 1904 date system | programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py) |
| 3 | `dates-1904-formulas` | 1904 date system: formulas | programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py) |
| 4 | `all-sheets-hidden` | Every sheet hidden | programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py) |
| 5 | `styles-basic` | Basic styles | programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py) |
| 6 | `styles-theme` | Theme colours, named styles and fills | programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py) |
| 7 | `number-formats` | Sixty number format codes | programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py) |
| 8 | `number-format-probe` | Number format probe (33 codes x 3 values) | xlsxwriter (Python), written by the library |
| 9 | `formulas-core` | Formulas core: the 159 probe formulas | xlsxwriter (Python), written by the library |
| 10 | `formulas-modern` | Modern formulas | programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py) |
| 11 | `formula-syntax` | Formula syntax probe (23 forms) | programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py) |
| 12 | `references` | References | programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py) |
| 13 | `formula-too-long` | Formulas at Excel's length limit | programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py) |
| 14 | `layout` | Layout | programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py) |
| 15 | `sheet-properties` | Sheet properties | programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py) |
| 16 | `names` | Defined names | programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py) |
| 17 | `names-scopes` | Defined names: scopes, chains and 3D | programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py) |
| 18 | `implicit-intersection` | Implicit intersection in legacy formulas | programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py) |
| 19 | `cf-basic` | Conditional formatting | programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py) |
| 20 | `cf-x14` | Conditional formatting: x14 extensions | programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py) |
| 21 | `cf-rules` | Conditional formatting: every kind the editor applies | programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py) |
| 22 | `cf-kept` | Conditional formatting: kept as written | programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py) |
| 23 | `cf-hostile` | Conditional formatting: awkward but valid | programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py) |
| 24 | `data-validation` | Data validation | programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py) |
| 25 | `dv-rules` | Data validation: every type the editor enforces | programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py) |
| 26 | `dv-kept` | Data validation: kept as written | programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py) |
| 27 | `dv-hostile` | Data validation: awkward | programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py) |
| 28 | `comments` | Comments: notes and threads | programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py) |
| 29 | `links` | Hyperlinks | programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py) |
| 30 | `images` | Images | programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py) |
| 31 | `charts` | Charts | programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py) |
| 32 | `grid-charts` | Charts drawn read only from their cached values | programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py) |
| 33 | `grid-objects` | Objects on the grid | programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py) |
| 34 | `grid-hostile-svg` | Pictures whose image is a hostile SVG | programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py) |
| 35 | `grid-svg-budget` | An SVG over the paint budget, and objects the file hides | programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py) |
| 36 | `grid-svg-gradient` | SVG gradients over the paint budget | programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py) |
| 37 | `tables` | Tables | programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py) |
| 38 | `filters-sort` | Filters and sort | programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py) |
| 39 | `filters-icons-x14` | Filters by the icon sets of Excel 2010 | programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py) |
| 40 | `filters-colour` | Filters and sorts by colour | programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py) |
| 41 | `pivots-slicers` | Pivot table and slicer | programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py) |
| 42 | `sparklines` | Sparklines | programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py) |
| 43 | `protection` | Protection | programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py) |
| 44 | `print-setup` | Print setup | programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py) |
| 45 | `rich-text` | Rich-text cells | programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py) |
| 46 | `macro-enabled` | Macro-enabled workbook (.xlsm) | programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py) |
| 47 | `openpyxl-image` | openpyxl: workbook with an image | openpyxl (Python), written by the library |
| 48 | `openpyxl-chart` | openpyxl: workbook with charts | openpyxl (Python), written by the library |
| 49 | `openpyxl-comment` | openpyxl: workbook with a cell comment | openpyxl (Python), written by the library |
| 50 | `xlsxwriter-rich` | xlsxwriter: many features | xlsxwriter (Python), written by the library |
| 51 | `libreoffice-rich` | LibreOffice: many features | openpyxl workbook converted by LibreOffice headless (soffice --convert-to xlsx) |
| 52 | `edge-truncated-zip` | Edge: truncated zip | programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py) |
| 53 | `opaque-extras` | Kept content: custom XML, form controls, an embedded object, ignored errors, custom views | programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py) |
| 54 | `edge-opaque-hostile` | Edge: kept content that must not be kept | programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py) |
| 55 | `edge-no-workbook` | Edge: no workbook part | programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py) |
| 56 | `edge-bad-rels` | Edge: relationships that point nowhere | programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py) |
| 57 | `edge-xml-entities` | Edge: XML entity declarations | programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py) |
| 58 | `edge-invalid-xml` | Edge: malformed worksheet XML | programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py) |
| 59 | `edge-encrypted` | Edge: encrypted workbook (OLE stub) | programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py) |
| 60 | `edge-legacy-xls` | Edge: legacy .xls (OLE stub) | programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py) |
| 61 | `edge-duplicate-sheet-names` | Edge: duplicate sheet names | programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py) |
| 62 | `edge-index-out-of-range` | Edge: indexes out of range | programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py) |
| 63 | `edge-empty-workbook` | Edge: empty workbook | programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py) |
| 64 | `edge-zip-bomb` | Edge: zip bomb (generated at run time) | programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py) |
| 65 | `edge-huge-dimension` | Edge: huge dimension (generated at run time) | programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py) |
| 66 | `perf-100k-x-10` | Performance: 100,000 rows x 10 columns (generated at run time) | programmatic: hand-authored OOXML (Python 3 zipfile via fixtures/xlsx/generators/xlsxbuilder.py) |

| Construct | 1 | 2 | 3 | 4 | 5 | 6 | 7 | 8 | 9 | 10 | 11 | 12 | 13 | 14 | 15 | 16 | 17 | 18 | 19 | 20 | 21 | 22 | 23 | 24 | 25 | 26 | 27 | 28 | 29 | 30 | 31 | 32 | 33 | 34 | 35 | 36 | 37 | 38 | 39 | 40 | 41 | 42 | 43 | 44 | 45 | 46 | 47 | 48 | 49 | 50 | 51 | 52 | 53 | 54 | 55 | 56 | 57 | 58 | 59 | 60 | 61 | 62 | 63 | 64 | 65 | 66 |
|---|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|:-:|
| Numeric cells (`cells.numbers`) | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |
| Shared-string cells (`cells.sharedStrings`) | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Inline-string cells (`cells.inlineStrings`) | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  | yes |
| Boolean cells (`cells.booleans`) | yes |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Error cells (`cells.errors`) | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Date / time formatted cells (`cells.dates`) | yes | yes | yes |  |  |  | yes | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Non-ASCII text (`cells.unicode`) | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Right-to-left text (Hebrew, Arabic) (`cells.rtl`) | yes |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Rich-text strings (runs) (`cells.richText`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| 1904 date system (`workbook.date1904`) |  | yes | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Calculation settings (calcPr) (`workbook.calcSettings`) | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| External workbook links (`workbook.externalLinks`) |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Cell formats beyond the default (`styles.basic`) |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Alignment (wrap, rotation, indent) (`styles.alignment`) |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Custom number formats (`styles.customNumFmts`) |  |  |  |  | yes |  | yes | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Theme colours (`styles.themeColors`) |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Indexed colours (other than the default pen 64) (`styles.indexedColors`) |  |  |  |  | yes | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Colour tints (`styles.tint`) |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Named cell styles (`styles.namedStyles`) |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Pattern fills (other than solid) (`styles.patternFill`) |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Gradient fills (`styles.gradientFill`) |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Distinct border styles (13 exist) (`styles.borderStyles`) |  |  |  |  | yes | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Diagonal borders (`styles.diagonalBorder`) |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Formulas (`formulas.basic`) |  |  | yes |  |  |  |  |  | yes |  |  |  | yes |  |  | yes | yes | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes | yes | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Formulas with a cached value (`formulas.cachedValues`) | yes |  | yes |  |  |  |  |  | yes | yes | yes |  | yes |  |  |  | yes | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Shared formulas (`formulas.shared`) |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Array formulas (t="array") (`formulas.array`) |  |  |  |  |  |  |  |  | yes | yes | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Dynamic-array formulas (cm metadata) (`formulas.dynamicArray`) |  |  |  |  |  |  |  |  | yes | yes | yes |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Future functions (_xlfn. prefix) (`formulas.xlfn`) |  |  |  |  |  |  |  |  | yes | yes | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| LET / LAMBDA parameters (_xlpm.) (`formulas.lambda`) |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Whole-column references (A:A) (`formulas.wholeColumn`) |  |  |  |  |  |  |  |  |  |  | yes | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Whole-row references (1:1) (`formulas.wholeRow`) |  |  |  |  |  |  |  |  |  |  | yes | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Cross-sheet references (`formulas.crossSheet`) |  |  |  |  |  |  |  |  | yes |  | yes | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| 3D references (Sheet1:Sheet3!A1) (`formulas.threeD`) |  |  |  |  |  |  |  |  |  |  | yes | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Structured table references (`formulas.structuredRef`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| External workbook references ([1]Sheet!A1) (`formulas.externalRef`) |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Self-referencing formulas (the cell itself, or a range, column or row that contains it) (`formulas.circular`) |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Defined names (`names.defined`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes | yes | yes |  |  | yes |  | yes |  | yes |  | yes |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  | yes | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Sheet-scoped names (`names.sheetScoped`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Print areas (`names.printArea`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Print titles (`names.printTitles`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Names holding constants (`names.constants`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Names holding a formula (an operator or a function call) (`names.formula`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Hidden names (`names.hidden`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Names on a 3D reference (Sheet1:Sheet3!A1) (`names.threeD`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Names whose definition uses a structured (table) reference (`names.unsupported`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Names that are cell addresses (Excel refuses them) (`names.invalid`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Custom column widths (`layout.colWidths`) |  |  |  |  | yes |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Custom row heights (`layout.rowHeights`) |  |  |  |  | yes |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Default column / row sizes (`layout.defaultSizes`) |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Hidden rows and columns (`layout.hidden`) |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes | yes | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Outline groups (`layout.outline`) |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Column default styles (`layout.columnStyles`) |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Frozen panes (`layout.frozenPanes`) |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Merged cells (`layout.merges`) |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Zoom other than 100% (`layout.zoom`) |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Gridlines off (`layout.noGridlines`) |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Right-to-left sheet (`layout.rtl`) |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| More than one sheet (`sheets.multiple`) |  |  |  | yes |  |  |  |  |  |  |  | yes |  | yes | yes | yes | yes | yes |  |  | yes |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes | yes |  | yes |  |  |  |  | yes |  |  |  |  |  |
| Hidden sheets (`sheets.hidden`) |  |  |  | yes |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Very hidden sheets (`sheets.veryHidden`) |  |  |  | yes |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Tab colours (`sheets.tabColor`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Active tab other than the first (`sheets.activeTab`) |  |  |  | yes |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Conditional formatting: cell value (`cf.cellIs`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  | yes | yes | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Conditional formatting: formula (`cf.expression`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  | yes | yes | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Conditional formatting: top / bottom (`cf.top10`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  | yes | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Conditional formatting: above / below average (`cf.aboveAverage`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Conditional formatting: duplicate / unique (`cf.duplicates`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Conditional formatting: text rules (`cf.text`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Conditional formatting: dates occurring (`cf.dates`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Conditional formatting: colour scales (`cf.colorScale`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  | yes | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Conditional formatting: data bars (`cf.dataBar`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes | yes | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Conditional formatting: icon sets (`cf.iconSet`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes | yes | yes | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Conditional formatting: stop if true (`cf.stopIfTrue`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Conditional formatting: x14 extensions (`cf.x14`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Validation: list (`dv.list`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes | yes | yes | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Validation: whole number (`dv.whole`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes | yes |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Validation: decimal (`dv.decimal`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Validation: date (`dv.date`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Validation: time (`dv.time`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Validation: text length (`dv.textLength`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Validation: custom formula (`dv.custom`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes | yes | yes | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Validation: input / error messages (`dv.messages`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes | yes |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Validation: warning / information alert (`dv.errorStyle`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Validation: list arrow hidden (showDropDown) (`dv.hideDropDown`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Validation: more than one range (`dv.multiRange`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Validation: Excel 2010 form (x14) (`dv.x14`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Comments (notes) (`comments.notes`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes | yes | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Threaded comments (`comments.threaded`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| External hyperlinks (http, https) (`links.external`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| mailto hyperlinks (`links.mailto`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Internal hyperlinks (location) (`links.internal`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Hyperlinks with a script scheme (`links.unsafeScheme`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Images: PNG (`images.png`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  | yes |  | yes |  |  |  |  |  |  |  |  |  |  |  | yes |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Images: JPEG (`images.jpeg`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Images: GIF (`images.gif`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Images: SVG (`images.svg`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  | yes | yes | yes | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Images: EMF (`images.emf`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Images: one-cell anchor (`images.oneCell`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  | yes | yes | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Images: two-cell anchor (`images.twoCell`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Images: absolute anchor (`images.absolute`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Cropped images (`images.crop`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Charts: bar / column (`charts.bar`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes | yes | yes |  | yes |  |  |  |  |  |  |  |  |  |  |  |  | yes |  | yes | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Charts: line (`charts.line`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Charts: pie (`charts.pie`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Charts: scatter (`charts.scatter`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Charts: combination (several plot types) (`charts.combo`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Drawing shapes (not text boxes) (`objects.shapes`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Text boxes (`objects.textBoxes`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Tables (list objects) (`tables.listObjects`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Tables with a totals row (`tables.totals`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Auto-filters (`filters.autoFilter`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes | yes | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Filter criteria (`filters.criteria`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes | yes | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Sort state (`filters.sort`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Pivot tables (`pivots.tables`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Slicers (`pivots.slicers`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Sparklines (`sparklines`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Sheet protection (`protection.sheet`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Sheet protection with a password hash (`protection.password`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Sheet protection without a password (`protection.noPassword`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Workbook structure protection (`protection.workbook`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Page setup (orientation, paper, scale) (`print.pageSetup`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Fit to page (`print.fitToPage`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Print headers and footers (`print.headerFooter`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Manual page breaks (`print.breaks`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Custom XML items (`objects.customXml`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Form controls (control properties) (`objects.formControls`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Embedded objects (OLE) (`objects.embedded`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Ignored errors (`sheet.ignoredErrors`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Custom sheet views (`sheet.customViews`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Kept content that must not be kept (a script address in a relationship, a part two sheets name) (`edge.keptContent`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |
| Macro project (vbaProject.bin) (`macros.vba`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Truncated zip (starts as a zip, cannot be read) (`edge.truncatedZip`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| Encrypted package (OLE with EncryptionInfo) (`edge.encrypted`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |
| Legacy .xls binary (OLE with a Workbook stream) (`edge.legacyBinary`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |
| Package without xl/workbook.xml (`edge.noWorkbook`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |  |  |
| Relationships that point nowhere (`edge.brokenRels`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes | yes |  |  |  |  |  |  |  |  |  |  |
| Part that is not well-formed XML (`edge.invalidXml`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |
| XML entity declarations (DOCTYPE) (`edge.xmlEntities`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |  |  |  |  |
| Duplicate sheet names (`edge.duplicateSheetNames`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |  |
| Shared-string or style index out of range (`edge.indexOutOfRange`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |  |
| Workbook whose sheets hold no cells (`edge.emptyWorkbook`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |  |
| Sheet dimension of 10 million cells or more (`edge.hugeDimension`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |
| Zip entry with a compression ratio of 200:1 or more (1 MB+) (`edge.zipBomb`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |  |  |
| Sheet of 100,000 rows or more (`perf.largeSheet`) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | yes |

<!-- coverage-matrix:end -->

`data/number-format-cases.json` is not a workbook: the table of number format codes (`[raw, editor, isDate, why]`) that the reader's cell-style test and
the editor's escaped-format parity test (`packages/sheets-core/src/export/xlsx-escaped-formats.test.ts`) both read, so neither package imports the other's source.
