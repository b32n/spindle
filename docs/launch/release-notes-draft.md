# Release notes: draft for the launch release

**A draft for Bharat to edit, not an announcement.** Nothing here has been published, tagged or versioned (`package.json` still says 0.4.1). The version (0.6.0 is the plan's recommendation, SD10), the date, the wording and whether anything is published are his decisions; [the release checklist](release-checklist.md) says what to read first. The full list of changes is the `[Unreleased]` section of [CHANGELOG.md](../../CHANGELOG.md); this page only carries what the CHANGELOG does not: the measured performance and what is not verified.

## What the launch bar says today

[launch-readiness.md](launch-readiness.md) is the scoreboard of the plan's launch bar (L1 to L20), generated from the harnesses. A claim of the plan's list of honest claims (section 7.4) is made only when its row is met; read that page for which rows are. At the head of the pull request that wrote this draft some rows were **not met** (with their numbers there) and the rows that need a real application or a decision of the maintainer were **pending: Bharat**: the Excel, PowerPoint, Word and Google checks of the three `real-app-checks.md` ledgers have not been run by anyone.

## Dependency change

`exceljs` is no longer a dependency of `@b32nio/spindle-io` (the XLSX reader and writer are the package's own, on `jszip` and `fast-xml-parser`). A host that relied on `exceljs` being installed through Spindle has to depend on it itself. The licence audit of the runtime dependencies is in [documentation/dependency-licences.md](../../documentation/dependency-licences.md): no GPL-only package, `jszip` used under MIT, no new runtime dependency since the S14 audit.

## Performance

Measured by the repository's own benchmark scripts and end-to-end specs, **on a shared development box, not on CI and not on a user's machine**: a virtual machine with 8 vCPUs ("Intel(R) Xeon(R) Processor") and about 16 GB of memory, Linux 6.12, Node 24.22.3, Google Chrome 157 for the browser runs. Heavy runs were taken one at a time, but the box is shared and the figures move by tens of percent from run to run; read orders of magnitude and ratios, never a figure as a promise. The commands are given so that the same can be run again (build first: `npm run build`).

### Opening a workbook of a million cells (launch-bar row L10)

The scoreboard reads rows L10 and L17 from `scripts/launch/benchmark-record.json`, which holds the figures below that the bar names, each with its command. It is recorded by hand from the benchmark commands on a shared box; rerun them to refresh it; orders of magnitude only.

The file is the corpus generator's `perf-100k-x-10` (100,000 rows of 10 columns = 1,000,000 cells, 5.3 MB; the bar names 10 MB, and a 10 MB file was not measured):

```
python3 fixtures/xlsx/generators/build_runtime.py --out DIR perf-100k-x-10
node --max-old-space-size=6000 --import tsx scripts/xlsx-fidelity/bench-import.mts DIR/perf-100k-x-10.xlsx <main|worker>
node --max-old-space-size=6000 --import tsx scripts/xlsx-fidelity/bench-open.mts DIR/perf-100k-x-10.xlsx <worker|main|legacy>
```

| What | Time | Longest task of the calling thread | Peak resident size of the process |
|---|---|---|---|
| The read alone (`importXlsx`), on the calling thread (one run) | 1,970 ms | 1,714 ms | 419 MB |
| The read alone, in the worker (one run) | 3,353 ms | 20 ms | 719 MB |
| The editor's open (`importFromXlsx`: scan, read, build), in the worker (three runs) | 6,213 / 6,160 / 6,415 ms | 48 / 64 / 57 ms | 739 / 757 / 790 MB |
| The same, on the calling thread (three runs) | 4,646 / 4,656 / 4,603 ms | 1,905 / 1,866 / 1,935 ms | 692 / 713 / 713 MB |
| The open as it was before the worker (`legacy`, three runs) | 4,740 / 4,792 / 4,608 ms | 1,879 / 1,886 / 1,805 ms | 721 / 729 / 738 MB |

The benchmark process itself holds 234 to 245 MB before it opens anything (the figure `baselineRssMb` of the script), which is inside every peak above. In a browser (Chromium, the end-to-end specs S-IMP-06 and S-IMP-07, `npx playwright test -g "S-IMP-0[67]"`): the 100,000-row file (300,000 cells) opens with a longest gap of the page's thread of **45.8 ms**, the million-cell file with **56.9 ms** (the bar and the asserted limit: 200 ms, in three engines in CI).

Against the launch bar (target: longest task at most 200 ms; end to end at most 5 s; peak memory within the S20 budget, initially proposed as 600 MB RSS-equivalent; the bar means the peak resident size (RSS) of the measured process):

- **Longest task: met** (57 ms in the browser, 64 ms at most in Node, with the worker).
- **End to end: not met for the editor's open**: 6.2 s with the worker in Node (6.96 s from choosing the file to the end of the window the browser spec watches). The read alone takes 3.4 s in the worker (met), but a user waits for the whole open.
- **Peak process RSS: not met** (739 to 790 MB against 600 MB); the open's own part of it (the peak minus the benchmark process's baseline) is about 500 to 550 MB. The bar is the peak resident size of the measured process, so the baseline counts. The editor's `memoryBudget` (600 MiB at 512 bytes a cell = 1,228,800 cells) is a cap on cells, a different thing that a file of 1,000,000 cells does not reach; it does not stand in for the bar.
- **Row L10 is not met** (open time and peak process RSS); it is a known launch blocker, follow-up PERF-L10-MILLION-CELL ([the release checklist](release-checklist.md#blocking-items)).

No earlier figure of the read is recorded in this repository (a search of the CHANGELOG, `documentation/`, the fixtures and the benchmark scripts finds none), so these figures are a first record, not a comparison: nothing here says whether they are better or worse than before. The worker trades time for the page's responsiveness: the editor's open takes about 1.35 times as long as on the calling thread (6.2 s against 4.6 s) and keeps the page's thread free (64 ms against 1.9 s).

### Writing, the cell store and the chart paint

| What | Command | Figure |
|---|---|---|
| `exportXlsx` of the same million cells with 20 looks (three runs) | `npx tsx --max-old-space-size=6000 scripts/xlsx-fidelity/bench-export.mts` | 4,108 / 3,928 / 3,909 ms, 5.74 MB, process peak 765 / 749 / 741 MB |
| The editor's cell store (`BlockedMap`) against a bare `Map`, a million cells in a thousand columns (three runs each, milliseconds) | `node --import tsx scripts/xlsx-fidelity/bench-store.mts <blocked\|plain>` | `getCell` 949 / 993 / 838 against 1,005 / 1,056 / 1,075; `has` 327 / 357 / 311 against 264 / 294 / 271; `setNew` 594 / 632 / 586 against 712 / 630 / 749; longest step of the table's growth 1.35 / 1.13 / 1.30 against 18.7 / 21.1 / 22.7 |
| The first paint of the worst chart the paint budget admits (a column, bar, line and pie chart, an ordinary one and many series of few points, five cold paints each, Chromium) | `npx playwright test -g S-FIO-38` | worst cold paint 12 ms, worst median 8 ms (the asserted limit: 250 ms) |

### Slides (launch-bar row L17)

`npm run slides:bench -- --runs 5` (decks written by `fixtures/pptx/generators/build_bench.py`, never committed; the filmstrip is timed in Chromium against the slides demo on the Vite dev server, which is unminified, so it is an upper bound for a built demo; medians of five runs, the figure in brackets is the worst):

| Deck | Slides | Size | Import | Filmstrip | Longest task | Peak RSS of the import |
|---|---|---|---|---|---|---|
| bench-100-slides | 100 | 123 KiB | 268 ms (282) | 579 ms (729) | 237 ms | 247 MiB |
| bench-200-slides | 200 | 235 KiB | 428 ms (457) | 967 ms (1,088) | 392 ms | 281 MiB |

The script reports both inside the L17 budget set in K17 (for 100 slides: import at most 1,500 ms, filmstrip at most 5,000 ms, 400 MiB, scaled with the slide count above 100). The budget has no limit on the longest task; for information, it was 237 and 392 ms here.

## What is not verified

- **No file written by Spindle has been opened in Excel, PowerPoint, Word, Google Sheets, Slides or Docs**, and no real file from those applications has been imported on the machine that wrote this draft: the three ledgers `fixtures/xlsx/real-app-checks.md`, `fixtures/pptx/real-app-checks.md` and `fixtures/docx/real-app-checks.md` say what to open and how to fill them. LibreOffice 26.8 opened every export of the corpora it was given (93 of 93 XLSX, 37 of 37 PPTX, 21 of 21 DOCX; none failed), which is a second opinion, not Excel's, PowerPoint's or Word's.
- The conformance tables are LibreOffice's values (with the rows where Excel is known to differ corrected by hand and marked); no Excel-computed file has been used (D8).
- The number-format round trip of L6 and the hostile files of L11 (zip bombs, entity bombs, path traversal, encrypted, legacy and truncated files) are not in a corpus: the scoreboard builds them at run time and reads them through the importers (pages [number-format-roundtrip.md](number-format-roundtrip.md) and [safety-probes.md](safety-probes.md)). Read the two rows for what they found: L6 reads `met` at 149 of 151 codes surviving a round trip (98.7%), and names the two that do not (`mm-dd-yy`, which the editor shows as `03-15-23` before and `3/15/2023` after, and `\$0.00`). L11 reads `met`: every applicable cell of the matrix ends as expected (136 of 136, in the Node and the browser decode paths), including the path-traversal names, and every one of the 35 shipped import limits is exceeded (or sat at) by a probe with a memory bound derived from it: the 7 of the safe zip and the 28 budgets of the XLSX reader (cells, rows, columns, ranges, sheets, formulas, comments, rules, opaque parts, objects, images), each over its limit by a small margin, read by the reader with the shipped limits in a process of its own; the reader cuts at the limit and reports what it left out. The bounds are generous (four times the documented weight of what a limit lets the reader keep, for the part being read and the allocator) and the page of the probes says how each is derived. A zip entry whose name has a `..` or `.` segment (or an empty one, or a name another entry has) used to be read, and could replace a real part that preceded it in the archive (`xl/../xl/worksheets/sheet1.xml`, `word/../word/document.xml`, `ppt/slides/../slides/slide1.xml`) because the zip reader resolved the name before the importer's check; the importers now read the names as the file writes them and refuse the archive with the named `ImportError` (`corrupt`, a part with an invalid path).
- The round-trip rows L7 (XLSX) and L14 (PPTX) read `met` with 0 differences on the files that import. Each corpus has four files the importer refuses by design (encrypted, legacy binary, truncated zip, and a package with no workbook or presentation part): they are counted as refused and named in the row, with the inclusive figure beside it, and only because a test opens each one with the importer and asserts the error code and the reason it gives. Any other skipped file or failed round trip keeps the row `not met`.
