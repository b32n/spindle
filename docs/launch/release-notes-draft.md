# Release notes: draft for the launch release

**A draft for Bharat to edit, not an announcement.** Nothing here has been published, tagged or versioned (`package.json` still says 0.4.1). The version (0.6.0 is the plan's recommendation, SD10), the date, the wording and whether anything is published are his decisions; [the release checklist](release-checklist.md) says what to read first. The full list of changes is the `[Unreleased]` section of [CHANGELOG.md](../../CHANGELOG.md); this page only carries what the CHANGELOG does not: the measured performance and what is not verified.

## What the launch bar says today

[launch-readiness.md](launch-readiness.md) is the scoreboard of the plan's launch bar (L1 to L20), generated from the harnesses. A claim of the plan's list of honest claims (section 7.4) is made only when its row is met; read that page for which rows are. At the head of the pull request that wrote this draft some rows were **not met** (with their numbers there) and the rows that need a real application or a decision of the maintainer were **pending: Bharat**: the Excel, PowerPoint, Word and Google checks of the three `real-app-checks.md` ledgers have not been run by anyone.

## Dependency change

`exceljs` is no longer a dependency of `@b32nio/spindle-io` (the XLSX reader and writer are the package's own, on `jszip` and `fast-xml-parser`). A host that relied on `exceljs` being installed through Spindle has to depend on it itself. The licence audit of the runtime dependencies is in [documentation/dependency-licences.md](../../documentation/dependency-licences.md): no GPL-only package, `jszip` used under MIT, no new runtime dependency since the S14 audit.

## Performance

Measured by the repository's own benchmark scripts and end-to-end specs, **on a shared development box, not on CI and not on a user's machine (the one exception is the L10 figures below, which are of a CI job)**: a virtual machine with 8 vCPUs ("Intel(R) Xeon(R) Processor") and about 16 GB of memory, Linux 6.12, Node 24.22.3, Google Chrome 157 for the browser runs. Heavy runs were taken one at a time, but the box is shared and the figures move by tens of percent from run to run; read orders of magnitude and ratios, never a figure as a promise. The commands are given so that the same can be run again (build first: `npm run build`).

### Opening a workbook of a million cells (launch-bar row L10)

The scoreboard reads rows L10 and L17 from `scripts/launch/benchmark-record.json`, which holds the figures that the bar names, each with its command. The L10 figures are measured on a GitHub Actions runner by the CI job "L10 bench" (`.github/workflows/ci.yml`); the record names the four runs it cites and takes each figure as the worst median of them; the L17 figures are recorded by hand from their benchmark command on a shared box; orders of magnitude only.

The file is the corpus generator's `perf-100k-x-10` (100,000 rows of 10 columns = 1,000,000 cells, 5.3 MB; the bar names 10 MB, and a 10 MB file was not measured). The job builds the packages, generates the file and runs the compiled bench five times, each in a fresh process (`scripts/launch/l10-ci.ts`), and fails when the checksum of the model differs or a median is over its bar:

```
python3 fixtures/xlsx/generators/build_runtime.py --out DIR perf-100k-x-10
npx tsx scripts/launch/l10-ci.ts --file DIR/perf-100k-x-10.xlsx --runs 5
# each run: node --max-old-space-size=6000 scripts/xlsx-fidelity/bench-open-compiled.mjs DIR/perf-100k-x-10.xlsx worker
```

The editor's open in a worker thread of Node, on GitHub-hosted runners of 4 vCPUs and 16 GB. Four runs of the job are cited, all of the same code under test (the job, the generator, the bench script and the packages did not change between them; the commits between them touch only the record, the docs, the launch scripts and tests): runs 49924582604, 49939552734, 49990867009 and 50005083300. Median of five runs, range in brackets. The runner CPUs differed, and so did the Node patch version (22.24.0 in run 49990867009, on the runner image 20261214.36.1; the others 22.23.5 and 24.22.3 on 20261129.15.1):

| Run | Node | Runner CPU | Open end to end | Longest task of the calling thread | Peak resident size of the process |
|---|---|---|---|---|---|
| 49924582604 | 22.23.5 | AMD EPYC 9V45 | 1,797 ms (1,771 to 1,927) | 36 ms (28 to 39) | 491 MB (465 to 506) |
| 49924582604 | 24.22.3 | Intel Xeon Platinum 8573C | 2,213 ms (2,127 to 2,297) | 32 ms (30 to 40) | 551 MB (536 to 558) |
| 49939552734 | 22.23.5 | AMD EPYC 7763 | 3,138 ms (3,052 to 3,175) | 55 ms (49 to 93) | 491 MB (488 to 512) |
| 49939552734 | 24.22.3 | AMD EPYC 7763 | 2,893 ms (2,876 to 2,943) | 40 ms (39 to 44) | 532 MB (527 to 536) |
| 49990867009 | 22.24.0 | AMD EPYC 7763 | 2,921 ms (2,885 to 2,987) | 49 ms (43 to 50) | 480 MB (475 to 490) |
| 49990867009 | 24.22.3 | Intel Xeon 6975P-C | 1,926 ms (1,877 to 1,955) | 35 ms (32 to 41) | 545 MB (528 to 558) |
| 50005083300 | 22.23.5 | AMD EPYC 9V45 | 1,801 ms (1,698 to 1,823) | 33 ms (27 to 35) | 488 MB (477 to 490) |
| 50005083300 | 24.22.3 | Intel Xeon 6975P-C | 1,923 ms (1,910 to 2,020) | 30 ms (28 to 35) | 559 MB (532 to 567) |

The same job on the same code took 1.8 s to 3.1 s to open on different runner CPUs: read a figure of a runner as a range, not a number. The peak resident size is `maxRSS` in KiB divided by 1024 (MiB), compared with the bar's 600 without conversion; the worst single run, 567 MiB, is about 595 MB decimal, under the bar either way (600 decimal MB is 572 MiB, so the margin under that reading is 5 MiB).

In a browser (Chromium, the end-to-end specs S-IMP-06 and S-IMP-07, `npx playwright test -g "S-IMP-0[67]"`): the million-cell file opens with a longest gap of the page's thread of **56.9 ms** (the asserted limit is 200 ms, in three engines in CI); that figure is from the shared development box.

Against the launch bar (longest task at most 200 ms; end to end at most 5 s; peak process RSS at most 600 MB; the bar means the peak resident size (RSS) of the measured process, baseline included), each figure of the record being the **worst median** of the eight jobs of the four cited runs (the worst of the cited runs, not of every run), not the best:

- **Longest task: met** (55 ms worst median, medians 30 to 55 ms, worst single run 93 ms).
- **End to end: met** (3.1 s worst median, medians 1.8 to 3.1 s, worst single run 3.2 s; bar 5 s).
- **Peak process RSS: met** (559 MB worst median, medians 480 to 559 MB, worst single run 567 MB: 33 MiB under the bar, the thin margin of the three, and 5 MiB under it if the bar is read as 600 decimal MB; another runner image or Node release can differ, and the job would then fail).
- **Row L10 is met**, in CI, for a plain-sheet file of 1,000,000 cells opened in Node. Not measured by it: a browser, and sheets with merges, filters or array formulas (still held as chunks, so a file made of them uses more memory).

The record is a snapshot of the four cited runs, not a live status. Runs of later heads, including the head that adds the record, are not in it: they are read from the job on the pull request or on master, and what governs the release is the release rule below, not this snapshot. The job measures again on every push and pull request and shows red when a median is over a bar, but it is not a required check on pull requests, it does not update the record and the L10 row does not follow it. Release rule: 0.6.0 cannot be released unless "L10 bench" is green on the release commit on master, on Node 22 and on Node 24, and the record is refreshed from that run if the code under test changed; a red "L10 bench" on master blocks the release. The artifacts and logs of the cited runs are kept 90 days (until 16 and 17 March 2027), after which the runs cannot be checked.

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
- The number-format round trip of L6 and the hostile files of L11 (zip bombs, entity bombs, path traversal, encrypted, legacy and truncated files) are not in a corpus: the scoreboard builds them at run time and reads them through the importers (pages [number-format-roundtrip.md](number-format-roundtrip.md) and [safety-probes.md](safety-probes.md)). Read the two rows for what they found: L6 reads `met` at 149 of 151 codes surviving a round trip (98.7%), and names the two that do not (`mm-dd-yy`, which the editor shows as `03-15-23` before and `3/15/2023` after, and `\$0.00`). L11 reads `met`: every applicable cell of the matrix ends as expected (136 of 136, in the Node and the browser decode paths), including the path-traversal names, and every one of the 35 shipped import limits is exceeded (or sat at) by a probe with a memory bound derived from it: the 7 of the safe zip and the 28 budgets of the XLSX reader (cells, rows, columns, ranges, sheets, formulas, comments, rules, opaque parts, objects, images), each over its limit by a small margin, read by the reader with the shipped limits in a process of its own; the reader cuts at the limit and reports what it left out. The bounds are generous (for most limits four times the documented weight of what a limit lets the reader keep, for the part being read and the allocator; two element-count limits use two times and the cell limit one time) and the page of the probes says how each is derived. A zip entry whose name has a `..` or `.` segment (or an empty one, or a name another entry has) used to be read, and could replace a real part that preceded it in the archive (`xl/../xl/worksheets/sheet1.xml`, `word/../word/document.xml`, `ppt/slides/../slides/slide1.xml`) because the zip reader resolved the name before the importer's check; the importers now read the names as the file writes them and refuse the archive with the named `ImportError` (`corrupt`, a part with an invalid path).
- The round-trip rows L7 (XLSX) and L14 (PPTX) read `met` with 0 differences on the files that import. Each corpus has four files the importer refuses by design (encrypted, legacy binary, truncated zip, and a package with no workbook or presentation part): they are counted as refused and named in the row, with the inclusive figure beside it, and only because a test opens each one with the importer and asserts the error code and the reason it gives. Any other skipped file or failed round trip keeps the row `not met`.
