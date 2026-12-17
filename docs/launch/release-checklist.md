# Release checklist for the launch (for Bharat)

**Cutting the release, tagging it and publishing it are your decisions.** The X10 pull request that wrote this page ran none of them: no version was bumped, no tag was made, no GitHub Release was created, nothing was staged or published on npm. Every command below is for you to run, in this order, when you decide to.

The plan's recommendation (SD10) is **0.6.0** as the launch version, once the launch bar is met or you have waived the rows that are not, item by item. Holding 0.5.0 as the launch is the plan's alternative; which packages go out is yours too. `v0.4.1` is the latest release on GitHub; this page assumes the next one.

## 1. Read the scoreboard

```
npm run build
npm run launch:scoreboard
```

(or [launch-readiness.md](launch-readiness.md), which is that table, committed). Read it row by row:

- **met**: a command in the repository measured it against its target. Nothing to do.
- **not met**: it was measured and missed; the number is next to the target. A claim of the plan's section 7.4 that rests on the row is not made until the row is met, or you waive the row yourself (write the waiver where you will find it again: the release notes, and the pull request that cuts the version). A script never waives a row.
- **not measured**: the command cannot measure it, or a part of the row's bar has no measure (the row prints the part that was measured). Decide whether you accept it as unmeasured.
- **pending: Bharat**: only you can close it (below).

The timings L10 and L17 are read from `scripts/launch/benchmark-record.json`, the L10 figures are the worst medians of four runs of the CI job "L10 bench" on GitHub Actions runners (a snapshot of the cited runs, not a live status, and runs of later heads are not in it; the release rule below governs: the job shows red on a pull request or push when a median misses a bar, is not a required check on pull requests, and does not update the record; its artifacts are kept 90 days; it is a release gate, though: 0.6.0 cannot be released unless the job is green on the release commit on master, on Node 22 and on Node 24, see section 3, and if the code under test (packages, corpus generator, bench script, job) changed since the cited runs, the record is refreshed from that run before the release), the L17 figures are recorded by hand from the benchmark command on a shared box (orders of magnitude only); the commands are in [release-notes-draft.md](release-notes-draft.md#performance). On that record L10 and L17 are both **met**.

## 2. Fill the real-application ledgers (D8)

Nothing has been opened in Excel, PowerPoint, Word or the Google apps by anyone but you. Each ledger starts with "How Bharat fills this", the exact command that writes the files into a directory, and the steps:

| Row | Ledger | What | Files |
|---|---|---|---|
| L9 | `fixtures/xlsx/real-app-checks.md` | Excel opens without a repair prompt, Google Sheets imports | files 1 to 10 of `npx tsx scripts/xlsx-fidelity/lo-check.mts --artifacts <dir>` |
| L15, L16 | `fixtures/pptx/real-app-checks.md` | PowerPoint opens without repair, Google Slides imports, you sign off the decks beside the LibreOffice render | the ten decks of `node scripts/fidelity-core/lo-check.mjs --export-pptx --png --out <dir> ...` (the command is in the ledger) |
| L3 | `fixtures/docx/real-app-checks.md` | Word and Google Docs open the eight exports; eight real documents of yours import with a loss report you accept | the eight files of `npm run launch:export-docx -- <dir>`, and eight documents of your own |
| L1 | (a decision) | confirm the accepted-loss list of the DOCX plan (D7), then read the loss column of the DOCX table of `documentation/compatibility.md` against it | none |

Until a row is filled, the corresponding claim for that application is not made (sections 7.4 and 7.3 of the plan): for example, "Excel opens what Sheets saves" is not said while L9 is pending.

## 3. Checks that must be green first

On the commit you will bump from (`master`), all of these:

- [ ] **CI**: every job of the `CI` workflow green (Packages on Node 22 and 24, Website, Examples) and the `E2E` workflow green; look at the latest `E2E nightly` too (it is not required; it finds flakes).
- [ ] **L10 bench (release gate)**: the CI job "L10 bench" is green on the release commit on master, on Node 22 and on Node 24. 0.6.0 cannot be released unless it is; a red "L10 bench" on master blocks the release. The job stays an advisory check on pull requests (it shows red on a missed bar and is not a required check), and nothing reruns it automatically beyond the one rerun per head allowed for a known flake. If the code under test (packages, corpus generator, bench script, job) changed since the runs the record cites, refresh the record from the release commit's run before the release.
- [ ] `npm run build && npm run type-check && npm run lint && npm test` (the workflow `Publish Packages` runs build, type-check and test again before staging; lint is CI's).
- [ ] `npm run fidelity` (the three harnesses, no golden drift) and `npm run compat:check` (the compatibility page is current).
- [ ] `npm run launch:scoreboard:check` (the committed scoreboard is current: regenerate with `npm run launch:scoreboard -- --write` after the last change to a harness, a golden, the licences or `import-loss.md`).
- [ ] `npm run check:network` (library code makes no network call) and `npm run docs:scenarios:check`.
- [ ] Playwright is still 1.64.1 with the image `v1.64.1-noble` (row L19 says so).
- [ ] The licence audit (row L20): no GPL-only runtime dependency, `exceljs` in no published package, `jszip` under MIT, no new runtime dependency. If a dependency was added since, update `scripts/launch/runtime-dependencies.json` in the pull request that added it, with the reason, and read its licence.

## 4. The documents of the cut

- [ ] **CHANGELOG.md**: turn `[Unreleased]` into `[0.6.0] - <date>`. Look first at `git log v0.4.1..HEAD`: the `[Unreleased]` section still holds entries that shipped in 0.4.1 (for example the `@b32nio/spindle-io` package, which `v0.4.1` already published), and there is no `[0.4.1]` section. Sort those out before you date the section. The section "Sheets and slides fidelity" and the entry that says `exceljs` is no longer a dependency of `@b32nio/spindle-io` (a CHANGELOG note, since hosts may have relied on the transitive install) belong to 0.6.0.
- [ ] **Release notes**: edit [release-notes-draft.md](release-notes-draft.md) (the Performance section is measured on one shared box, said so; keep that sentence). `.github/release.yml` groups the merged pull requests into the notes GitHub generates; the draft is for what those do not say.
- [ ] **Claims**: README, website and the docs say what section 7.4 of the plan allows and no more. `documentation/compatibility.md` is generated (`npm run compat`); `documentation/import-loss.md` and the ids of the code are checked against each other by the scoreboard (row L18).
- [ ] **Per-app TODOs** (`documentation/docs/TODO.md`, `sheets/TODO.md`, `slides/TODO.md`) say what is left.

## 5. Bump the version (a pull request of its own)

All `@b32nio/spindle-*` packages are versioned in lockstep. The model is the commit that made 0.4.1 (`git show --stat 317a7cbc`). Find every place with `grep -rn '0\.4\.1' --include=package.json --include=*.md --include=*.tsx . | grep -v node_modules`: at the time of writing they are the root `package.json`, the nine `packages/*/package.json` (the `version` and the `^0.4.1` ranges on each other, including the `peerDependencies` of `shared` on `io`), `package-lock.json`, `documentation/README.md` ("Version"), and the version cell in `website/src/App.tsx`. Then `npm install` (updates the lock), `npm run build`, `npm test`, and let CI run on the pull request. **Do not publish from a branch**: merge the bump to `master` first.

## 6. Tag and create the GitHub Release

Creating a published GitHub Release is the single action that tags the commit **and** starts the publish workflow (`.github/workflows/publish.yml`):

```
gh release create v0.6.0 --target <the merge commit of the bump> --title "0.6.0" --notes-file <your edited notes>
```

(or the Releases page of GitHub, "Generate release notes"). The workflow runs in the protected environment `release` (it waits for a reviewer), builds, type-checks and tests the tagged commit, and then **stages** each package whose version is not yet on npm with `npm stage publish`. Staging uploads the tarball; **nothing is public yet**. `workflow_dispatch` is the manual fallback for a retry.

## 7. Approve the staged versions (publish)

With 2FA, one package at a time (`npm stage list` finds the stage ids, `npm stage view <stage-id>` shows what would go out, `npm stage approve <stage-id>` makes it live; or the "Versions" tab of each package on npmjs.com). A suggested order, so that nothing is installable before what it depends on: `@b32nio/spindle-shared`, `@b32nio/spindle-io`, then `spindle-docs-core`, `spindle-sheets-core`, `spindle-slides-core`, `spindle-transport-websocket`, then `spindle-docs-react`, `spindle-sheets-react`, `spindle-slides-react`. Look at each `npm stage view` before you approve it; do not approve a stage you doubt. Re-running the workflow before approving submits a second stage for the same version (harmless: approve one).

## 8. After

- [ ] `npm view @b32nio/spindle-io@0.6.0 version` for each package; install them in an empty directory and open a workbook and a deck (a smoke test of what a host gets).
- [ ] The website redeploys on a push to `master` that touches `website/**` or `documentation/**`; `deploy-website.yml` can be run by hand. Check the compatibility page on the site.
- [ ] Say in the release notes which rows were waived, if any, and that the real-application checks are the ledgers' (so a user knows what has been verified by whom).

## Blocking items

- **PERF-L10-MILLION-CELL (was a launch blocker for 0.6.0; row L10 is met in CI).** The CI job "L10 bench" (runs 49924582604, 49939552734, 49990867009 and 50005083300, the same code under test) measures the million-cell file (`perf-100k-x-10`, 1,000,000 cells, 5.3 MB) on GitHub Actions runners, the median of five runs in fresh processes, on Node 22 and Node 24; the record takes each figure as the worst median of the eight jobs (the worst of the cited runs, not of every run): open end to end 3.1 s against 5 s (the medians range from 1.8 s to 3.1 s with the runner CPU), longest main-thread task 55 ms against 200 ms (worst single run 93 ms), peak resident size (RSS) of the measured process 559 MB against 600 MB (the thin margin: the worst single run is 567 MB, 33 MiB under the bar; the figure is MiB, about 595 MB decimal for that run, under the bar either way, but only 5 MiB under it if the bar is read as 600 decimal MB, 572 MiB). The record is a snapshot of those runs, and runs of later heads are not in it, not a live status: the job fails, and shows red on a pull request or push, when a median is over a bar, but it is not a required check on pull requests and does not update the record, and the artifacts of the cited runs are kept 90 days. The release rule: 0.6.0 cannot be released unless the job "L10 bench" is green on the release commit on master, on Node 22 and on Node 24; a red "L10 bench" on master blocks the release (a gate, listed in section 3). If the code under test changed since the cited runs, the record is refreshed from the release commit's run before the release. The 600 MB is the peak process RSS, including the process's own baseline; it is not the editor's cell-count cap (`memoryBudget`). The job measures a plain-sheet file in Node, not a browser, and not a file with merges, filters or array formulas (those sheets are still held as chunks).
- **SAFETY-L11-DOTDOT-NAMES (fixed; no longer a blocker).** A zip entry named with `..` or `.` (or an empty segment, a name another entry has, or a name in an overlong UTF-8 form) used to be read, not refused, in XLSX, PPTX and DOCX, because the zip reader resolved the name before the importer's check (and, with no `Buffer`, as in a browser, read an overlong `C0 AE` as `.`), and it could replace a real part that preceded it in the archive. The importers now read the names as the file writes them (central directory, local header, Unicode-path field) before the zip library loads it, decode them strictly, and refuse the whole archive with the named `ImportError` (`corrupt`, a part with an invalid path); the matrix runs the overlong shapes in both decode paths. Row L11 reads met from the regenerated matrix: every applicable cell ends as expected (136 of 136, `docs/launch/safety-probes.md`), and every one of the 35 shipped limits has a probe that goes over it (or sits at it) with a memory bound derived from the limit: the 7 of the safe zip, and the 28 reader budgets (cells, rows, columns, ranges, sheets, formulas, comments, rules, opaque parts, objects, images), each over its limit by a small margin, read by the reader in a process of its own, cut at the limit and reported. A repeated entry name, a `./` prefix, an empty segment and a repeated folder entry are refused on purpose, though an earlier version opened them (see `documentation/import-loss.md`).

## What the X10 pull request did and did not do

Did: the scoreboard script and its page, the ledgers' "how to fill" headers and their LibreOffice columns (the only column an agent can fill), the benchmark figures, the licence re-audit, the check of the loss ids against `import-loss.md`, this page. Did not: open any file in Excel, PowerPoint, Word or a Google app; waive anything; bump a version; tag; create a release; stage or publish a package; change product code or a dependency.
