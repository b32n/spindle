/**
 * The launch-bar scoreboard (plan section 7.3, rows L1 to L20), printed from what the repository can measure and nothing else.
 *
 *   npm run launch:scoreboard                   run the three fidelity harnesses (needs `npm run build`) and print the table
 *   npm run launch:scoreboard -- --write        rewrite docs/launch/launch-readiness.md
 *   npm run launch:scoreboard -- --check        the same, into memory: exit 1 when the committed page differs
 *   npm run launch:scoreboard -- --xlsx f.json --pptx g.json --docx h.json    use reports a harness already wrote (`--report json --report-out`)
 *                                               instead of running it (CI passes the files of its own fidelity steps)
 *   npm run launch:scoreboard -- --probes p.json    use the output of `scripts/launch/probes.ts` (L6 round trip, L11 hostile files) instead of running it
 *
 * A row that needs a real application (Excel, PowerPoint, Word, the Google apps) or a decision of the maintainer is printed as
 * `pending: Bharat`; a row this command cannot measure is `not measured`. Neither is ever filled in by a guess, and a row that misses its
 * target says so with its number: `not met`. No timestamps and no run ids: the same tree gives the same text.
 */
import { spawnSync } from 'node:child_process';
import { mkdtempSync, readFileSync, readdirSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { runHarness, type FormatKey } from '../compat-page/cli';
import { getAllFunctionDocs } from '../../packages/sheets-core/src/formula-parser/functions/catalog';
import type { FidelityReport, ReportFile } from '../fidelity-core/report';
import { percent, roundtripStats as docxRoundtripStats } from '../fidelity-core/scoreboard';
import { ROUNDTRIP_EXCEPTIONS, exceptionStats as roundtripExceptionStats } from '../docx-fidelity/exceptions';
import { BENCHMARK_PATH, l10Row, l17Row, parseBenchmarkRecord, type BenchmarkRecord } from './benchmark';
import { readConformance, type Conformance } from './conformance';
import type { Probes } from './probes';
import { renderRoundtripPage, roundtripStats } from './roundtrip';
import { SAFETY_FORMATS, limitCoverage, renderSafetyPage, safetyComplete, safetyStats, shadowImpact, TIME_BOUND_MS, BUDGET_TIME_BOUND_MS, MEMORY_BOUND_BYTES } from './safety';
import { auditLicences, readPublished, readRuntime, type LicenceAudit } from './licences';
import { reconcileRepository, type LossReconciliation } from './loss-ids';

export const LAUNCH_PAGE_PATH = 'docs/launch/launch-readiness.md';
export const BASELINE_PATH = 'scripts/launch/runtime-dependencies.json';
export const SCENARIOS_PATH = 'docs/testing/scenarios.md';
export const SAFETY_PAGE_PATH = 'docs/launch/safety-probes.md';
export const ROUNDTRIP_PAGE_PATH = 'docs/launch/number-format-roundtrip.md';

export type LaunchStatus = 'met' | 'not met' | 'not measured' | 'pending: Bharat';

export interface LaunchRow {
  id: string;
  area: string;
  criterion: string;
  target: string;
  measured: string;
  status: LaunchStatus;
  /** For a pending row: what Bharat does. For a row that is not met: the measurement that is missing. */
  next?: string;
}

export interface Inputs {
  reports: Record<FormatKey, FidelityReport>;
  conformance: Conformance;
  /** The run-time probes of L6 (the round trip of the codes) and L11 (the hostile files). */
  probes: Probes;
  licences: LicenceAudit;
  loss: LossReconciliation;
  /** The hand-recorded timings of L10 and L17. */
  benchmarks: BenchmarkRecord;
  /** The catalog's function count (what the engine has, whatever the tables cover). */
  functions: number;
  playwright: { range: string; installed: string; images: string[] };
  /** Rows `*-GAP-01` of the scenario map: id and title. */
  scenarioGaps: Array<{ id: string; title: string }>;
  networkCheckOk: boolean;
  version: string;
}

const KEYS: FormatKey[] = ['xlsx', 'pptx', 'docx'];

const plural = (n: number, one: string, many = `${one}s`): string => `${n} ${n === 1 ? one : many}`;

const named = (files: ReportFile[], pick: (f: ReportFile) => boolean): string =>
  files.filter(pick).map((f) => f.id).join(', ');

/** A row the harness measures, passed on as it says it (its target and criterion are the plan's wording for that format). */
function fromHarness(
  report: FidelityReport,
  id: string,
  area: string,
  target: string,
  /** The files a missed row is about, appended to what the harness says. */
  culprits?: (f: ReportFile) => boolean
): LaunchRow {
  const row = report.scoreboard.find((r) => r.id === id);
  if (!row)
    return { id, area, criterion: '', target, measured: 'the harness gave no row for this', status: 'not measured' };
  return {
    id,
    area,
    criterion: row.criterion,
    target,
    measured: row.measured + (row.status === 'not-met' && culprits && report.files.some(culprits) ? ` (${named(report.files, culprits)})` : ''),
    status: row.status === 'met' ? 'met' : row.status === 'not-met' ? 'not met' : 'not measured',
  };
}

function docxRows(report: FidelityReport): LaunchRow[] {
  const files = report.files;
  const withLoss = files.filter((f) => f.loss.length > 0);
  const stats = docxRoundtripStats(files);
  const ex = roundtripExceptionStats(files);
  return [
    {
      id: 'L1',
      area: 'Docs',
      criterion: "DOCX corpus: every file's loss report is within the accepted list of the DOCX plan (D7)",
      target: 'accepted list only',
      measured: `the harness is ${report.ok ? 'green' : 'RED'}: the loss reports of ${plural(files.length, 'file')} equal their goldens (${plural(withLoss.length, 'file')} with any loss, ${files.reduce((n, f) => n + f.loss.length, 0)} items); whether each item is on the accepted list cannot be judged here: the list (D7) is not confirmed`,
      status: 'pending: Bharat',
      next: 'Confirm the accepted-loss list (DOCX plan D7), then read the loss column of the DOCX table of the compatibility page against it.',
    },
    {
      id: 'L2',
      area: 'Docs',
      criterion: 'DOCX round-trip diff empty on the corpus (accepted exceptions listed)',
      target: '0 remaining differences; every exception one of the named list',
      measured: l2Measured(stats, ex, files),
      status: ex.remaining === 0 && ex.invalid === 0 && stats.failed === 0 ? 'met' : 'not met',
    },
  ];
}

/**
 * The L2 text: the raw differences, the part each named exception covers (with its files), the hit count, the invalid hits and the
 * remaining differences, so a new kind of difference is printed as remaining and never hides behind the list.
 */
function l2Measured(stats: ReturnType<typeof docxRoundtripStats>, ex: ReturnType<typeof roundtripExceptionStats>, files: ReportFile[]): string {
  const withDiffs = named(files, (f) => f.roundtrip.status === 'ok' && (f.roundtrip.diff?.total ?? 0) > 0);
  const covered = ex.byName.map((r) => `${r.name} ${r.hits} (${r.files.map((f) => f.id).join(', ')})`).join('; ');
  return (
    `${plural(ex.raw, 'raw difference')} in ${stats.filesWithDiffs} of ${stats.roundTripped} round-tripped files${stats.filesWithDiffs > 0 ? ` (${withDiffs})` : ''}; ` +
    `covered by the ${plural(ROUNDTRIP_EXCEPTIONS.length, 'named exception')} (${ROUNDTRIP_EXCEPTIONS.map((e) => e.name).join(', ')}): ${covered || 'none'}; ` +
    `exception hits ${ex.hits}, invalid hits ${ex.invalid}; ${plural(ex.remaining, 'difference')} remaining; ${stats.failed} failed, ${stats.skipped} skipped (import error)`
  );
}

function conformanceRows(c: Conformance, round: Probes['roundtrip'], functions: number, harness: LaunchRow, why?: string): LaunchRow[] {
  const f = c.formula;
  const fMet = f.matched / f.cases >= 0.98 && f.cases >= 400 && f.functions >= 200;
  return [
    {
      id: 'L5',
      area: 'Sheets',
      criterion: 'Conformance suite: cases over functions match the LibreOffice values; unsupported functions are listed, never `#NAME?`',
      target: '>= 400 cases, >= 98%, >= 200 functions',
      measured: `${f.matched} of ${f.cases} cases match (${percent(f.matched, f.cases)}) over ${f.functions} functions with a matching case (the engine has ${functions}); the cases that do not match: ${[...new Set(f.failing)].join(', ')}. Cached-value probe of the harness: ${harness.measured}`,
      status: fMet ? 'met' : 'not met',
    },
    l6Row(c.numberFormat, round, why),
  ];
}

/** At most this many codes that did not survive are named in the row; the page lists all of them. */
const NAMED_FAILURES = 10;

/**
 * L6: the display half (the conformance table through the formatter) and the round-trip half (the codes of the same table through the
 * exporter and the importer, `roundtrip.ts`). Met only when both are measured and met; the round-trip bar is an integer comparison.
 */
function l6Row(n: Conformance['numberFormat'], round: Probes['roundtrip'], why?: string): LaunchRow {
  const base = { id: 'L6', area: 'Sheets', criterion: 'Number-format suite: display match; codes survive a round trip', target: '>= 98%; >= 95%' };
  const displayMet = n.matched * 100 >= 98 * n.cases;
  const display = `display: ${n.matched} of ${n.cases} cases match (${percent(n.matched, n.cases)}) over ${n.codes} codes`;
  const r = roundtripStats(round);
  if (why !== undefined || r.total === 0 || r.total !== n.codes)
    return { ...base, measured: `${display}; codes that survive a round trip: not measured (${why ?? `${r.total} codes went through the exporter, the table has ${n.codes}`})`, status: 'not measured' };
  const failed = r.failed.slice(0, NAMED_FAILURES).map((x) => `${x.id} \`${x.code}\` -> ${x.after === null ? 'lost' : `\`${x.after}\``}`);
  const survived =
    `codes that survive a round trip (a workbook with the code on a cell, written by the harness, read by the importer, written by the exporter, read and written again; the code is read back from each export): ${r.identical + r.normalised} of ${r.total} (${r.percent}), ` +
    `${r.identical} identical to the source code (${r.percentIdentical}) and ${r.normalised} by a normalisation (a listed pair the editor's formatter shows the same on every sample value; a change that shows differently is not one); ` +
    `${r.failed.length === 0 ? 'every code survives' : `${r.failed.length} ${r.failed.length === 1 ? 'does' : 'do'} not survive: ${failed.join('; ')}${r.failed.length > NAMED_FAILURES ? `; ${r.failed.length - NAMED_FAILURES} more` : ''}`}; ` +
    `[the page of the round trip](number-format-roundtrip.md) lists every code that does not survive and every normalised one`;
  return { ...base, measured: `${display}; ${survived}`, status: displayMet && r.met ? 'met' : 'not met' };
}

const SAFETY: Array<{ format: FormatKey; id: string; what: string; rejected: boolean }> = [
  { format: 'xlsx', id: 'edge-encrypted', what: 'encrypted XLSX', rejected: true },
  { format: 'xlsx', id: 'edge-legacy-xls', what: 'legacy .xls', rejected: true },
  { format: 'xlsx', id: 'edge-xml-entities', what: 'XLSX with XML entities', rejected: false },
  { format: 'pptx', id: 'edge-encrypted', what: 'encrypted PPTX', rejected: true },
  { format: 'pptx', id: 'edge-legacy-ppt', what: 'legacy .ppt', rejected: true },
  { format: 'docx', id: 'edge-zip-bomb', what: 'DOCX zip bomb', rejected: true },
  { format: 'docx', id: 'edge-entity-bomb', what: 'DOCX entity bomb', rejected: false },
];

function safetyRow(reports: Record<FormatKey, FidelityReport>, probes: Probes): LaunchRow {
  const bad: string[] = [];
  for (const s of SAFETY) {
    const file = reports[s.format].files.find((f) => f.id === s.id);
    const ok =
      file !== undefined &&
      file.importExpectation === 'as-expected' &&
      (s.rejected ? file.importError !== null && file.importError !== '' : file.importError === null);
    if (!ok) bad.push(`${s.what} (${s.format}/${s.id})`);
  }
  const done = SAFETY.length - bad.length;
  const corpus = `${done} of ${SAFETY.length} probes of the corpora end as expected (rejected with a named message, or read without expanding the entities)${bad.length > 0 ? `; not as expected: ${bad.join(', ')}` : ''}`;
  const base = { id: 'L11', area: 'Sheets/Slides', criterion: 'Safety: bomb, entity, traversal, encrypted and legacy files rejected with a named message under the limits', target: 'all rejected' };
  const run = probes.safety;
  const s = safetyStats(run);
  // (a list of no limits is no list: there would be nothing to probe, and the row would read met for it)
  const listed = limitCoverage(run).total;
  if (probes.notMeasured !== undefined || !safetyComplete(run) || s.badControls.length > 0 || listed === 0)
    return {
      ...base,
      measured: `${corpus}; run-time matrix: not measured (${probes.notMeasured !== undefined ? probes.notMeasured : !safetyComplete(run) ? 'a format or a kind has no cell' : listed === 0 ? 'the probes were not given the shipped limits (none, or an empty list), so no bound is derived from one and no limit is counted' : `the control package of ${s.badControls.join(', ')} is refused, so its cells prove nothing`})`,
      // a corpus probe that failed is a real failure whatever the matrix could not say
      status: bad.length > 0 ? 'not met' : 'not measured',
    };
  const impact = shadowImpact(run);
  const matrix =
    `run-time matrix of hostile files built here with a zip writer of the harness's own and read by the real importer of each format with the shipped limits: ${s.kinds} kinds x ${SAFETY_FORMATS.length} formats (${SAFETY_FORMATS.join(', ')}), ${s.applicable} applicable cells and ${s.notApplicable} not applicable (${notApplicable(run)}); ` +
    `${s.asExpected} of ${s.applicable} end as expected (a named ImportError with a code and a message of the kind, or for the entity files a refusal or a read with no entity in the model, or for the reader budgets a cut that the reader reports and a result within the limit), ` +
    `${s.findings.length === 0 ? 'none read through or refused with an unnamed error' : `${s.findings.length} ${s.findings.length === 1 ? 'does' : 'do'} not: ${s.findings.join(', ')}`}; ` +
    `controls ${s.controlsOk} of ${s.controls} (a small valid package of each format is read); ${bounds(run)}; ` +
    (impact === '' ? '' : `${impact}; `) +
    `files the bar does not name are observed, not judged, and do not change the row (${s.observed} kinds: a symbolic link, a nested zip, 20,000 nested elements, a lone \`..\` entry); ` +
    'every cell in [the page of the safety probes](safety-probes.md)';
  const cover = limitCoverage(run);
  const failing = bad.length > 0 || s.findings.length > 0;
  const bar =
    `clause 1 (${s.asExpected} of ${s.applicable} cells as expected; traversal, bomb, entity, encrypted and legacy files evidenced in the Node and the browser decode paths) ${failing ? 'is not evidenced' : 'is evidenced'}; ` +
    `clause 2 (no import over the limits allocates beyond them): ${cover.probed.length} of ${cover.total} shipped limits are probed (${cover.probed.join(', ')})` +
    (cover.failing.length === 0 ? '' : `, of which probed with the cell failing: ${cover.failing.join(', ')}`) +
    (cover.unprobed.length === 0 ? '' : `, ${cover.unprobed.length} are not: ${cover.unprobed.join(', ')}`);
  const row = { ...base, measured: `${corpus}; ${matrix}; ${bar}` };
  if (failing) return { ...row, status: 'not met' };
  if (cover.unprobed.length > 0)
    return {
      ...row,
      status: 'not met',
      next: `L11-READER-BUDGET-PROBES: one over-limit probe per reader-budget family (${cover.unprobed.length} limits unprobed, listed on the page of the safety probes) with a memory bound derived from the limit it exceeds; the row reads met when every shipped limit is probed.`,
    };
  return { ...row, status: 'met' };
}

/**
 * What each probe is held to. A probe that exceeds a shipped limit (or sits at one) is held to a memory bound derived from that limit; the
 * others, files that exceed none, to a constant. The measured peaks vary from run to run and are not printed (the PR carries them).
 */
function bounds(run: Probes['safety']): string {
  const derived = [...new Set(run.cells.filter((c) => c.verdict !== 'not-applicable' && c.basis !== '' && !c.basis.startsWith('a constant')).map((c) => c.kind))];
  const basis = derived.map((k) => `${k}: ${run.cells.find((c) => c.kind === k && c.verdict !== 'not-applicable')?.basis}`);
  const held = run.cells.every((c) => c.verdict !== 'out-of-bounds');
  return (
    `each probe's memory growth is held to a bound, and a probe that exceeds a shipped limit or sits at one is held to one derived from that limit (a refusal made from the headers must allocate far below the limit it declares past, a package at the entry limit must stay within it, and a file over a reader budget is cut at the limit and must stay within what the limit lets the reader keep): ${basis.join('; ')}; ` +
    `every other probe (a small file that exceeds no limit) is held to a constant ${MEMORY_BOUND_BYTES / (1024 * 1024)} MB, and every probe to ${TIME_BOUND_MS / 1000} s (${BUDGET_TIME_BOUND_MS / 1000} s for a reader budget, which reads a file of up to a hundred megabytes of XML); ${held ? 'all stayed within their bounds' : 'one did not'} (growth is the peak resident size over the start of the probe, from the kernel's high-water mark restarted for each probe; the peaks vary from run to run and are in the PR, not here)`
  );
}

/** The cells that do not apply, by kind and format, with the reason; the kinds that share a reason and the formats it is for are told together (a long run of them by their first and last). */
function notApplicable(run: Probes['safety']): string {
  const na = run.cells.filter((c) => c.verdict === 'not-applicable');
  const groups = new Map<string, { kinds: string[]; formats: string[]; reason: string }>();
  for (const kind of [...new Set(na.map((c) => c.kind))]) {
    const cells = na.filter((c) => c.kind === kind);
    const formats = cells.map((c) => c.format);
    const key = `${formats.join(' and ')}: ${cells[0].detail}`;
    const group = groups.get(key) ?? { kinds: [], formats, reason: cells[0].detail };
    group.kinds.push(kind);
    groups.set(key, group);
  }
  return [...groups.values()].map((g) => `${g.kinds.length > 3 ? `${g.kinds.length} kinds (${g.kinds[0]} to ${g.kinds[g.kinds.length - 1]})` : g.kinds.join(', ')} for ${g.formats.join(' and ')}: ${g.reason}`).join('; ');
}

const pending = (id: string, area: string, criterion: string, target: string, measured: string, next: string): LaunchRow => ({
  id,
  area,
  criterion,
  target,
  measured,
  status: 'pending: Bharat',
  next,
});

function ciRow(i: Inputs): LaunchRow {
  const problems: string[] = [];
  const reds = KEYS.filter((k) => !i.reports[k].ok);
  if (reds.length > 0) problems.push(`the fidelity harness is red for ${reds.join(', ')}`);
  if (!i.networkCheckOk) problems.push('`npm run check:network` fails');
  const pinned = i.playwright.range.replace(/^[\^~]/, '');
  const images = i.playwright.images;
  const playwrightOk = pinned === i.playwright.installed && images.length > 0 && images.every((m) => m === `v${pinned}-noble`);
  if (!playwrightOk) problems.push(`Playwright is ${i.playwright.range} (installed ${i.playwright.installed}) with the images ${images.join(', ') || 'none'}`);
  if (i.scenarioGaps.length > 0)
    problems.push(`the scenario map still has ${i.scenarioGaps.map((g) => `${g.id} (${g.title})`).join('; ')}`);
  return {
    id: 'L19',
    area: 'CI',
    criterion: 'The three fidelity harnesses green; `check:network` green; Playwright 1.64.1 and its image; no remaining `*-GAP-01` for file I/O in the scenario map',
    target: 'green',
    measured:
      `harnesses ${KEYS.map((k) => `${k} ${i.reports[k].ok ? 'green' : 'red'}`).join(', ')}; check:network ${i.networkCheckOk ? 'green' : 'red'}; Playwright ${i.playwright.range} (installed ${i.playwright.installed}), CI images ${images.join(', ')}; ` +
      `scenario map: ${i.scenarioGaps.length === 0 ? 'no `*-GAP-01`' : i.scenarioGaps.map((g) => `${g.id} "${g.title}" is still there`).join('; ')}; ` +
      'Node 22 and 24 are the CI matrix and are not both observable in one local run',
    status: problems.length === 0 ? 'met' : 'not met',
  };
}

function licenceRow(a: LicenceAudit): LaunchRow {
  const failed = a.checks.filter((c) => !c.ok);
  return {
    id: 'L20',
    area: 'Supply chain',
    criterion: 'Licence audit: no GPL-only runtime dependency (jszip under MIT), exceljs removed, no new runtime dependency',
    target: 'recorded',
    measured: `${a.packages} runtime packages; ${a.checks.map((c) => `${c.ok ? 'yes' : 'NO'}: ${c.text}`).join('; ')}`,
    status: failed.length === 0 ? 'met' : 'not met',
  };
}

/** The rows L1 to L20, in order. */
export function buildRows(i: Inputs): LaunchRow[] {
  const { xlsx, pptx, docx } = i.reports;
  const l5 = fromHarness(xlsx, 'L5', 'Sheets', '>= 98%');
  const byId = new Map<string, LaunchRow>(
    [
      ...docxRows(docx),
      fromHarness(xlsx, 'L4', 'Sheets', '0'),
      ...conformanceRows(i.conformance, i.probes.roundtrip, i.functions, l5, i.probes.notMeasured),
      fromHarness(xlsx, 'L7', 'Sheets', '0 diffs', (f) => (f.roundtrip.diff?.total ?? 0) > 0),
      fromHarness(xlsx, 'L8', 'Sheets', '0 unaccounted; every item in the loss report with its state', (f) => (f.ledger?.unaccounted ?? 0) > 0),
      safetyRow(i.reports, i.probes),
      fromHarness(pptx, 'L12', 'Slides', '0'),
      fromHarness(pptx, 'L13', 'Slides', '0 unaccounted; text parity 100%; mapping >= 95%', (f) => (f.ledger?.unaccounted ?? 0) > 0),
      fromHarness(pptx, 'L14', 'Slides', '0 diffs', (f) => (f.roundtrip.diff?.total ?? 0) > 0),
      ciRow(i),
      licenceRow(i.licences),
      l10Row(i.benchmarks),
      l17Row(i.benchmarks),
      pending('L3', 'Docs', '8 Spindle-exported DOCX open in Word and Google Docs with no repair prompt; 8 real Word/Docs files import with loss within the accepted list', 'all pass', 'not run: needs Word, Google Docs and real files', 'Fill fixtures/docx/real-app-checks.md (the files and the steps are in it).'),
      pending('L9', 'Sheets', '10 Spindle-exported XLSX: Excel opens without repair; Google Sheets imports; LibreOffice converts (local)', 'all pass', 'LibreOffice (local): see fixtures/xlsx/real-app-checks.md; Excel and Google Sheets: not run', 'Fill fixtures/xlsx/real-app-checks.md (the files and the steps are in it).'),
      pending('L15', 'Slides', '10 Spindle-exported decks: PowerPoint opens without repair; Google Slides imports; LibreOffice page count = slide count', 'all pass', 'LibreOffice (local): see fixtures/pptx/real-app-checks.md; PowerPoint and Google Slides: not run', 'Fill fixtures/pptx/real-app-checks.md (the files and the steps are in it).'),
      pending('L16', 'Slides', 'Visual ledger: 10 decks side by side with the LibreOffice render, signed off by the maintainer', '10 of 10 acceptable or listed', 'not run: a manual sign-off', 'Open the exported decks and the PNGs of the LibreOffice render side by side (fixtures/pptx/real-app-checks.md) and note each deck acceptable or listed.'),
      pending('L18', 'Release', 'Version cut by the maintainer (0.6.0 recommended, SD10); CHANGELOG, import-loss.md, per-app TODO and docs updated; compatibility page generated from the harness', 'done', `the cut is not done: package.json says ${i.version}; the ids of the code and of import-loss.md ${i.loss.missingFromPage.length + i.loss.missingFromCode.length === 0 ? `agree (${i.loss.codeCount} in the code)` : `DIFFER (not in the page: ${i.loss.missingFromPage.join(', ') || 'none'}; not in the code: ${i.loss.missingFromCode.join(', ') || 'none'})`}`, 'Follow docs/launch/release-checklist.md.'),
    ].map((r) => [r.id, r])
  );
  // every row of the bar has an evaluator above (the tests assert the twenty ids)
  return Array.from({ length: 20 }, (_, n) => byId.get(`L${n + 1}`) as LaunchRow);
}

const cell = (text: string): string => text.replace(/\|/g, '\\|').replace(/\n/g, ' ');

export function renderScoreboard(rows: LaunchRow[]): string {
  const tally = (status: LaunchStatus): number => rows.filter((r) => r.status === status).length;
  const out = [
    '| Row | Area | Criterion | Target | Measured | Status |',
    '|---|---|---|---|---|---|',
    ...rows.map((r) => `| ${r.id} | ${r.area} | ${cell(r.criterion)} | ${cell(r.target)} | ${cell(r.measured)} | ${r.status} |`),
    '',
    `${tally('met')} met, ${tally('not met')} not met, ${tally('not measured')} not measured, ${tally('pending: Bharat')} pending: Bharat (of ${rows.length}).`,
  ];
  return out.join('\n');
}

export function renderPage(rows: LaunchRow[], audit: LicenceAudit): string {
  const pendingRows = rows.filter((r) => r.status === 'pending: Bharat');
  const nextRows = rows.filter((r) => r.status !== 'pending: Bharat' && r.next !== undefined);
  return [
    '# Launch readiness',
    '',
    '<!-- Generated by `npm run launch:scoreboard -- --write`; do not edit by hand. -->',
    '',
    'The launch-ready bar of the fidelity plan (section 7.3), as the repository measures it today. It is evidence, not a claim: a row is **met** only when a command in this repository measured it against its target (for the timings: a figure recorded from the benchmark commands), **not met** when it measured and missed (the number is next to the target), **not measured** when this command cannot measure it, and **pending: Bharat** when it needs a real application (Excel, PowerPoint, Word, the Google apps) or a decision that is the maintainer\'s. A script never fills in a pending row.',
    '',
    '- Regenerate: `npm run build && npm run launch:scoreboard -- --write`. Read the table without writing: `npm run launch:scoreboard`.',
    '- The rows of the three fidelity harnesses (L2, L4, L7, L8, L12 to L14), the conformance tables (L5, L6) and the checks of L11, L19 and L20 are measured by that command on the committed goldens and the committed tables. L6 adds the round trip of every code of the number-format table through the exporter and the importer ([the page of the round trip](number-format-roundtrip.md)), and L11 adds the hostile files it builds at run time and reads through the importer of each format ([the page of the safety probes](safety-probes.md)); both run the built packages (`npm run build` first). The timings (L10, L17) are read from `scripts/launch/benchmark-record.json`: the L10 figures are measured on a GitHub Actions runner by the CI job "L10 bench" (a row is met only with every figure of a CI run), the L17 figures are recorded from the benchmark command on a shared box; rerun them to refresh the record; orders of magnitude only (see [the release notes draft](release-notes-draft.md#performance)).',
    '- The checks of the release cut are in [the release checklist](release-checklist.md); the ledgers a person fills are `fixtures/xlsx/real-app-checks.md`, `fixtures/pptx/real-app-checks.md` and `fixtures/docx/real-app-checks.md`.',
    '',
    renderScoreboard(rows),
    '',
    '## Pending for Bharat',
    '',
    ...pendingRows.map((r) => `- **${r.id}**: ${r.next}`),
    '',
    ...(nextRows.length === 0 ? [] : ['## Next measurements', '', ...nextRows.map((r) => `- **${r.id}**: ${r.next}`), '']),
    '## Licence audit',
    '',
    'The method is in [documentation/dependency-licences.md](../../documentation/dependency-licences.md). The packages by licence, as each package says it:',
    '',
    '| Licence | Packages |',
    '|---|---|',
    ...audit.byLicence.map(([licence, n]) => `| ${cell(licence)} | ${n} |`),
    '',
  ].join('\n');
}

export interface LaunchIo {
  log(line: string): void;
  error(line: string): void;
  readFile(file: string): string;
  readDir(dir: string): string[];
  writeFile(file: string, text: string): void;
  /** The report of a harness run now, as the `--report json` of its command. */
  runHarness(key: FormatKey): FidelityReport;
  /** The run-time probes now: the output of `scripts/launch/probes.ts`. */
  runProbes(): Probes;
  /** Run a command in the checkout and give its standard output and exit status. */
  run(command: string, args: string[]): { stdout: string; status: number };
}

/** The bound on the whole probes child, in ms: the matrix takes about two minutes on an idle machine (the hostile files half a minute, the twenty-eight reader budgets in a process each the rest; the 5,000,001-cell file alone is fifteen seconds), and each of those is held to a bound of its own, so ten minutes is for a loaded machine and far below a CI job. */
export const PROBES_TIMEOUT_MS = 600_000;

/**
 * Run `scripts/launch/probes.ts` into a fresh temporary file and read the result back (needs `npm run build`). The child is bounded: one
 * that does not finish in `timeoutMs`, or is killed, gives probes that say they were not measured and why (the rows read 'not measured'),
 * it never hangs the scoreboard. `spawn` is the process runner (injectable for the tests).
 */
export function runProbes(root: string, spawn: typeof spawnSync = spawnSync, timeoutMs: number = PROBES_TIMEOUT_MS): Probes {
  const dir = mkdtempSync(path.join(tmpdir(), 'launch-probes-'));
  try {
    const out = path.join(dir, 'probes.json');
    // node with the tsx loader, not `npx tsx`: one process, so the kill at the bound reaches the code that is running; its temporary files
    // (the scratch directory of the probes) go under `dir`, so they are removed with it even when the child is killed
    const run = spawn(process.execPath, ['--import', 'tsx', 'scripts/launch/probes.ts', '--out', out], { cwd: root, encoding: 'utf8', maxBuffer: 256 * 1024 * 1024, timeout: timeoutMs, killSignal: 'SIGKILL', env: { ...process.env, TMPDIR: dir } });
    if (run.status === null)
      return { safety: { controls: [], cells: [] }, roundtrip: [], notMeasured: `the run-time probes did not finish (${run.error?.message ?? `killed by ${String(run.signal)}`}; bound ${timeoutMs / 1000} s)` };
    if (run.status !== 0) throw new Error(`The run-time probes failed (exit ${run.status}); run npm run build first, then npx tsx scripts/launch/probes.ts --out probes.json, to see why:\n${run.stdout}${run.stderr}`);
    return JSON.parse(readFileSync(out, 'utf8')) as Probes;
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
}

export function realIo(root: string): LaunchIo {
  return {
    log: (l) => console.log(l),
    error: (l) => console.error(l),
    readFile: (f) => readFileSync(f, 'utf8'),
    readDir: (d) => readdirSync(d),
    writeFile: (f, t) => writeFileSync(f, t),
    runHarness: (key) => runHarness(key, root),
    runProbes: () => runProbes(root),
    run: (command, args) => {
      const r = spawnSync(command, args, { cwd: root, encoding: 'utf8', maxBuffer: 256 * 1024 * 1024 });
      return { stdout: r.stdout ?? '', status: r.status ?? 1 };
    },
  };
}

export interface LaunchArgs {
  check: boolean;
  write: boolean;
  reports: Partial<Record<FormatKey, string>>;
  /** A file the probes already wrote (`--probes`). */
  probes?: string;
}

export function parseLaunchArgs(argv: string[]): LaunchArgs {
  const args: LaunchArgs = { check: false, write: false, reports: {} };
  for (let i = 0; i < argv.length; i++) {
    const arg = argv[i];
    const key = arg.replace(/^--/, '') as FormatKey;
    if (arg === '--check') args.check = true;
    else if (arg === '--write') args.write = true;
    else if (arg === '--probes') {
      const file = argv[++i];
      if (!file || file.startsWith('--')) throw new Error('--probes needs the path of a JSON file');
      args.probes = file;
    }
    else if (arg.startsWith('--') && KEYS.includes(key)) {
      const file = argv[++i];
      if (!file || file.startsWith('--')) throw new Error(`${arg} needs the path of a JSON report`);
      args.reports[key] = file;
    } else throw new Error(`Unknown argument: ${arg}`);
  }
  if (args.check && args.write) throw new Error('--check and --write cannot be used together');
  return args;
}

/** The scenario rows `X-GAP-01`: id and the title (the second cell). */
export function scenarioGaps(map: string): Array<{ id: string; title: string }> {
  return [...map.matchAll(/^\| ([A-Z]+-GAP-01) \| ([^|]*) \|/gm)].map((m) => ({ id: m[1], title: m[2].trim() }));
}

/** Every Playwright image tag the workflows use, e.g. `v1.64.1-noble`. */
export function playwrightImages(workflows: string[]): string[] {
  return [...new Set(workflows.flatMap((w) => [...w.matchAll(/mcr\.microsoft\.com\/playwright:(v[\w.-]+)/g)].map((m) => m[1])))].sort();
}

export function gather(root: string, args: LaunchArgs, io: LaunchIo): Inputs {
  const file = (rel: string): string => io.readFile(path.join(root, rel));
  const report = (key: FormatKey): FidelityReport => {
    const given = args.reports[key];
    return given === undefined ? io.runHarness(key) : (JSON.parse(io.readFile(given)) as FidelityReport);
  };
  const manifest = JSON.parse(file('package.json')) as { version: string; devDependencies: Record<string, string> };
  const published = readPublished(root);
  const runtime = readRuntime(published, (npmArgs) => io.run('npm', npmArgs).stdout);
  const workflows = io.readDir(path.join(root, '.github/workflows')).filter((f) => f.endsWith('.yml'));
  return {
    reports: { xlsx: report('xlsx'), pptx: report('pptx'), docx: report('docx') },
    conformance: readConformance(),
    probes: args.probes === undefined ? io.runProbes() : (JSON.parse(io.readFile(args.probes)) as Probes),
    licences: auditLicences(runtime, published, JSON.parse(file(BASELINE_PATH)) as string[]),
    loss: reconcileRepository(root),
    benchmarks: parseBenchmarkRecord(file(BENCHMARK_PATH)),
    functions: getAllFunctionDocs().length,
    playwright: {
      range: manifest.devDependencies['@playwright/test'],
      installed: (JSON.parse(file('node_modules/@playwright/test/package.json')) as { version: string }).version,
      images: playwrightImages(workflows.map((w) => file(`.github/workflows/${w}`))),
    },
    scenarioGaps: scenarioGaps(file(SCENARIOS_PATH)),
    networkCheckOk: io.run('node', ['scripts/check-no-network.mjs']).status === 0,
    version: manifest.version,
  };
}

/** Returns the process exit code. */
export function main(argv: string[], root: string, io: LaunchIo): number {
  let args: LaunchArgs;
  try {
    args = parseLaunchArgs(argv);
  } catch (e) {
    io.error((e as Error).message);
    return 2;
  }
  let rows: LaunchRow[];
  let pages: Array<[string, string]>;
  try {
    const inputs = gather(root, args, io);
    rows = buildRows(inputs);
    pages = [
      [LAUNCH_PAGE_PATH, renderPage(rows, inputs.licences)],
      // probes that were not measured have no pages: the rows say so, and a page of nothing is not written
      ...(inputs.probes.notMeasured === undefined
        ? ([
            [SAFETY_PAGE_PATH, renderSafetyPage(inputs.probes.safety)],
            [ROUNDTRIP_PAGE_PATH, renderRoundtripPage(inputs.probes.roundtrip)],
          ] as Array<[string, string]>)
        : []),
    ];
  } catch (e) {
    io.error((e as Error).message);
    return 2;
  }
  if (args.check) {
    const stale = pages.filter(([file, page]) => {
      try {
        return io.readFile(path.join(root, file)) !== page;
      } catch {
        return true; // a missing page is as stale as a changed one
      }
    });
    if (stale.length === 0) {
      io.log(`${pages.map(([file]) => file).join(', ')} are up to date.`);
      return 0;
    }
    io.error(`${stale.map(([file]) => file).join(', ')} ${stale.length === 1 ? 'is' : 'are'} stale; run 'npm run launch:scoreboard -- --write' and commit ${stale.length === 1 ? 'it' : 'them'}.`);
    return 1;
  }
  if (args.write) {
    for (const [file, page] of pages) io.writeFile(path.join(root, file), page);
    io.log(`Wrote ${pages.map(([file]) => file).join(', ')}.`);
    return 0;
  }
  io.log(renderScoreboard(rows));
  return 0;
}

/* istanbul ignore next -- process bootstrap: runs only when the file is executed (tsx), not when Jest imports it */
if (require.main === module) {
  const root = path.resolve(__dirname, '../..');
  process.exit(main(process.argv.slice(2), root, realIo(root)));
}
