import type { ReportFile } from './report';

/** One row of the launch-bar scoreboard (plan section 7.3). */
export interface ScoreRow {
  /** The plan's row id, e.g. `L4`. */
  id: string;
  area: string;
  criterion: string;
  /** What this run measured, as text ("3 of 46 files", "104 of 159 (65.4%)") or why it cannot be measured here. */
  measured: string;
  target: string;
  status: 'met' | 'not-met' | 'not-measured';
}

export const percent = (part: number, whole: number): string =>
  whole === 0 ? 'n/a' : `${((part / whole) * 100).toFixed(1)}%`;

export function scoreRow(
  id: string,
  area: string,
  criterion: string,
  measured: string,
  target: string,
  met: boolean
): ScoreRow {
  return { id, area, criterion, measured, target, status: met ? 'met' : 'not-met' };
}

/**
 * A row whose bar has several parts. `parts` holds one entry per part of the bar: true (measured and met), false (measured and
 * missed) or undefined (not measured here). Any miss is `not-met`; `met` needs every part measured and met, so a met part beside
 * an unmeasured one reads `not-measured`.
 */
export function partsRow(
  id: string,
  area: string,
  criterion: string,
  measured: string,
  target: string,
  parts: (boolean | undefined)[]
): ScoreRow {
  const status = parts.includes(false) ? 'not-met' : parts.includes(undefined) ? 'not-measured' : 'met';
  return { id, area, criterion, measured, target, status };
}

export function unmeasuredRow(
  id: string,
  area: string,
  criterion: string,
  why: string,
  target: string
): ScoreRow {
  return { id, area, criterion, measured: why, target, status: 'not-measured' };
}

/** Files whose import did not end as the manifest says (an unexpected throw is an uncaught exception in the importer). */
export function exceptionStats(files: ReportFile[]) {
  return {
    total: files.length,
    unexpectedErrors: files
      .filter((f) => f.importExpectation === 'unexpected-error')
      .map((f) => f.id),
    unexpectedSuccesses: files
      .filter((f) => f.importExpectation === 'unexpected-success')
      .map((f) => f.id),
  };
}

/** Why the importer refuses a corpus file by design: its `ImportError` code and a fragment of the message it gives. */
export interface DesignedRefusal {
  code: string;
  fragment: string;
}

/** The corpus files refused by design, by id (a format's table; the tests assert each against the real importer). */
export type DesignedRefusals = Readonly<Record<string, DesignedRefusal>>;

/**
 * A skipped file is refused by design only when all of this holds: the manifest expects the import error, the table names the
 * file, and the file was refused with that code and a message that holds that fragment. A refusal for another reason is not one.
 */
export function refusedByDesign(f: ReportFile, designed: DesignedRefusals): boolean {
  const expected = Object.prototype.hasOwnProperty.call(designed, f.id) ? designed[f.id] : undefined;
  return (
    f.roundtrip.status === 'skipped-import-error' &&
    f.importExpectation === 'as-expected' &&
    expected !== undefined &&
    f.importErrorCode === expected.code &&
    (f.importError ?? '').includes(expected.fragment)
  );
}

/**
 * Round-trip tallies: files that round-tripped, how many differ, the difference total, and failures. A skipped file is counted
 * `refused` when `designed` names it and it was refused for that reason, and `skipped` otherwise.
 */
export function roundtripStats(files: ReportFile[], designed: DesignedRefusals = {}) {
  const ok = files.filter((f) => f.roundtrip.status === 'ok');
  const diffTotals = ok.map((f) => f.roundtrip.diff?.total ?? 0);
  const skipped = files.filter((f) => f.roundtrip.status === 'skipped-import-error');
  const refused = skipped.filter((f) => refusedByDesign(f, designed));
  return {
    total: files.length,
    roundTripped: ok.length,
    filesWithDiffs: diffTotals.filter((n) => n > 0).length,
    diffs: diffTotals.reduce((a, b) => a + b, 0),
    skipped: skipped.length - refused.length,
    /** The files refused by design, by id. */
    refusedFiles: refused.map((f) => f.id),
    failed: files.filter(
      (f) => f.roundtrip.status === 'export-error' || f.roundtrip.status === 'reimport-error'
    ).length,
  };
}

/**
 * The round-trip half of a row's "measured" text: the differences on the files that round-tripped, the files refused by design
 * by name, the other skips and the failures, and the inclusive figure over every file of the corpus.
 */
export function roundtripMeasured(rt: ReturnType<typeof roundtripStats>): string {
  const refused = rt.refusedFiles.length;
  return (
    `${rt.diffs} differences in ${rt.filesWithDiffs} of ${rt.roundTripped} round-tripped files; ` +
    `${refused} refused by design${refused > 0 ? ` (${rt.refusedFiles.join(', ')})` : ''}, ${rt.skipped} skipped (import error), ${rt.failed} failed; ` +
    `inclusive: ${rt.diffs} differences over all ${rt.total} files with ${refused} refused`
  );
}

/** The round-trip bar: no differences on the files that import, no failure, and no skip other than a refusal by design. */
export const roundtripMet = (rt: ReturnType<typeof roundtripStats>): boolean => rt.diffs === 0 && rt.failed === 0 && rt.skipped === 0;

/** Ledger tallies over the files that have one. */
export function ledgerStats(files: ReportFile[]) {
  const ledgers = files.flatMap((f) => (f.ledger ? [f.ledger] : []));
  const sum = (key: 'mapped' | 'opaque' | 'dropped' | 'unaccounted' | 'refused' | 'total') =>
    ledgers.reduce((n, l) => n + l[key], 0);
  return {
    files: ledgers.length,
    filesWithUnaccounted: ledgers.filter((l) => l.unaccounted > 0).length,
    /** The files whose parts are refused by design, by id. */
    refusedFiles: files.filter((f) => f.ledger && f.ledger.refused > 0).map((f) => f.id),
    mapped: sum('mapped'),
    opaque: sum('opaque'),
    dropped: sum('dropped'),
    unaccounted: sum('unaccounted'),
    refused: sum('refused'),
    total: sum('total'),
  };
}

/** The ledger half of a scoreboard row's "measured" text: the unaccounted count and, beside it, the refused count with the files. */
export function ledgerMeasured(lg: ReturnType<typeof ledgerStats>): string {
  const refusedIn = lg.refusedFiles.length;
  return (
    `${lg.unaccounted} of ${lg.total} parts unaccounted in ${lg.filesWithUnaccounted} of ${lg.files} files (${lg.mapped} mapped, ${lg.opaque} opaque, ${lg.dropped} dropped); ` +
    `refused ${lg.refused} parts in ${refusedIn} ${refusedIn === 1 ? 'file' : 'files'}${refusedIn > 0 ? ` (${lg.refusedFiles.join(', ')}, refused by design)` : ''}`
  );
}

/**
 * The ledger counted as a share of parts. A part is "mapped" here when the reader reads it or keeps it as an opaque part (the
 * ledger's `mapped` and `opaque`). The verdict figure leaves the parts refused by design out of the denominator (nothing was read
 * of them); the inclusive figure counts them as not mapped. This is a count of package parts, not of slide elements.
 */
export function partsMappedShare(lg: ReturnType<typeof ledgerStats>) {
  const mapped = lg.mapped + lg.opaque;
  return { mapped, ofRead: lg.total - lg.refused, ofAll: lg.total, refused: lg.refused };
}

export function partsMappedMeasured(lg: ReturnType<typeof ledgerStats>): string {
  const s = partsMappedShare(lg);
  return (
    `parts mapped (parts read or kept opaque; a count of package parts, not of slide elements): ${s.mapped} of ${s.ofRead} parts (${percent(s.mapped, s.ofRead)}) with the ${s.refused} refused parts left out; ` +
    `${s.mapped} of ${s.ofAll} (${percent(s.mapped, s.ofAll)}) counting them as not mapped`
  );
}

/** Text parity tallies over the files that have a check. */
export function parityStats(files: ReportFile[]) {
  const checks = files.flatMap((f) => (f.textParity ? [f.textParity] : []));
  const sum = (key: keyof NonNullable<ReportFile['textParity']>) => checks.reduce((n, c) => n + c[key], 0);
  const sourceRuns = sum('sourceRuns');
  const missing = sum('missing');
  const extra = sum('extra');
  return {
    files: checks.length,
    sourceRuns,
    modelRuns: sum('modelRuns'),
    missing,
    extra,
    /** True when every source run is in the model and the model holds no other. Undefined when no file was checked. */
    full: checks.length === 0 ? undefined : missing === 0 && extra === 0 && sum('modelRuns') === sourceRuns,
  };
}

export function parityMeasured(p: ReturnType<typeof parityStats>): string {
  return p.files === 0
    ? 'text parity 100%: not measured (no file carries a text parity check)'
    : `text parity ${percent(p.sourceRuns - p.missing, p.sourceRuns)}: ${p.sourceRuns - p.missing} of ${p.sourceRuns} source text runs of ${p.files} files are in the model, ${p.extra} runs in the model that the source lacks (read from the model snapshots)`;
}

/** The least share of slide elements that must be editable or opaque (launch row L13). */
export const MAPPING_BAR_PERCENT = 95;
/** How many unmapped kinds, files and no-model files the row text names before it says how many more there are. */
const MAPPING_LISTED = 8;

/**
 * Element mapping tallies over the files that have a check. Only files with a model count toward the share: a file the importer
 * refuses (or cannot read) has no model, so its source elements are listed apart (`noModel`) and never enter the denominator.
 * `met` is undefined when no element was counted, and otherwise holds the bar exactly: (editable + opaque) / source >= 95%, compared in integers.
 */
export function mappingStats(files: ReportFile[]) {
  const checked = files.flatMap((f) => (f.elementMapping ? [{ id: f.id, m: f.elementMapping }] : []));
  const counted = checked.filter((c) => c.m.hasModel);
  const sum = (key: 'source' | 'editable' | 'opaque') => counted.reduce((n, c) => n + c.m[key], 0);
  const source = sum('source');
  const mapped = sum('editable') + sum('opaque');
  const unmapped = new Map<string, Array<{ id: string; count: number }>>();
  for (const c of counted)
    for (const [kind, count] of Object.entries(c.m.unmapped))
      unmapped.set(kind, [...(unmapped.get(kind) ?? []), { id: c.id, count }]);
  const shares = counted
    .filter((c) => c.m.source > 0)
    .map((c) => ({ id: c.id, mapped: c.m.editable + c.m.opaque, source: c.m.source }))
    .sort((a, b) => a.mapped * b.source - b.mapped * a.source || a.id.localeCompare(b.id));
  return {
    files: counted.length,
    source,
    editable: sum('editable'),
    opaque: sum('opaque'),
    mapped,
    unmapped: [...unmapped.entries()].sort(([a], [b]) => a.localeCompare(b)).map(([kind, where]) => ({ kind, where, count: where.reduce((n, w) => n + w.count, 0) })),
    worst: shares[0],
    alternate: { blocks: counted.reduce((n, c) => n + c.m.alternate.blocks, 0), withFallback: counted.reduce((n, c) => n + c.m.alternate.withFallback, 0) },
    warned: counted.filter((c) => Object.keys(c.m.unmapped).length > 0 && c.m.warnings > 0).map((c) => ({ id: c.id, warnings: c.m.warnings })),
    noModel: checked.filter((c) => !c.m.hasModel).map((c) => ({ id: c.id, source: c.m.source })),
    met: source === 0 ? undefined : mapped * 100 >= source * MAPPING_BAR_PERCENT,
  };
}

export function mappingMeasured(m: ReturnType<typeof mappingStats>): string {
  if (m.source === 0) return `element mapping >= ${MAPPING_BAR_PERCENT}%: not measured (no slide element was counted)`;
  const more = (n: number): string => (n > MAPPING_LISTED ? `, and ${n - MAPPING_LISTED} more` : '');
  // (with a source element counted there is a file with a share)
  const worst = m.worst as NonNullable<typeof m.worst>;
  const unmapped = m.unmapped.map((u) => `${u.count} ${u.kind} (${u.where.map((w) => `${w.id}: ${w.count}`).join(', ')})`);
  return (
    `element mapping ${percent(m.mapped, m.source)} (bar >= ${MAPPING_BAR_PERCENT}%): ${m.mapped} of ${m.source} slide elements of ${m.files} files are editable (${m.editable}) or kept opaque (${m.opaque}); ` +
    `unmapped ${m.source - m.mapped}${unmapped.length > 0 ? `: ${unmapped.slice(0, MAPPING_LISTED).join('; ')}${more(unmapped.length)}` : ''}; ` +
    `worst file ${worst.id} at ${percent(worst.mapped, worst.source)}; ` +
    `not counted, outside the share, no model (${m.noModel.length} ${m.noModel.length === 1 ? 'file' : 'files'}): ${m.noModel.length > 0 ? `${m.noModel.slice(0, MAPPING_LISTED).map((n) => `${n.id} ${n.source} elements`).join(', ')}${more(m.noModel.length)}` : 'none'}; ` +
    `${m.warned.length > 0 ? `the unmapped elements of ${m.warned.map((w) => `${w.id} (${w.warnings} ${w.warnings === 1 ? 'warning' : 'warnings'})`).join(', ')} are warned on import and are not items of the loss report; ` : ''}` +
    'the source elements are counted from the slide XML by a walker of the harness, not by the importer (shapes, pictures, tables, charts, SmartArt, OLE objects, connectors, content parts, and each group and every element in it; slides only, not layouts, masters or notes); ' +
    'the match is per slide by the count of each element kind, not per element (a dropped shape and an invented one of the same kind on a slide balance), and a picture counts as editable or opaque interchangeably; ' +
    `alternate content is counted once, by the branch the importer's own tree walk takes (${m.alternate.blocks} alternate content blocks on the corpus, ${m.alternate.withFallback} with a fallback), so for that choice the count is not independent of the importer`
  );
}

/** A unit test cited as the evidence for a loss id, with whether the test was found in its file. */
export interface CitedTest {
  id: string;
  file: string;
  test: string;
  found: boolean;
}

/**
 * Per-item loss check tallies (launch row L8), over the two reports a file has: the inspect report (`loss`, the one of the goldens) and the import
 * report (`importLoss`, what the import itself returns: the detector's items and the ones only the import tells). Any finding in either makes `met`
 * false. With none, `met` is true only when every loss id that occurs in either report of the files is covered by evidence: `claimed` (a claim reads
 * its construct from the package) or a cited unit test that is found in its file (`tests`). An id that occurs and has neither is a report item
 * nothing checks against its source, and the row is then not measured (`met` undefined), as it is when no file had a construct to check or when a
 * cited test is gone. A finding is a construct missing from its file's report, one in it with the wrong state word, or an item with no construct
 * behind it. `candidateOnly` lists the items (file and id) that were read against a candidate in the package and not against the construct itself.
 *
 * `catalogue` is every loss id the code can report for the format, `claimed` the ids the claims cover, `tests` the cited tests and `importClaimed` the ids whose construct is also looked up in the import report; all are given, not typed here.
 */
export function lossCheckStats(files: ReportFile[], claimed: readonly string[], catalogue: readonly string[], tests: readonly CitedTest[] = [], importClaimed: readonly string[] = []) {
  const checks = files.flatMap((f) => [
    ...(f.lossCheck ? [{ id: f.id, c: f.lossCheck }] : []),
    ...(f.importLossCheck ? [{ id: `${f.id} (import report)`, c: f.importLossCheck }] : []),
  ]);
  const findings = checks.flatMap(({ id, c }) => c.findings.map((f) => ({ file: id, ...f })));
  const checked = checks.reduce((n, { c }) => n + c.checked, 0);
  const byClaim = new Set(claimed);
  const cited = tests.filter((t) => t.found);
  const byTest = new Set(cited.map((t) => t.id));
  const covered = new Set([...byClaim, ...byTest]);
  const inspectItems = files.flatMap((f) => f.loss);
  const importItems = files.flatMap((f) => f.importLoss ?? []);
  const items = [...inspectItems, ...importItems];
  const occurring = [...new Set(items.map((i) => i.id))].sort();
  const inspectIds = new Set(inspectItems.map((i) => i.id));
  const importIds = new Set(importItems.map((i) => i.id));
  const unclaimed = occurring.filter((id) => !covered.has(id));
  return {
    files: files.filter((f) => f.lossCheck).length,
    importFiles: files.filter((f) => f.importLossCheck).length,
    checked,
    reported: checks.reduce((n, { c }) => n + c.reported, 0),
    absent: findings.filter((f) => f.problem === 'absent'),
    wrongState: findings.filter((f) => f.problem === 'state'),
    phantom: findings.filter((f) => f.problem === 'phantom'),
    catalogue: catalogue.length,
    claimed: catalogue.filter((id) => covered.has(id)).length,
    occurring: occurring.length,
    /** The ids whose construct is looked up in the import report as well (the claims made for it). */
    importClaimed: [...importClaimed],
    /** The occurring ids that only the import report has. */
    importOnly: occurring.filter((id) => !inspectIds.has(id)),
    /** The occurring ids that only the full-detail inspect report has (none of the import reports carries them), and the ones of them with an item that is `lost`. */
    inspectOnly: occurring.filter((id) => !importIds.has(id)),
    inspectOnlyLost: occurring.filter((id) => !importIds.has(id) && inspectItems.some((i) => i.id === id && /^lost: /.test(i.effect))),
    /** The occurring ids by the kind of evidence that covers each (a claim first). */
    byClaim: occurring.filter((id) => byClaim.has(id)),
    byTest: cited.filter((t) => !byClaim.has(t.id) && occurring.includes(t.id)),
    missingTests: tests.filter((t) => !t.found),
    inspectItems: inspectItems.length,
    importItems: importItems.length,
    reportItems: items.length,
    candidateOnly: [...new Set(checks.flatMap(({ id, c }) => (c.candidateOnly ?? []).map((i) => `${id.replace(' (import report)', '')}: ${i}`)))].sort(),
    unclaimed,
    unclaimedItems: items.filter((i) => !covered.has(i.id)).length,
    met: findings.length > 0 ? false : checked === 0 || unclaimed.length > 0 ? undefined : true,
  };
}

export function lossCheckMeasured(lc: ReturnType<typeof lossCheckStats>): string {
  const scope =
    'scope: two reports are read for each file, the inspect report (inspectXlsx with every detail: the one of the goldens) and the import report (what importFromXlsx returns: the detector\'s items of the import dialog and the items only the import tells). ' +
    'Every loss id that occurs in either has one kind of evidence. A corpus claim finds the construct in the package by rules of the harness\'s own (part names, element and attribute names, the relationships between parts, the cell formats the sheets use, the function names of formulas against the editor\'s function catalogue, the limits the catalogue documents), and not by the loss detector or the importer, and looks it up in the report; ' +
    'for the inspect report both ways (a construct in the package must be in the report, an item in the report must have a construct or a candidate in the package), for the import report the ids of the claims made for it (' + `${lc.importClaimed.join(', ')}; ${lc.importOnly.length > 0 ? `of them ${lc.importOnly.join(', ')} occur only in the import reports` : 'none of them occurs only in the import reports'}` + ') both ways and every other item of it one way (it must have its construct and its state word), because the import report does not carry the ids the inspect report adds at full detail (' + `${lc.inspectOnly.length} loss ids occur only in the inspect reports and never in an import report, ${lc.inspectOnlyLost.length} of them with a lost item${lc.inspectOnlyLost.length > 0 ? ` (${lc.inspectOnlyLost.slice(0, MAPPING_LISTED).join(', ')}${lc.inspectOnlyLost.length > MAPPING_LISTED ? ', and others' : ''})` : ''}: the import report is not read for them at all; of the ids it does carry, only the ${lc.importClaimed.length} with import claims of their own are checked in both directions, and for any other an item that is dropped from it is not caught` + '); ' +
    'where an item depends on what the editor\'s parser accepts (a formula nested deeper than it reads, a name that uses a name it cannot calculate) the claim finds the cases the file shows (an unknown function, a table reference, another workbook) and reads the other items against a candidate in the package (a rule, a validation, a name, a formula) only; ' +
    'a unit test is cited where the decision is a cost model the package cannot show (what an SVG or a chart costs to paint), the scoreboard finds the named test in its file, and a corpus check still tells an item for which the package holds no candidate';
  if (lc.checked === 0 && lc.met === undefined) return `every lost or kept item appears in the loss report with its state: not measured (no file has a construct the check looks for); ${scope}`;
  const list = (items: Array<{ file: string; construct: string; detail: string }>): string => items.slice(0, MAPPING_LISTED).map((f) => `${f.file}: ${f.construct} (${f.detail})`).join('; ') + (items.length > MAPPING_LISTED ? `; and ${items.length - MAPPING_LISTED} more` : '');
  const bad = lc.absent.length + lc.wrongState.length + lc.phantom.length;
  const evidence =
    `evidence of the ${lc.occurring} loss ids that occur on the corpus: ${lc.byClaim.length} by a corpus claim (${lc.byClaim.join(', ')}), ` +
    `${lc.byTest.length} by a cited unit test${lc.byTest.length > 0 ? ` (${lc.byTest.map((t) => `${t.id}: ${t.file}, "${t.test}"`).join('; ')})` : ''}, ${lc.unclaimed.length} by none`;
  const gap =
    lc.unclaimed.length === 0
      ? `every loss id that occurs on the corpus has evidence; ${evidence}`
      : `${lc.unclaimed.length} loss ids occur on the corpus without evidence (${lc.unclaimedItems} of ${lc.reportItems} report items): ${lc.unclaimed.join(', ')}; ${evidence}`;
  const gone = lc.missingTests.length > 0 ? `; ${lc.missingTests.length} cited unit tests not found in their file: ${lc.missingTests.map((t) => `${t.id}: ${t.file}, "${t.test}"`).join('; ')}` : '';
  const weak = `${lc.candidateOnly.length} report items are checked only against a candidate in the package and not against an exact construct (${lc.candidateOnly.join(', ')})`;
  return (
    `every lost or kept item appears in the loss report with its state: ${lc.claimed} of ${lc.catalogue} loss ids are covered by a check, and ${lc.occurring} loss ids occur in the reports of the corpus (${lc.inspectItems} items of the inspect reports and ${lc.importItems} items of the import reports, ${lc.reportItems} in all); ` +
    `${lc.reported} of ${lc.checked} constructs found in the source packages of ${lc.files} files are in the loss report of their file with a state word the catalogue gives them (` +
    `${lc.absent.length} missing from the report${lc.absent.length > 0 ? ` (${list(lc.absent)})` : ''}, ${lc.wrongState.length} with another state${lc.wrongState.length > 0 ? ` (${list(lc.wrongState)})` : ''}, ` +
    `${lc.phantom.length} items in a report with no such construct in the source${lc.phantom.length > 0 ? ` (${list(lc.phantom)})` : ''}${bad === 0 ? '' : `; ${bad} findings`}); ${gap}${gone}; ${weak}; ${scope}`
  );
}

/** Loss report items whose effect starts with its state word (`lost`, `approximated` or `kept`), over every file. */
export function stateStats(files: ReportFile[]) {
  const items = files.flatMap((f) => [...f.loss, ...(f.importLoss ?? [])]);
  return { items: items.length, withState: items.filter((i) => /^(lost|approximated|kept): \S/.test(i.effect)).length };
}

/** Values tallies, over every file or only the given fixture ids. */
export function valuesStats(files: ReportFile[], ids?: string[]) {
  const picked = files.flatMap((f) => (f.values && (!ids || ids.includes(f.id)) ? [f.values] : []));
  const sum = (key: 'compared' | 'matched' | 'mismatched') =>
    picked.reduce((n, v) => n + v[key], 0);
  return {
    files: picked.length,
    compared: sum('compared'),
    matched: sum('matched'),
    mismatched: sum('mismatched'),
  };
}
