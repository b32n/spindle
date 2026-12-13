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

/** Round-trip tallies: files that round-tripped, how many differ, the difference total, and failures. */
export function roundtripStats(files: ReportFile[]) {
  const ok = files.filter((f) => f.roundtrip.status === 'ok');
  const diffTotals = ok.map((f) => f.roundtrip.diff?.total ?? 0);
  return {
    total: files.length,
    roundTripped: ok.length,
    filesWithDiffs: diffTotals.filter((n) => n > 0).length,
    diffs: diffTotals.reduce((a, b) => a + b, 0),
    skipped: files.filter((f) => f.roundtrip.status === 'skipped-import-error').length,
    failed: files.filter(
      (f) => f.roundtrip.status === 'export-error' || f.roundtrip.status === 'reimport-error'
    ).length,
  };
}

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

/** Loss report items whose effect starts with its state word (`lost`, `approximated` or `kept`), over every file. */
export function stateStats(files: ReportFile[]) {
  const items = files.flatMap((f) => f.loss);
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
