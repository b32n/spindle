import { readFileSync } from 'node:fs';
import path from 'node:path';
import type { HarnessReport } from '../fidelity-core/harness';
import type { FidelityReport, ReportFile } from '../fidelity-core/report';
import {
  exceptionStats,
  ledgerMeasured,
  ledgerStats,
  lossCheckMeasured,
  lossCheckStats,
  percent,
  partsRow,
  roundtripMeasured,
  roundtripMet,
  roundtripStats,
  scoreRow,
  stateStats,
  unmeasuredRow,
  valuesStats,
  type ScoreRow,
} from '../fidelity-core/scoreboard';
import { formatLossIds } from '../launch/loss-ids';
import { CLAIMED_IDS, IMPORT_CLAIMED_IDS, citedTests } from './loss-claims';
import { DESIGNED_REFUSALS } from './refusals';
import { XLSX_KINDS, type XlsxResult } from './run';

/** The fixture that holds the plan's 159 probe formulas (row L5's baseline). */
export const FORMULA_PROBE_IDS = ['formulas-core'];

const ROOT = path.resolve(__dirname, '..', '..');
const MAX_UNACCOUNTED_LISTED = 12;

/** A file of the repository as text, `undefined` when it is not there. */
export function readRepositoryFile(file: string): string | undefined {
  try {
    return readFileSync(path.join(ROOT, file), 'utf8');
  } catch {
    return undefined;
  }
}

export function toReportFile(o: HarnessReport<XlsxResult>['fixtures'][number]): ReportFile {
  const r = o.result;
  return {
    id: o.entry.id,
    title: o.entry.title,
    producer: o.entry.source.tool,
    snapshots: o.status,
    problems: o.problems,
    importError: r.model.importError,
    ...(r.importErrorCode === undefined ? {} : { importErrorCode: r.importErrorCode }),
    importExpectation: o.importExpectation,
    warnings: r.model.warnings,
    loss: r.loss.items,
    roundtrip: r.roundtrip,
    lossCheck: r.lossCheck,
    importLoss: r.importLoss,
    importLossCheck: r.importLossCheck,
    ledger: {
      ...r.ledger.totals,
      refused: r.ledger.totals.refused ?? 0,
      unaccountedParts: r.ledger.parts
        .filter((p) => p.status === 'unaccounted')
        .map((p) => p.name)
        .slice(0, MAX_UNACCOUNTED_LISTED),
    },
    values: {
      status: r.values.status,
      compared: r.values.compared,
      matched: r.values.matched,
      mismatched: r.values.mismatched,
      cachedOnly: r.values.cachedOnly,
      firstMismatches: r.values.firstMismatches,
    },
  };
}

/** The launch-bar rows (plan 7.3) an XLSX run can measure. L9 to L11 need other tools and are not listed. */
export function xlsxScoreboard(
  files: ReportFile[],
  catalogue: readonly string[] = formatLossIds(ROOT, 'xlsx'),
  tests: ReturnType<typeof citedTests> = citedTests(readRepositoryFile)
): ScoreRow[] {
  const ex = exceptionStats(files);
  const rt = roundtripStats(files, DESIGNED_REFUSALS);
  const lg = ledgerStats(files);
  const st = stateStats(files);
  const lc = lossCheckStats(files, CLAIMED_IDS, catalogue, tests, IMPORT_CLAIMED_IDS);
  const all = valuesStats(files);
  const probe = valuesStats(files, FORMULA_PROBE_IDS);
  const area = 'Sheets';
  const bad = ex.unexpectedErrors.length + ex.unexpectedSuccesses.length;
  return [
    scoreRow(
      'L4',
      area,
      'Corpus and edge: 0 uncaught exceptions; every edge file ends as its manifest says',
      `${bad} of ${ex.total} files${bad ? `: ${[...ex.unexpectedErrors.map((i) => `${i} threw`), ...ex.unexpectedSuccesses.map((i) => `${i} imported but should fail`)].join(', ')}` : ''}`,
      '0',
      bad === 0
    ),
    probe.compared > 0
      ? scoreRow(
          'L5',
          area,
          "Formulas match the file's cached values (probe: the 159 formulas of formulas-core; all files below)",
          `probe ${probe.matched} of ${probe.compared} (${percent(probe.matched, probe.compared)}); corpus ${all.matched} of ${all.compared} over ${all.files} files (${percent(all.matched, all.compared)})`,
          '>= 98%',
          probe.matched / probe.compared >= 0.98 && all.matched / all.compared >= 0.98
        )
      : unmeasuredRow(
          'L5',
          area,
          "Formulas match the file's cached values",
          'no probe values compared',
          '>= 98%'
        ),
    unmeasuredRow(
      'L6',
      area,
      'Number-format display match, codes survive a round trip',
      'this harness reads the values kind, which has no display strings: the display match and the round trip of the number-format codes are measured by `npm run launch:scoreboard` (row L6), not here',
      '>= 98%; >= 95%'
    ),
    scoreRow(
      'L7',
      area,
      'Round trip: no differences on the corpus (a file the importer refuses by design is counted as refused, for its tested reason, and named; any other skip or failure blocks the row)',
      roundtripMeasured(rt),
      '0',
      roundtripMet(rt)
    ),
    partsRow(
      'L8',
      area,
      'Ledger: 0 unaccounted package parts on every file (parts of a package the importer refuses by design are counted as refused and reported on their own); every lost or kept item appears in the loss report with its state',
      `${ledgerMeasured(lg)}; loss report states: ${st.withState} of ${st.items} items start with their state word (lost, approximated or kept); ${lossCheckMeasured(lc)}`,
      '0 unaccounted; every item in the loss report with its state',
      [lg.unaccounted === 0, st.items > 0 ? st.withState === st.items : undefined, lc.met]
    ),
  ];
}

export function toXlsxReport(run: HarnessReport<XlsxResult>): FidelityReport {
  const files = run.fixtures.map(toReportFile);
  return {
    format: 'XLSX',
    updateCommand: 'npm run sheets:xlsx-fidelity:update',
    ok: run.ok,
    kinds: [...XLSX_KINDS],
    orphanGoldens: run.orphanGoldens,
    files,
    scoreboard: xlsxScoreboard(files),
  };
}
