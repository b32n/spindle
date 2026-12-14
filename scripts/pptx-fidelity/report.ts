import type { HarnessReport } from '../fidelity-core/harness';
import type { FidelityReport, ReportFile } from '../fidelity-core/report';
import { exceptionStats, ledgerMeasured, ledgerStats, mappingMeasured, mappingStats, parityMeasured, parityStats, partsMappedMeasured, partsRow, roundtripMeasured, roundtripMet, roundtripStats, scoreRow, unmeasuredRow, type ScoreRow } from '../fidelity-core/scoreboard';
import { DESIGNED_REFUSALS } from './refusals';
import { PPTX_KINDS, type PptxResult } from './run';

const MAX_UNACCOUNTED_LISTED = 12;

export function toReportFile(o: HarnessReport<PptxResult>['fixtures'][number]): ReportFile {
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
    ...(r.model.textParity
      ? { textParity: { sourceRuns: r.model.textParity.sourceRuns, modelRuns: r.model.textParity.modelRuns, missing: r.model.textParity.missing.length, extra: r.model.textParity.extra.length } }
      : {}),
    elementMapping: { source: r.elementMapping.source, editable: r.elementMapping.editable, opaque: r.elementMapping.opaque, unmapped: r.elementMapping.unmapped, alternate: r.elementMapping.alternate, warnings: r.model.warnings.length, hasModel: r.model.presentation !== null },
    ledger: {
      ...r.ledger.totals,
      refused: r.ledger.totals.refused ?? 0,
      unaccountedParts: r.ledger.parts
        .filter((p) => p.status === 'unaccounted')
        .map((p) => p.name)
        .slice(0, MAX_UNACCOUNTED_LISTED),
    },
  };
}

/**
 * The launch-bar rows (plan 7.3) a PPTX run can speak to. L12 and L13 are real now that the reader exists (K9); L11 only
 * covers the stub files until the limit probes are added, and L14 is the round trip (the writer, K12). L15 to L17 need other tools (PowerPoint, Google Slides, LibreOffice) and are not listed.
 */
export function pptxScoreboard(files: ReportFile[]): ScoreRow[] {
  const area = 'Slides';
  const lg = ledgerStats(files);
  const withId = (id: string) => files.find((f) => f.id === id);
  const flagged = (id: string, lossId: string) =>
    withId(id)?.loss.some((i) => i.id === lossId) ? 'reported' : 'not reported';
  const parity = parityStats(files);
  const mapping = mappingStats(files);
  const ex = exceptionStats(files);
  const rt = roundtripStats(files, DESIGNED_REFUSALS);
  const bad = ex.unexpectedErrors.length + ex.unexpectedSuccesses.length;
  return [
    unmeasuredRow(
      'L11',
      area,
      'Safety: bomb, entity, traversal, encrypted, legacy files rejected with a named message under the limits',
      `the corpus covers the stub files only (the reader rejects them with a named message; the detector reports encrypted: ${flagged('edge-encrypted', 'pptx.encrypted')}, legacy .ppt: ${flagged('edge-legacy-ppt', 'pptx.legacyBinary')}); the zip bomb, entity, path traversal and other hostile files are built at run time and read through the importer by \`npm run launch:scoreboard\` (row L11), not by this harness`,
      'all rejected'
    ),
    scoreRow(
      'L12',
      area,
      'Corpus and edge: 0 uncaught exceptions; every edge file ends as its manifest says',
      `${bad} of ${ex.total} files${bad ? `: ${[...ex.unexpectedErrors.map((i) => `${i} threw`), ...ex.unexpectedSuccesses.map((i) => `${i} imported but should fail`)].join(', ')}` : ''}`,
      '0',
      bad === 0
    ),
    partsRow(
      'L13',
      area,
      'Ledger and text: 0 unaccounted package parts on every file (parts of a package the importer refuses by design are counted as refused and reported on their own); text parity 100% (every source text run is in the model); element mapping >= 95% editable or opaque (a count of slide elements)',
      `${ledgerMeasured(lg)}; ${partsMappedMeasured(lg)}; ${parityMeasured(parity)}; ${mappingMeasured(mapping)}`,
      '0 unaccounted; text parity 100%; mapping >= 95%',
      [lg.unaccounted === 0, parity.full, mapping.met]
    ),
    scoreRow(
      'L14',
      area,
      'Round trip: counts, positions, text, theme equal; opaque parts hash-identical (a file the importer refuses by design is counted as refused, for its tested reason, and named; any other skip or failure blocks the row)',
      roundtripMeasured(rt),
      '0 diffs',
      roundtripMet(rt)
    ),
  ];
}

export function toPptxReport(run: HarnessReport<PptxResult>): FidelityReport {
  const files = run.fixtures.map(toReportFile);
  return {
    format: 'PPTX',
    updateCommand: 'npm run slides:pptx-fidelity:update',
    ok: run.ok,
    kinds: [...PPTX_KINDS],
    orphanGoldens: run.orphanGoldens,
    files,
    scoreboard: pptxScoreboard(files),
  };
}
