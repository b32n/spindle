import type { ReportFile } from '../../../../../scripts/fidelity-core/report';
import {
  exceptionStats,
  ledgerMeasured,
  ledgerStats,
  parityMeasured,
  parityStats,
  partsMappedMeasured,
  partsMappedShare,
  partsRow,
  percent,
  roundtripStats,
  scoreRow,
  stateStats,
  unmeasuredRow,
  valuesStats,
} from '../../../../../scripts/fidelity-core/scoreboard';

const file = (id: string, extra: Partial<ReportFile> = {}): ReportFile => ({
  id,
  title: id,
  producer: 'p',
  snapshots: {},
  problems: [],
  importError: null,
  importExpectation: 'as-expected',
  warnings: [],
  loss: [],
  roundtrip: { status: 'ok', exportWarnings: [], reimportWarnings: [], diff: null },
  ...extra,
});
const diff = (total: number) => ({
  total,
  added: 0,
  removed: 0,
  changed: total,
  byField: {},
  before: {},
  after: {},
  entries: [],
  truncated: false,
});

describe('scoreboard helpers', () => {
  it('formats percentages and guards the empty case', () => {
    expect(percent(1, 3)).toBe('33.3%');
    expect(percent(0, 0)).toBe('n/a');
  });

  it('builds met, not-met and not-measured rows', () => {
    expect(scoreRow('L4', 'A', 'c', 'm', 't', true)).toEqual({
      id: 'L4',
      area: 'A',
      criterion: 'c',
      measured: 'm',
      target: 't',
      status: 'met',
    });
    expect(scoreRow('L4', 'A', 'c', 'm', 't', false).status).toBe('not-met');
    expect(unmeasuredRow('L6', 'A', 'c', 'why', 't')).toMatchObject({
      measured: 'why',
      status: 'not-measured',
    });
  });

  it('counts imports that did not end as the manifest says', () => {
    const stats = exceptionStats([
      file('a'),
      file('b', { importExpectation: 'unexpected-error' }),
      file('c', { importExpectation: 'unexpected-success' }),
    ]);
    expect(stats).toEqual({ total: 3, unexpectedErrors: ['b'], unexpectedSuccesses: ['c'] });
  });

  it('tallies round trips', () => {
    const stats = roundtripStats([
      file('clean', {
        roundtrip: { status: 'ok', exportWarnings: [], reimportWarnings: [], diff: diff(0) },
      }),
      file('dirty', {
        roundtrip: { status: 'ok', exportWarnings: [], reimportWarnings: [], diff: diff(7) },
      }),
      file('nodiff'),
      file('skipped', {
        roundtrip: {
          status: 'skipped-import-error',
          exportWarnings: [],
          reimportWarnings: [],
          diff: null,
        },
      }),
      file('exp', {
        roundtrip: { status: 'export-error', exportWarnings: [], reimportWarnings: [], diff: null },
      }),
      file('re', {
        roundtrip: {
          status: 'reimport-error',
          exportWarnings: [],
          reimportWarnings: [],
          diff: null,
        },
      }),
    ]);
    expect(stats).toEqual({
      total: 6,
      roundTripped: 3,
      filesWithDiffs: 1,
      diffs: 7,
      skipped: 1,
      failed: 2,
    });
  });

  it('tallies ledgers over the files that have one', () => {
    const ledger = (u: number) => ({
      mapped: 5,
      opaque: 1,
      dropped: 2,
      unaccounted: u,
      total: 8 + u,
      refused: 0, unaccountedParts: [],
    });
    expect(
      ledgerStats([file('a', { ledger: ledger(0) }), file('b', { ledger: ledger(3) }), file('c')])
    ).toEqual({
      files: 2,
      filesWithUnaccounted: 1,
      refusedFiles: [],
      mapped: 10,
      opaque: 2,
      dropped: 4,
      unaccounted: 3,
      refused: 0,
      total: 19,
    });
    expect(ledgerStats([])).toMatchObject({ files: 0, unaccounted: 0 });
  });

  it('tallies the refused parts and names the files that hold them', () => {
    const ledger = (refused: number, unaccounted = 0) => ({
      mapped: 4,
      opaque: 0,
      dropped: 0,
      unaccounted,
      refused,
      total: 4 + refused + unaccounted,
      unaccountedParts: [],
    });
    const files = [file('a', { ledger: ledger(0) }), file('r1', { ledger: ledger(4) }), file('r2', { ledger: ledger(2) }), file('c')];
    expect(ledgerStats(files)).toMatchObject({ files: 3, refused: 6, refusedFiles: ['r1', 'r2'], unaccounted: 0, filesWithUnaccounted: 0, total: 18 });
    expect(ledgerStats([file('a', { ledger: ledger(0) })]).refusedFiles).toEqual([]);
  });

  it('prints the unaccounted count and the refused count with the file names, one file or several', () => {
    const ledger = (refused: number, unaccounted = 0) => ({
      mapped: 4,
      opaque: 1,
      dropped: 2,
      unaccounted,
      refused,
      total: 7 + refused + unaccounted,
      unaccountedParts: [],
    });
    expect(ledgerMeasured(ledgerStats([file('a', { ledger: ledger(0) }), file('edge-no-workbook', { ledger: ledger(4) })]))).toBe(
      '0 of 18 parts unaccounted in 0 of 2 files (8 mapped, 2 opaque, 4 dropped); refused 4 parts in 1 file (edge-no-workbook, refused by design)'
    );
    expect(ledgerMeasured(ledgerStats([file('x', { ledger: ledger(3) }), file('y', { ledger: ledger(2, 1) })]))).toBe(
      '1 of 20 parts unaccounted in 1 of 2 files (8 mapped, 2 opaque, 4 dropped); refused 5 parts in 2 files (x, y, refused by design)'
    );
    expect(ledgerMeasured(ledgerStats([file('a', { ledger: ledger(0) })]))).toBe(
      '0 of 7 parts unaccounted in 0 of 1 files (4 mapped, 1 opaque, 2 dropped); refused 0 parts in 0 files'
    );
  });

  it('tallies values over all files or a chosen few', () => {
    const v = (compared: number, matched: number) => ({
      status: 'ok',
      compared,
      matched,
      mismatched: compared - matched,
      firstMismatches: [],
    });
    const files = [file('a', { values: v(10, 7) }), file('b', { values: v(4, 4) }), file('c')];
    expect(valuesStats(files)).toEqual({ files: 2, compared: 14, matched: 11, mismatched: 3 });
    expect(valuesStats(files, ['a'])).toEqual({
      files: 1,
      compared: 10,
      matched: 7,
      mismatched: 3,
    });
    expect(valuesStats(files, ['zzz'])).toEqual({
      files: 0,
      compared: 0,
      matched: 0,
      mismatched: 0,
    });
  });
});

describe('rows with several parts of the bar', () => {
  const row = (parts: (boolean | undefined)[]) => partsRow('L0', 'A', 'c', 'm', 't', parts).status;

  it('is met only when every part is measured and met', () => {
    expect(row([true, true, true])).toBe('met');
    expect(row([])).toBe('met');
  });

  it('reads not-measured when a part is met and another is not measured', () => {
    expect(row([true, undefined])).toBe('not-measured');
    expect(row([undefined, true, true])).toBe('not-measured');
  });

  it('reads not-met when a part is missed, even beside a part that is not measured', () => {
    expect(row([true, false])).toBe('not-met');
    expect(row([undefined, false])).toBe('not-met');
  });

  it('keeps the row fields', () => {
    expect(partsRow('L13', 'Slides', 'crit', 'meas', 'tgt', [true, undefined])).toEqual({
      id: 'L13',
      area: 'Slides',
      criterion: 'crit',
      measured: 'meas',
      target: 'tgt',
      status: 'not-measured',
    });
  });
});

describe('parts mapped', () => {
  const ledger = (over: Partial<NonNullable<ReportFile['ledger']>>) => ({
    mapped: 0,
    opaque: 0,
    dropped: 0,
    unaccounted: 0,
    refused: 0,
    total: 0,
    unaccountedParts: [],
    ...over,
  });

  it('counts mapped and opaque parts over the parts read, and over all parts with the refused ones as not mapped', () => {
    const lg = ledgerStats([
      file('a', { ledger: ledger({ mapped: 90, opaque: 5, dropped: 5, total: 100 }) }),
      file('edge-no-presentation', { ledger: ledger({ refused: 26, total: 26 }) }),
    ]);
    expect(partsMappedShare(lg)).toEqual({ mapped: 95, ofRead: 100, ofAll: 126, refused: 26 });
    expect(partsMappedMeasured(lg)).toBe(
      'parts mapped (parts read or kept opaque; a count of package parts, not of slide elements): 95 of 100 parts (95.0%) with the 26 refused parts left out; 95 of 126 (75.4%) counting them as not mapped'
    );
  });

  it('prints n/a for a corpus without parts', () => {
    expect(partsMappedMeasured(ledgerStats([]))).toContain('0 of 0 parts (n/a)');
  });
});

describe('text parity', () => {
  const parity = (sourceRuns: number, modelRuns: number, missing = 0, extra = 0) => ({ sourceRuns, modelRuns, missing, extra });

  it('is full when every source run is in the model and nothing else is', () => {
    const p = parityStats([file('a', { textParity: parity(60, 60) }), file('b', { textParity: parity(40, 40) }), file('c')]);
    expect(p).toEqual({ files: 2, sourceRuns: 100, modelRuns: 100, missing: 0, extra: 0, full: true });
    expect(parityMeasured(p)).toBe(
      'text parity 100.0%: 100 of 100 source text runs of 2 files are in the model, 0 runs in the model that the source lacks (read from the model snapshots)'
    );
  });

  it('is not full for one missing run of a hundred, or one extra run, or a different count', () => {
    const missing = parityStats([file('a', { textParity: parity(100, 99, 1) })]);
    expect(missing.full).toBe(false);
    expect(parityMeasured(missing)).toContain('text parity 99.0%: 99 of 100');
    expect(parityStats([file('a', { textParity: parity(100, 101, 0, 1) })]).full).toBe(false);
    expect(parityStats([file('a', { textParity: parity(100, 99) })]).full).toBe(false);
  });

  it('is not measured without a file that carries the check', () => {
    const p = parityStats([file('a')]);
    expect(p.full).toBeUndefined();
    expect(parityMeasured(p)).toBe('text parity 100%: not measured (no file carries a text parity check)');
  });
});

describe('loss report states', () => {
  const item = (effect: string) => ({ id: 'x.y', label: 'l', count: 1, effect });

  it('counts the items whose effect starts with a state word', () => {
    const files = [
      file('a', { loss: [item('lost: a'), item('approximated: b'), item('kept: c')] }),
      file('b', { loss: [item('kept:'), item('Kept: c'), item('gone: d'), item('e')] }),
    ];
    expect(stateStats(files)).toEqual({ items: 7, withState: 3 });
    expect(stateStats([])).toEqual({ items: 0, withState: 0 });
  });
});
