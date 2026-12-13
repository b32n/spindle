import type { ReportFile } from '../../../../../scripts/fidelity-core/report';
import {
  exceptionStats,
  ledgerMeasured,
  ledgerStats,
  percent,
  roundtripStats,
  scoreRow,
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
