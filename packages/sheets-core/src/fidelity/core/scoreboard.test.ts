import type { ReportFile } from '../../../../../scripts/fidelity-core/report';
import {
  exceptionStats,
  ledgerMeasured,
  ledgerStats,
  lossCheckMeasured,
  lossCheckStats,
  type CitedTest,
  mappingMeasured,
  mappingStats,
  parityMeasured,
  parityStats,
  partsMappedMeasured,
  partsMappedShare,
  partsRow,
  percent,
  refusedByDesign,
  roundtripMeasured,
  roundtripMet,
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
      refusedFiles: [],
      failed: 2,
    });
  });

  describe('a refusal by design', () => {
    const designed = { enc: { code: 'encrypted', fragment: 'password' } };
    const skipped = (id: string, over: Partial<ReportFile> = {}) =>
      file(id, {
        importError: 'This file is password-protected.',
        importErrorCode: 'encrypted',
        importExpectation: 'as-expected',
        roundtrip: { status: 'skipped-import-error', exportWarnings: [], reimportWarnings: [], diff: null },
        ...over,
      });

    it('counts a skipped file refused when the manifest expects the error and the code and the message are the named ones', () => {
      expect(refusedByDesign(skipped('enc'), designed)).toBe(true);
      const rt = roundtripStats([skipped('enc'), file('ok')], designed);
      expect(rt).toMatchObject({ skipped: 0, refusedFiles: ['enc'], total: 2 });
      expect(roundtripMet(rt)).toBe(true);
    });

    it.each([
      ['another code', { importErrorCode: 'corrupt' }],
      ['no code', { importErrorCode: undefined }],
      ['another message', { importError: 'The file is damaged.' }],
      ['no message', { importError: null }],
      ['a file the manifest does not expect to fail', { importExpectation: 'unexpected-error' as const }],
      ['a round trip that did not skip', { roundtrip: { status: 'export-error', exportWarnings: [], reimportWarnings: [], diff: null } as ReportFile['roundtrip'] }],
    ])('counts a skipped file skipped, and the row not met, for %s', (_, over) => {
      const f = skipped('enc', over);
      expect(refusedByDesign(f, designed)).toBe(false);
      const rt = roundtripStats([f], designed);
      expect(rt.refusedFiles).toEqual([]);
      expect(roundtripMet(rt)).toBe(false);
    });

    it('counts a skipped file that the table does not name skipped, also when its id is an object property name', () => {
      for (const id of ['other', 'constructor', 'toString']) {
        expect(refusedByDesign(skipped(id), designed)).toBe(false);
        expect(roundtripStats([skipped(id)], designed)).toMatchObject({ skipped: 1, refusedFiles: [] });
      }
      // an id that is an inherited property of the table is not a name in it, even for a file with no code and a message that matches the property's absent fragment
      const inherited = skipped('constructor', { importErrorCode: undefined, importError: 'undefined' });
      expect(refusedByDesign(inherited, designed)).toBe(false);
      // with no table (the DOCX rows) nothing is refused
      expect(roundtripStats([skipped('enc')])).toMatchObject({ skipped: 1, refusedFiles: [] });
    });

    it('blocks the bar on a difference, a failure or another skip, beside refused files', () => {
      const dirty = file('dirty', { roundtrip: { status: 'ok', exportWarnings: [], reimportWarnings: [], diff: diff(1) } });
      const failed = file('f', { roundtrip: { status: 'reimport-error', exportWarnings: [], reimportWarnings: [], diff: null } });
      expect(roundtripMet(roundtripStats([skipped('enc'), dirty], designed))).toBe(false);
      expect(roundtripMet(roundtripStats([skipped('enc'), failed], designed))).toBe(false);
      expect(roundtripMet(roundtripStats([skipped('enc'), skipped('x')], designed))).toBe(false);
    });

    it('prints the refused files by name, the other skips, and the inclusive figure', () => {
      expect(roundtripMeasured(roundtripStats([skipped('enc'), skipped('x'), file('ok')], designed))).toBe(
        '0 differences in 0 of 1 round-tripped files; 1 refused by design (enc), 1 skipped (import error), 0 failed; inclusive: 0 differences over all 3 files with 1 refused'
      );
      expect(roundtripMeasured(roundtripStats([file('ok')], designed))).toBe(
        '0 differences in 0 of 1 round-tripped files; 0 refused by design, 0 skipped (import error), 0 failed; inclusive: 0 differences over all 1 files with 0 refused'
      );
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

describe('element mapping', () => {
  type Mapping = NonNullable<ReportFile['elementMapping']>;
  const map = (source: number, editable: number, opaque = 0, unmapped: Record<string, number> = {}, hasModel = true, alternate = { blocks: 0, withFallback: 0 }, warnings = 0): Mapping => ({ source, editable, opaque, unmapped, alternate, warnings, hasModel });
  const withMap = (id: string, m: Mapping) => file(id, { elementMapping: m });

  it('sums the elements of the files with a model and counts editable and opaque elements as mapped', () => {
    const m = mappingStats([withMap('a', map(60, 55, 3, { shape: 2 })), withMap('b', map(40, 40)), file('c')]);
    expect(m).toMatchObject({ files: 2, source: 100, editable: 95, opaque: 3, mapped: 98, met: true, worst: { id: 'a', mapped: 58, source: 60 } });
    expect(m.noModel).toEqual([]);
  });

  it('meets the bar at exactly 95% and not at one element below it', () => {
    expect(mappingStats([withMap('a', map(100, 95))]).met).toBe(true);
    expect(mappingStats([withMap('a', map(100, 94, 0, { shape: 6 }))]).met).toBe(false);
    expect(mappingStats([withMap('a', map(20, 19, 0, { shape: 1 }))]).met).toBe(true);
    expect(mappingStats([withMap('a', map(1000, 949, 0, { shape: 51 }))]).met).toBe(false);
    expect(mappingStats([withMap('a', map(1000, 940, 10, { shape: 50 }))]).met).toBe(true);
    // opaque elements count as mapped too
    expect(mappingStats([withMap('a', map(100, 0, 95, { shape: 5 }))]).met).toBe(true);
  });

  it('is not measured when no element was counted, and not met by a share of a hundred percent over zero', () => {
    expect(mappingStats([]).met).toBeUndefined();
    expect(mappingStats([withMap('a', map(0, 0))]).met).toBeUndefined();
    expect(mappingStats([withMap('a', map(0, 0))]).worst).toBeUndefined();
    expect(mappingMeasured(mappingStats([withMap('a', map(0, 0))]))).toBe('element mapping >= 95%: not measured (no slide element was counted)');
  });

  it('leaves a file with no model out of the share and names it with its elements', () => {
    const m = mappingStats([withMap('a', map(10, 10)), withMap('refused', map(500, 0, 0, { shape: 500 }, false)), withMap('empty', map(0, 0, 0, {}, false))]);
    expect(m).toMatchObject({ files: 1, source: 10, mapped: 10, met: true, noModel: [{ id: 'refused', source: 500 }, { id: 'empty', source: 0 }] });
    expect(m.unmapped).toEqual([]);
    // counting the refused file would fail the bar: that is what leaving it out is for
    expect(mappingStats([withMap('a', map(10, 10)), withMap('refused', map(500, 0, 0, { shape: 500 }))]).met).toBe(false);
  });

  it('lists the unmapped elements by kind with the files, and the worst file by its share', () => {
    const m = mappingStats([
      withMap('a', map(10, 8, 0, { shape: 1, picture: 1 })),
      withMap('b', map(4, 2, 0, { shape: 1, table: 1 })),
      withMap('c', map(3, 3)),
      withMap('d', map(4, 2, 0, { shape: 2 })),
    ]);
    expect(m.unmapped).toEqual([
      { kind: 'picture', count: 1, where: [{ id: 'a', count: 1 }] },
      { kind: 'shape', count: 4, where: [{ id: 'a', count: 1 }, { id: 'b', count: 1 }, { id: 'd', count: 2 }] },
      { kind: 'table', count: 1, where: [{ id: 'b', count: 1 }] },
    ]);
    // b and d are both at 50%: the name decides, and a file with no source elements is never the worst
    expect(m.worst).toMatchObject({ id: 'b' });
    expect(mappingStats([withMap('z', map(0, 0)), withMap('y', map(2, 2))]).worst).toMatchObject({ id: 'y' });
  });

  it('prints the share, the definition, the unmapped kinds, the worst file and the files with no model', () => {
    const text = mappingMeasured(mappingStats([withMap('a', map(10, 8, 1, { shape: 1 })), withMap('refused', map(6, 0, 0, { shape: 6 }, false))]));
    expect(text).toContain('element mapping 90.0% (bar >= 95%): 9 of 10 slide elements of 1 files are editable (8) or kept opaque (1); unmapped 1: 1 shape (a: 1); worst file a at 90.0%; not counted, outside the share, no model (1 file): refused 6 elements; ');
    expect(text).toContain('counted from the slide XML by a walker of the harness, not by the importer');
    expect(text).toContain('slides only, not layouts, masters or notes');
    const clean = mappingMeasured(mappingStats([withMap('a', map(2, 2)), withMap('b', map(2, 2))]));
    expect(clean).toContain('unmapped 0; worst file a at 100.0%; not counted, outside the share, no model (0 files): none; ');
  });

  it('names every file with no model, also one with no source element', () => {
    const text = mappingMeasured(mappingStats([withMap('a', map(10, 10)), withMap('enc', map(0, 0, 0, {}, false)), withMap('none', map(6, 0, 0, { shape: 6 }, false))]));
    expect(text).toContain('no model (2 files): enc 0 elements, none 6 elements; ');
  });

  it('prints the match rule: per slide by kind counts, a picture editable or opaque, and the alternate content branch with its block counts', () => {
    const text = mappingMeasured(mappingStats([withMap('a', map(10, 10, 0, {}, true, { blocks: 3, withFallback: 1 })), withMap('b', map(2, 2, 0, {}, true, { blocks: 1, withFallback: 1 }))]));
    expect(text).toContain('the match is per slide by the count of each element kind, not per element (a dropped shape and an invented one of the same kind on a slide balance), and a picture counts as editable or opaque interchangeably; ');
    expect(text).toContain("by the branch the importer's own tree walk takes (4 alternate content blocks on the corpus, 2 with a fallback), so for that choice the count is not independent of the importer");
  });

  it('says that the unmapped elements of a file with an import warning are warned and not loss report items, only for a file with unmapped elements', () => {
    const warned = mappingStats([withMap('a', map(10, 8, 0, { shape: 2 }, true, undefined, 1)), withMap('b', map(4, 4, 0, {}, true, undefined, 3)), withMap('c', map(4, 2, 0, { shape: 2 }, true, undefined, 2)), withMap('d', map(4, 2, 0, { shape: 2 }))]);
    expect(warned.warned).toEqual([{ id: 'a', warnings: 1 }, { id: 'c', warnings: 2 }]);
    const text = mappingMeasured(warned);
    expect(text).toContain('the unmapped elements of a (1 warning), c (2 warnings) are warned on import and are not items of the loss report; ');
    expect(mappingMeasured(mappingStats([withMap('a', map(10, 10, 0, {}, true, undefined, 2))]))).not.toContain('warned on import');
  });

  it('names at most eight unmapped kinds and eight files with no model, and says how many more there are', () => {
    const kinds = Object.fromEntries(Array.from({ length: 10 }, (_, i) => [`k${i}`, 1]));
    const refused = Array.from({ length: 10 }, (_, i) => withMap(`r${i}`, map(1, 0, 0, {}, false)));
    const text = mappingMeasured(mappingStats([withMap('a', map(10, 0, 0, kinds)), ...refused]));
    expect(text).toContain('k7 (a: 1), and 2 more; ');
    expect(text).not.toContain('k8 (a: 1)');
    expect(text).toContain('r7 1 elements, and 2 more; ');
    expect(text).not.toContain('r8 1 elements');
  });
});

describe('per-item loss check', () => {
  type Check = NonNullable<ReportFile['lossCheck']>;
  const check = (checked: number, reported: number, findings: Check['findings'] = []): Check => ({ checked, reported, findings });
  const finding = (problem: 'absent' | 'state' | 'phantom', construct = 'a chart part'): Check['findings'][number] => ({ id: 'xlsx.charts', construct, problem, detail: 'kept' });
  const withCheck = (id: string, c: Check, ids: string[] = ['xlsx.charts']) => file(id, { lossCheck: c, loss: ids.map((i) => ({ id: i, label: i, count: 1, effect: 'kept: x', where: [] })) as ReportFile['loss'] });
  const CLAIMED = ['xlsx.charts', 'xlsx.tables'];
  const CATALOGUE = ['xlsx.charts', 'xlsx.tables', 'xlsx.formulas.array', 'xlsx.richText'];
  const stats = (files: ReportFile[], tests: CitedTest[] = []) => lossCheckStats(files, CLAIMED, CATALOGUE, tests);
  const cited = (id: string, found = true): CitedTest => ({ id, file: 'x/a.test.ts', test: `tells ${id}`, found });

  it('sums the constructs found and reported, and is met only when there is no finding and every id on the corpus has a claim', () => {
    const lc = stats([withCheck('a', check(3, 3)), withCheck('b', check(2, 2), ['xlsx.tables']), file('c')]);
    expect(lc).toMatchObject({ files: 2, checked: 5, reported: 5, met: true, absent: [], wrongState: [], phantom: [], unclaimed: [], unclaimedItems: 0, reportItems: 2, catalogue: 4, claimed: 2 });
  });

  it('is not measured when an id occurs on the corpus without a claim, and counts its ids and its items', () => {
    const lc = stats([withCheck('a', check(3, 3), ['xlsx.charts', 'xlsx.formulas.array', 'xlsx.richText']), withCheck('b', check(2, 2), ['xlsx.richText', 'xlsx.charts'])]);
    expect(lc.met).toBeUndefined();
    expect(lc).toMatchObject({ unclaimed: ['xlsx.formulas.array', 'xlsx.richText'], unclaimedItems: 3, reportItems: 5 });
  });

  it('is met again once every id that occurs is claimed, and an id of the catalogue that does not occur needs no claim', () => {
    const files = [withCheck('a', check(3, 3), ['xlsx.charts', 'xlsx.richText'])];
    expect(lossCheckStats(files, CLAIMED, CATALOGUE).met).toBeUndefined();
    const lc = lossCheckStats(files, [...CLAIMED, 'xlsx.richText'], CATALOGUE);
    expect(lc.met).toBe(true);
    expect(lc.claimed).toBe(3);
  });

  it('counts a claimed id that is not in the catalogue for no checked id', () => {
    expect(lossCheckStats([], ['x.one', 'xlsx.charts'], CATALOGUE).claimed).toBe(1);
  });

  it.each(['absent', 'state', 'phantom'] as const)('is not met by one %s finding, with the file name', (problem) => {
    const lc = stats([withCheck('a', check(3, 3)), withCheck('b', check(2, 1, [finding(problem)]))]);
    expect(lc.met).toBe(false);
    const list = problem === 'absent' ? lc.absent : problem === 'state' ? lc.wrongState : lc.phantom;
    expect(list).toEqual([{ file: 'b', ...finding(problem) }]);
  });

  it('is not met by a finding even when an id occurs without a claim', () => {
    expect(stats([withCheck('a', check(2, 1, [finding('absent')]), ['xlsx.charts', 'xlsx.richText'])]).met).toBe(false);
  });

  it('is not measured when no file has a construct to check, even with no findings', () => {
    expect(stats([]).met).toBeUndefined();
    expect(stats([withCheck('a', check(0, 0))]).met).toBeUndefined();
    expect(stats([file('a')]).files).toBe(0);
    expect(lossCheckMeasured(stats([withCheck('a', check(0, 0))]))).toContain(
      'with its state: not measured (no file has a construct the check looks for); scope: two reports are read for each file'
    );
  });

  it('is not met when a finding is there although nothing else was checked', () => {
    expect(stats([withCheck('a', check(1, 0, [finding('absent')]))]).met).toBe(false);
    // a phantom item alone, with no construct found in any file, is still a finding
    expect(stats([withCheck('a', check(0, 0, [finding('phantom')]))]).met).toBe(false);
  });

  it('prints the measured part, the findings by file and construct, the gap and the scope', () => {
    const text = lossCheckMeasured(stats([withCheck('a', check(4, 1, [finding('absent', 'a pivot table part'), finding('state'), finding('phantom', 'a slicer part')]), ['xlsx.charts', 'xlsx.richText'])]));
    expect(text).toContain('2 of 4 loss ids are covered by a check, and 2 loss ids occur in the reports of the corpus (2 items of the inspect reports and 0 items of the import reports, 2 in all); 1 of 4 constructs found in the source packages of 1 files are in the loss report of their file with a state word the catalogue gives them (');
    expect(text).toContain('1 missing from the report (a: a pivot table part (kept)), 1 with another state (a: a chart part (kept)), 1 items in a report with no such construct in the source (a: a slicer part (kept)); 3 findings); ');
    expect(text).toContain('1 loss ids occur on the corpus without evidence (1 of 2 report items): xlsx.richText; evidence of the 2 loss ids that occur on the corpus: 1 by a corpus claim (xlsx.charts), 0 by a cited unit test, 1 by none; 0 report items are checked only against a candidate in the package and not against an exact construct (); scope: two reports are read for each file');
    expect(text).toContain("the function names of formulas against the editor's function catalogue");
    expect(text).toContain('a unit test is cited where the decision is a cost model');
  });

  it('says that every id is checked when none is left', () => {
    expect(lossCheckMeasured(stats([withCheck('a', check(1, 1))]))).toContain(
      '); every loss id that occurs on the corpus has evidence; evidence of the 1 loss ids that occur on the corpus: 1 by a corpus claim (xlsx.charts), 0 by a cited unit test, 0 by none; 0 report items are checked only against a candidate in the package and not against an exact construct (); scope'
    );
  });

  describe('with cited unit tests', () => {
    const files = [withCheck('a', check(3, 3), ['xlsx.charts', 'xlsx.images.svgOverBudget'])];

    it('covers an id that occurs by a cited test that is found, and is met when that was the only gap', () => {
      expect(stats(files).met).toBeUndefined();
      const lc = stats(files, [cited('xlsx.images.svgOverBudget')]);
      expect(lc).toMatchObject({ met: true, unclaimed: [], byClaim: ['xlsx.charts'], missingTests: [] });
      expect(lc.byTest).toEqual([cited('xlsx.images.svgOverBudget')]);
      expect(lossCheckMeasured(lc)).toContain(
        'evidence of the 2 loss ids that occur on the corpus: 1 by a corpus claim (xlsx.charts), 1 by a cited unit test (xlsx.images.svgOverBudget: x/a.test.ts, "tells xlsx.images.svgOverBudget"), 0 by none; 0 report items are checked only against a candidate in the package and not against an exact construct (); scope'
      );
    });

    it('leaves the id uncovered, and the row not measured, when its test is gone, and says which', () => {
      const lc = stats(files, [cited('xlsx.images.svgOverBudget', false)]);
      expect(lc).toMatchObject({ met: undefined, unclaimed: ['xlsx.images.svgOverBudget'], byTest: [] });
      expect(lc.missingTests).toEqual([cited('xlsx.images.svgOverBudget', false)]);
      expect(lossCheckMeasured(lc)).toContain('; 1 cited unit tests not found in their file: xlsx.images.svgOverBudget: x/a.test.ts, "tells xlsx.images.svgOverBudget"; 0 report items are checked only against a candidate');
    });

    it('lists a cited test only for an id that occurs and has no claim, and counts an id it covers in the catalogue', () => {
      const lc = stats([withCheck('a', check(3, 3))], [cited('xlsx.charts'), cited('xlsx.richText')]);
      expect(lc.byTest).toEqual([]);
      expect(lc).toMatchObject({ met: true, claimed: 3 });
    });

    it('is not met by a finding, whatever the tests', () => {
      expect(stats([withCheck('a', check(2, 1, [finding('absent')]), ['xlsx.charts', 'xlsx.images.svgOverBudget'])], [cited('xlsx.images.svgOverBudget', false)]).met).toBe(false);
    });
  });

  describe('with the import report of each file', () => {
    const told = (id: string): ReportFile['loss'][number] => ({ id, label: id, count: 1, effect: 'kept: x', where: [] }) as ReportFile['loss'][number];
    const both = (id: string, inspect: Check, imported: Check, importIds: string[], ids: string[] = ['xlsx.charts']) => ({ ...withCheck(id, inspect, ids), importLossCheck: imported, importLoss: importIds.map(told) });
    const withImport = (files: ReportFile[]) => lossCheckStats(files, [...CLAIMED, 'xlsx.richText'], CATALOGUE, [], ['xlsx.richText']);

    it('counts the constructs, the items and the ids of both reports, and tells the ids only the import report has', () => {
      const lc = withImport([both('a', check(3, 3), check(1, 1), ['xlsx.richText', 'xlsx.charts']), both('b', check(2, 2), check(0, 0), [], ['xlsx.tables']), withCheck('c', check(1, 1))]);
      expect(lc).toMatchObject({ files: 3, importFiles: 2, checked: 7, reported: 7, met: true, occurring: 3, importOnly: ['xlsx.richText'], inspectItems: 3, importItems: 2, reportItems: 5, importClaimed: ['xlsx.richText'], unclaimed: [] });
      expect(lc.byClaim).toEqual(['xlsx.charts', 'xlsx.richText', 'xlsx.tables']);
    });

    it('is not measured for an id that only the import report has and nothing covers, and has the id and its items in the gap', () => {
      const lc = lossCheckStats([both('a', check(3, 3), check(1, 1), ['xlsx.richText'])], CLAIMED, CATALOGUE);
      expect(lc).toMatchObject({ met: undefined, unclaimed: ['xlsx.richText'], unclaimedItems: 1, reportItems: 2 });
    });

    it('is not met by a finding of the import report, which names the report with the file', () => {
      const lc = withImport([both('a', check(3, 3), check(1, 0, [finding('absent')]), ['xlsx.richText'])]);
      expect(lc.met).toBe(false);
      expect(lc.absent).toEqual([{ file: 'a (import report)', ...finding('absent') }]);
      expect(lossCheckMeasured(lc)).toContain('1 missing from the report (a (import report): a chart part (kept))');
    });

    it('counts an item read against a candidate once per file and id whichever report it is in, and says so on the row', () => {
      const weak = (c: Check, ids: string[]): Check => ({ ...c, candidateOnly: ids });
      const lc = withImport([
        both('a', weak(check(1, 1), ['xlsx.images', 'xlsx.charts']), weak(check(0, 0), ['xlsx.images']), ['xlsx.richText']),
        both('b', check(1, 1), weak(check(0, 0), ['xlsx.charts']), ['xlsx.richText']),
      ]);
      expect(lc.candidateOnly).toEqual(['a: xlsx.charts', 'a: xlsx.images', 'b: xlsx.charts']);
      expect(lossCheckMeasured(lc)).toContain('3 report items are checked only against a candidate in the package and not against an exact construct (a: xlsx.charts, a: xlsx.images, b: xlsx.charts)');
    });

    it('counts the ids that only the inspect reports have, the ones with a lost item, and says on the row that the import report is read both ways for the claimed ones only', () => {
      const lostItem = (id: string): ReportFile['loss'][number] => ({ ...told(id), effect: 'lost: x' });
      const a = { ...both('a', check(3, 3), check(1, 1), ['xlsx.richText', 'xlsx.charts'], ['xlsx.charts', 'xlsx.tables']), loss: [told('xlsx.charts'), told('xlsx.tables'), lostItem('xlsx.sparklines'), lostItem('xlsx.slicers'), lostItem('xlsx.outline'), lostItem('xlsx.rtl'), told('xlsx.print.setup')] };
      const lc = lossCheckStats([a], [...CLAIMED, 'xlsx.richText'], CATALOGUE, [], ['xlsx.richText']);
      expect(lc.inspectOnly).toEqual(['xlsx.outline', 'xlsx.print.setup', 'xlsx.rtl', 'xlsx.slicers', 'xlsx.sparklines', 'xlsx.tables']);
      expect(lc.inspectOnlyLost).toEqual(['xlsx.outline', 'xlsx.rtl', 'xlsx.slicers', 'xlsx.sparklines']);
      expect(lossCheckMeasured(lc)).toContain(
        '(6 loss ids occur only in the inspect reports and never in an import report, 4 of them with a lost item (xlsx.outline, xlsx.rtl, xlsx.slicers, xlsx.sparklines): the import report is not read for them at all; of the ids it does carry, only the 1 with import claims of their own are checked in both directions, and for any other an item that is dropped from it is not caught); ',
      );
      const nine = Array.from({ length: 9 }, (_, i) => `xlsx.n${i}`);
      const many = lossCheckStats([{ ...a, loss: nine.map(lostItem) }], [...CLAIMED, 'xlsx.richText', ...nine], CATALOGUE, [], ['xlsx.richText']);
      expect(lossCheckMeasured(many)).toContain('9 of them with a lost item (xlsx.n0, xlsx.n1, xlsx.n2, xlsx.n3, xlsx.n4, xlsx.n5, xlsx.n6, xlsx.n7, and others):');
      // fewer lost ones are all named, and none leaves no list
      const few = lossCheckStats([{ ...a, loss: [told('xlsx.charts'), lostItem('xlsx.rtl')] }], [...CLAIMED, 'xlsx.richText', 'xlsx.rtl'], CATALOGUE, [], ['xlsx.richText']);
      expect(lossCheckMeasured(few)).toContain('1 loss ids occur only in the inspect reports and never in an import report, 1 of them with a lost item (xlsx.rtl):');
      expect(lossCheckMeasured(withImport([both('a', check(1, 1), check(1, 1), ['xlsx.charts'])]))).toContain('0 loss ids occur only in the inspect reports and never in an import report, 0 of them with a lost item:');
    });

    it('prints both reports and the claims made for the import report on the row, and counts the import items in the state words', () => {
      const text = lossCheckMeasured(withImport([both('a', check(3, 3), check(1, 1), ['xlsx.richText'])]));
      expect(text).toContain('(1 items of the inspect reports and 1 items of the import reports, 2 in all)');
      expect(text).toContain('for the import report the ids of the claims made for it (xlsx.richText; of them xlsx.richText occur only in the import reports) both ways');
      expect(lossCheckMeasured(stats([withCheck('a', check(1, 1))]))).toContain('for the import report the ids of the claims made for it (; none of them occurs only in the import reports) both ways');
      expect(stateStats([both('a', check(1, 1), check(1, 1), ['xlsx.richText'])])).toEqual({ items: 1 + 1, withState: 2 });
    });
  });

  it('names at most eight findings of a kind and says how many more there are', () => {
    const many = Array.from({ length: 10 }, (_, i) => finding('absent', `c${i}`));
    const text = lossCheckMeasured(stats([withCheck('a', check(10, 0, many))]));
    expect(text).toContain('c7 (kept); and 2 more)');
    expect(text).not.toContain('c8 (kept)');
  });
});
