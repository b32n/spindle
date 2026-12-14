import type { FixtureOutcome, HarnessReport } from '../../../../scripts/fidelity-core/harness';
import type { ReportFile } from '../../../../scripts/fidelity-core/report';
import { pptxScoreboard, toPptxReport, toReportFile } from '../../../../scripts/pptx-fidelity/report';
import { crashedResult, type PptxResult } from '../../../../scripts/pptx-fidelity/run';

const result = (over: Partial<PptxResult> = {}): PptxResult => ({
  loss: { format: 'pptx', items: [{ id: 'pptx.charts', label: 'Charts', count: 1, effect: 'e' }] },
  model: { importError: 'no importer', warnings: [], presentation: null },
  roundtrip: { status: 'skipped-import-error', exportWarnings: [], reimportWarnings: [], diff: null },
  ledger: {
    package: 'zip',
    importError: true,
    totals: { mapped: 0, opaque: 0, dropped: 1, unaccounted: 2, total: 3 },
    parts: [
      { name: 'b', status: 'dropped', rule: 'r', loss: ['x'] },
      ...Array.from({ length: 14 }, (_, i) => ({ name: `u${String(i).padStart(2, '0')}`, status: 'unaccounted' as const, rule: 'none' })),
    ],
  },
  elementMapping: { source: 0, editable: 0, opaque: 0, unmapped: {}, extra: 0, alternate: { blocks: 0, withFallback: 0 } },
  ...over,
});
const outcome = (id: string, r: PptxResult, over: Partial<FixtureOutcome<PptxResult>> = {}): FixtureOutcome<PptxResult> => ({
  entry: { id, filename: `${id}.pptx`, title: `T ${id}`, source: { tool: 'tool', os: 'o' }, license: 'l', constructs: [], notes: '' },
  result: r,
  status: { model: 'match', loss: 'match', roundtrip: 'match', ledger: 'match' },
  problems: [],
  importExpectation: 'unexpected-error',
  ...over,
});

describe('toReportFile', () => {
  it('maps a harness outcome onto the report file, listing at most twelve unaccounted parts, with no values section', () => {
    const f = toReportFile(outcome('a', result()));
    expect(f).toMatchObject({ id: 'a', title: 'T a', producer: 'tool', importError: 'no importer', importExpectation: 'unexpected-error' });
    expect(f.ledger).toMatchObject({ dropped: 1, unaccounted: 2, total: 3 });
    expect(f.ledger?.unaccountedParts).toHaveLength(12);
    expect(f.values).toBeUndefined();
    expect(f.textParity).toBeUndefined();
  });

  it('carries the counts of the text parity check of a file that imported', () => {
    const model = { importError: null, warnings: [], presentation: {}, textParity: { sourceRuns: 5, modelRuns: 4, outOfScope: 0, inErrorSlides: 0, missing: ['a'], extra: [] } };
    expect(toReportFile(outcome('a', result({ model }))).textParity).toEqual({ sourceRuns: 5, modelRuns: 4, missing: 1, extra: 0 });
  });
});

describe('toReportFile with an element mapping', () => {
  it('carries the counts of the element mapping, and whether the file has a model', () => {
    const elementMapping = { source: 5, editable: 3, opaque: 1, unmapped: { shape: 1 }, extra: 2, alternate: { blocks: 2, withFallback: 1 } };
    const model = { importError: null, warnings: ['w1', 'w2'], presentation: {} };
    expect(toReportFile(outcome('a', result({ model, elementMapping }))).elementMapping).toEqual({ source: 5, editable: 3, opaque: 1, unmapped: { shape: 1 }, alternate: { blocks: 2, withFallback: 1 }, warnings: 2, hasModel: true });
    expect(toReportFile(outcome('a', result({ elementMapping }))).elementMapping).toMatchObject({ source: 5, hasModel: false });
  });
});

describe('toReportFile with a refused package', () => {
  it('carries the refused count of the ledger', () => {
    const refused = result({ ledger: { ...result().ledger, totals: { mapped: 0, opaque: 0, dropped: 0, unaccounted: 0, refused: 26, total: 26 }, parts: [] } });
    expect(toReportFile(outcome('edge-no-presentation', refused)).ledger).toMatchObject({ refused: 26, unaccounted: 0 });
    expect(toReportFile(outcome('a', result())).ledger?.refused).toBe(0);
  });
});

describe('toReportFile and the import error code', () => {
  it('carries the code of the error the import threw, and none when it did not throw', () => {
    expect(toReportFile(outcome('a', result({ importErrorCode: 'encrypted' }))).importErrorCode).toBe('encrypted');
    expect('importErrorCode' in toReportFile(outcome('a', result()))).toBe(false);
  });
});

describe('pptxScoreboard', () => {
  const files = (list: Array<[string, Partial<ReportFile>]>): ReportFile[] => list.map(([id, over]) => ({ ...toReportFile(outcome(id, result())), ...over }));

  it('measures L12 and L13, covers only the stubs for L11 and measures L14 from the round trip', () => {
    const rows = pptxScoreboard(files([['a', {}], ['b', {}]]));
    expect(rows.map((r) => r.id)).toEqual(['L11', 'L12', 'L13', 'L14']);
    // both files threw although the manifest does not say they should: L12 is not met
    expect(rows.map((r) => r.status)).toEqual(['not-measured', 'not-met', 'not-met', 'not-met']);
    expect(rows[1].measured).toBe('2 of 2 files: a threw, b threw');
    expect(rows[2].measured).toContain('4 of 6 parts unaccounted in 2 of 2 files (0 mapped, 0 opaque, 2 dropped); refused 0 parts in 0 files; parts mapped');
    expect(rows[2].measured).toContain('text parity 100%: not measured (no file carries a text parity check)');
    expect(rows[0].measured).toMatch(/^the corpus covers the stub files only/);
    expect(rows[0].measured).toContain('read through the importer by `npm run launch:scoreboard` (row L11), not by this harness');
    expect(rows[3].measured).toMatch(/^0 differences in 0 of 0 round-tripped files; 0 refused by design, 2 skipped \(import error\), 0 failed; inclusive: 0 differences over all 2 files with 0 refused$/);
  });

  describe('L14 and the files the importer refuses by design', () => {
    const refusal = (id: string, over: Partial<ReportFile> = {}): [string, Partial<ReportFile>] => [
      id,
      { importError: 'This file is password-protected.', importErrorCode: 'encrypted', importExpectation: 'as-expected', ...over },
    ];
    const ok = (id: string, total = 0): [string, Partial<ReportFile>] => [
      id,
      { importExpectation: 'as-expected', roundtrip: { status: 'ok', exportWarnings: [], reimportWarnings: [], diff: { total } as never } },
    ];
    const l14 = (list: Array<[string, Partial<ReportFile>]>) => pptxScoreboard(files(list))[3];

    it('names the refused files and the inclusive figure, and meets the bar', () => {
      expect(l14([ok('a'), refusal('edge-encrypted')])).toMatchObject({
        status: 'met',
        measured:
          '0 differences in 0 of 1 round-tripped files; 1 refused by design (edge-encrypted), 0 skipped (import error), 0 failed; inclusive: 0 differences over all 2 files with 1 refused',
      });
    });

    it.each([
      ['another code', { importErrorCode: 'corrupt' }],
      ['another message', { importError: 'The file is damaged (it is not a complete zip archive).' }],
      ['an import the manifest does not expect to fail', { importExpectation: 'unexpected-error' as const }],
    ])('counts a file refused for %s as skipped and does not meet the bar', (_, over) => {
      const r = l14([ok('a'), refusal('edge-encrypted', over)]);
      expect(r.status).toBe('not-met');
      expect(r.measured).toContain('0 refused by design, 1 skipped (import error)');
    });

    it('does not meet the bar for a skipped file that is not in the table, or a difference, beside a refused file', () => {
      expect(l14([ok('a'), refusal('edge-encrypted'), refusal('other')]).status).toBe('not-met');
      expect(l14([ok('a', 1), refusal('edge-encrypted')]).status).toBe('not-met');
    });
  });

  it('meets L12 when every file ends as its manifest says, and names a file that imported but should have failed', () => {
    const fine = pptxScoreboard(files([['a', { importExpectation: 'as-expected' }]]));
    expect(fine[1]).toMatchObject({ status: 'met', measured: '0 of 1 files' });
    const odd = pptxScoreboard(files([['e', { importExpectation: 'unexpected-success' }]]));
    expect(odd[1]).toMatchObject({ status: 'not-met', measured: '1 of 1 files: e imported but should fail' });
  });

  it('shows whether the detector names the encrypted and legacy stubs', () => {
    const named = pptxScoreboard(
      files([
        ['edge-encrypted', { loss: [{ id: 'pptx.encrypted', label: 'e', count: 1, effect: 'x' }] }],
        ['edge-legacy-ppt', { loss: [] }],
      ])
    );
    expect(named[0].measured).toContain('encrypted: reported, legacy .ppt: not reported');
    expect(pptxScoreboard(files([['a', {}]]))[0].measured).toContain('encrypted: not reported, legacy .ppt: not reported');
  });

  const ledger = (over: Partial<ReportFile['ledger'] & object>) => ({ mapped: 3, opaque: 0, dropped: 0, unaccounted: 0, refused: 0, total: 3, unaccountedParts: [], ...over });
  const parity = (sourceRuns: number, modelRuns: number, missing = 0, extra = 0) => ({ sourceRuns, modelRuns, missing, extra });

  it('reads L13 as not measured when the ledger and the text parity are met but no slide element was counted', () => {
    const rows = pptxScoreboard(files([
      ['a', { ledger: ledger({ opaque: 1, mapped: 2, dropped: 1, total: 4 }), textParity: parity(10, 10) }],
      ['edge-no-presentation', { ledger: ledger({ mapped: 0, refused: 26, total: 26 }) }],
    ]));
    expect(rows[2].status).toBe('not-measured');
    expect(rows[2].measured).toContain('0 of 30 parts unaccounted in 0 of 2 files (2 mapped, 1 opaque, 1 dropped); refused 26 parts in 1 file (edge-no-presentation, refused by design)');
    expect(rows[2].measured).toContain('3 of 4 parts (75.0%) with the 26 refused parts left out; 3 of 30 (10.0%) counting them as not mapped');
    expect(rows[2].measured).toContain('text parity 100.0%: 10 of 10 source text runs of 1 files are in the model');
    expect(rows[2].measured).toContain('element mapping >= 95%: not measured (no slide element was counted)');
  });

  describe('the element mapping of L13', () => {
    const mapped = (source: number, editable: number, opaque = 0, hasModel = true) => ({ source, editable, opaque, unmapped: (source > editable + opaque ? { shape: source - editable - opaque } : {}) as Record<string, number>, alternate: { blocks: 0, withFallback: 0 }, warnings: 0, hasModel });
    const fine = { ledger: ledger({}), textParity: parity(10, 10) };

    it('meets L13 with every part met, at exactly 95% and above, and prints the figure beside the parts', () => {
      for (const [source, editable, opaque] of [[100, 95, 0], [100, 90, 5], [20, 20, 0]]) {
        const rows = pptxScoreboard(files([['a', { ...fine, elementMapping: mapped(source, editable, opaque) }]]));
        expect({ source, status: rows[2].status }).toEqual({ source, status: 'met' });
      }
      const rows = pptxScoreboard(files([['a', { ...fine, elementMapping: mapped(40, 38) }]]));
      expect(rows[2].measured).toContain('element mapping 95.0% (bar >= 95%): 38 of 40 slide elements of 1 files are editable (38) or kept opaque (0); unmapped 2: 2 shape (a: 2)');
    });

    it('does not meet L13 below 95%, whatever the other parts say, and states the number', () => {
      const rows = pptxScoreboard(files([['a', { ...fine, elementMapping: mapped(100, 94) }]]));
      expect(rows[2].status).toBe('not-met');
      expect(rows[2].measured).toContain('element mapping 94.0% (bar >= 95%): 94 of 100 slide elements');
      expect(rows[2].measured).toContain('worst file a at 94.0%');
    });

    it('leaves a file with no model out of the denominator and prints it apart', () => {
      const rows = pptxScoreboard(files([['a', { ...fine, elementMapping: mapped(100, 100) }], ['refused', { ledger: ledger({}), elementMapping: mapped(50, 0, 0, false) }]]));
      expect(rows[2].status).toBe('met');
      expect(rows[2].measured).toContain('100 of 100 slide elements of 1 files');
      expect(rows[2].measured).toContain('not counted, outside the share, no model (1 file): refused 50 elements');
    });

    it('does not meet L13 on the mapping alone: a text run missing or a part unaccounted still fails it', () => {
      const elementMapping = mapped(100, 100);
      expect(pptxScoreboard(files([['a', { ledger: ledger({}), textParity: parity(10, 9, 1), elementMapping }]]))[2].status).toBe('not-met');
      expect(pptxScoreboard(files([['a', { ledger: ledger({ unaccounted: 1 }), textParity: parity(10, 10), elementMapping }]]))[2].status).toBe('not-met');
      expect(pptxScoreboard(files([['a', { ledger: ledger({}), elementMapping }]]))[2].status).toBe('not-measured');
    });
  });

  it('does not meet L13 for one source text run of a hundred missing from the model', () => {
    const rows = pptxScoreboard(files([['a', { ledger: ledger({}), textParity: parity(100, 99, 1) }]]));
    expect(rows[2].status).toBe('not-met');
    expect(rows[2].measured).toContain('text parity 99.0%: 99 of 100');
  });

  it('does not meet L13 for a file that failed without being expected to: its parts stay unaccounted beside the refused ones', () => {
    const ledger = (over: Partial<ReportFile['ledger'] & object>) => ({ mapped: 0, opaque: 0, dropped: 0, unaccounted: 0, refused: 0, total: 0, unaccountedParts: [], ...over });
    const rows = pptxScoreboard(files([['edge-no-presentation', { ledger: ledger({ refused: 26, total: 26 }) }], ['broken', { ledger: ledger({ unaccounted: 5, total: 5 }) }]]));
    expect(rows[2].status).toBe('not-met');
    expect(rows[2].measured).toContain('5 of 31 parts unaccounted in 1 of 2 files');
    expect(rows[2].measured).toContain('refused 26 parts in 1 file (edge-no-presentation, refused by design)');
  });

  it('never meets L13 on the unaccounted count alone', () => {
    const clean = { mapped: 3, opaque: 0, dropped: 0, unaccounted: 0, total: 3, refused: 0, unaccountedParts: [] };
    expect(pptxScoreboard(files([['a', { ledger: clean }]]))[2].status).toBe('not-measured');
    expect(pptxScoreboard(files([['a', { ledger: clean, textParity: parity(5, 5) }]]))[2].status).toBe('not-measured');
  });
});

describe('toPptxReport', () => {
  it('assembles the format-neutral report', () => {
    const run: HarnessReport<PptxResult> = {
      fixtures: [outcome('a', result()), outcome('b', crashedResult('x'))],
      orphanGoldens: ['old.model.json'],
      ok: false,
    };
    const report = toPptxReport(run);
    expect(report).toMatchObject({
      format: 'PPTX',
      updateCommand: 'npm run slides:pptx-fidelity:update',
      ok: false,
      orphanGoldens: ['old.model.json'],
      kinds: ['model', 'loss', 'roundtrip', 'ledger'],
    });
    expect(report.files.map((f) => f.id)).toEqual(['a', 'b']);
    expect(report.scoreboard).toHaveLength(4);
  });
});
