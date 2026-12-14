import type { FixtureOutcome, HarnessReport } from '../../../../scripts/fidelity-core/harness';
import type { ReportFile } from '../../../../scripts/fidelity-core/report';
import {
  FORMULA_PROBE_IDS,
  toReportFile,
  toXlsxReport,
  xlsxScoreboard,
} from '../../../../scripts/xlsx-fidelity/report';
import { crashedResult, type XlsxResult } from '../../../../scripts/xlsx-fidelity/run';

const result = (over: Partial<XlsxResult> = {}): XlsxResult => ({
  loss: { format: 'xlsx', items: [{ id: 'xlsx.charts', label: 'Charts', count: 1, effect: 'e' }] },
  model: { importError: null, warnings: ['w'], workbook: {} },
  roundtrip: { status: 'ok', exportWarnings: [], reimportWarnings: [], diff: null },
  ledger: {
    package: 'zip',
    importError: false,
    totals: { mapped: 1, opaque: 0, dropped: 1, unaccounted: 2, total: 4 },
    parts: [
      { name: 'a', status: 'mapped', rule: 'r' },
      { name: 'b', status: 'dropped', rule: 'r', loss: ['x'] },
      ...Array.from({ length: 14 }, (_, i) => ({
        name: `u${String(i).padStart(2, '0')}`,
        status: 'unaccounted' as const,
        rule: 'none',
      })),
    ],
  },
  values: {
    status: 'ok',
    formulaCells: 3,
    compared: 3,
    matched: 2,
    mismatched: 1,
    uncached: 0,
    volatile: 0,
    cachedOnly: 0,
    unreadableSheets: 0,
    mismatchClasses: { 'number -> text': 1 },
    firstMismatches: [{ sheet: 'S', cell: 'A1', expected: '1', actual: '2' }],
  },
  lossCheck: { checked: 0, reported: 0, candidateOnly: [], findings: [] },
  importLoss: [],
  importLossCheck: { checked: 0, reported: 0, candidateOnly: [], findings: [] },
  ...over,
});
const outcome = (
  id: string,
  r: XlsxResult,
  over: Partial<FixtureOutcome<XlsxResult>> = {}
): FixtureOutcome<XlsxResult> => ({
  entry: {
    id,
    filename: `${id}.xlsx`,
    title: `T ${id}`,
    source: { tool: 'tool', os: 'o' },
    license: 'l',
    constructs: [],
    notes: '',
  },
  result: r,
  status: { model: 'match', loss: 'match', roundtrip: 'match', ledger: 'match', values: 'match' },
  problems: [],
  importExpectation: 'as-expected',
  ...over,
});

describe('toReportFile', () => {
  it('maps a harness outcome onto the report file, listing at most twelve unaccounted parts', () => {
    const f = toReportFile(outcome('a', result()));
    expect(f).toMatchObject({
      id: 'a',
      title: 'T a',
      producer: 'tool',
      importError: null,
      warnings: ['w'],
      importExpectation: 'as-expected',
    });
    expect(f.loss).toHaveLength(1);
    expect(f.ledger).toMatchObject({ mapped: 1, unaccounted: 2, total: 4 });
    expect(f.ledger?.unaccountedParts).toHaveLength(12);
    expect(f.ledger?.unaccountedParts[0]).toBe('u00');
    expect(f.ledger?.refused).toBe(0);
    expect(f.values).toEqual({
      status: 'ok',
      compared: 3,
      matched: 2,
      mismatched: 1,
      cachedOnly: 0,
      firstMismatches: [{ sheet: 'S', cell: 'A1', expected: '1', actual: '2' }],
    });
  });
});

describe('toReportFile and the import error code', () => {
  it('carries the code of the error the import threw, and none when it did not throw', () => {
    expect(toReportFile(outcome('a', result({ importErrorCode: 'encrypted' }))).importErrorCode).toBe('encrypted');
    expect('importErrorCode' in toReportFile(outcome('a', result()))).toBe(false);
  });
});

describe('toReportFile with a refused package', () => {
  it('carries the refused count of the ledger, and 0 for a ledger without the key', () => {
    const refused = result({ ledger: { ...result().ledger, importError: true, totals: { mapped: 0, opaque: 0, dropped: 0, unaccounted: 0, refused: 4, total: 4 }, parts: [] } });
    expect(toReportFile(outcome('edge-no-workbook', refused)).ledger).toMatchObject({ refused: 4, unaccounted: 0, total: 4 });
  });
});

describe('xlsxScoreboard', () => {
  const files = (list: Array<[string, Partial<ReportFile>]>): ReportFile[] =>
    list.map(([id, over]) => ({ ...toReportFile(outcome(id, result())), ...over }));
  const row = (rows: ReturnType<typeof xlsxScoreboard>, id: string) =>
    rows.find((r) => r.id === id);

  it('measures L4 (exceptions), L5 (values), L7 (round trip) and L8 (ledger), and says L6 is not measurable', () => {
    const rows = xlsxScoreboard(
      files([
        [
          'formulas-core',
          {
            values: {
              status: 'ok',
              compared: 159,
              matched: 109,
              mismatched: 50,
              firstMismatches: [],
            },
          },
        ],
        ['openpyxl-image', { importError: 'boom', importExpectation: 'unexpected-error' }],
        ['edge-x', { importExpectation: 'unexpected-success' }],
      ])
    );
    expect(rows.map((r) => r.id)).toEqual(['L4', 'L5', 'L6', 'L7', 'L8']);
    expect(row(rows, 'L4')).toMatchObject({
      status: 'not-met',
      measured: '2 of 3 files: openpyxl-image threw, edge-x imported but should fail',
    });
    expect(row(rows, 'L5')).toMatchObject({ status: 'not-met' });
    expect(row(rows, 'L5')?.measured).toBe(
      'probe 109 of 159 (68.6%); corpus 113 of 165 over 3 files (68.5%)'
    );
    expect(row(rows, 'L6')?.status).toBe('not-measured');
    expect(row(rows, 'L6')?.measured).toContain('measured by `npm run launch:scoreboard` (row L6), not here');
    expect(row(rows, 'L7')).toMatchObject({
      status: 'met',
      measured: '0 differences in 0 of 3 round-tripped files; 0 refused by design, 0 skipped (import error), 0 failed; inclusive: 0 differences over all 3 files with 0 refused',
    });
    expect(row(rows, 'L8')).toMatchObject({ status: 'not-met' });
    expect(row(rows, 'L8')?.measured).toContain(
      '6 of 12 parts unaccounted in 3 of 3 files (3 mapped, 0 opaque, 3 dropped); refused 0 parts in 0 files; loss report states: 0 of 3 items start with their state word'
    );
  });

  const ledger = (over: Partial<ReportFile['ledger'] & object>) => ({ mapped: 3, opaque: 0, dropped: 0, unaccounted: 0, refused: 0, total: 3, unaccountedParts: [], ...over });
  const stated = [{ id: 'xlsx.charts', label: 'Charts', count: 1, effect: 'kept: x' }];

  it('reads L8 as not measured when the parts that can be measured are met, with the refused parts and the file name printed', () => {
    const rows = xlsxScoreboard(
      files([
        ['a', { ledger: ledger({}), loss: stated }],
        ['edge-no-workbook', { importError: 'x', ledger: ledger({ mapped: 0, refused: 4, total: 4 }), loss: [] }],
      ])
    );
    expect(row(rows, 'L8')).toMatchObject({ status: 'not-measured' });
    expect(row(rows, 'L8')?.measured).toContain(
      '0 of 7 parts unaccounted in 0 of 2 files (3 mapped, 0 opaque, 0 dropped); refused 4 parts in 1 file (edge-no-workbook, refused by design); ' +
        'loss report states: 1 of 1 items start with their state word (lost, approximated or kept); ' +
        'every lost or kept item appears in the loss report with its state: not measured (no file has a construct the check looks for); scope: two reports are read for each file'
    );
  });

  it('does not meet L8 when an item of the loss report has no state word, nor when a part is unaccounted', () => {
    const odd = xlsxScoreboard(files([['a', { ledger: ledger({}), loss: [{ ...stated[0], effect: 'x' }] }]]));
    expect(row(odd, 'L8')?.status).toBe('not-met');
    const unaccounted = xlsxScoreboard(files([['a', { ledger: ledger({ unaccounted: 1 }), loss: stated }]]));
    expect(row(unaccounted, 'L8')?.status).toBe('not-met');
  });

  it('reads L8 as not measured, never met, when the corpus has no loss items to check', () => {
    const rows = xlsxScoreboard(files([['a', { ledger: ledger({}), loss: [] }]]));
    expect(row(rows, 'L8')?.status).toBe('not-measured');
    expect(row(rows, 'L8')?.measured).toContain('loss report states: 0 of 0 items');
  });

  it('does not meet L8 for a file that failed without being expected to: its parts stay unaccounted, and the refused file does not hide them', () => {
    const rows = xlsxScoreboard(
      files([
        ['edge-no-workbook', { ledger: { mapped: 0, opaque: 0, dropped: 0, unaccounted: 0, refused: 4, total: 4, unaccountedParts: [] } }],
        ['broken', { importError: 'boom', ledger: { mapped: 0, opaque: 0, dropped: 0, unaccounted: 5, refused: 0, total: 5, unaccountedParts: ['x'] } }],
      ])
    );
    expect(row(rows, 'L8')?.status).toBe('not-met');
    expect(row(rows, 'L8')?.measured).toContain('5 of 9 parts unaccounted in 1 of 2 files');
    expect(row(rows, 'L8')?.measured).toContain('refused 4 parts in 1 file (edge-no-workbook, refused by design)');
  });

  describe('the per-item loss check of L8', () => {
    const clean = ledger({});
    const found = (checked: number, reported: number, findings: NonNullable<ReportFile['lossCheck']>['findings'] = []) => ({ checked, reported, candidateOnly: [], findings });
    const CATALOGUE = ['xlsx.charts', 'xlsx.pivotTables', 'xlsx.formulas.array'];
    const unclaimed = { id: 'xlsx.not.claimed', label: 'An id with no evidence', count: 2, effect: 'lost: x' };
    const finding = (problem: 'absent' | 'state' | 'phantom', construct = 'a pivot table part') => ({ id: 'xlsx.pivotTables', construct, problem, detail: 'kept' });

    it('meets L8 only when every construct found in a source is in its report with a state word and no item lacks its construct', () => {
      const rows = xlsxScoreboard(files([['a', { ledger: clean, loss: stated, lossCheck: found(3, 3) }], ['b', { ledger: clean, loss: stated, lossCheck: found(2, 2) }]]), CATALOGUE);
      expect(row(rows, 'L8')?.status).toBe('met');
      expect(row(rows, 'L8')?.measured).toContain('3 of 3 loss ids are covered by a check, and 1 loss ids occur in the reports of the corpus (2 items of the inspect reports and 0 items of the import reports, 2 in all); 5 of 5 constructs found in the source packages of 2 files are in the loss report of their file with a state word the catalogue gives them (0 missing from the report, 0 with another state, 0 items in a report with no such construct in the source); every loss id that occurs on the corpus has evidence; evidence of the 1 loss ids that occur on the corpus: 1 by a corpus claim (xlsx.charts), 0 by a cited unit test, 0 by none; 0 report items are checked only against a candidate in the package and not against an exact construct (); scope');
    });

    it.each([
      ['absent', '1 missing from the report (a: a pivot table part (kept)), 0 with another state, 0 items'],
      ['state', '0 missing from the report, 1 with another state (a: a pivot table part (kept)), 0 items'],
      ['phantom', '0 missing from the report, 0 with another state, 1 items in a report with no such construct in the source (a: a pivot table part (kept))'],
    ] as const)('does not meet L8 for one construct %s, and names the file and the construct', (problem, text) => {
      const rows = xlsxScoreboard(files([['a', { ledger: clean, loss: stated, lossCheck: found(2, problem === 'phantom' ? 2 : 1, [finding(problem)]) }]]), CATALOGUE);
      expect(row(rows, 'L8')?.status).toBe('not-met');
      expect(row(rows, 'L8')?.measured).toContain(text);
      expect(row(rows, 'L8')?.measured).toContain('; 1 findings); every loss id');
    });

    it('reads L8 as not measured when a loss id occurs on the corpus without a claim, with the measured part and the gap printed', () => {
      const rows = xlsxScoreboard(files([['a', { ledger: clean, loss: [...stated, unclaimed], lossCheck: found(3, 3) }], ['b', { ledger: clean, loss: stated, lossCheck: found(2, 2) }]]), CATALOGUE);
      expect(row(rows, 'L8')?.status).toBe('not-measured');
      expect(row(rows, 'L8')?.measured).toContain('3 of 3 loss ids are covered by a check, and 2 loss ids occur in the reports of the corpus (3 items of the inspect reports and 0 items of the import reports, 3 in all); 5 of 5 constructs found in the source packages of 2 files are in the loss report of their file with a state word the catalogue gives them (0 missing from the report, 0 with another state, 0 items in a report with no such construct in the source); 1 loss ids occur on the corpus without evidence (1 of 3 report items): xlsx.not.claimed; evidence of the 2 loss ids that occur on the corpus: 1 by a corpus claim (xlsx.charts), 0 by a cited unit test, 1 by none; 0 report items are checked only against a candidate in the package and not against an exact construct (); scope');
    });

    it('keeps L8 not met by a finding even with an unclaimed id on the corpus', () => {
      const rows = xlsxScoreboard(files([['a', { ledger: clean, loss: [...stated, unclaimed], lossCheck: found(2, 1, [finding('absent')]) }]]), CATALOGUE);
      expect(row(rows, 'L8')?.status).toBe('not-met');
    });

    it('reads the catalogue from the code when none is given, and the ids of the claims all belong to it', () => {
      const rows = xlsxScoreboard(files([['a', { ledger: clean, loss: stated, lossCheck: found(1, 1) }]]));
      expect(row(rows, 'L8')?.status).toBe('met');
      expect(row(rows, 'L8')?.measured).toMatch(/ \d+ of \d+ loss ids are covered by a check, /);
    });

    it('reads the import report of a file too: its items, its findings and its claimed ids', () => {
      const importOnly = { id: 'xlsx.not.claimed', label: 'Told by the import only', count: 1, effect: 'approximated: x' };
      const a = { ledger: clean, loss: stated, lossCheck: found(1, 1), importLoss: [...stated, importOnly], importLossCheck: found(1, 1) };
      expect(row(xlsxScoreboard(files([['a', a]]), CATALOGUE), 'L8')?.status).toBe('not-measured');
      expect(row(xlsxScoreboard(files([['a', a]]), CATALOGUE), 'L8')?.measured).toContain('1 loss ids occur on the corpus without evidence (1 of 3 report items): xlsx.not.claimed');
      const bad = { ...a, importLossCheck: found(1, 0, [finding('absent')]) };
      expect(row(xlsxScoreboard(files([['a', bad]]), CATALOGUE), 'L8')?.status).toBe('not-met');
    });

    it('keeps L8 not met by a finding even when no unaccounted part and every state word are fine, and carries the check into the report file', () => {
      const file = toReportFile(outcome('a', result({ lossCheck: found(1, 0, [finding('absent')]) })));
      expect(file.lossCheck).toEqual(found(1, 0, [finding('absent')]));
      expect(file.importLoss).toEqual([]);
      expect(file.importLossCheck).toEqual({ checked: 0, reported: 0, candidateOnly: [], findings: [] });
      expect(row(xlsxScoreboard([{ ...file, ledger: clean, loss: stated }]), 'L8')?.status).toBe('not-met');
    });
  });

  it('marks rows met when the numbers reach the target', () => {
    const perfect = {
      status: 'ok',
      compared: 100,
      matched: 100,
      mismatched: 0,
      firstMismatches: [],
    };
    const clean = {
      mapped: 3,
      opaque: 0,
      dropped: 0,
      unaccounted: 0,
      total: 3,
      refused: 0, unaccountedParts: [],
    };
    const rows = xlsxScoreboard(
      files([
        ['formulas-core', { values: perfect, ledger: clean, loss: [{ id: 'xlsx.charts', label: 'Charts', count: 1, effect: 'kept: x' }] }],
        ['b', { values: perfect, ledger: clean, loss: [] }],
      ])
    );
    // L8 is not measured here: no file of this run has a construct the per-item loss check looks for
    expect(rows.map((r) => r.status)).toEqual(['met', 'met', 'not-measured', 'met', 'not-measured']);
    expect(row(rows, 'L4')?.measured).toBe('0 of 2 files');
  });

  it('fails L7 on a difference, a skipped file or a failed round trip', () => {
    const rt = (status: 'ok' | 'skipped-import-error' | 'export-error', total = 0) => ({
      roundtrip: {
        status,
        exportWarnings: [],
        reimportWarnings: [],
        diff:
          status === 'ok'
            ? {
                total,
                added: 0,
                removed: 0,
                changed: total,
                byField: {},
                before: {},
                after: {},
                entries: [],
                truncated: false,
              }
            : null,
      },
    });
    for (const over of [rt('ok', 1), rt('skipped-import-error'), rt('export-error')])
      expect(row(xlsxScoreboard(files([['a', over]])), 'L7')?.status).toBe('not-met');
  });

  describe('L7 and the files the importer refuses by design', () => {
    const refusal = (id: string, over: Partial<ReportFile> = {}): [string, Partial<ReportFile>] => [
      id,
      {
        importError: 'This file is password-protected. Remove the password.',
        importErrorCode: 'encrypted',
        importExpectation: 'as-expected',
        roundtrip: { status: 'skipped-import-error', exportWarnings: [], reimportWarnings: [], diff: null },
        ...over,
      },
    ];
    const l7 = (list: Array<[string, Partial<ReportFile>]>) => row(xlsxScoreboard(files(list)), 'L7');

    it('names the refused files and the inclusive figure, and meets the bar', () => {
      expect(l7([['a', {}], refusal('edge-encrypted')])).toMatchObject({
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
      const r = l7([refusal('edge-encrypted', over)]);
      expect(r?.status).toBe('not-met');
      expect(r?.measured).toContain('0 refused by design, 1 skipped (import error)');
    });

    it('does not meet the bar for a skipped file that is not in the table of refusals, beside a refused one', () => {
      const r = l7([refusal('edge-encrypted'), refusal('openpyxl-image')]);
      expect(r?.status).toBe('not-met');
      expect(r?.measured).toContain('1 refused by design (edge-encrypted), 1 skipped (import error)');
    });
  });

  it('says L5 cannot be measured without the probe values, and passes it when both ratios are high', () => {
    expect(FORMULA_PROBE_IDS).toEqual(['formulas-core']);
    expect(row(xlsxScoreboard(files([['other', {}]])), 'L5')).toMatchObject({
      status: 'not-measured',
      measured: 'no probe values compared',
    });
    const probe = { status: 'ok', compared: 100, matched: 99, mismatched: 1, firstMismatches: [] };
    expect(row(xlsxScoreboard(files([['formulas-core', { values: probe }]])), 'L5')?.status).toBe(
      'met'
    );
    const lowCorpus = files([
      ['formulas-core', { values: probe }],
      ['b', { values: { ...probe, matched: 10, mismatched: 90 } }],
    ]);
    expect(row(xlsxScoreboard(lowCorpus), 'L5')?.status).toBe('not-met');
  });
});

describe('toXlsxReport', () => {
  it('assembles the format-neutral report', () => {
    const run: HarnessReport<XlsxResult> = {
      fixtures: [outcome('a', result()), outcome('b', crashedResult('x'))],
      orphanGoldens: ['old.model.json'],
      ok: false,
    };
    const report = toXlsxReport(run);
    expect(report).toMatchObject({
      format: 'XLSX',
      updateCommand: 'npm run sheets:xlsx-fidelity:update',
      ok: false,
      orphanGoldens: ['old.model.json'],
      kinds: ['model', 'loss', 'roundtrip', 'ledger', 'values'],
    });
    expect(report.files.map((f) => f.id)).toEqual(['a', 'b']);
    expect(report.scoreboard).toHaveLength(5);
  });
});
