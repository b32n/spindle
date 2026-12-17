import { spawnSync, type SpawnSyncOptions, type SpawnSyncReturns } from 'node:child_process';
import { existsSync, mkdirSync, mkdtempSync, readFileSync, readdirSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import path from 'node:path';
import type { FidelityReport, ReportFile } from '../../../../scripts/fidelity-core/report';
import {
  formulaConformance,
  normalise,
  numberFormatConformance,
  readConformance,
  sameValue,
  type Conformance,
  type FormulaOracle,
} from '../../../../scripts/launch/conformance';
import {
  BENCHMARK_PATH,
  checkCiSet,
  describeCiRuns,
  inWords,
  l10Row,
  l17Row,
  parseBenchmarkRecord,
  REQUIRED_FIGURES,
  runIds,
  worstSingle,
  type BenchmarkRecord,
} from '../../../../scripts/launch/benchmark';
import {
  auditLicences,
  classifyLicence,
  collectRuntime,
  readPublished,
  readRuntime,
  type LsNode,
  type RuntimePackage,
} from '../../../../scripts/launch/licences';
import {
  codeIds,
  docIds,
  isRetired,
  reconcileLossIds,
  formatLossIds,
  reconcileRepository,
  sourceFiles,
} from '../../../../scripts/launch/loss-ids';
import { LOSS_CLAIMS } from '../../../../scripts/xlsx-fidelity/loss-claims';
import type { Probes } from '../../../../scripts/launch/probes';
import type { CodeResult } from '../../../../scripts/launch/roundtrip';
import { KINDS, SAFETY_FORMATS, type SafetyCell } from '../../../../scripts/launch/safety';
import {
  LAUNCH_PAGE_PATH,
  PROBES_TIMEOUT_MS,
  ROUNDTRIP_PAGE_PATH,
  SAFETY_PAGE_PATH,
  buildRows,
  gather,
  main,
  parseLaunchArgs,
  playwrightImages,
  realIo,
  runProbes,
  renderPage,
  renderScoreboard,
  scenarioGaps,
  type Inputs,
  type LaunchIo,
} from '../../../../scripts/launch/scoreboard';
import { SHIPPED as FIXTURE_LIMITS } from '../test-support/launch-limits';

import { xlsxScoreboard } from '../../../../scripts/xlsx-fidelity/report';

const root = path.resolve(__dirname, '../../../..');

const file = (id: string, over: Partial<ReportFile> = {}): ReportFile => ({
  id,
  title: id,
  producer: 'test',
  snapshots: {},
  problems: [],
  importError: null,
  importExpectation: 'as-expected',
  warnings: [],
  loss: [],
  roundtrip: { status: 'ok', diff: { total: 0 } } as ReportFile['roundtrip'],
  ...over,
});

const report = (
  files: ReportFile[],
  scoreboard: FidelityReport['scoreboard'] = [],
  ok = true
): FidelityReport => ({
  format: 'X',
  updateCommand: 'x',
  ok,
  kinds: [],
  orphanGoldens: [],
  files,
  scoreboard,
});

const board = (id: string, status: 'met' | 'not-met' | 'not-measured', measured = 'm') => ({
  id,
  area: 'a',
  criterion: `criterion ${id}`,
  measured,
  target: 't',
  status,
});

describe('licences', () => {
  it('classifies licence expressions', () => {
    expect(classifyLicence('MIT')).toBe('permissive');
    expect(classifyLicence('(MIT AND Zlib)')).toBe('permissive');
    expect(classifyLicence('(MIT OR GPL-3.0-or-later)')).toBe('dual-elected');
    expect(classifyLicence('GPL-3.0-only')).toBe('copyleft-only');
    expect(classifyLicence('(GPL-2.0 OR LGPL-3.0)')).toBe('copyleft-only');
    expect(classifyLicence('(MIT AND GPL-2.0)')).toBe('copyleft-only');
    expect(classifyLicence('')).toBe('unread');
    expect(classifyLicence(' ( ) ')).toBe('unread');
  });

  it('collects each name@version once, leaves out the repository packages and what is not installed, and reads an object licence', () => {
    const tree = (): Record<string, LsNode> => ({
      '@b32nio/spindle-shared': { version: '1.0.0', dependencies: { hidden: { version: '9.9.9', license: 'MIT' } } },
      a: { version: '1.0.0', license: 'MIT', dependencies: { b: { version: '2.0.0', license: { type: 'ISC' } } } },
      missing: {},
    });
    expect(collectRuntime([tree(), tree(), { b: { version: '2.0.0' } }])).toEqual([
      { name: 'a', version: '1.0.0', license: 'MIT' },
      { name: 'b', version: '2.0.0', license: 'ISC' },
    ]);
    expect(collectRuntime([{ x: { version: '1.0.0' } }])).toEqual([{ name: 'x', version: '1.0.0', license: '' }]);
  });

  const pkg = (name: string, license: string, version = '1.0.0'): RuntimePackage => ({ name, version, license });

  it('passes a clean tree and names each way it can fail', () => {
    const clean = auditLicences(
      [pkg('a', 'MIT'), pkg('jszip', '(MIT OR GPL-3.0-or-later)'), pkg('c', 'ISC'), pkg('d', 'MIT')],
      [{ name: 'p', dependencies: ['a'] }],
      ['a', 'jszip', 'c', 'd']
    );
    expect(clean.checks.every((c) => c.ok)).toBe(true);
    expect(clean.packages).toBe(4);
    expect(clean.byLicence).toEqual([
      ['MIT', 2],
      ['(MIT OR GPL-3.0-or-later)', 1],
      ['ISC', 1],
    ]);

    const failing = auditLicences(
      [pkg('g', 'GPL-3.0-only'), pkg('nolicence', ''), pkg('exceljs', 'MIT'), pkg('jszip', 'GPL-3.0-only'), pkg('fresh', 'MIT')],
      [{ name: 'p', dependencies: ['exceljs'] }],
      ['g', 'nolicence', 'exceljs', 'jszip', 'old']
    );
    const by = Object.fromEntries(failing.checks.map((c) => [c.id, c]));
    expect(by.noCopyleftOnly.ok).toBe(false);
    expect(by.noCopyleftOnly.text).toContain('g@1.0.0');
    expect(by.allRead.ok).toBe(false);
    expect(by.allRead.text).toContain('nolicence@1.0.0');
    expect(by.exceljsAbsent.ok).toBe(false);
    expect(by.exceljsAbsent.text).toContain('declared by: p');
    expect(by.exceljsAbsent.text).toContain('exceljs@1.0.0');
    expect(by.jszipMit.ok).toBe(false);
    expect(by.noNewDependency.ok).toBe(false);
    expect(by.noNewDependency.text).toContain('new: fresh');
    expect(by.noNewDependency.text).toContain('gone since: old');
    expect(auditLicences([], [], []).checks.find((c) => c.id === 'jszipMit')).toMatchObject({
      ok: false,
      text: expect.stringContaining('is not in the runtime tree'),
    });
    // a package with no licence field is counted under "(none)"
    expect(failing.byLicence.map(([l]) => l)).toContain('(none)');
  });

  it('reads the published workspaces of this repository and none of them has exceljs', () => {
    const published = readPublished(root);
    expect(published.map((m) => m.name)).toContain('@b32nio/spindle-io');
    expect(published.every((m) => !m.dependencies.includes('exceljs'))).toBe(true);
    expect(published.find((m) => m.name === '@b32nio/spindle-io')?.dependencies).toContain('jszip');
  });

  it('skips private and unreadable workspaces', () => {
    const dir = mkdtempSync(path.join(tmpdir(), 'launch-pub-'));
    try {
      mkdirSync(path.join(dir, 'packages/a'), { recursive: true });
      mkdirSync(path.join(dir, 'packages/b'), { recursive: true });
      mkdirSync(path.join(dir, 'packages/c'), { recursive: true });
      writeFileSync(path.join(dir, 'packages/a/package.json'), JSON.stringify({ name: 'a', optionalDependencies: { o: '1' }, peerDependencies: { p: '1' } }));
      writeFileSync(path.join(dir, 'packages/b/package.json'), JSON.stringify({ name: 'b', private: true }));
      expect(readPublished(dir)).toEqual([{ name: 'a', dependencies: ['o', 'p'] }]);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  it('asks npm for each workspace and reads the tree below it', () => {
    const asked: string[][] = [];
    const out = readRuntime([{ name: 'w1', dependencies: [] }, { name: 'w2', dependencies: [] }, { name: 'w3', dependencies: [] }], (args) => {
      asked.push(args);
      if (args[args.length - 1] === 'w1')
        return JSON.stringify({ dependencies: { w1: { dependencies: { x: { version: '1.0.0', license: 'MIT' } } } } });
      if (args[args.length - 1] === 'w2') return JSON.stringify({ dependencies: { w2: {} } });
      return JSON.stringify({});
    });
    expect(out).toEqual([{ name: 'x', version: '1.0.0', license: 'MIT' }]);
    expect(asked[0]).toEqual(['ls', '--omit=dev', '--all', '--long', '--json', '-w', 'w1']);
  });
});

describe('loss id reconciliation', () => {
  it('reads quoted ids of the four formats and nothing else', () => {
    expect(
      [
        ...codeIds([
          "a('xlsx.cf.unsupported', \"pptx.charts\"); `docx.fields` csv.delimiter 'xlsx' 'notaformat.x' 'xlsx.'",
          "'csv.delimiter'",
        ]),
      ].sort()
    ).toEqual(['csv.delimiter', 'docx.fields', 'pptx.charts', 'xlsx.cf.unsupported']);
  });

  it('resolves short ids against the id before them, the way the page writes them', () => {
    const known = new Set(['xlsx.sheet.rtl', 'xlsx.sheet.zoom', 'xlsx.dv.unsupported', 'xlsx.dataValidation', 'pptx.text.tabStops', 'xlsx.objects.shapes', 'xlsx.objects.textBoxes']);
    const page = [
      'Ids `xlsx.sheet.rtl`, `.zoom` and `.dataValidation`, then `.dv.unsupported`.',
      'Same paragraph: `.nothing`.',
      '',
      'Another `.orphan` has no id before it, and the file extensions xlsx.xls and csv.tsv are not ids.',
      '`pptx.text.bullets.*` and `.tabStops` follow; also `xlsx.objects.shapes`, `.textBoxes` and `.csv`.',
      'Call `.toString()` or `.map(` are not ids.',
    ].join('\n');
    expect([...docIds(page, known)].sort()).toEqual([
      'pptx.text.tabStops',
      'xlsx.dataValidation',
      'xlsx.dv.nothing',
      'xlsx.dv.unsupported',
      'xlsx.objects.shapes',
      'xlsx.objects.textBoxes',
      'xlsx.sheet.rtl',
      'xlsx.sheet.zoom',
    ]);
  });

  it('accepts an id the page names as gone, and only that', () => {
    const page = [
      'The id `xlsx.comments` is gone. Another `xlsx.kept` is reported.',
      'Table | `docx.bookmarks`: there is no `docx.bookmarks` id any more | and `xlsx.sheet.tabColor`, `.zoom` are no longer reported',
      'A `.zoom` that is only mentioned.',
    ].join('\n');
    expect(isRetired(page, 'xlsx.comments')).toBe(true);
    expect(isRetired(page, 'docx.bookmarks')).toBe(true);
    expect(isRetired(page, 'xlsx.sheet.zoom')).toBe(true);
    expect(isRetired(page, 'xlsx.kept')).toBe(false);
    expect(isRetired(page, 'xlsx.unknown')).toBe(false);
  });

  it('reports the ids that only one side has', () => {
    const result = reconcileLossIds(["'xlsx.a'; 'xlsx.b'"], 'The ids `xlsx.a` and `xlsx.c`.\nThe old `xlsx.d` is gone.');
    expect(result).toEqual({ missingFromPage: ['xlsx.b'], missingFromCode: ['xlsx.c'], codeCount: 2, pageCount: 3 });
  });

  it('lists product sources only', () => {
    const dir = mkdtempSync(path.join(tmpdir(), 'launch-src-'));
    try {
      mkdirSync(path.join(dir, 'sub'));
      mkdirSync(path.join(dir, 'node_modules'));
      mkdirSync(path.join(dir, 'dist'));
      for (const f of ['a.ts', 'b.tsx', 'sub/c.ts', 'a.test.ts', 'b.spec.tsx', 'd.d.ts', 'e.js', 'node_modules/x.ts', 'dist/y.ts'])
        writeFileSync(path.join(dir, f), '');
      expect(sourceFiles(dir).map((f) => path.relative(dir, f))).toEqual(['a.ts', 'b.tsx', 'sub/c.ts']);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  it('finds no difference between the code and documentation/import-loss.md of this repository', () => {
    const result = reconcileRepository(root);
    expect(result.missingFromPage).toEqual([]);
    expect(result.missingFromCode).toEqual([]);
    expect(result.codeCount).toBeGreaterThan(100);
  });

  it('lists the ids of one format, sorted, from the code of the repository, and every id of the claims is one of them', () => {
    const ids = formatLossIds(root, 'xlsx');
    expect(ids.length).toBeGreaterThan(60);
    expect(ids.every((id) => id.startsWith('xlsx.'))).toBe(true);
    expect([...ids].sort()).toEqual(ids);
    expect(formatLossIds(root, 'xls')).toEqual([]);
    for (const c of LOSS_CLAIMS) for (const id of c.ids) expect(ids).toContain(id);
  });

  it('skips a package with no src and a file that is not a directory', () => {
    const dir = mkdtempSync(path.join(tmpdir(), 'launch-repo-'));
    try {
      mkdirSync(path.join(dir, 'packages/with/src'), { recursive: true });
      mkdirSync(path.join(dir, 'packages/without'), { recursive: true });
      mkdirSync(path.join(dir, 'documentation'));
      writeFileSync(path.join(dir, 'packages/with/src/a.ts'), "'xlsx.a'");
      writeFileSync(path.join(dir, 'packages/stray.txt'), '');
      writeFileSync(path.join(dir, 'documentation/import-loss.md'), '`xlsx.a`');
      expect(reconcileRepository(dir)).toMatchObject({ missingFromPage: [], missingFromCode: [], codeCount: 1 });
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});

describe('conformance', () => {
  it('compares numbers to 1e-9, arrays element by element, and the rest exactly', () => {
    expect(sameValue(1, 1 + 1e-12)).toBe(true);
    expect(sameValue(1e20, 1e20 * (1 + 1e-10))).toBe(true);
    expect(sameValue(1, 1.001)).toBe(false);
    expect(sameValue('a', 'a')).toBe(true);
    expect(sameValue('a', 'b')).toBe(false);
    expect(sameValue(1, '1')).toBe(false);
    expect(sameValue([1, [2]], [1, [2]])).toBe(true);
    expect(sameValue([1, 2], [1])).toBe(false);
    expect(sameValue(5, [5])).toBe(false);
    expect(sameValue([1, 3], [1, 2])).toBe(false);
  });

  it('reads a missing value as an empty text and an error by its code', () => {
    expect(normalise(null)).toBe('');
    expect(normalise(undefined)).toBe('');
    expect(normalise('#NAME? Function X not found')).toBe('#NAME?');
    expect(normalise([['#N/A x', 1, null]])).toEqual([['#N/A', 1, '']]);
    expect(normalise('plain')).toBe('plain');
    expect(normalise(0)).toBe(0);
  });

  const oracle: FormulaOracle = {
    probeData: { cells: { A1: 1, A2: 2 } },
    rows: [
      { function: 'SUM', formula: 'SUM(A1:A2)', sheet: null, cell: 'C1', cells: {}, group: 'probe', expected: 3 },
      { function: 'SUM', formula: 'SUM(A1:A2)', sheet: 'S', cell: 'C1', cells: { A1: 4, A2: '=A1+1' }, group: 'batch-a', expected: 9 },
      { function: 'SUM', formula: 'SUM(A1:A2)', sheet: null, cell: 'C1', cells: { A1: 4 }, group: 'batch-a', expected: 99 },
      { function: 'ZZZ', formula: 'ZZZ(1)', sheet: null, cell: 'C1', cells: {}, group: 'batch-a', expected: 1 },
      { function: '(operator)', formula: '1+1', sheet: null, cell: 'C1', cells: {}, group: 'batch-a', expected: 2 },
      { function: 'SEQUENCE', formula: 'SEQUENCE(2,2)', sheet: null, cell: 'C1', cells: {}, group: 'batch-a', expected: [[1, 2], [3, 4]], spill: [2, 2] },
      { function: 'BADREF', formula: 'SUM(', sheet: null, cell: 'C1', cells: {}, group: 'batch-a', expected: 0 },
      { function: 'THROWS', formula: '1', sheet: null, cell: 'not a cell', cells: {}, group: 'batch-a', expected: 1 },
      { function: 'T', formula: 'T(1)', sheet: null, cell: 'C1', cells: {}, group: 'batch-a', expected: '' },
    ],
  };

  it('counts matching cases and the functions with a matching case, an operator row not being one', () => {
    const result = formulaConformance(oracle);
    expect(result.cases).toBe(9);
    expect(result.functions).toBe(3);
    expect(result.failing).toContain('THROWS');
    expect(result.failing).toContain('ZZZ');
    expect(result.matched).toBe(9 - result.failing.length);
    expect(result.failing).not.toContain('(operator)');
    expect(result.failing).not.toContain('SEQUENCE');
    expect(result.failing.filter((f) => f === 'SUM')).toHaveLength(1);
  });

  it('counts the number-format cases that show what the table expects', () => {
    expect(
      numberFormatConformance([
        { code: '0.00', value: 1.5, expected: '1.50' },
        { code: '0.00', value: 2, expected: 'wrong' },
        { code: 'yyyy', value: 0, expected: '1900' },
        { code: 'yyyy', value: 0, expected: '1904', dateSystem: 1904 },
        { code: '0', value: { toString: () => { throw new Error('boom'); } } as unknown as number, expected: 'x' },
      ])
    ).toEqual({ cases: 5, matched: 3, codes: 3 });
  });

  it('reads the tables of sheets-core: the engine matches nearly all of them', () => {
    const c = readConformance();
    expect(c.formula.cases).toBeGreaterThanOrEqual(400);
    expect(c.formula.matched / c.formula.cases).toBeGreaterThan(0.98);
    expect(c.numberFormat.matched).toBe(c.numberFormat.cases);
  });
});

/** The 35 limits the importers ship: the 7 of the safe zip and the 28 of the XLSX reader. */
const SHIPPED = FIXTURE_LIMITS;
const XLSX_ONLY = 'a budget of the XLSX reader: not read by the other importers';

/** The probes of a clean run: every kind rejected (the entity ones read inertly), every control read, `codes` codes all identical after the round trip. */
const cleanProbes = (codes = 60): Probes => {
  const cells: SafetyCell[] = KINDS.flatMap((k) =>
    SAFETY_FORMATS.map((format): SafetyCell => {
      const na = (k.id === 'binary-workbook' && format !== 'xlsx') || (k.id === 'traversal-shadow-part-rels' && format === 'docx') || (k.id.startsWith('budget-') && format !== 'xlsx');
      const bound = k.memory === undefined ? { bytes: 64 * 1024 * 1024, basis: 'a constant of 64 MB (this file exceeds no limit)' } : k.memory(SHIPPED);
      return { format, kind: k.id, what: k.what, verdict: na ? 'not-applicable' : k.expect.how === 'reject' ? 'rejected' : k.expect.how === 'cut' ? 'cut' : 'read-inert', detail: na ? (k.id === 'binary-workbook' ? 'only a workbook has one' : k.id.startsWith('budget-') ? XLSX_ONLY : 'no relationships part') : 'done', elapsedMs: 1, growthBytes: 1, allowedBytes: na ? 0 : bound.bytes, basis: na ? '' : bound.basis };
    })
  );
  const roundtrip: CodeResult[] = Array.from({ length: codes }, (_v, i) => ({ id: i + 1, code: `c${i}`, after: `c${i}`, again: `c${i}`, status: 'identical' }));
  return { safety: { controls: SAFETY_FORMATS.map((format) => ({ format, ok: true, detail: 'read' })), cells, limits: SHIPPED }, roundtrip };
};

describe('the scoreboard', () => {
  const conformance = (over: Partial<Conformance['formula']> = {}, matchedFormats = 100): Conformance => ({
    formula: { cases: 500, matched: 495, functions: 210, failing: ['A', 'A', 'B'], ...over },
    numberFormat: { cases: 100, matched: matchedFormats, codes: 60 },
  });
  const audit = (ok = true) => ({
    packages: 3,
    byLicence: [['MIT', 3]] as Array<[string, number]>,
    checks: [{ id: 'noCopyleftOnly' as const, ok, text: 't' }],
  });
  const record = (): BenchmarkRecord => parseBenchmarkRecord(readFileSync(path.join(__dirname, '../../../../', BENCHMARK_PATH), 'utf8'));
  const inputs = (over: Partial<Inputs> = {}): Inputs => ({
    reports: {
      xlsx: report(
        [file('f', { roundtrip: { status: 'ok', diff: { total: 1 } } as ReportFile['roundtrip'], ledger: { total: 2, mapped: 1, opaque: 0, dropped: 0, unaccounted: 1, refused: 0, unaccountedParts: ['p'] } }), file('g'), file('h', { roundtrip: { status: 'skipped-import-error', diff: null } as ReportFile['roundtrip'], ledger: { total: 1, mapped: 1, opaque: 0, dropped: 0, unaccounted: 0, refused: 0, unaccountedParts: [] } })],
        [board('L4', 'met'), board('L5', 'met', 'probe'), board('L7', 'not-met', '1 differences'), board('L8', 'not-met', '1 unaccounted')]
      ),
      pptx: report(
        [
          file('p', { ledger: { total: 2, mapped: 2, opaque: 0, dropped: 0, unaccounted: 2, refused: 0, unaccountedParts: [] } }),
          file('q', { roundtrip: { status: 'ok', diff: { total: 1 } } as ReportFile['roundtrip'] }),
          file('r', { roundtrip: { status: 'skipped-import-error', diff: null } as ReportFile['roundtrip'] }),
        ],
        [board('L12', 'not-measured'), board('L13', 'not-met'), board('L14', 'not-met')]
      ),
      docx: report([
        file('d1', { loss: [{ id: 'docx.x', label: 'x', count: 1, effect: 'e' }] }),
        file('d2', { roundtrip: { status: 'ok', diff: { total: 2 } } as ReportFile['roundtrip'] }),
        file('d3', { importError: 'refused', roundtrip: { status: 'skipped-import-error', diff: null } as ReportFile['roundtrip'] }),
      ]),
    },
    conformance: conformance(),
    probes: cleanProbes(),
    licences: audit(),
    loss: { missingFromPage: [], missingFromCode: [], codeCount: 10, pageCount: 12 },
    benchmarks: record(),
    functions: 229,
    playwright: { range: '^1.64.1', installed: '1.64.1', images: ['v1.64.1-noble'] },
    scenarioGaps: [],
    networkCheckOk: true,
    version: '0.4.1',
    ...over,
  });
  const byId = (i: Inputs) => Object.fromEntries(buildRows(i).map((r) => [r.id, r]));

  it('has twenty rows in order, with a status for each and a next step for each pending one', () => {
    const rows = buildRows(inputs());
    expect(rows.map((r) => r.id)).toEqual(Array.from({ length: 20 }, (_, n) => `L${n + 1}`));
    expect(rows.filter((r) => r.status === 'pending: Bharat').map((r) => r.id)).toEqual(['L1', 'L3', 'L9', 'L15', 'L16', 'L18']);
    for (const r of rows.filter((x) => x.status === 'pending: Bharat')) expect(r.next).toBeTruthy();
    for (const r of rows.filter((x) => x.status !== 'pending: Bharat')) expect(r.next).toBeUndefined();
    expect(rows.find((r) => r.id === 'L10')?.status).toBe('met');
    expect(rows.find((r) => r.id === 'L17')?.status).toBe('met');
  });

  it('passes the harness rows on and names the files of a missed row', () => {
    const rows = byId(inputs());
    expect(rows.L4.status).toBe('met');
    expect(rows.L7).toMatchObject({ status: 'not met', measured: '1 differences (f)' });
    expect(rows.L8.measured).toBe('1 unaccounted (f)');
    expect(rows.L12).toMatchObject({ status: 'not measured', measured: 'm' });
    expect(rows.L13.measured).toBe('m (p)');
    expect(rows.L14).toMatchObject({ status: 'not met', measured: 'm (q)' });
  });

  it('prints the unaccounted count and the refused count with the file names for L8, from the harness rows themselves', () => {
    const ledger = (over: Partial<NonNullable<ReportFile['ledger']>>) => ({ mapped: 3, opaque: 0, dropped: 0, unaccounted: 0, refused: 0, total: 3, unaccountedParts: [], ...over });
    const xlsxFiles = [file('a', { ledger: ledger({}) }), file('edge-no-workbook', { importError: 'x', ledger: ledger({ mapped: 0, refused: 4, total: 4 }) })];
    const base = inputs();
    const rows = byId({
      ...base,
      reports: { ...base.reports, xlsx: report(xlsxFiles, xlsxScoreboard(xlsxFiles)) },
    });
    expect(rows.L8.status).toBe('not measured');
    expect(rows.L8.measured).toContain('0 of 7 parts unaccounted');
    expect(rows.L8.measured).toContain('refused 4 parts in 1 file (edge-no-workbook, refused by design)');
    expect(renderScoreboard([rows.L8])).toContain('refused 4 parts in 1 file (edge-no-workbook, refused by design)');
  });

  it('keeps L8 not met, and names the file, when a file that was not expected to fail has unaccounted parts', () => {
    const ledger = (over: Partial<NonNullable<ReportFile['ledger']>>) => ({ mapped: 0, opaque: 0, dropped: 0, unaccounted: 0, refused: 0, total: 0, unaccountedParts: [], ...over });
    const xlsxFiles = [file('edge-no-workbook', { ledger: ledger({ refused: 4, total: 4 }) }), file('broken', { ledger: ledger({ unaccounted: 2, total: 2 }) })];
    const base = inputs();
    const rows = byId({
      ...base,
      reports: { ...base.reports, xlsx: report(xlsxFiles, xlsxScoreboard(xlsxFiles)) },
    });
    expect(rows.L8.status).toBe('not met');
    expect(rows.L8.measured).toMatch(/\(broken\)$/);
  });

  it('says a harness row is missing rather than guessing it', () => {
    const rows = byId(inputs({ reports: { ...inputs().reports, xlsx: report([], []) } }));
    expect(rows.L4).toMatchObject({ status: 'not measured', measured: 'the harness gave no row for this' });
  });

  it('judges the DOCX round trip and leaves the accepted list to the maintainer', () => {
    const rows = byId(inputs());
    expect(rows.L2).toMatchObject({ status: 'not met' });
    expect(rows.L2.measured).toBe(
      '2 raw differences in 1 of 2 round-tripped files (d2); covered by the 2 named exceptions (hyperlink-run-style, derived-table-grid): none; exception hits 0, invalid hits 0; 2 differences remaining; 0 failed, 1 skipped (import error)'
    );
    expect(rows.L1.measured).toContain('the harness is green');
    expect(rows.L1.measured).toContain('1 file with any loss, 1 items');
    const red = byId(inputs({ reports: { ...inputs().reports, docx: report([file('d')], [], false) } }));
    expect(red.L1.measured).toContain('RED');
    expect(red.L2.status).toBe('met');
    expect(red.L2.measured).toBe(
      '0 raw differences in 0 of 1 round-tripped files; covered by the 2 named exceptions (hyperlink-run-style, derived-table-grid): none; exception hits 0, invalid hits 0; 0 differences remaining; 0 failed, 0 skipped (import error)'
    );
    const broken = byId(inputs({ reports: { ...inputs().reports, docx: report([file('d', { roundtrip: { status: 'export-error', diff: null } as ReportFile['roundtrip'] })]) } }));
    expect(broken.L2.status).toBe('not met');
  });

  describe('the DOCX round-trip exceptions', () => {
    const entry = (path: string, after: string, kind: 'added' | 'changed' = 'added') => ({ path, kind, after, ...(kind === 'changed' && { before: '"x"' }) });
    const styled = (id: string, extra: Array<ReturnType<typeof entry>> = []): ReportFile => {
      const entries = [entry('sections[0].blocks[2].content[1].style', '{"underline":true,"color":"#0563c1"}'), ...extra];
      return file(id, {
        roundtrip: { status: 'ok', diff: { total: entries.length, entries } } as unknown as ReportFile['roundtrip'],
        roundtripExceptions: [{ name: 'hyperlink-run-style', path: 'sections[0].blocks[2].content[1].style' }],
      });
    };
    const gridded = (id: string): ReportFile => {
      const entries = [entry('sections[0].blocks[12].colWidths', '[624]'), entry('sections[0].blocks[12].rows[0].cells[0].colwidth', '[624]')];
      return file(id, {
        roundtrip: { status: 'ok', diff: { total: 2, entries } } as unknown as ReportFile['roundtrip'],
        roundtripExceptions: entries.map((e) => ({ name: 'derived-table-grid', path: e.path })),
      });
    };
    const l2 = (files: ReportFile[]) => byId(inputs({ reports: { ...inputs().reports, docx: report(files) } })).L2;

    it('is met when every difference is an instance of a named exception, and prints the raw count, each exception with its files and the hit count', () => {
      const row = l2([styled('edge-a'), gridded('edge-b'), file('clean'), file('nodiff', { roundtrip: { status: 'ok', diff: null } as ReportFile['roundtrip'] })]);
      expect(row.status).toBe('met');
      expect(row.measured).toBe(
        '3 raw differences in 2 of 4 round-tripped files (edge-a, edge-b); covered by the 2 named exceptions (hyperlink-run-style, derived-table-grid): hyperlink-run-style 1 (edge-a); derived-table-grid 2 (edge-b); exception hits 3, invalid hits 0; 0 differences remaining; 0 failed, 0 skipped (import error)'
      );
    });

    it('is not met when a new kind of difference sits beside the exceptions, and prints it as remaining', () => {
      const row = l2([styled('edge-a', [entry('sections[0].blocks[0].text', '"b"', 'changed')]), gridded('edge-b')]);
      expect(row.status).toBe('not met');
      expect(row.measured).toContain('4 raw differences');
      expect(row.measured).toContain('exception hits 3, invalid hits 0; 1 difference remaining');
    });

    it('is not met for a hit that is not a named exception or has not its shape', () => {
      const bad = styled('edge-a');
      bad.roundtripExceptions = [{ name: 'something-new', path: 'sections[0].blocks[2].content[1].style' }];
      const row = l2([bad]);
      expect(row.status).toBe('not met');
      expect(row.measured).toContain('exception hits 0, invalid hits 1; 1 difference remaining');
      const wrongValue = styled('edge-a');
      wrongValue.roundtrip.diff!.entries[0].after = '{"color":"#ff0000"}';
      expect(l2([wrongValue]).status).toBe('not met');
    });

    it('is not met when a hit is listed twice for one difference, though nothing remains', () => {
      const twice = styled('edge-a');
      twice.roundtripExceptions = [...twice.roundtripExceptions!, ...twice.roundtripExceptions!];
      const row = l2([twice]);
      expect(row.measured).toContain('exception hits 1, invalid hits 1; 0 differences remaining');
      expect(row.status).toBe('not met');
    });

    it('is not met when a file failed, whatever the exceptions cover', () => {
      const failed = file('x', { roundtrip: { status: 'reimport-error', diff: null } as ReportFile['roundtrip'] });
      expect(l2([styled('edge-a'), failed]).status).toBe('not met');
    });
  });

  it('meets L5 only on the cases, the percentage and the functions together', () => {
    expect(byId(inputs()).L5.status).toBe('met');
    expect(byId(inputs()).L5.measured).toContain('495 of 500 cases match (99.0%) over 210 functions');
    expect(byId(inputs()).L5.measured).toContain('the cases that do not match: A, B');
    expect(byId(inputs({ conformance: conformance({ functions: 194 }) })).L5.status).toBe('not met');
    expect(byId(inputs({ conformance: conformance({ cases: 300, matched: 300 }) })).L5.status).toBe('not met');
    expect(byId(inputs({ conformance: conformance({ matched: 400 }) })).L5.status).toBe('not met');
  });

  describe('L6', () => {
    const l6 = (over: Partial<Inputs> = {}) => byId(inputs(over)).L6;
    const failing = (n: number): CodeResult[] =>
      cleanProbes().roundtrip.map((r, i) => (i < n ? { ...r, status: 'changed', after: i === 0 ? null : 'other' } : r));

    it('is met when the display and the round trip both are, and prints both halves', () => {
      const row = l6();
      expect(row.status).toBe('met');
      expect(row.measured).toContain('display: 100 of 100 cases match (100.0%) over 60 codes');
      expect(row.measured).toContain('60 of 60 (100.0%), 60 identical to the source code (100.0%) and 0 by a normalisation');
      expect(row.measured).toContain('every code survives');
      expect(row.measured).toContain('[the page of the round trip](number-format-roundtrip.md)');
    });

    it('is not met when the display is below 98%, even with every code surviving', () => {
      expect(l6({ conformance: conformance({}, 97) }).status).toBe('not met');
      expect(l6({ conformance: conformance({}, 98) }).status).toBe('met');
    });

    it('is not met when the codes that survive are under 95%, and names the codes that do not (id, code, what came back)', () => {
      const row = l6({ probes: { ...cleanProbes(), roundtrip: failing(4) } });
      expect(row.status).toBe('not met');
      expect(row.measured).toContain('56 of 60 (93.3%)');
      expect(row.measured).toContain('4 do not survive: 1 `c0` -> lost; 2 `c1` -> `other`; 3 `c2` -> `other`; 4 `c3` -> `other`');
      expect(l6({ probes: { ...cleanProbes(), roundtrip: failing(1) } }).measured).toContain('1 does not survive: 1 `c0` -> lost');
    });

    it('is met at exactly 95% and not below it', () => {
      expect(l6({ probes: { ...cleanProbes(20), roundtrip: failing(1).slice(0, 20) }, conformance: { ...conformance(), numberFormat: { cases: 100, matched: 100, codes: 20 } } }).status).toBe('met');
      expect(l6({ probes: { ...cleanProbes(20), roundtrip: failing(2).slice(0, 20) }, conformance: { ...conformance(), numberFormat: { cases: 100, matched: 100, codes: 20 } } }).status).toBe('not met');
    });

    it('counts the normalised codes apart from the identical ones', () => {
      const roundtrip = cleanProbes().roundtrip.map((r, i): CodeResult => (i < 2 ? { ...r, status: 'normalised' } : r));
      expect(l6({ probes: { ...cleanProbes(), roundtrip } }).measured).toContain('60 of 60 (100.0%), 58 identical to the source code (96.7%) and 2 by a normalisation');
    });

    it('names at most ten codes and counts the rest', () => {
      const row = l6({ probes: { ...cleanProbes(), roundtrip: failing(12) } });
      expect(row.measured).toContain('12 do not survive');
      expect(row.measured).toContain('; 2 more;');
      expect(row.measured).not.toContain('11 `c10`');
    });

    it('is not measured when no code went through the exporter or the count differs from the table, and keeps the display figure', () => {
      for (const roundtrip of [[], cleanProbes(59).roundtrip]) {
        const row = l6({ probes: { ...cleanProbes(), roundtrip } });
        expect(row.status).toBe('not measured');
        expect(row.measured).toContain('display: 100 of 100 cases match');
        expect(row.measured).toContain('not measured');
      }
    });
  });

  describe('L11', () => {
    const ok = (id: string, rejected: boolean) => file(id, { importError: rejected ? 'a named message' : null });
    const reports = (xlsxFiles: ReportFile[]) => ({
      xlsx: report(xlsxFiles),
      pptx: report([ok('edge-encrypted', true), ok('edge-legacy-ppt', true)]),
      docx: report([ok('edge-zip-bomb', true), ok('edge-entity-bomb', false)]),
    });
    const goodCorpus = reports([ok('edge-encrypted', true), ok('edge-legacy-xls', true), ok('edge-xml-entities', false)]);
    const withCells = (change: (c: SafetyCell) => SafetyCell): Probes => {
      const p = cleanProbes();
      return { ...p, safety: { ...p.safety, cells: p.safety.cells.map(change) } };
    };
    const l11 = (over: Partial<Inputs> = {}) => byId(inputs({ reports: goodCorpus, ...over })).L11;

    it('is met when the corpus probes and every applicable cell of the matrix end as expected, and prints the matrix', () => {
      const row = l11();
      expect(row.status).toBe('met');
      expect(row.measured).toContain('7 of 7 probes of the corpora end as expected');
      expect(row.measured).toContain(`65 kinds x 3 formats (xlsx, pptx, docx), 136 applicable cells and 59 not applicable (traversal-shadow-part-rels for docx: no relationships part; binary-workbook for pptx and docx: only a workbook has one; 28 kinds (budget-maxTotalCells to budget-maxImageTotalPixels) for pptx and docx: ${XLSX_ONLY})`);
      expect(row.measured).toContain('136 of 136 end as expected');
      expect(row.measured).toContain('or for the reader budgets a cut that the reader reports and a result within the limit');
      expect(row.measured).toContain('none read through or refused with an unnamed error');
      expect(row.measured).toContain('controls 3 of 3');
      expect(row.measured).toContain("each probe's memory growth is held to a bound, and a probe that exceeds a shipped limit or sits at one is held to one derived from that limit");
      expect(row.measured).toContain('bomb-ratio: the ratio floor (16 MB, under which a part\'s ratio is not judged), plus 32 MB for the runtime');
      expect(row.measured).toContain('bomb-total: 1/16 of the total size limit (1024 MB), plus 32 MB for the runtime');
      expect(row.measured).toContain('bomb-part-size: 1/16 of the part size limit (500 MB), plus 32 MB for the runtime');
      expect(row.measured).toContain('entries-at-limit: 4 KB for each of the 20000 entries read, plus 32 MB for the runtime');
      expect(row.measured).toContain('every other probe (a small file that exceeds no limit) is held to a constant 64 MB, and every probe to 30 s (90 s for a reader budget, which reads a file of up to a hundred megabytes of XML); all stayed within their bounds');
      expect(row.measured).toContain('clause 1 (136 of 136 cells as expected; traversal, bomb, entity, encrypted and legacy files evidenced in the Node and the browser decode paths) is evidenced');
      expect(row.measured).toContain(`clause 2 (no import over the limits allocates beyond them): 35 of 35 shipped limits are probed (${Object.keys(SHIPPED).join(', ')})`);
      expect(row.measured).not.toContain('are not:');
      expect(row.measured).toContain('budget-maxTotalCells: 5000000 cells at 512 bytes for each');
      expect(row.next).toBeUndefined();
      expect(row.measured).not.toContain('not derived from a shipped limit');
      expect(row.measured).toContain('files the bar does not name are observed, not judged, and do not change the row (0 kinds:');
      expect(row.measured).toContain('(0 kinds: a symbolic link, a nested zip, 20,000 nested elements, a lone `..` entry)');
      expect(row.measured).not.toContain('duplicate names');
      expect(row.measured).toContain('[the page of the safety probes](safety-probes.md)');
    });

    it('is not met while a shipped limit has no probe, with the numbers and the measurement that is next, and met again when every limit is probed', () => {
      const p = cleanProbes();
      const more = { ...SHIPPED, maxBrandNew: 1, maxAnotherNew: 2 };
      const row = l11({ probes: { ...p, safety: { ...p.safety, limits: more } } });
      expect(row.status).toBe('not met');
      expect(row.measured).toContain('136 of 136 end as expected');
      expect(row.measured).toContain('clause 1 (136 of 136 cells as expected; traversal, bomb, entity, encrypted and legacy files evidenced in the Node and the browser decode paths) is evidenced');
      expect(row.measured).toContain('35 of 37 shipped limits are probed (');
      expect(row.measured).toContain('), 2 are not: maxBrandNew, maxAnotherNew');
      expect(row.next).toContain('L11-READER-BUDGET-PROBES: one over-limit probe per reader-budget family');
      expect(row.next).toContain('2 limits unprobed');
      expect(row.next).toContain('memory bound derived from the limit it exceeds');
      // the same fixture with the list of the limits the probes cover is met
      expect(l11({ probes: p }).status).toBe('met');
    });

    it('never lets the limits mask a failing cell: a cell not as expected is not met whatever the probed count', () => {
      const bad = withCells((c) => (c.format === 'pptx' && c.kind === 'traversal-dotdot' ? { ...c, verdict: 'read-through' } : c));
      const row = l11({ probes: bad });
      expect(row.status).toBe('not met');
      expect(row.measured).toContain('clause 1 (135 of 136 cells as expected; traversal, bomb, entity, encrypted and legacy files evidenced in the Node and the browser decode paths) is not evidenced');
      expect(row.next).toBeUndefined();
      const both = l11({ probes: { ...bad, safety: { ...bad.safety, limits: { ...SHIPPED, maxBrandNew: 1 } } } });
      expect(both.status).toBe('not met');
      expect(both.next).toBeUndefined();
    });

    it('says which probed limit has a cell failing, on the row, and not for limits whose cells all ended as expected', () => {
      const bad = withCells((c) => (c.format === 'xlsx' && c.kind === 'budget-maxRows' ? { ...c, verdict: 'out-of-bounds' } : c));
      const row = l11({ probes: bad });
      expect(row.status).toBe('not met');
      expect(row.measured).toContain('35 of 35 shipped limits are probed (');
      expect(row.measured).toContain('), of which probed with the cell failing: maxRows');
      expect(row.measured).toContain('1 does not: xlsx/budget-maxRows (out-of-bounds)');
      expect(l11().measured).not.toContain('cell failing');
    });

    it('is not met when a cell was read through, refused with a wrong or unnamed error, expanded or out of bounds, and lists it by format and kind', () => {
      for (const verdict of ['read-through', 'wrong-error', 'expanded', 'oversized-model', 'out-of-bounds'] as const) {
        const row = l11({ probes: withCells((c) => (c.format === 'pptx' && c.kind === 'traversal-dotdot' ? { ...c, verdict } : c)) });
        expect(row.status).toBe('not met');
        expect(row.measured).toContain('135 of 136 end as expected');
        expect(row.measured).toContain(`1 does not: pptx/traversal-dotdot (${verdict})`);
      }
      const two = l11({ probes: withCells((c) => (c.kind === 'bomb-total' && c.format !== 'docx' ? { ...c, verdict: 'wrong-error' } : c)) });
      expect(two.measured).toContain('134 of 136 end as expected');
      expect(two.measured).toContain('2 do not: xlsx/bomb-total (wrong-error), pptx/bomb-total (wrong-error)');
    });

    it('prints no measured peak (they vary from run to run), and says so when a probe went over its bound', () => {
      const peaks = (elapsedMs: number, growthBytes: number) => l11({ probes: withCells((c) => (c.format === 'xlsx' && c.kind === 'bomb-ratio' ? { ...c, elapsedMs, growthBytes } : c)) });
      expect(peaks(4000, 100).measured).not.toMatch(/at most \d+ s/);
      expect(peaks(4000, 100).status).toBe('met');
      const over = withCells((c) => (c.format === 'xlsx' && c.kind === 'bomb-ratio' ? { ...c, verdict: 'out-of-bounds' } : c));
      const row = l11({ probes: over });
      expect(row.status).toBe('not met');
      expect(row.measured).toContain('one did not');
    });

    it('is not measured when the probes were not given the shipped limits, or an empty list of them (no bound is then derived from one, and nothing is left unprobed in a list of nothing)', () => {
      const p = cleanProbes();
      const { limits: _limits, ...safety } = p.safety;
      const row = l11({ probes: { ...p, safety } });
      expect(row.status).toBe('not measured');
      expect(row.measured).toContain('run-time matrix: not measured (the probes were not given the shipped limits (none, or an empty list), so no bound is derived from one and no limit is counted)');
      // an empty list reads the same, never met (0 of 0 would leave nothing unprobed)
      const empty = l11({ probes: { ...p, safety: { ...p.safety, limits: {} as typeof SHIPPED } } });
      expect(empty.status).toBe('not measured');
      expect(empty.measured).toContain('not measured (the probes were not given the shipped limits (none, or an empty list)');
      expect(empty.next).toBeUndefined();
      // a corpus probe that failed is still a failure of the row
      const bad = byId(inputs({ reports: reports([file('edge-encrypted', { importError: '' }), file('edge-legacy-xls', { importError: 'x' }), file('edge-xml-entities', { importError: null })]), probes: { ...p, safety: { ...p.safety, limits: {} as typeof SHIPPED } } })).L11;
      expect(bad.status).toBe('not met');
    });

    it('states the full impact of the traversal finding on the row, derived from the shadow cells, and stays not met', () => {
      const shadow = withCells((c) => (c.kind === 'traversal-shadow' ? { ...c, verdict: 'read-through', detail: 'read; it replaced a real part' } : c.kind === 'traversal-shadow-part-rels' && c.format === 'xlsx' ? { ...c, verdict: 'wrong-error' } : c));
      const row = l11({ probes: shadow });
      expect(row.status).toBe('not met');
      expect(row.measured).toContain('replaced the real part that precedes it in xlsx, pptx, docx (its content reached the model)');
      expect(row.measured).toContain('a bypass of the part-name check, not a new write capability');
      expect(row.measured).toContain('xlsx wrong-error');
      expect(row.measured).toContain('xlsx/traversal-shadow-part-rels (wrong-error)');
      expect(l11().measured).not.toContain('bypass of the part-name check');
    });

    it('is not met when a corpus probe does not end as expected, even with a clean matrix', () => {
      const bad = byId(inputs({ reports: reports([file('edge-encrypted', { importError: '' }), file('edge-legacy-xls', { importError: 'x', importExpectation: 'unexpected-success' }), file('edge-xml-entities', { importError: 'it threw' })]) })).L11;
      expect(bad.status).toBe('not met');
      expect(bad.measured).toContain('4 of 7 probes');
      expect(bad.measured).toContain('encrypted XLSX (xlsx/edge-encrypted)');
      expect(bad.measured).toContain('legacy .xls (xlsx/edge-legacy-xls)');
      expect(bad.measured).toContain('XLSX with XML entities (xlsx/edge-xml-entities)');
      expect(byId(inputs({ reports: reports([]) })).L11.measured).toContain('encrypted XLSX (xlsx/edge-encrypted)');
    });

    it('is not measured when a control package is refused (its cells prove nothing) or the matrix has a hole', () => {
      const p = cleanProbes();
      const control = l11({ probes: { ...p, safety: { ...p.safety, controls: p.safety.controls.map((c) => (c.format === 'docx' ? { ...c, ok: false } : c)) } } });
      expect(control.status).toBe('not measured');
      expect(control.measured).toContain('run-time matrix: not measured (the control package of docx is refused, so its cells prove nothing)');
      const hole = l11({ probes: { ...p, safety: { ...p.safety, cells: p.safety.cells.slice(1) } } });
      expect(hole.status).toBe('not measured');
      expect(hole.measured).toContain('a format or a kind has no cell');
      expect(hole.measured).toContain('7 of 7 probes of the corpora');
    });

    it('is not measured, with the reason on the row, when the probes child did not finish', () => {
      const p: Probes = { safety: { controls: [], cells: [] }, roundtrip: [], notMeasured: 'the run-time probes did not finish (spawnSync node ETIMEDOUT; bound 600 s)' };
      const row = l11({ probes: p });
      expect(row.status).toBe('not measured');
      expect(row.measured).toContain('run-time matrix: not measured (the run-time probes did not finish (spawnSync node ETIMEDOUT; bound 600 s))');
      const l6 = byId(inputs({ probes: p })).L6;
      expect(l6.status).toBe('not measured');
      expect(l6.measured).toContain('codes that survive a round trip: not measured (the run-time probes did not finish (spawnSync node ETIMEDOUT; bound 600 s))');
      expect(l6.measured).toContain('display: ');
    });

    it('is not measured when the child did not finish, whatever data the probes carry', () => {
      const row = l11({ probes: { ...cleanProbes(), notMeasured: 'the child was killed' } });
      expect(row.status).toBe('not measured');
      expect(row.measured).toContain('run-time matrix: not measured (the child was killed)');
      expect(byId(inputs({ probes: { ...cleanProbes(), notMeasured: 'the child was killed' } })).L6.status).toBe('not measured');
    });

    it('stays not met when a corpus probe failed and the matrix could not be read', () => {
      const p = cleanProbes();
      const row = l11({ probes: { ...p, safety: { ...p.safety, cells: [] } }, reports: reports([]) });
      expect(row.status).toBe('not met');
      expect(row.measured).toContain('run-time matrix: not measured');
    });
  });

  it('meets L19 only when every part holds, and says which does not', () => {
    expect(byId(inputs()).L19.status).toBe('met');
    expect(byId(inputs()).L19.measured).toContain('scenario map: no `*-GAP-01`');
    const worse = byId(
      inputs({
        reports: { ...inputs().reports, pptx: report([], [], false) },
        networkCheckOk: false,
        playwright: { range: '^1.65.0', installed: '1.64.1', images: ['v1.64.1-noble', 'v1.63.0-noble'] },
        scenarioGaps: [{ id: 'S-GAP-01', title: 'Import / export' }],
      })
    ).L19;
    expect(worse.status).toBe('not met');
    expect(worse.measured).toContain('pptx red');
    expect(worse.measured).toContain('check:network red');
    expect(worse.measured).toContain('S-GAP-01 "Import / export" is still there');
    expect(byId(inputs({ playwright: { range: '1.64.1', installed: '1.64.1', images: [] } })).L19.status).toBe('not met');
    expect(byId(inputs({ playwright: { range: '1.64.1', installed: '1.64.1', images: ['v1.64.1-noble'] } })).L19.status).toBe('met');
  });

  it('meets L20 from the audit and reports the reconciliation of the ids under L18', () => {
    expect(byId(inputs()).L20.status).toBe('met');
    expect(byId(inputs({ licences: audit(false) })).L20.status).toBe('not met');
    expect(byId(inputs({ licences: audit(false) })).L20.measured).toContain('NO: t');
    expect(byId(inputs()).L18.measured).toContain('agree (10 in the code)');
    const differ = byId(inputs({ loss: { missingFromPage: ['xlsx.a'], missingFromCode: [], codeCount: 3, pageCount: 3 } })).L18;
    expect(differ.measured).toContain('DIFFER (not in the page: xlsx.a; not in the code: none)');
    expect(byId(inputs({ loss: { missingFromPage: [], missingFromCode: ['xlsx.b'], codeCount: 3, pageCount: 3 } })).L18.measured).toContain('not in the page: none; not in the code: xlsx.b');
  });

  it('prints a table with a tally, escapes pipes and renders the page with the pending steps and the licences', () => {
    const rows = buildRows(inputs());
    const table = renderScoreboard([{ ...rows[0], criterion: 'a | b\nc' }, ...rows.slice(1)]);
    expect(table.split('\n')[0]).toBe('| Row | Area | Criterion | Target | Measured | Status |');
    expect(table).toContain('a \\| b c');
    expect(table).toMatch(/\n\d+ met, \d+ not met, \d+ not measured, 6 pending: Bharat \(of 20\)\.$/);
    const page = renderPage(rows, audit());
    expect(page).toContain('# Launch readiness');
    expect(page).toContain('- **L3**: Fill fixtures/docx/real-app-checks.md');
    expect(page).toContain('| MIT | 3 |');
    // a row that is not met and names its next measurement is not listed under the pending steps
    expect(page).not.toContain('## Next measurements');
    const gap = renderPage(rows.map((r) => (r.id === 'L11' ? { ...r, status: 'not met' as const, next: 'L11-X: a probe' } : r)), audit());
    expect(gap).toContain('## Next measurements\n\n- **L11**: L11-X: a probe');
    expect(gap.slice(gap.indexOf('## Pending for Bharat'), gap.indexOf('## Next measurements'))).not.toContain('L11-X');
    expect(page).not.toMatch(/\d{4}-\d{2}-\d{2}T/);
  });
});

const RUN_PAIRS = ['49924582604', '49939552734', '49990867009', '50005083300'].flatMap((run) => [`${run}/22`, `${run}/24`]);

describe('the benchmark record (L10 and L17)', () => {
  const text = readFileSync(path.join(__dirname, '../../../../', BENCHMARK_PATH), 'utf8');
  const withFigure = (id: string, value: number | string): BenchmarkRecord => {
    const r = JSON.parse(text) as BenchmarkRecord;
    (r.figures[id] as { value: unknown }).value = value;
    return r;
  };
  const mutated = (edit: (r: BenchmarkRecord) => void): string => {
    const r = JSON.parse(text) as BenchmarkRecord;
    edit(r);
    return JSON.stringify(r);
  };

  it('has every figure the two rows need, each with its unit, statistic and command, and the machine class in words', () => {
    const r = parseBenchmarkRecord(text);
    expect(r.machine).toBe('shared 8 vCPU box, not CI');
    expect(Object.keys(r.figures).sort()).toEqual([...REQUIRED_FIGURES].sort());
    expect(text).not.toMatch(/20\d\d-\d\d-\d\d|\/tmp|\/home|\/workspace/);
  });
  it('refuses a record with a figure missing, not a positive number, or without its words', () => {
    for (const id of REQUIRED_FIGURES) expect(() => parseBenchmarkRecord(mutated((r) => delete r.figures[id]))).toThrow(`the figure ${id} is missing`);
    expect(() => parseBenchmarkRecord(mutated((r) => ((r.figures['l10.openMs'] as { value: unknown }).value = '6.2')))).toThrow('l10.openMs is not a positive number');
    expect(() => parseBenchmarkRecord(mutated((r) => (r.figures['l10.openMs'].value = 0)))).toThrow('l10.openMs is not a positive number');
    expect(() => parseBenchmarkRecord(mutated((r) => (r.figures['l10.openMs'].value = Infinity)))).toThrow('l10.openMs is not a positive number');
    expect(() => parseBenchmarkRecord(mutated((r) => (r.figures['l10.openMs'].command = '')))).toThrow('needs its unit, statistic and command');
    expect(() => parseBenchmarkRecord(mutated((r) => (r.figures['l10.openMs'].unit = '')))).toThrow('needs its unit, statistic and command');
    expect(() => parseBenchmarkRecord(mutated((r) => (r.figures['l10.openMs'].statistic = '')))).toThrow('needs its unit, statistic and command');
    expect(() => parseBenchmarkRecord(mutated((r) => (r.machine = '')))).toThrow('machine class');
    expect(() => parseBenchmarkRecord(mutated((r) => (r.provenance = '')))).toThrow('provenance');
    expect(() => parseBenchmarkRecord(mutated((r) => ((r as { machine: unknown }).machine = 8)))).toThrow('machine class');
    expect(() => parseBenchmarkRecord(JSON.stringify({ machine: 'm', provenance: 'p' }))).toThrow('l10.longestTaskMs is missing');
  });
  it('L10 is met on the recorded figures, every one the worst median of CI runs on a runner, each within its bar', () => {
    const row = l10Row(parseBenchmarkRecord(text));
    expect(row.status).toBe('met');
    expect(row.measured).toContain('longest main-thread task 55 ms against 200 ms: met (worst median; medians 30 ms to 55 ms across 8 jobs, worst single run 93 ms)');
    expect(row.measured).toContain('open end to end 3.1 s against 5 s: met (worst median; medians 1.8 s to 3.1 s across 8 jobs, worst single run 3.2 s)');
    expect(row.measured).toContain('peak process RSS 559 MB against 600 MB: met (worst median; medians 480 MB to 559 MB across 8 jobs, worst single run 567 MB)');
    expect(row.measured).toContain('the memory bar is the peak resident size of the measuring process');
    expect(row.measured).toContain('KiB/1024 (MiB) compared with the bar\'s 600 as it is, and the worst single run of 567 MiB is about 595 MB decimal, 33 MiB under the bar (5 MiB under the bar read as 600 decimal MB, 572 MiB): the memory margin is the thin one');
    expect(row.measured).toContain('measured by the CI job "L10 bench" on a GitHub Actions runner (runs 49924582604, 49939552734, 49990867009 and 50005083300)');
    expect(row.measured).toContain('the worst of the cited runs, not of every run: runs of later commits are not in the record and are read from the job');
    expect(row.measured).toContain('AMD EPYC 9V45');
    expect(row.measured).toContain('the worst median of five runs in fresh processes across those runs and both Node 22 and Node 24, not the best');
    expect(row.measured).toContain('AMD EPYC 9V45');
    expect(row.measured).toContain('AMD EPYC 7763');
    expect(row.measured).toContain('A snapshot of the cited runs, not a live status');
    expect(row.measured).toContain('shows red when a median misses a bar, it is not a required check on pull requests');
    expect(row.measured).toContain('0.6.0 cannot be released unless the job is green on the release commit on master, on Node 22 and on Node 24');
    expect(row.measured).toContain('kept 90 days');
    expect(row.measured).toContain('the record is refreshed from that run if the code under test changed');
    expect(row.measured).not.toMatch(/memory-budget|maintainer|not CI|not evidenced/);
    const r = parseBenchmarkRecord(text);
    for (const id of ['l10.longestTaskMs', 'l10.openMs', 'l10.peakRssMb']) {
      const runs = r.figures[id].ciRuns ?? [];
      expect(runs.map((x) => `${x.run}/${x.node}`)).toEqual(RUN_PAIRS);
      expect(runs.every((x) => /^\d+$/.test(x.run))).toBe(true);
      expect(r.figures[id].machine).toContain('GitHub-hosted');
      expect(r.figures[id].command).toContain('runs 49924582604, 49939552734, 49990867009 and 50005083300');
      expect(r.figures[id].statistic).toContain('worst median');
      expect(r.figures[id].statistic).toContain('worst single run');
    }
    expect(r.figures['l10.peakRssMb'].statistic).toContain('KiB divided by 1024 (MiB)');
    expect(r.provenance).toContain('not a live status');
    expect(r.provenance).toContain('not a required check');
    expect(r.provenance).toContain('90 days');
  });
  it('the figure of each CI row is the worst median of its runs, not the best, the first or the last', () => {
    const r = parseBenchmarkRecord(text);
    const worst = (id: string): number => Math.max(...(r.figures[id].ciRuns ?? []).map((x) => x.median));
    expect([r.figures['l10.longestTaskMs'].value, r.figures['l10.openMs'].value, r.figures['l10.peakRssMb'].value]).toEqual([55, 3138, 559]);
    for (const id of ['l10.longestTaskMs', 'l10.openMs', 'l10.peakRssMb']) expect(r.figures[id].value).toBe(worst(id));
    // a figure that takes the best (or any other) median of its runs is refused, naming the worst
    for (const id of ['l10.longestTaskMs', 'l10.openMs', 'l10.peakRssMb']) {
      const best = Math.min(...(r.figures[id].ciRuns ?? []).map((x) => x.median));
      expect(() => parseBenchmarkRecord(mutated((m) => (m.figures[id].value = best)))).toThrow(`the figure ${id} is ${best}, not the worst median of its runs (${worst(id)})`);
      expect(() => parseBenchmarkRecord(mutated((m) => (m.figures[id].value = worst(id) + 1)))).toThrow('not the worst median of its runs');
    }
  });
  it('a record whose worst median is over its bar reads not met in that part', () => {
    const r = JSON.parse(text) as BenchmarkRecord;
    const f = r.figures['l10.peakRssMb'];
    (f.ciRuns ?? [])[1].median = 601;
    (f.ciRuns ?? [])[1].max = 610;
    f.value = 601;
    const row = l10Row(parseBenchmarkRecord(JSON.stringify(r)));
    expect(row.status).toBe('not met');
    expect(row.measured).toContain('peak process RSS 601 MB against 600 MB: not met');
  });
  it('L10 is not met, even with every figure in its bar, while one figure is not of a CI run', () => {
    for (const lacking of ['ciRuns', 'machine'] as const) {
      for (const id of ['l10.longestTaskMs', 'l10.openMs', 'l10.peakRssMb']) {
        const r = JSON.parse(text) as BenchmarkRecord;
        delete r.figures[id][lacking];
        const row = l10Row(r);
        expect(row.status).toBe('not met');
        expect(row.measured).toContain('not evidenced in CI');
        expect(row.measured).toContain('recorded from the benchmark commands on a shared 8 vCPU box, not CI');
        expect(row.measured.match(/: not met/g)).toBeNull();
      }
    }
  });
  it('a figure with an empty or non-string machine is refused', () => {
    for (const bad of ['', 7]) {
      expect(() => parseBenchmarkRecord(mutated((r) => ((r.figures['l10.openMs'] as unknown as Record<string, unknown>).machine = bad)))).toThrow('the machine of the figure l10.openMs must be given in words');
    }
  });
  it('a list of CI runs that is empty or not a list is refused', () => {
    for (const bad of [[], null, '49924582604', {}]) {
      expect(() => parseBenchmarkRecord(mutated((r) => ((r.figures['l10.openMs'] as unknown as Record<string, unknown>).ciRuns = bad)))).toThrow('the ciRuns of the figure l10.openMs must be a list of at least one run');
    }
  });
  it('a run that is not made of digits, or an entry that is not a run, is refused', () => {
    for (const bad of ['', 'abc', '4992 4582', '49924582604x', 'x49924582604', '-1', '1.5', 49924582604]) {
      expect(() => parseBenchmarkRecord(mutated((r) => ((r.figures['l10.openMs'].ciRuns?.[0] as unknown as Record<string, unknown>).run = bad)))).toThrow('the run of an entry of ciRuns of the figure l10.openMs must be made of digits');
    }
    for (const bad of [null, 7, 'x']) {
      expect(() => parseBenchmarkRecord(mutated((r) => ((r.figures['l10.openMs'].ciRuns as unknown[])[1] = bad)))).toThrow('must be made of digits');
    }
  });
  it('an entry without its Node version, or with a median and range that are not positive and in order, is refused', () => {
    expect(() => parseBenchmarkRecord(mutated((r) => ((r.figures['l10.openMs'].ciRuns?.[0] as unknown as Record<string, unknown>).node = '')))).toThrow('the Node version of run 49924582604');
    for (const [key, bad] of [['median', 0], ['min', -1], ['max', 'x'], ['median', Infinity], ['min', 99999], ['max', 1]] as const) {
      expect(() => parseBenchmarkRecord(mutated((r) => ((r.figures['l10.openMs'].ciRuns?.[0] as unknown as Record<string, unknown>)[key] = bad)))).toThrow('must be positive numbers with min <= median <= max');
    }
  });
  describe('the runs of the L10 figures as a set (hostile records)', () => {
    const L10 = ['l10.longestTaskMs', 'l10.openMs', 'l10.peakRssMb'];
    const entries = (r: BenchmarkRecord, id: string) => r.figures[id].ciRuns ?? [];
    const notMet = (r: BenchmarkRecord): void => {
      const row = l10Row(r);
      expect(row.status).toBe('not met');
      expect(row.measured).toContain('not evidenced in CI');
    };

    it('refuses a (run, Node) job listed twice in a figure, naming it, and reads such a record as not met', () => {
      for (const id of L10) {
        const dup = (r: BenchmarkRecord): void => {
          const e = entries(r, id);
          e.push({ ...e[2] });
        };
        expect(() => parseBenchmarkRecord(mutated(dup))).toThrow(`the ciRuns of the figure ${id} list the job 49939552734/22 (run/Node) twice`);
        const r = JSON.parse(text) as BenchmarkRecord;
        dup(r);
        notMet(r);
      }
    });
    it('the same run with the same Node version twice is refused even when the medians differ, and the same run on the other version is not a duplicate', () => {
      expect(() => parseBenchmarkRecord(mutated((r) => entries(r, 'l10.openMs').push({ ...entries(r, 'l10.openMs')[0], median: 1800, max: 1930 })))).toThrow('twice');
      expect(() => parseBenchmarkRecord(text)).not.toThrow();
    });
    it('refuses a figure with no job of Node 22, or none of Node 24, and a figure of one job', () => {
      for (const id of L10) {
        for (const [node, other] of [['22', '24'], ['24', '22']] as const) {
          const drop = (r: BenchmarkRecord): void => {
            r.figures[id].ciRuns = entries(r, id).filter((x) => x.node !== node);
            r.figures[id].value = Math.max(...entries(r, id).map((x) => x.median));
          };
          expect(() => parseBenchmarkRecord(mutated(drop))).toThrow(`the ciRuns of the figure ${id} have no job of Node ${node}`);
          const r = JSON.parse(text) as BenchmarkRecord;
          drop(r);
          expect(entries(r, id).every((x) => x.node === other)).toBe(true);
          notMet(r);
        }
        const one = (r: BenchmarkRecord): void => {
          r.figures[id].ciRuns = entries(r, id).slice(0, 1);
          r.figures[id].value = entries(r, id)[0].median;
        };
        expect(() => parseBenchmarkRecord(mutated(one))).toThrow(/have no job of Node 24/);
        const r = JSON.parse(text) as BenchmarkRecord;
        one(r);
        notMet(r);
      }
    });
    it('refuses figures that cite different (run, Node) jobs, naming the figure that differs from the first', () => {
      const fewer = (r: BenchmarkRecord): void => {
        entries(r, 'l10.openMs').shift();
      };
      expect(() => parseBenchmarkRecord(mutated(fewer))).toThrow('the ciRuns of the figure l10.openMs are not the runs and Node versions of the figure l10.longestTaskMs');
      const other = (r: BenchmarkRecord): void => {
        entries(r, 'l10.peakRssMb')[3].run = '49939552735';
      };
      expect(() => parseBenchmarkRecord(mutated(other))).toThrow('the ciRuns of the figure l10.peakRssMb are not the runs and Node versions of the figure l10.longestTaskMs');
      const r = JSON.parse(text) as BenchmarkRecord;
      other(r);
      notMet(r);
      const f = JSON.parse(text) as BenchmarkRecord;
      fewer(f);
      notMet(f);
    });
    it('refuses a Node version that the machine text does not name, and a text that only names it as part of another number', () => {
      const node23 = (r: BenchmarkRecord): void => {
        entries(r, 'l10.longestTaskMs')[1].node = '23';
      };
      expect(() => parseBenchmarkRecord(mutated(node23))).toThrow('the machine of the figure l10.longestTaskMs names no Node 23 version, but run 49924582604 has a job of Node 23');
      const r = JSON.parse(text) as BenchmarkRecord;
      node23(r);
      notMet(r);
      // no version of Node 22 left in the text: "24.22.3" and the image "20261129.15.1" are not one
      const no22 = (x: BenchmarkRecord): void => {
        x.figures['l10.longestTaskMs'].machine = (x.figures['l10.longestTaskMs'].machine ?? '').replace(/22\.2\d\.\d/g, 'x');
      };
      expect(() => parseBenchmarkRecord(mutated(no22))).toThrow('the machine of the figure l10.longestTaskMs names no Node 22 version');
      const no24 = (x: BenchmarkRecord): void => {
        x.figures['l10.openMs'].machine = (x.figures['l10.openMs'].machine ?? '').replace(/24\.22\.3/g, 'x');
      };
      expect(() => parseBenchmarkRecord(mutated(no24))).toThrow('the machine of the figure l10.openMs names no Node 24 version');
      // a version followed by more digits or dots is not a version of that major
      const glued = (x: BenchmarkRecord): void => {
        x.figures['l10.openMs'].machine = 'Node 22.1.2.3 and 24.5.6.7 and 122.3.4 and 9.22.3.4';
      };
      expect(() => parseBenchmarkRecord(mutated(glued))).toThrow('names no Node 22 version');
    });
    it('takes the jobs of a figure as a set: the order of the entries is not part of the record', () => {
      const r = JSON.parse(text) as BenchmarkRecord;
      entries(r, 'l10.openMs').reverse();
      expect(() => parseBenchmarkRecord(JSON.stringify(r))).not.toThrow();
      expect(l10Row(r).status).toBe('met');
    });
    it('refuses ciRuns on a figure with no machine text, and checkCiSet accepts the record', () => {
      expect(() => parseBenchmarkRecord(mutated((r) => delete r.figures['l10.openMs'].machine))).toThrow('the figure l10.openMs has ciRuns and must name its machine');
      expect(() => checkCiSet((JSON.parse(text) as BenchmarkRecord).figures)).not.toThrow();
    });
    it('names the strictest reading of the memory bar, and says when the worst run is over it', () => {
      expect(l10Row(parseBenchmarkRecord(text)).measured).toContain('5 MiB under the bar read as 600 decimal MB, 572 MiB');
      const r = JSON.parse(text) as BenchmarkRecord;
      entries(r, 'l10.peakRssMb')[7].max = 580;
      const row = l10Row(parseBenchmarkRecord(JSON.stringify(r)));
      expect(row.status).toBe('met');
      expect(row.measured).toContain('over the bar read as 600 decimal MB, 572 MiB');
      expect(row.measured).toContain('20 MiB under the bar (over the bar');
    });
  });
  it('the texts of the record are the entries in words, and every cited run is named in the provenance, the command and the machine', () => {
    const r = parseBenchmarkRecord(text);
    for (const id of ['l10.longestTaskMs', 'l10.openMs', 'l10.peakRssMb']) {
      const f = r.figures[id];
      expect(f.statistic).toContain(describeCiRuns(f));
      expect(f.statistic).toContain(`worst single run ${worstSingle(f).toLocaleString('en-US')} ${f.unit}`);
      for (const run of runIds([f])) {
        expect(f.command).toContain(run);
        expect(r.provenance).toContain(run);
        expect(f.machine).toContain(run);
      }
      expect(f.command).toContain(inWords(runIds([f])));
    }
    expect(runIds(Object.values(r.figures).filter((f) => f.ciRuns !== undefined))).toEqual(['49924582604', '49939552734', '49990867009', '50005083300']);
    // every CPU and Node version of the artifacts of those runs is in the machine text
    for (const word of ['AMD EPYC 9V45', 'AMD EPYC 7763', 'Intel Xeon Platinum 8573C', 'Intel Xeon 6975P-C', '22.23.5', '22.24.0', '24.22.3', '20261214.36.1']) expect(r.figures['l10.openMs'].machine).toContain(word);
    expect(r.provenance).toContain('Runs of later heads');
    expect(r.provenance).toContain('are not in the record');
    expect(r.provenance).toContain('the release rule, not this snapshot');
    expect(r.provenance).toContain('the worst of the cited runs, not of every run');
  });
  it('lists words', () => {
    expect([inWords([]), inWords(['a']), inWords(['a', 'b']), inWords(['a', 'b', 'c'])]).toEqual(['', 'a', 'a and b', 'a, b and c']);
  });
  it('the release notes table holds the median and range of every job of the record', () => {
    const notes = readFileSync(path.join(__dirname, '../../../../docs/launch/release-notes-draft.md'), 'utf8').split('\n');
    const f = (id: string) => parseBenchmarkRecord(text).figures[id].ciRuns ?? [];
    const fmt = (n: number): string => n.toLocaleString('en-US');
    f('l10.openMs').forEach((e, i) => {
      const t = f('l10.longestTaskMs')[i];
      const m = f('l10.peakRssMb')[i];
      const row = notes.filter((l) => l.startsWith(`| ${e.run} | `));
      const want = [`${fmt(e.median)} ms (${fmt(e.min)} to ${fmt(e.max)})`, `${fmt(t.median)} ms (${fmt(t.min)} to ${fmt(t.max)})`, `${fmt(m.median)} MB (${fmt(m.min)} to ${fmt(m.max)})`];
      expect(row.some((l) => want.every((w) => l.includes(w)))).toBe(true);
    });
  });
  it('L10 is met only when all three parts are, and each threshold decides its own part', () => {
    const verdicts = (id: string, value: number): string => l10Row(withFigure(id, value)).measured;
    const allIn = (r: BenchmarkRecord): BenchmarkRecord => {
      r.figures['l10.longestTaskMs'].value = 200;
      r.figures['l10.openMs'].value = 5000;
      r.figures['l10.peakRssMb'].value = 600;
      return r;
    };
    const edge = allIn(JSON.parse(text) as BenchmarkRecord);
    expect(l10Row(edge).status).toBe('met');
    for (const [id, over] of [['l10.longestTaskMs', 201], ['l10.openMs', 5001], ['l10.peakRssMb', 601]] as const) {
      const r = allIn(JSON.parse(text) as BenchmarkRecord);
      r.figures[id].value = over;
      expect(l10Row(r).status).toBe('not met');
      expect(l10Row(r).measured.match(/: not met/g)).toHaveLength(1);
    }
    expect(verdicts('l10.longestTaskMs', 300)).toContain('longest main-thread task 300 ms against 200 ms: not met');
  });
  it('L17 is met inside the K17 budget (scaled with the slide count) and not met over it, for each figure of each deck', () => {
    const row = l17Row(parseBenchmarkRecord(text));
    expect(row.status).toBe('met');
    expect(row.measured).toContain('100 slides: import 268 ms (budget 1,500), filmstrip 579 ms (budget 5,000), memory 247 MiB (budget 400)');
    expect(row.measured).toContain('200 slides: import 428 ms (budget 3,000), filmstrip 967 ms (budget 10,000), memory 281 MiB (budget 800)');
    expect(row.measured).toContain('within the K17 budget');
    for (const [id, over] of [
      ['l17.100.importMs', 1501],
      ['l17.100.filmstripMs', 5001],
      ['l17.100.rssMiB', 401],
      ['l17.200.importMs', 3001],
      ['l17.200.filmstripMs', 10001],
      ['l17.200.rssMiB', 801],
    ] as const) {
      const bad = l17Row(withFigure(id, over));
      expect(bad.status).toBe('not met');
      expect(bad.measured).toContain('over the K17 budget');
      expect(l17Row(withFigure(id, over - 1)).status).toBe('met');
    }
  });
});

describe('the command', () => {
  it('parses its arguments', () => {
    expect(parseLaunchArgs([])).toEqual({ check: false, write: false, reports: {} });
    expect(parseLaunchArgs(['--check', '--xlsx', 'a.json', '--pptx', 'b.json', '--docx', 'c.json'])).toEqual({
      check: true,
      write: false,
      reports: { xlsx: 'a.json', pptx: 'b.json', docx: 'c.json' },
    });
    expect(parseLaunchArgs(['--write']).write).toBe(true);
    expect(parseLaunchArgs(['--probes', 'p.json']).probes).toBe('p.json');
    expect(() => parseLaunchArgs(['--probes'])).toThrow('--probes needs the path of a JSON file');
    expect(() => parseLaunchArgs(['--probes', '--check'])).toThrow('--probes needs the path');
    expect(() => parseLaunchArgs(['--bogus'])).toThrow('Unknown argument: --bogus');
    expect(() => parseLaunchArgs(['--xlsx'])).toThrow('--xlsx needs the path of a JSON report');
    expect(() => parseLaunchArgs(['--xlsx', '--check'])).toThrow('needs the path');
    expect(() => parseLaunchArgs(['--check', '--write'])).toThrow('cannot be used together');
  });

  it('reads the gaps of the scenario map and the images of the workflows', () => {
    expect(
      scenarioGaps('| S-GAP-01 | Import | not covered | | n |\n| S-GAP-02 | Multi | n/a |\n| D-GAP-01 | Docx | x |\nS-GAP-01 in prose')
    ).toEqual([
      { id: 'S-GAP-01', title: 'Import' },
      { id: 'D-GAP-01', title: 'Docx' },
    ]);
    expect(playwrightImages(['image: mcr.microsoft.com/playwright:v1.64.1-noble\n', 'x mcr.microsoft.com/playwright:v1.64.1-noble y', 'none'])).toEqual(['v1.64.1-noble']);
    expect(playwrightImages([])).toEqual([]);
  });

  /** A repository in a directory, with every file `gather` reads. */
  const fakeRepo = (): string => {
    const dir = mkdtempSync(path.join(tmpdir(), 'launch-repo-'));
    const put = (rel: string, text: string): void => {
      mkdirSync(path.dirname(path.join(dir, rel)), { recursive: true });
      writeFileSync(path.join(dir, rel), text);
    };
    put('package.json', JSON.stringify({ version: '9.9.9', devDependencies: { '@playwright/test': '^1.64.1' } }));
    put('node_modules/@playwright/test/package.json', JSON.stringify({ version: '1.64.1' }));
    put('.github/workflows/ci.yml', 'image: mcr.microsoft.com/playwright:v1.64.1-noble\n');
    put('.github/workflows/notes.txt', 'ignored');
    put('scripts/launch/runtime-dependencies.json', JSON.stringify(['x']));
    put(BENCHMARK_PATH, readFileSync(path.join(__dirname, '../../../../', BENCHMARK_PATH), 'utf8'));
    put('docs/testing/scenarios.md', '| S-GAP-01 | Import | not covered |\n');
    put('packages/a/package.json', JSON.stringify({ name: 'a', dependencies: { x: '1' } }));
    put('packages/a/src/a.ts', "'xlsx.a'");
    put('documentation/import-loss.md', '`xlsx.a`');
    return dir;
  };

  const fakeIo = (dir: string, over: Partial<LaunchIo> = {}) => {
    const logs: string[] = [];
    const errors: string[] = [];
    const written: Record<string, string> = {};
    const reports: Record<string, FidelityReport> = {
      xlsx: report([], [board('L4', 'met')]),
      pptx: report([]),
      docx: report([]),
    };
    const io: LaunchIo = {
      log: (l) => logs.push(l),
      error: (l) => errors.push(l),
      readFile: (f) => readFileSync(f, 'utf8'),
      readDir: (d) => readdirSync(d),
      writeFile: (f, t) => {
        written[f] = t;
      },
      runHarness: (key) => reports[key],
      runProbes: () => cleanProbes(),
      run: (command, args) =>
        command === 'npm'
          ? { stdout: JSON.stringify({ dependencies: { a: { dependencies: { x: { version: '1.0.0', license: 'MIT' } } } } }), status: 0 }
          : { stdout: args.join(' '), status: 0 },
      ...over,
    };
    return { io, logs, errors, written, dir };
  };

  it('gathers every input from the repository, a report file or a harness run', () => {
    const dir = fakeRepo();
    try {
      const jsonFile = path.join(dir, 'x.json');
      writeFileSync(jsonFile, JSON.stringify(report([file('from-file')])));
      const { io } = fakeIo(dir);
      const probesFile = path.join(dir, 'probes.json');
      writeFileSync(probesFile, JSON.stringify(cleanProbes(7)));
      const inputs = gather(dir, { check: false, write: false, reports: { docx: jsonFile }, probes: probesFile }, io);
      expect(inputs.probes.roundtrip).toHaveLength(7);
      expect(gather(dir, { check: false, write: false, reports: { docx: jsonFile } }, io).probes.roundtrip).toHaveLength(60);
      expect(inputs.reports.docx.files[0].id).toBe('from-file');
      expect(inputs.reports.xlsx.scoreboard[0].id).toBe('L4');
      expect(inputs.version).toBe('9.9.9');
      expect(inputs.playwright).toEqual({ range: '^1.64.1', installed: '1.64.1', images: ['v1.64.1-noble'] });
      expect(inputs.scenarioGaps).toEqual([{ id: 'S-GAP-01', title: 'Import' }]);
      expect(inputs.networkCheckOk).toBe(true);
      expect(inputs.licences.packages).toBe(1);
      expect(inputs.licences.checks.find((c) => c.id === 'noNewDependency')?.ok).toBe(true);
      expect(inputs.loss).toMatchObject({ missingFromPage: [], missingFromCode: [] });
      expect(inputs.functions).toBeGreaterThan(200);
      expect(inputs.benchmarks.figures['l10.openMs'].value).toBeGreaterThan(0);
      expect(fakeIo(dir, { run: () => ({ stdout: '', status: 1 }) }).io.run('node', [])).toEqual({ stdout: '', status: 1 });
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  it('prints, writes and checks the page, and says why it cannot', () => {
    const dir = fakeRepo();
    try {
      const run = (argv: string[], over: Partial<LaunchIo> = {}) => {
        const f = fakeIo(dir, over);
        return { ...f, code: main(argv, dir, f.io) };
      };
      const printed = run([]);
      expect(printed.code).toBe(0);
      expect(printed.logs[0]).toContain('| L1 |');

      const wrote = run(['--write']);
      expect(wrote.code).toBe(0);
      const target = path.join(dir, LAUNCH_PAGE_PATH);
      const pages = [LAUNCH_PAGE_PATH, SAFETY_PAGE_PATH, ROUNDTRIP_PAGE_PATH];
      expect(Object.keys(wrote.written)).toEqual(pages.map((p) => path.join(dir, p)));
      expect(wrote.logs).toEqual([`Wrote ${pages.join(', ')}.`]);
      expect(wrote.written[path.join(dir, SAFETY_PAGE_PATH)]).toContain('# Launch readiness: safety probes');
      expect(wrote.written[path.join(dir, ROUNDTRIP_PAGE_PATH)]).toContain('# Launch readiness: number-format codes through a round trip');

      const missing = run(['--check']);
      expect(missing.code).toBe(1);

      expect(missing.errors[0]).toContain(`${pages.join(', ')} are stale; run 'npm run launch:scoreboard -- --write' and commit them.`);

      mkdirSync(path.dirname(target), { recursive: true });
      for (const [file, text] of Object.entries(wrote.written)) writeFileSync(file, text);
      const current = run(['--check']);
      expect(current.code).toBe(0);
      expect(current.logs).toEqual([`${pages.join(', ')} are up to date.`]);

      // each page is checked: one that differs is named alone
      for (const page of pages) {
        writeFileSync(path.join(dir, page), 'old');
        const stale = run(['--check']);
        expect(stale.code).toBe(1);
        expect(stale.errors).toEqual([`${page} is stale; run 'npm run launch:scoreboard -- --write' and commit it.`]);
        writeFileSync(path.join(dir, page), wrote.written[path.join(dir, page)]);
      }

      const bad = run(['--nope']);
      expect(bad.code).toBe(2);
      expect(bad.errors).toEqual(['Unknown argument: --nope']);

      const broken = run([], { runHarness: () => { throw new Error('the xlsx fidelity run failed'); } });
      expect(broken.code).toBe(2);
      expect(broken.errors).toEqual(['the xlsx fidelity run failed']);

      // probes that were not measured: the launch page says so on both rows, and no page of nothing is written or checked
      const unmeasured = run(['--write'], { runProbes: () => ({ safety: { controls: [], cells: [] }, roundtrip: [], notMeasured: 'the run-time probes did not finish (bound 600 s)' }) });
      expect(unmeasured.code).toBe(0);
      expect(Object.keys(unmeasured.written)).toEqual([path.join(dir, LAUNCH_PAGE_PATH)]);
      expect(unmeasured.written[path.join(dir, LAUNCH_PAGE_PATH)]).toContain('not measured (the run-time probes did not finish (bound 600 s))');

      const noProbes = run([], { runProbes: () => { throw new Error('the run-time probes failed'); } });
      expect(noProbes.code).toBe(2);
      expect(noProbes.errors).toEqual(['the run-time probes failed']);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  it('the real io runs a harness of the repository', () => {
    expect(realIo(root).runHarness('docx').files.length).toBeGreaterThan(10);
  }, 120_000);

  it('the real io runs the probes of the repository, and says how to see why they failed', () => {
    const probes = realIo(root).runProbes();
    expect(probes.safety.cells.length).toBeGreaterThan(40);
    expect(probes.roundtrip.length).toBeGreaterThan(100);
    const empty = mkdtempSync(path.join(tmpdir(), 'launch-noprobes-'));
    try {
      expect(() => runProbes(empty)).toThrow(/The run-time probes failed \(exit \d+\); run npm run build first/);
    } finally {
      rmSync(empty, { recursive: true, force: true });
    }
  }, 120_000);

  describe('the child of the probes is bounded', () => {
    const exited = (status: number | null, extra: Partial<SpawnSyncReturns<string>> = {}): SpawnSyncReturns<string> =>
      ({ status, signal: null, stdout: '', stderr: '', output: [], pid: 1, ...extra }) as SpawnSyncReturns<string>;

    it('gives the runner a bound of 600 s and a kill, and reads what the child wrote', () => {
      let given: { command: string; args: string[]; options: SpawnSyncOptions } | undefined;
      const probes = runProbes(root, ((command: string, args: string[], options: SpawnSyncOptions) => {
        given = { command, args, options };
        writeFileSync(args[args.indexOf('--out') + 1], JSON.stringify(cleanProbes(3)));
        return exited(0);
      }) as unknown as typeof spawnSync);
      expect(PROBES_TIMEOUT_MS).toBe(600_000);
      expect(given?.options).toMatchObject({ cwd: root, timeout: 600_000, killSignal: 'SIGKILL' });
      expect(given?.command).toBe(process.execPath);
      // the child's temporary files live under the parent's directory, which is removed with it
      const tmp = (given?.options.env as Record<string, string>).TMPDIR;
      expect(path.basename(tmp)).toMatch(/^launch-probes-/);
      expect(existsSync(tmp)).toBe(false);
      expect(given?.args.slice(0, 3)).toEqual(['--import', 'tsx', 'scripts/launch/probes.ts']);
      expect(probes.roundtrip).toHaveLength(3);
      expect(probes.notMeasured).toBeUndefined();
    });

    it('turns a child that was timed out or killed into probes that were not measured, with the reason', () => {
      const timedOut = runProbes(root, (() => exited(null, { signal: 'SIGKILL', error: Object.assign(new Error('spawnSync node ETIMEDOUT'), { code: 'ETIMEDOUT' }) })) as unknown as typeof spawnSync);
      expect(timedOut).toEqual({ safety: { controls: [], cells: [] }, roundtrip: [], notMeasured: 'the run-time probes did not finish (spawnSync node ETIMEDOUT; bound 600 s)' });
      const killed = runProbes(root, (() => exited(null, { signal: 'SIGTERM' })) as unknown as typeof spawnSync, 5000);
      expect(killed.notMeasured).toBe('the run-time probes did not finish (killed by SIGTERM; bound 5 s)');
    });

    it('really ends a child that never settles at the bound (no hang)', () => {
      const started = Date.now();
      const never = ((_command: string, _args: string[], options: SpawnSyncOptions) =>
        spawnSync(process.execPath, ['-e', 'setInterval(() => {}, 1000)'], options)) as unknown as typeof spawnSync;
      const probes = runProbes(root, never, 400);
      expect(Date.now() - started).toBeLessThan(10_000);
      expect(probes.notMeasured).toContain('the run-time probes did not finish (spawnSync');
      expect(probes.notMeasured).toContain('bound 0.4 s');
    });
  });

  it('the real io reads, writes, lists and runs', () => {
    const dir = mkdtempSync(path.join(tmpdir(), 'launch-io-'));
    try {
      const io = realIo(dir);
      io.writeFile(path.join(dir, 'a.txt'), 'hello');
      expect(io.readFile(path.join(dir, 'a.txt'))).toBe('hello');
      expect(io.readDir(dir)).toEqual(['a.txt']);
      expect(io.run('node', ['-e', 'console.log(process.cwd() === process.argv[1] ? "same" : "other")', dir]).stdout).toBe('same\n');
      expect(io.run('node', ['-e', 'process.exit(3)']).status).toBe(3);
      expect(io.run('definitely-not-a-command', []).status).toBe(1);
      const log = jest.spyOn(console, 'log').mockImplementation(() => undefined);
      const error = jest.spyOn(console, 'error').mockImplementation(() => undefined);
      io.log('l');
      io.error('e');
      expect(log).toHaveBeenCalledWith('l');
      expect(error).toHaveBeenCalledWith('e');
      log.mockRestore();
      error.mockRestore();
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
