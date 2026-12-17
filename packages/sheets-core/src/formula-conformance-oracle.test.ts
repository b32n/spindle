// The formula conformance suite (plan S11/S12, L5): every row of formula-conformance-oracle.json (the 159-formula
// probe plus the batch-A, batch-B and batch-C cases, values recalculated by LibreOffice by fixtures/xlsx/generators/build_conformance_oracle.py;
// the batch-C rows by LibreOffice 26.8.3.1, each tagged `oracleVersion`) is run through the engine. Numbers match to a relative 1e-9, text and booleans exactly, errors by code.
//
// Rows the engine cannot pass yet (functions of later batches, text and date functions, syntax S4 handles) are in
// `KNOWN_FAILING` with the reason. The suite asserts that each of them still fails, so the list has to shrink as
// functions land.

import { createHash } from 'crypto';
import * as fs from 'fs';
import * as path from 'path';
import { formulaConformance, type FormulaOracle } from '../../../scripts/launch/conformance';
import { WorkbookImpl } from './workbook';

interface OracleRow {
  id: string;
  function: string;
  formula: string;
  sheet: string | null;
  cell: string;
  cells: Record<string, unknown>;
  group: 'probe' | 'batch-a' | 'batch-b' | 'batch-c';
  expectation: 'value' | 'error' | 'array';
  expected: unknown;
  oracle: 'libreoffice';
  spill?: [number, number];
  excel?: true;
  unverified?: true;
  libreoffice?: unknown;
  note?: string;
  oracleVersion?: string;
}

interface Oracle {
  libreoffice: string;
  libreofficeAdded?: string[];
  probeData: { sheet: string; cells: Record<string, unknown> };
  rows: OracleRow[];
}

const oracle = JSON.parse(
  fs.readFileSync(path.join(__dirname, 'formula-conformance-oracle.json'), 'utf8')
) as Oracle;

/** Rows the engine fails today, with the reason, until the PR that fixes them lands. */
const KNOWN_FAILING: Record<string, string> = {
  'hyperlink-03':
    'HYPERLINK keeps the type of its friendly name (5); the engine returns the text "5" (follow-up L5-ENGINE-FIXES)',
  'ipmt-04':
    'a period below 1 is #NUM! in Excel (LibreOffice #VALUE!); the engine computes a payment (follow-up L5-ENGINE-FIXES)',
  'not-03':
    'NOT of a text argument is #VALUE! in LibreOffice and Excel; the engine returns FALSE (follow-up L5-ENGINE-FIXES)',
  'ppmt-04':
    'a period above nper is #NUM! in Excel (LibreOffice #VALUE!); the engine computes a payment (follow-up L5-ENGINE-FIXES)',
  'probe-066': 'deferred until Excel-computed files (D8), plan S12: LibreOffice 25.2 has no TEXTBEFORE',
  'probe-067': 'deferred until Excel-computed files (D8), plan S12: LibreOffice 25.2 has no TEXTSPLIT',
  'probe-132': 'LET is post-launch (LET and the LAMBDA family)',
  'probe-133': 'HSTACK is a post-launch dynamic-array function',
  'probe-134': 'VSTACK is a post-launch dynamic-array function',
  'probe-135': 'TAKE is a post-launch dynamic-array function',
  'probe-152':
    'the file stores a legacy (implicit intersection) formula that Excel shows as #VALUE! in row 152; the engine always evaluates it as a dynamic array (import policy, S4)',
};

function colIndex(label: string): number {
  let col = 0;
  for (const ch of label) col = col * 26 + (ch.charCodeAt(0) - 64);
  return col - 1;
}

function at(addr: string): [number, number] {
  const m = /^([A-Z]+)(\d+)$/.exec(addr) as RegExpExecArray;
  return [Number(m[2]) - 1, colIndex(m[1])];
}

/** The engine's result for a row: the value of the formula cell, or the block it spills for an array row. */
function evaluate(row: OracleRow): unknown {
  const w = new WorkbookImpl('wb', 'WB');
  const sheetName = row.sheet ?? 'Sheet1';
  const sheetId = w.getSheet().id;
  w.renameSheet(sheetId, sheetName);
  const cells = row.group === 'probe' ? oracle.probeData.cells : row.cells;
  for (const [ref, v] of Object.entries(cells)) {
    const [r, c] = at(ref);
    if (typeof v === 'string' && v.startsWith('=')) w.setFormula(sheetId, r, c, v);
    else w.setCellValue(sheetId, r, c, v);
  }
  const [r0, c0] = at(row.cell);
  w.setFormula(sheetId, r0, c0, `=${row.formula}`);
  const read = (r: number, c: number): unknown => w.getCellCalculatedValue(sheetId, r, c);
  if (!row.spill) return read(r0, c0);
  return Array.from({ length: row.spill[0] }, (_, i) =>
    Array.from({ length: row.spill![1] }, (_, j) => read(r0 + i, c0 + j))
  );
}

const ERROR_CODE = /^#[A-Z0-9/?]+[!?]?|^#N\/A/;

/** An engine error carries trailing detail ("#NAME? Function X not found"): keep the code. */
function normalise(v: unknown): unknown {
  if (Array.isArray(v)) return v.map(normalise);
  if (v == null) return '';
  if (typeof v === 'string' && v.startsWith('#'))
    return (ERROR_CODE.exec(v)?.[0] ?? v).split(' ')[0];
  return v;
}

function sameValue(actual: unknown, expected: unknown): boolean {
  if (Array.isArray(expected)) {
    return (
      Array.isArray(actual) &&
      actual.length === expected.length &&
      expected.every((e, i) => sameValue(actual[i], e))
    );
  }
  if (typeof expected === 'number' && typeof actual === 'number') {
    const d = Math.abs(actual - expected);
    return d <= 1e-9 * Math.max(Math.abs(actual), Math.abs(expected)) || d < 1e-12;
  }
  return actual === expected;
}

function passes(row: OracleRow): { ok: boolean; actual: unknown } {
  const actual = normalise(evaluate(row));
  return { ok: sameValue(actual, row.expected), actual };
}

describe('conformance oracle table', () => {
  it('records the LibreOffice build that produced it', () => {
    expect(oracle.libreoffice).toMatch(/^\d+\.\d+/);
  });

  it('has unique ids and a note on every Excel-documented row', () => {
    const ids = oracle.rows.map((r) => r.id);
    expect(new Set(ids).size).toBe(ids.length);
    for (const r of oracle.rows) {
      expect(r.oracle).toBe('libreoffice');
      if (r.unverified && !r.excel) expect(r.note).toBeTruthy(); // LibreOffice's value, flagged: say why
      if (r.excel) {
        expect(r.unverified).toBe(true);
        expect(r.note).toBeTruthy();
        expect(r.libreoffice).not.toEqual(r.expected);
      }
    }
  });

  it('covers the 159 formulas of the probe', () => {
    expect(oracle.rows.filter((r) => r.group === 'probe')).toHaveLength(159);
  });

  it('has at least 120 batch-A rows and three per batch-A function', () => {
    const batchA = oracle.rows.filter((r) => r.group === 'batch-a');
    expect(batchA.length).toBeGreaterThanOrEqual(120);
    const perFunction = new Map<string, number>();
    for (const r of batchA) perFunction.set(r.function, (perFunction.get(r.function) ?? 0) + 1);
    const thin = [...perFunction].filter(([, n]) => n < 3).map(([f]) => f);
    expect(thin).toEqual([]);
    expect([...perFunction.keys()].sort()).toEqual(BATCH_A.slice().sort());
  });

  it('has at least 120 batch-B rows and three per batch-B function', () => {
    const batchB = oracle.rows.filter((r) => r.group === 'batch-b');
    expect(batchB.length).toBeGreaterThanOrEqual(120);
    const perFunction = new Map<string, number>();
    for (const r of batchB) perFunction.set(r.function, (perFunction.get(r.function) ?? 0) + 1);
    expect([...perFunction].filter(([, n]) => n < 3).map(([f]) => f)).toEqual([]);
    expect([...perFunction.keys()].sort()).toEqual(BATCH_B.slice().sort());
  });

  it('marks every Excel-documented row of a function LibreOffice lacks as unverified', () => {
    const lacking = new Set(['TEXTBEFORE', 'TEXTAFTER', 'TEXTSPLIT']);
    for (const r of oracle.rows.filter((row) => lacking.has(row.function))) {
      expect(r.excel).toBe(true);
      expect(r.unverified).toBe(true);
      expect(r.note).toContain('LibreOffice 25.2 has no');
    }
  });

  it('has the 133 batch-C rows for the 34 functions that had no case, two or more each, tagged with the LibreOffice that computed them', () => {
    const batchC = oracle.rows.filter((r) => r.group === 'batch-c');
    expect(batchC).toHaveLength(133);
    const perFunction = new Map<string, OracleRow[]>();
    for (const r of batchC)
      perFunction.set(r.function, [...(perFunction.get(r.function) ?? []), r]);
    expect([...perFunction.keys()].sort()).toEqual(BATCH_C.slice().sort());
    expect([...perFunction].filter(([, rows]) => rows.length < 2).map(([f]) => f)).toEqual([]);
    // an Excel-documented row never backs a function alone: each has a row whose value LibreOffice computed
    expect(
      [...perFunction].filter(([, rows]) => rows.every((r) => r.excel)).map(([f]) => f)
    ).toEqual([]);
    expect(batchC.filter((r) => r.excel)).toHaveLength(11);
    for (const r of batchC) expect(r.oracleVersion).toBe('26.8.3.1');
    expect(oracle.libreofficeAdded).toEqual(['26.8.3.1']);
  });

  it('leaves the 776 original rows as the 25.2 oracle wrote them, without a version of their own', () => {
    const original = oracle.rows.filter((r) => r.group !== 'batch-c');
    expect(original).toHaveLength(776);
    expect(original.filter((r) => r.oracleVersion !== undefined)).toEqual([]);
    expect(oracle.libreoffice).toBe('25.2.3.2');
    expect(createHash('sha256').update(JSON.stringify(original)).digest('hex')).toBe(
      'c53c98b3c4b13cdf617d3a3778db63e60cd2553d3d4f6458c4c7a5ea581cece8'
    );
  });

  it('agrees with the count of the launch scoreboard: every row matches but the known failing', () => {
    const counted = formulaConformance(oracle as unknown as FormulaOracle);
    expect(counted.cases).toBe(oracle.rows.length);
    expect(counted.cases - counted.matched).toBe(Object.keys(KNOWN_FAILING).length);
  });

  it('knownFailing lists only rows of the table, each with a reason', () => {
    const ids = new Set(oracle.rows.map((r) => r.id));
    for (const [id, reason] of Object.entries(KNOWN_FAILING)) {
      expect(ids.has(id)).toBe(true);
      expect(reason.length).toBeGreaterThan(10);
    }
  });
});

const BATCH_A = [
  'SIN',
  'COS',
  'TAN',
  'ASIN',
  'ACOS',
  'ATAN',
  'ATAN2',
  'SINH',
  'COSH',
  'TANH',
  'ASINH',
  'ACOSH',
  'ATANH',
  'PI',
  'RADIANS',
  'DEGREES',
  'FACT',
  'FACTDOUBLE',
  'COMBIN',
  'PERMUT',
  'SUMSQ',
  'EVEN',
  'ODD',
  'ISEVEN',
  'ISODD',
  'CEILING.MATH',
  'FLOOR.MATH',
  'MAXIFS',
  'MINIFS',
  'AGGREGATE',
  'STDEV.S',
  'STDEV.P',
  'VAR.S',
  'VAR.P',
  'PERCENTILE.INC',
  'PERCENTILE.EXC',
  'QUARTILE.INC',
  'QUARTILE.EXC',
  'RANK.EQ',
  'MODE.SNGL',
  'SLOPE',
  'INTERCEPT',
  'RSQ',
  'FORECAST',
  'FORECAST.LINEAR',
  'GEOMEAN',
  'FREQUENCY',
];

const BATCH_B = [
  'CLEAN',
  'NUMBERVALUE',
  'UNICHAR',
  'UNICODE',
  'T',
  'FIXED',
  'DOLLAR',
  'BASE',
  'DECIMAL',
  'ROMAN',
  'ARABIC',
  'ISNONTEXT',
  'EDATE',
  'DAYS',
  'DAYS360',
  'YEARFRAC',
  'ISOWEEKNUM',
  'WORKDAY.INTL',
  'NETWORKDAYS.INTL',
  'INDEX',
  'SUMX2MY2',
  'SUMX2PY2',
  'SUMXMY2',
  'QUOTIENT',
  'SQRTPI',
  'XNPV',
  'XIRR',
  'MIRR',
  'SLN',
  'SYD',
  'DDB',
  'EFFECT',
  'NOMINAL',
  'RRI',
  'PDURATION',
  'ISPMT',
  'FVSCHEDULE',
  'TRANSPOSE',
];

const BATCH_C = [
  'AVERAGEIFS',
  'CELL',
  'CHAR',
  'CODE',
  'CONCATENATE',
  'COVAR',
  'ERROR.TYPE',
  'FALSE',
  'HOUR',
  'HYPERLINK',
  'IFNA',
  'IPMT',
  'ISERR',
  'ISFORMULA',
  'ISLOGICAL',
  'ISREF',
  'LOG10',
  'MINUTE',
  'NA',
  'NOT',
  'NOW',
  'OR',
  'PPMT',
  'RAND',
  'RANDBETWEEN',
  'REPLACE',
  'SECOND',
  'STDEVP',
  'TIME',
  'TIMEVALUE',
  'TODAY',
  'TRUE',
  'VAR',
  'VARP',
];

describe('conformance rows the engine passes', () => {
  const rows = oracle.rows.filter((r) => !(r.id in KNOWN_FAILING));
  it.each(rows.map((r) => [r.id, r.formula, r] as const))('%s  =%s', (_id, _formula, row) => {
    const { ok, actual } = passes(row);
    if (!ok) expect(actual).toEqual(row.expected);
    expect(ok).toBe(true);
  });
});

describe('knownFailing rows still fail', () => {
  const rows = oracle.rows.filter((r) => r.id in KNOWN_FAILING);
  it.each(rows.map((r) => [r.id, r.formula, r] as const))('%s  =%s', (id, _formula, row) => {
    expect(KNOWN_FAILING[id]).toBeTruthy();
    expect(passes(row).ok).toBe(false);
  });

  it('the list is sorted by id and has no stale entry', () => {
    expect(Object.keys(KNOWN_FAILING)).toEqual(Object.keys(KNOWN_FAILING).sort());
  });
});

describe('the comparison', () => {
  it('compares numbers to a relative 1e-9, text exactly and arrays element-wise', () => {
    expect(sameValue(1.0000000001, 1)).toBe(true);
    expect(sameValue(1.00001, 1)).toBe(false);
    expect(sameValue(1e-13, 0)).toBe(true);
    expect(sameValue('a', 'A')).toBe(false);
    expect(sameValue(true, 1)).toBe(false);
    expect(sameValue([[1, 'x']], [[1, 'x']])).toBe(true);
    expect(sameValue([[1]], [[1], [2]])).toBe(false);
    expect(sameValue(1, [[1]])).toBe(false);
  });

  it('compares errors by code', () => {
    expect(normalise('#NAME? Function X not found')).toBe('#NAME?');
    expect(normalise('#N/A')).toBe('#N/A');
    expect(normalise('#DIV/0!')).toBe('#DIV/0!');
    expect(normalise(null)).toBe('');
    expect(normalise([['#VALUE! x']])).toEqual([['#VALUE!']]);
  });
});
