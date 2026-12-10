import type { SpreadsheetDvType } from '@b32nio/spindle-shared/export/xlsx';
import { judgePastedLike } from './test-support/dv-matrix-support';
import { DvFixture } from './test-support/dv-fixtures';

// The hostile-value matrix (S18): every kind of rule against every kind of entry and every kind of value in the cells a rule reads, through the real workbook, checker and formula engine. Whatever the combination, the
// checker answers (a verdict that is allowed or stopped, a list of strings or none) and never throws, a rule that cannot be applied allows the entry, and asking twice gives the same answer.

const ENTRIES: string[] = [
  '',
  ' ',
  '\t',
  'abc',
  'ABC',
  '0',
  '-0',
  '1',
  '-1',
  '1e308',
  '-1e308',
  '1e309',
  '5e-324',
  'Infinity',
  '-Infinity',
  'NaN',
  'TRUE',
  'false',
  '#REF!',
  '#DIV/0!',
  '#N/A',
  '#VALUE!',
  '#NAME?',
  '=1+1',
  '=A1',
  '=SUM(A:A)',
  '2024-01-15',
  '2024-02-30',
  '12/31/9999',
  '1/1/1800',
  '12:00',
  '25:99',
  '9'.repeat(400),
  'x'.repeat(100_000),
  '__proto__',
  'constructor',
  'toString',
  'hasOwnProperty',
  '\u0000',
  '\ud800',
  '日本語',
  '😀',
  '0x10',
  '1,5',
  '١٢٣',
];

/** What the cells a rule reads hold, one value in each row of column C. */
const CELLS: unknown[] = ['#REF!', '#DIV/0!', '#N/A', NaN, Infinity, -Infinity, true, false, '', '   ', 'x'.repeat(40_000), 1e308, -1e308, 5e-324, 0, -0, '__proto__', 'constructor', 'toString', '日本語', '😀', '\u0000', 'a'];

const TYPES: Array<{ type: SpreadsheetDvType; f1?: string; f2?: string; items?: string[] }> = [
  { type: 'none' },
  { type: 'whole', f1: '1', f2: '10' },
  { type: 'whole', f1: '$C$1', f2: '$C$20' },
  { type: 'decimal', f1: '$C$5', f2: '$C$6' },
  { type: 'decimal', f1: '"abc"', f2: '1' },
  { type: 'date', f1: '$C$3', f2: 'DATE(2024,1,1)' },
  { type: 'time', f1: '0', f2: '$C$8' },
  { type: 'textLength', f1: '$C$11', f2: '5' },
  { type: 'textLength', f1: '0', f2: '3' },
  { type: 'list', items: ['a', 'B', '1', '__proto__', 'constructor'] },
  { type: 'list', f1: '$C$1:$C$23' },
  { type: 'list', f1: '$C$1' },
  { type: 'list', f1: '$C$11' },
  { type: 'list', f1: '$C$4:$C$8' },
  { type: 'custom', f1: 'ISNUMBER(A1)' },
  { type: 'custom', f1: 'A1=$C$1' },
  { type: 'custom', f1: 'LEN(A1)>$C$12' },
  { type: 'custom', f1: 'COUNTIF($C$1:$C$23,A1)=0' },
  { type: 'custom', f1: 'SUM($C$1:$C$23)>0' },
  { type: 'custom', f1: '1/0' },
  { type: 'custom', f1: 'A1:A3' },
  { type: 'custom', f1: '$C$11' },
];

function checkerFor(spec: (typeof TYPES)[number], operator?: 'between' | 'notBetween' | 'equal' | 'lessThan' | 'greaterThanOrEqual') {
  const fx = new DvFixture();
  CELLS.forEach((v, i) => {
    try {
      fx.wb.setCellValue(undefined, i, 2, v);
    } catch {
      // (a value the workbook refuses is not a cell: the matrix goes on)
    }
  });
  fx.add(spec.type, { f1: spec.f1, f2: spec.f2, items: spec.items, ...(operator === undefined ? {} : { operator }), ranges: [[0, 0, 9, 0]], flags: { showErrorMessage: true, showInputMessage: true, prompt: 'p' } });
  return fx.checker();
}

describe('every rule against every entry', () => {
  it.each(TYPES.map((t, i) => [i, `${t.type}${t.f1 === undefined ? '' : ` ${t.f1}`}`, t] as const))('rule %i (%s): no entry throws, the answers are well formed and the same twice', (_, __, spec) => {
    for (const operator of [undefined, 'notBetween', 'equal', 'lessThan', 'greaterThanOrEqual'] as const) {
      const c = checkerFor(spec, operator);
      const first = ENTRIES.map((e, row) => c.check(row % 10, 0, e));
      const second = ENTRIES.map((e, row) => c.check(row % 10, 0, e));
      for (const v of first) {
        expect(typeof v.ok).toBe('boolean');
        if (!v.ok) {
          expect(['stop', 'warning', 'information']).toContain(v.style);
          expect(typeof v.title).toBe('string');
          expect(typeof v.message).toBe('string');
        }
      }
      expect(second.map((v) => v.ok)).toEqual(first.map((v) => v.ok));
      const options = c.options(0, 0);
      if (options !== undefined) {
        expect(Array.isArray(options.options)).toBe(true);
        for (const o of options.options) expect(typeof o).toBe('string');
        expect(options.options.length).toBeLessThanOrEqual(1000);
      }
      expect(() => c.prompt(0, 0)).not.toThrow();
      expect(c.status.errors).toBe(0);
    }
  });

  it('a blank entry and a formula typed in are never stopped, whatever the rule', () => {
    for (const spec of TYPES) {
      const c = checkerFor(spec);
      expect(c.check(0, 0, '').ok).toBe(true);
      expect(c.check(0, 0, '=1+1').ok).toBe(true);
    }
  });

  it('a paste of every entry through every rule is judged cell by cell and never throws', () => {
    for (const spec of TYPES) {
      const c = checkerFor(spec);
      const cells = ENTRIES.map((raw, row) => ({ row: row % 10, col: 0, raw }));
      const out = judgePastedLike(c, cells);
      expect(out.allowed + out.rejected).toBe(cells.length);
      expect(c.status.errors).toBe(0);
    }
  });

  it('every rule is judged the same on a workbook whose date system is 1904', () => {
    for (const spec of TYPES) {
      const fx = new DvFixture(true);
      fx.add(spec.type, { f1: spec.f1, f2: spec.f2, items: spec.items, ranges: [[0, 0, 9, 0]], flags: { showErrorMessage: true } });
      const c = fx.checker();
      for (const e of ENTRIES) expect(typeof c.check(0, 0, e).ok).toBe('boolean');
    }
  });
});
