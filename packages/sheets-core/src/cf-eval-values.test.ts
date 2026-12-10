import type { Cell } from './types';
import type { CfKind } from './conditional-format';
import { CF_ERROR_VALUES } from './cf-eval';
import { BOLD, CfFixture, isBold } from './test-support/cf-eval-support';
import * as helpers from './formula-parser/functions/helpers';

// A cell of any value reaches every rule: the painter must give a result and never throw (an exception in a frame blanks the grid). The values are given as the cell's content, as the canvas does.

const ERRORS = [...CF_ERROR_VALUES];
const HOSTILE: Array<[string, unknown]> = [
  ...ERRORS.map((e): [string, unknown] => [`error ${e}`, e]),
  ['NaN', NaN],
  ['Infinity', Infinity],
  ['-Infinity', -Infinity],
  ['1e308', 1e308],
  ['-1e308', -1e308],
  ['empty text', ''],
  ['blank', null],
  ['undefined', undefined],
  ['TRUE', true],
  ['FALSE', false],
  ['text', 'abc'],
  ['numeric text', '10'],
  ['a date serial', 45000],
  ['a date string', '2024-01-01'],
  ['an object', {}],
  ['an array', [1, 2]],
];

const NUMBERS = [1, 2, 3, 4];
const KINDS = (m: (t: string) => ReturnType<CfFixture['f']>): Array<[string, CfKind]> => [
  ...(['equal', 'notEqual', 'lessThan', 'lessThanOrEqual', 'greaterThan', 'greaterThanOrEqual'] as const).map((operator): [string, CfKind] => [`cellIs ${operator}`, { kind: 'cellIs', operator, formulas: [m('2')] }]),
  ...(['between', 'notBetween'] as const).map((operator): [string, CfKind] => [`cellIs ${operator}`, { kind: 'cellIs', operator, formulas: [m('1'), m('3')] }]),
  ['expression', { kind: 'expression', formula: m('A1>2') }],
  ['top10', { kind: 'top10', rank: 2 }],
  ['top10 percent bottom', { kind: 'top10', rank: 50, percent: true, bottom: true }],
  ['aboveAverage', { kind: 'aboveAverage' }],
  ['aboveAverage below equal', { kind: 'aboveAverage', below: true, equalAverage: true }],
  ['aboveAverage stdDev', { kind: 'aboveAverage', stdDev: 1 }],
  ['duplicateValues', { kind: 'duplicateValues' }],
  ['uniqueValues', { kind: 'duplicateValues', unique: true }],
  ...(['contains', 'notContains', 'beginsWith', 'endsWith'] as const).map((match): [string, CfKind] => [`containsText ${match}`, { kind: 'containsText', match, text: 'a' }]),
  ...(['today', 'thisMonth', 'lastWeek'] as const).map((period): [string, CfKind] => [`timePeriod ${period}`, { kind: 'timePeriod', period }]),
  ['colorScale 2', { kind: 'colorScale', stops: [{ value: { type: 'min' }, color: '#ff0000' }, { value: { type: 'max' }, color: '#00ff00' }] }],
  ['colorScale 3', { kind: 'colorScale', stops: [{ value: { type: 'min' }, color: '#ff0000' }, { value: { type: 'percentile', value: 50 }, color: '#ffff00' }, { value: { type: 'max' }, color: '#00ff00' }] }],
  ['dataBar', { kind: 'dataBar', min: { type: 'min' }, max: { type: 'max' }, color: '#638ec6' }],
  ['iconSet', { kind: 'iconSet', iconSet: '3Arrows', thresholds: [{ type: 'percent', value: 0 }, { type: 'percent', value: 33 }, { type: 'percent', value: 67 }] }],
];

const names = KINDS(() => ({}) as never).map(([n]) => n);

describe('every kind of rule over every sort of cell value: a result, never a throw', () => {
  it.each(names)('%s', (name) => {
    const f = new CfFixture();
    f.put(0, NUMBERS);
    const kind = KINDS(f.f.bind(f)).find(([n]) => n === name) as [string, CfKind];
    f.add(kind[1], { format: BOLD }).apply();
    const painter = f.paint();
    for (const [label, value] of HOSTILE) {
      painter.begin();
      expect(() => painter.resolve(50, 0, { value } as Cell)).not.toThrow();
      const paint = painter.resolve(50, 0, { value } as Cell);
      // (a result: nothing, or a paint whose numbers are finite and whose colours are colours)
      if (paint !== undefined) {
        expect(JSON.stringify(paint)).not.toMatch(/NaN|Infinity|undefined/);
        if (paint.bar !== undefined) expect(Number.isFinite(paint.bar.length)).toBe(true);
      }
      void label;
    }
    expect(painter.status.tooExpensive).toBe(0);
  });
});

describe('a cell that holds an error matches no cell value rule', () => {
  const OPERATORS = ['equal', 'notEqual', 'lessThan', 'lessThanOrEqual', 'greaterThan', 'greaterThanOrEqual', 'between', 'notBetween'] as const;
  const formulas = (m: (t: string) => ReturnType<CfFixture['f']>, operator: string): Array<ReturnType<CfFixture['f']>> => (operator.includes('etween') ? [m('0'), m('5')] : [m('2')]);

  // (rows 0, 1 and 3 hold 1, 5 and 3; the operand is 2, the ends 0 and 5)
  const EXPECTED: Record<(typeof OPERATORS)[number], number[]> = { equal: [], notEqual: [0, 1, 3], lessThan: [0], lessThanOrEqual: [0], greaterThan: [1, 3], greaterThanOrEqual: [1, 3], between: [0, 1, 3], notBetween: [] };

  it.each(OPERATORS.flatMap((o) => ERRORS.map((e): [(typeof OPERATORS)[number], string] => [o, e])))('%s: a cell of %s is not formatted, the rows around it are as without it', (operator, error) => {
    const f = new CfFixture();
    f.put(0, [1, 5, error, 3]);
    f.add((m) => ({ kind: 'cellIs', operator, formulas: formulas(m, operator) }), { format: BOLD }).apply();
    expect(f.rowsWhere(4, isBold)).toEqual(EXPECTED[operator]);
  });

  it('a formula cell that gives #DIV/0! under greaterThan does not stop the paint of the cells after it', () => {
    const f = new CfFixture();
    f.put(0, [1, 5, null, 9]);
    f.wb.setFormula(undefined, 2, 0, '=1/0');
    f.add((m) => ({ kind: 'cellIs', operator: 'greaterThan', formulas: [m('2')] }), { format: BOLD }).apply();
    expect(f.rowsWhere(4, isBold)).toEqual([1, 3]);
  });

  it.each([
    ['contains', []],
    ['beginsWith', []],
    ['endsWith', []],
    // (the file's own formula for "does not contain" is ISERROR(SEARCH()): true of an error)
    ['notContains', [0]],
  ] as const)('text rule %s: an error cell does not hold the text it shows, and "x#N/A" still does', (match, expected) => {
    const f = new CfFixture();
    f.put(0, ['#N/A']);
    f.add({ kind: 'containsText', match, text: match === 'beginsWith' ? '#' : 'A' }, { format: BOLD }).apply();
    expect(f.rowsWhere(1, isBold)).toEqual(expected);
    const g = new CfFixture();
    g.put(0, ['x#N/A']);
    g.add({ kind: 'containsText', match: 'contains', text: 'N/A' }, { format: BOLD }).apply();
    expect(g.rowsWhere(1, isBold)).toEqual([0]);
  });
});

describe('a rule that throws does not abort the frame', () => {
  afterEach(() => jest.restoreAllMocks());

  it('is not applied, is counted once, and the other rules and cells are painted', () => {
    const f = new CfFixture();
    f.put(0, [1, 5, 9]);
    f.add((m) => ({ kind: 'cellIs', operator: 'greaterThan', formulas: [m('2')] }), { format: { italic: true } });
    f.add((m) => ({ kind: 'expression', formula: m('ISNUMBER(A1)') }), { format: BOLD }).apply();
    const spy = jest.spyOn(helpers, 'compareValues').mockImplementation(() => {
      throw new Error('boom');
    });
    const painter = f.paint();
    painter.begin();
    const paints = [0, 1, 2].map((r) => painter.resolve(r, 0));
    expect(spy).toHaveBeenCalled();
    expect(paints.map((p) => p?.style?.bold)).toEqual([true, true, true]);
    expect(paints.map((p) => p?.style?.italic)).toEqual([undefined, undefined, undefined]);
    expect(painter.status.errors).toBe(1);
  });
});

describe('a cell value rule orders the types as the formula engine does', () => {
  // (the engine's own ordering, which is not Excel's: text that reads as a number is a number, TRUE and FALSE are 1 and 0, and `""` sorts before any text: `documentation/sheets/conditional-formatting.md`)
  const VALUES: unknown[] = [2, 10, 5, '2', '10', '5', 'abc', '', 'ABC', true, false, null];
  const PAIRS: Array<[string, string, string[]]> = [
    ['equal', '=', ['5']],
    ['notEqual', '<>', ['5']],
    ['lessThan', '<', ['5']],
    ['lessThanOrEqual', '<=', ['5']],
    ['greaterThan', '>', ['5']],
    ['greaterThanOrEqual', '>=', ['5']],
    ['between', 'AND', ['3', '8']],
    ['notBetween', 'NOT', ['3', '8']],
  ];
  const expressionOf = (sign: string, ops: string[]): string => (sign === 'AND' ? `AND(A1>=${ops[0]},A1<=${ops[1]})` : sign === 'NOT' ? `NOT(AND(A1>=${ops[0]},A1<=${ops[1]}))` : `A1${sign}${ops[0]}`);

  it.each(PAIRS)('%s: the rule marks the cells the formula %s says are true, for every pair of types', (operator, sign, ops) => {
    const marked = (kind: (m: (t: string) => ReturnType<CfFixture['f']>) => CfKind): number[] => {
      const f = new CfFixture();
      f.put(0, VALUES);
      f.add(kind, { format: BOLD }).apply();
      return f.rowsWhere(VALUES.length, isBold);
    };
    const byRule = marked((m) => ({ kind: 'cellIs', operator: operator as never, formulas: ops.map((o) => m(o)) }));
    const byFormula = marked((m) => ({ kind: 'expression', formula: m(expressionOf(sign, ops)) }));
    expect(byRule).toEqual(byFormula);
  });

  it('is the engine ordering: a text that reads as a number is that number, TRUE is 1', () => {
    const f = new CfFixture();
    f.put(0, ['10', '2', true, 'abc']);
    f.add((m) => ({ kind: 'cellIs', operator: 'greaterThan', formulas: [m('5')] }), { format: BOLD }).apply();
    expect(f.rowsWhere(4, isBold)).toEqual([0, 3]);
  });
});
