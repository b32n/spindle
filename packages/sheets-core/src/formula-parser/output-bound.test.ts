import { FormulaParser } from './parser';
import { getRegisteredFunctionNames } from './functions';
import * as bound from './output-bound';
import { CONSTANT_GROWTH_FUNCTIONS, OUTPUT_ESTIMATES, broadcastGrowth, callGrowth, joinGrowth, unitsOf } from './output-bound';
import type { EvaluationContext, ParsedFormulaNode } from './types';

const parser = new FormulaParser();
/** The room a run has in these tests (the painter's is `MAX_CF_RUN_OUTPUT`; the inputs here are made small enough that a result that is not bounded still fits in memory). */
const ROOM = 20_000;
const TEXT = 'ab'.repeat(1500);
const MATRIX = Array.from({ length: 60 }, (_, r) => Array.from({ length: 60 }, (_, c) => (c % 2 === 0 ? 'x'.repeat(8) : r * c)));

const lit = (value: unknown): ParsedFormulaNode =>
  Array.isArray(value) ? { type: 'array', value } : typeof value === 'number' ? { type: 'number', value } : { type: 'string', value };

/** A context with a room of `ROOM`, as the painter gives one (the room is asked and taken, a call over it throws `#NUM!`). */
function guarded(): { ctx: EvaluationContext; left: () => number } {
  let room = ROOM;
  const ctx: EvaluationContext = {
    getCellValue: () => TEXT,
    getRangeValues: () => MATRIX,
    reserveOutput: (units) => {
      if (units > room) throw new Error('#NUM!');
      room -= units;
    },
  };
  return { ctx, left: () => room };
}

function call(name: string, args: unknown[], ctx: EvaluationContext): unknown {
  return parser.evaluate({ type: 'function', functionName: name, args: args.map(lit) }, ctx);
}

/** The arguments a hostile rule gives: long texts where texts are read, large counts where a size is, a matrix where a range is, each in the places a function takes them. */
const HOSTILE: unknown[][] = [
  [TEXT, TEXT, TEXT, TEXT],
  [TEXT, 'a', 'bbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbb'],
  [TEXT, 1, 0, TEXT],
  [TEXT, 1, 5000, TEXT],
  [TEXT, 100_000],
  ['ab', 1e12],
  [',', false, TEXT, TEXT, TEXT, TEXT],
  [TEXT, ',', TEXT],
  [100_000, 100_000, 1, 1],
  [100_000],
  [1e9, 2],
  [TEXT, '@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@'],
  [1e300, 127, 1],
  [1e15, 255, 255],
  [MATRIX],
  [MATRIX, MATRIX, MATRIX],
  [MATRIX, 1, 1, MATRIX],
  [MATRIX, 1, MATRIX, 1],
  ['ß'.repeat(3000)],
  [3999, 4],
];

describe('every function the evaluator registers is held to the room of a run', () => {
  const names = [...getRegisteredFunctionNames()];

  it('every registered function is either one whose result is estimated or one listed as making no more than its arguments, and none is both or stale', () => {
    const estimated = new Set(Object.keys(OUTPUT_ESTIMATES));
    const registered = new Set(names);
    const uncovered = names.filter((n) => !estimated.has(n) && !CONSTANT_GROWTH_FUNCTIONS.has(n));
    expect(uncovered).toEqual([]);
    expect([...estimated].filter((n) => CONSTANT_GROWTH_FUNCTIONS.has(n))).toEqual([]);
    expect([...estimated, ...CONSTANT_GROWTH_FUNCTIONS].filter((n) => !registered.has(n))).toEqual([]);
  });

  it.each(names)('%s: against hostile arguments it fails as an error before it makes more than the room, or it makes nothing beyond its arguments and the room', (name) => {
    const unplanned = jest.spyOn(bound, 'unplannedGrowth');
    try {
      for (const args of HOSTILE) {
        const { ctx } = guarded();
        const largest = args.reduce<number>((m, a) => Math.max(m, unitsOf(a)), 0);
        let result: unknown;
        try {
          result = call(name, args, ctx);
        } catch (error) {
          // (an error value of the function itself, or the room: either is a failure of the call and nothing was made)
          expect(String((error as Error).message)).toMatch(/^#|Invalid|Maximum|too/i);
          continue;
        }
        expect(unitsOf(result)).toBeLessThanOrEqual(largest + ROOM);
      }
      // (a function that is not estimated and makes a result larger than its arguments by more than a constant factor of three, once, is a gap in the table: UPPER of a sharp s is two letters, an array read as a text has its commas)
      unplanned.mock.calls.forEach((made, i) => {
        const largest = (made[1] as unknown[]).reduce<number>((m, a) => Math.max(m, unitsOf(a)), 0);
        expect(unplanned.mock.results[i].value).toBeLessThanOrEqual(64 + 2 * largest);
      });
    } finally {
      unplanned.mockRestore();
    }
  });
});

describe('the size of what is made is worked out before it is made', () => {
  it('SUBSTITUTE counts the copies and the length of the new text: 3000 x 100 is asked, nothing is joined', () => {
    const join = jest.spyOn(Array.prototype, 'join');
    try {
      const { ctx } = guarded();
      expect(() => call('SUBSTITUTE', [TEXT, 'a', 'b'.repeat(100)], ctx)).toThrow('#NUM!');
      expect(join).not.toHaveBeenCalledWith('b'.repeat(100));
    } finally {
      join.mockRestore();
    }
  });

  it('a chain of three SUBSTITUTEs pays at each link and fails at the first that is over', () => {
    const { ctx } = guarded();
    const formula = '=LEN(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE("' + TEXT + '","a",REPT("bb",5)),"b",REPT("c",8)),"c","dd"))';
    const { ast } = parser.parse(formula);
    expect(() => parser.evaluate(ast, ctx)).toThrow('#NUM!');
  });

  it('REPLACE, CONCAT, CONCATENATE, TEXTJOIN, TEXT, REPT, SEQUENCE and FREQUENCY ask for what they make', () => {
    expect(callGrowth('REPLACE', [TEXT, 1, 0, TEXT])).toBe(TEXT.length);
    expect(callGrowth('CONCAT', [TEXT, TEXT, TEXT])).toBe(2 * TEXT.length);
    expect(callGrowth('CONCATENATE', [TEXT, TEXT])).toBe(TEXT.length);
    expect(callGrowth('TEXTJOIN', [TEXT, false, 'a', 'b', 'c'])).toBe(TEXT.length + 3);
    expect(callGrowth('TEXT', [TEXT, '@@@'])).toBe(3 + 400 + 3 * TEXT.length - TEXT.length);
    expect(callGrowth('REPT', ['ab', 1000])).toBe(1998);
    expect(callGrowth('REPT', ['ab', -1])).toBe(0);
    expect(callGrowth('SEQUENCE', [1000, 1000])).toBe(999_999);
    expect(callGrowth('TRANSPOSE', [[[1, 2, 3]]])).toBe(0);
    // (TRANSPOSE has no estimate of its own: the matrix it makes from a ragged one is the grid every function is held to; three rows of the width of the longest hold nine places, the argument five)
    expect(callGrowth('TRANSPOSE', [[[1, 2, 3], [1], [1]]])).toBeGreaterThan(0);
    expect(callGrowth('FREQUENCY', [[[1]], [[1, 2, 3, 4, 5]]])).toBe(1);
    expect(callGrowth('SUM', [1, 2])).toBe(0);
    // (a function whose arguments the estimate cannot read is left to throw its own error)
    expect(callGrowth('REPT', [Symbol.iterator, 'x'])).toBe(0);
  });

  it('the size of a matrix is read from a ragged argument and from numbers written as text', () => {
    // (a row that is not an array counts as one element, a flat array is one row, a text that reads as a number is a number for FIXED)
    expect(callGrowth('ATAN2', [[[1, 2], 3], [[1], [2], [3]]])).toBe(3);
    expect(callGrowth('ATAN2', [[1, 2, 3], [[1], [2]]])).toBe(3);
    expect(callGrowth('FIXED', [[['1000000', 'x']], '127'])).toBe(2 * (7 + 2 + 128 + 4) - 8);
    expect(callGrowth('FIXED', [[1, 2, 3]])).toBe(3 * (1 + 0 + 3 + 4) - 3);
  });

  it('& pays for the characters beyond the longer, and an element-wise & for the matrix and the characters it makes', () => {
    expect(joinGrowth(TEXT, 'x')).toBe(1);
    expect(joinGrowth(TEXT, TEXT)).toBe(TEXT.length);
    expect(broadcastGrowth(10, 'a', 'b')).toBe(9);
    expect(broadcastGrowth(1, 'a', 'b')).toBe(0);
    const { ctx } = guarded();
    const eval1 = (formula: string): unknown => parser.evaluate(parser.parse(formula).ast, ctx);
    expect(() => eval1('=A1&A1&A1&A1&A1&A1&A1&A1')).toThrow('#NUM!');
    expect(() => eval1('=SEQUENCE(300)&TRANSPOSE(SEQUENCE(300))')).toThrow('#NUM!');
    expect(() => eval1('=A1:A60&REPT("x",1000)')).toThrow('#NUM!');
    expect(eval1('="a"&"b"')).toBe('ab');
  });

  it('whichever function it is, one that works element by element over a row and a column makes their outer product: it is asked before it is made', () => {
    const { ctx } = guarded();
    const eval1 = (formula: string): unknown => parser.evaluate(parser.parse(formula).ast, ctx);
    const functions = (parser as unknown as { functions: Map<string, (args: unknown[], ctx: EvaluationContext) => unknown> }).functions;
    const real = functions.get('ATAN2') as (args: unknown[], ctx: EvaluationContext) => unknown;
    const spy = jest.fn(real);
    functions.set('ATAN2', spy);
    try {
      expect(() => eval1('=ATAN2(SEQUENCE(300),TRANSPOSE(SEQUENCE(300)))')).toThrow('#NUM!');
      expect(spy).not.toHaveBeenCalled();
    } finally {
      functions.set('ATAN2', real);
    }
    expect(() => eval1('=ATAN2(SEQUENCE(10),TRANSPOSE(SEQUENCE(10)))')).not.toThrow();
  });

  it('a function that makes more than it was listed to is stopped at the next link: its result is charged after it is made', () => {
    const functions = (parser as unknown as { functions: Map<string, (args: unknown[]) => unknown> }).functions;
    functions.set('BLOATED', () => 'x'.repeat(50_000));
    try {
      const { ctx } = guarded();
      expect(() => parser.evaluate(parser.parse('=LEN(BLOATED())').ast, ctx)).toThrow('#NUM!');
    } finally {
      functions.delete('BLOATED');
    }
  });

  it('a cell formula has no room asked: the functions are as they were', () => {
    const plain: EvaluationContext = { getCellValue: () => null, getRangeValues: () => [] };
    expect(String(parser.evaluate(parser.parse('=REPT("ab",50000)').ast, plain)).length).toBe(100_000);
    expect(String(parser.evaluate(parser.parse('=SUBSTITUTE(REPT("a",3000),"a","bbbbbbbbbbbbbbbbbbbb")').ast, plain)).length).toBe(60_000);
  });
});
