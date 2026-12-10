import { CF_OVERSIZED_RANGE_CELLS, CF_UNKNOWN_SIZE, CF_RANGE_CELL_COST, CF_SPAN_FACTOR, MAX_CF_FORMULA_COST, CF_FORMULA_BASE_COST, costOf, shapeOf } from './cf-cost';

// What a rule's formula costs, worked out from the engine's own tree (cf-cost.ts): the cells of the ranges it reads, whole columns and rows and oversized ranges by what the sheet stores, the functions that read what is only known
// when they run, references over several sheets, and a tree that is not one. The trees are made by hand here: the figures are the model's, not a timing.

const at = (row: number, col: number): { row: number; col: number } => ({ row, col });
const abs = (row: number, col: number) => ({ row, col, rowAbsolute: true, colAbsolute: true });
const rel = (row: number, col: number) => ({ row, col, rowAbsolute: false, colAbsolute: false });
const range = (start: ReturnType<typeof abs>, end: ReturnType<typeof abs>, whole?: 'column' | 'row') => ({ type: 'range', rangeRef: { start, end, ...(whole === undefined ? {} : { whole }) } });
const sum = (...args: unknown[]) => ({ type: 'function', functionName: 'SUM', args });

describe('shapeOf', () => {
  it('counts the nodes and the cells of each range, absolute or relative (a relative corner is an offset from the cell the formula is run for)', () => {
    const tree = { type: 'operator', operator: '>', left: sum(range(abs(0, 0), abs(99, 1))), right: { type: 'cell', cellRef: rel(0, 0) } };
    const shape = shapeOf(tree, at(0, 0), at(9, 0));
    expect(shape).toEqual({ nodes: 4, ranges: [{ area: 200, whole: false, factor: 1 }], extra: 0, unbounded: 0, tooDeep: false });
    // (a range of relative corners is as big wherever it is run)
    expect(shapeOf(range(rel(0, 0), rel(4, 2)), at(0, 0), at(50, 50)).ranges[0].area).toBe(15);
    // (one corner absolute and one relative: the larger of the first and the last cell of the rule counts, `$A$1:A1` grows down the rule)
    expect(shapeOf(range(abs(0, 0), rel(0, 0)), at(0, 0), at(999, 0)).ranges[0].area).toBe(1000);
    // (corners the other way round are the same range)
    expect(shapeOf(range(abs(9, 0), abs(0, 0)), at(0, 0), at(0, 0)).ranges[0].area).toBe(10);
  });

  it('marks a whole column or row, a reference over several sheets (costed for the sheets it spans), and the functions that read what is only known when they run', () => {
    expect(shapeOf(range(abs(0, 0), abs(1_048_575, 0), 'column'), at(0, 0), at(0, 0)).ranges[0]).toMatchObject({ whole: true, axis: 'column' });
    expect(shapeOf(range(abs(0, 0), abs(0, 16_383), 'row'), at(0, 0), at(0, 0)).ranges[0]).toMatchObject({ whole: true, axis: 'row' });
    const three = { type: 'ref3d', rangeRef: { start: abs(0, 0), end: abs(9, 0) } };
    expect(shapeOf(three, at(0, 0), at(0, 0)).ranges[0]).toEqual({ area: 10, whole: false, factor: CF_SPAN_FACTOR });
    // (the factor reaches what is inside it)
    expect(shapeOf({ type: 'ref3d', args: [range(abs(0, 0), abs(0, 0))] }, at(0, 0), at(0, 0)).ranges[0].factor).toBe(CF_SPAN_FACTOR);
    expect(shapeOf({ type: 'function', functionName: 'indirect', args: [{ type: 'string', value: 'A1' }] }, at(0, 0), at(0, 0)).unbounded).toBe(1);
    expect(shapeOf({ type: 'function', functionName: 'OFFSET', args: [] }, at(0, 0), at(0, 0)).unbounded).toBe(1);
    expect(shapeOf({ type: 'function', functionName: 'SUM' }, at(0, 0), at(0, 0)).unbounded).toBe(0);
  });

  it('reads nothing from what is not a tree, and says so for a tree too deep to cost', () => {
    for (const junk of [undefined, null, 5, 'x', {}, { type: 'range', rangeRef: {} }, { type: 'range', rangeRef: { start: {} } }]) expect(shapeOf(junk, at(0, 0), at(0, 0)).ranges).toEqual([]);
    // (a corner with no position is the first line)
    expect(shapeOf({ type: 'range', rangeRef: { start: {}, end: {} } }, at(3, 3), at(3, 3)).ranges[0].area).toBe(1);
    let deep: unknown = { type: 'number', value: 1 };
    for (let i = 0; i < 300; i++) deep = { type: 'percent', left: deep };
    expect(shapeOf(deep, at(0, 0), at(0, 0)).tooDeep).toBe(true);
    expect(costOf(shapeOf(deep, at(0, 0), at(0, 0)), { stored: 10, rows: 10, cols: 1 })).toBe(Infinity);
  });
});

describe('costOf', () => {
  // (a sheet of `stored` cells whose used extent is `rows` by `cols`: the cells in a column of that many rows by default)
  const cost = (tree: unknown, stored: number, rows = stored, cols = 1, last = at(0, 0)): number => costOf(shapeOf(tree, at(0, 0), last), { stored, rows, cols });
  const fn = (functionName: string, ...args: unknown[]) => ({ type: 'function', functionName, args });
  const num = (value: number) => ({ type: 'number', value });

  it('is the base, the nodes and the cells of the ranges (CF_RANGE_CELL_COST each)', () => {
    expect(cost({ type: 'number', value: 1 }, 100)).toBe(CF_FORMULA_BASE_COST + 1);
    expect(cost(sum(range(abs(0, 0), abs(99, 0))), 100)).toBe(CF_FORMULA_BASE_COST + 2 + 100 * CF_RANGE_CELL_COST);
  });

  it('a whole column costs the cells the sheet stores and the rows of its used extent (a sparse sheet with a cell far down costs the grid), a whole row the stored cells and the columns, a range over the oversized bound the stored cells and the grid it holds, and INDIRECT and OFFSET are costed as a whole column', () => {
    const column = sum(range(abs(0, 0), abs(1_048_575, 0), 'column'));
    expect(cost(column, 3000)).toBe(CF_FORMULA_BASE_COST + 2 + 6000 * CF_RANGE_CELL_COST);
    expect(cost(column, 0, 0, 0)).toBe(CF_FORMULA_BASE_COST + 2 + 2 * CF_RANGE_CELL_COST);
    // (a hundred cells and one in row 1,000,000: a million cells of grid)
    expect(cost(column, 101, 1_000_000)).toBeGreaterThan(MAX_CF_FORMULA_COST);
    const row = sum(range(abs(0, 0), abs(0, 16_383), 'row'));
    expect(cost(row, 50, 9, 40)).toBe(CF_FORMULA_BASE_COST + 2 + 90 * CF_RANGE_CELL_COST);
    const big = sum(range(abs(0, 0), abs(CF_OVERSIZED_RANGE_CELLS, 0)));
    expect(cost(big, 50, 50, 1)).toBe(CF_FORMULA_BASE_COST + 2 + (50 + 50) * CF_RANGE_CELL_COST);
    expect(cost(big, 10 * CF_OVERSIZED_RANGE_CELLS, 10 * CF_OVERSIZED_RANGE_CELLS, 1)).toBe(CF_FORMULA_BASE_COST + 2 + (10 * CF_OVERSIZED_RANGE_CELLS + CF_OVERSIZED_RANGE_CELLS + 1) * CF_RANGE_CELL_COST);
    expect(cost({ type: 'function', functionName: 'INDIRECT', args: [] }, 40, 40)).toBe(CF_FORMULA_BASE_COST + 1 + 80 * CF_RANGE_CELL_COST);
  });

  it('is the limit of a rule at about two thousand five hundred cells of a range for each cell it formats: a column of a sheet with 3,000 cells is over it, a range of 100 is not', () => {
    expect(cost(sum(range(abs(0, 0), abs(1_048_575, 0), 'column')), 3000)).toBeGreaterThan(MAX_CF_FORMULA_COST);
    expect(cost(sum(range(abs(0, 0), abs(99, 0))), 200_000)).toBeLessThan(MAX_CF_FORMULA_COST);
  });

  it('costs the functions that make an array of the size they are told, or are given one: SEQUENCE and RANDARRAY by their rows and columns, REPT by its count, the ones that work on all of an array by the largest they are given (CF_UNKNOWN_SIZE when the formula does not say)', () => {
    expect(cost(sum(fn('SEQUENCE', num(10))), 1)).toBeLessThan(MAX_CF_FORMULA_COST);
    expect(cost(sum(fn('SEQUENCE', num(1_000_000))), 1)).toBeGreaterThan(MAX_CF_FORMULA_COST);
    expect(cost(sum(fn('SEQUENCE', num(1000), num(1000))), 1)).toBeGreaterThan(MAX_CF_FORMULA_COST);
    expect(cost(fn('RANDARRAY', num(1000), num(1000)), 1)).toBeGreaterThan(MAX_CF_FORMULA_COST);
    expect(cost(fn('LEN', fn('REPT', { type: 'string', value: 'x' }, num(30_000_000))), 1)).toBeGreaterThan(MAX_CF_FORMULA_COST);
    expect(cost(fn('LEN', fn('REPT', { type: 'string', value: 'x' }, num(10))), 1)).toBeLessThan(MAX_CF_FORMULA_COST);
    // (the ones that work on an array: by what they are given, however it was made)
    expect(cost(fn('COUNTA', fn('UNIQUE', fn('SEQUENCE', num(100_000)))), 1)).toBeGreaterThan(MAX_CF_FORMULA_COST);
    expect(cost(fn('LEN', fn('TEXTJOIN', { type: 'string', value: ',' }, { type: 'boolean', value: true }, fn('SEQUENCE', num(1_000_000)))), 1)).toBeGreaterThan(MAX_CF_FORMULA_COST);
    expect(cost(fn('SUM', { type: 'operator', operator: '*', left: fn('SEQUENCE', num(10)), right: num(2) }), 1)).toBeLessThan(MAX_CF_FORMULA_COST);
    const rangeOf = (n: number) => range(abs(0, 0), abs(n - 1, 0));
    expect(cost(fn('SUM', fn('SORT', rangeOf(100_000))), 1)).toBeGreaterThan(MAX_CF_FORMULA_COST);
    expect(cost(fn('SUM', fn('SORT', rangeOf(100))), 1)).toBeLessThan(MAX_CF_FORMULA_COST);
    // (what is not a number written in the formula is CF_UNKNOWN_SIZE, a size not given is one, a number below one is one, and a huge number is bounded)
    const unknown = cost(sum(fn('SEQUENCE', { type: 'cell', cellRef: rel(0, 0) })), 1);
    expect(unknown).toBe(cost(sum(fn('SEQUENCE', num(CF_UNKNOWN_SIZE))), 1));
    expect(cost(sum(fn('SEQUENCE')), 1)).toBeCloseTo(cost(sum(fn('SEQUENCE', num(1))), 1) - 1, 6);
    expect(cost(sum(fn('SEQUENCE', num(-5))), 1)).toBe(cost(sum(fn('SEQUENCE', num(1))), 1));
    expect(Number.isFinite(cost(sum(fn('SEQUENCE', num(1e30))), 1))).toBe(true);
    // (a function with no arguments at all, and a range with no corners given, are one)
    expect(cost({ type: 'function', functionName: 'UNIQUE' }, 1)).toBeLessThan(MAX_CF_FORMULA_COST);
    expect(cost(fn('UNIQUE', { type: 'range', rangeRef: { start: {}, end: {} } }), 1)).toBeLessThan(MAX_CF_FORMULA_COST);
    // (a depth the size is not followed down: one)
    let deep: unknown = fn('SEQUENCE', num(1_000_000));
    for (let i = 0; i < 40; i++) deep = fn('UNIQUE', deep);
    expect(cost(deep, 1)).toBeLessThan(cost(fn('UNIQUE', fn('SEQUENCE', num(1_000_000))), 1) * 40);
  });
});
