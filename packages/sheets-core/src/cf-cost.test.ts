import { CF_OVERSIZED_RANGE_CELLS, CF_RANGE_CELL_COST, CF_SPAN_FACTOR, MAX_CF_FORMULA_COST, CF_FORMULA_BASE_COST, costOf, shapeOf } from './cf-cost';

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
    expect(shape).toEqual({ nodes: 4, ranges: [{ area: 200, whole: false, factor: 1 }], unbounded: 0, tooDeep: false });
    // (a range of relative corners is as big wherever it is run)
    expect(shapeOf(range(rel(0, 0), rel(4, 2)), at(0, 0), at(50, 50)).ranges[0].area).toBe(15);
    // (one corner absolute and one relative: the larger of the first and the last cell of the rule counts, `$A$1:A1` grows down the rule)
    expect(shapeOf(range(abs(0, 0), rel(0, 0)), at(0, 0), at(999, 0)).ranges[0].area).toBe(1000);
    // (corners the other way round are the same range)
    expect(shapeOf(range(abs(9, 0), abs(0, 0)), at(0, 0), at(0, 0)).ranges[0].area).toBe(10);
  });

  it('marks a whole column or row, a reference over several sheets (costed for the sheets it spans), and the functions that read what is only known when they run', () => {
    expect(shapeOf(range(abs(0, 0), abs(1_048_575, 0), 'column'), at(0, 0), at(0, 0)).ranges[0].whole).toBe(true);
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
    expect(costOf(shapeOf(deep, at(0, 0), at(0, 0)), 10)).toBe(Infinity);
  });
});

describe('costOf', () => {
  const cost = (tree: unknown, stored: number, last = at(0, 0)): number => costOf(shapeOf(tree, at(0, 0), last), stored);

  it('is the base, the nodes and the cells of the ranges (CF_RANGE_CELL_COST each)', () => {
    expect(cost({ type: 'number', value: 1 }, 100)).toBe(CF_FORMULA_BASE_COST + 1);
    expect(cost(sum(range(abs(0, 0), abs(99, 0))), 100)).toBe(CF_FORMULA_BASE_COST + 2 + 100 * CF_RANGE_CELL_COST);
  });

  it('a whole column or row costs what the sheet stores (at least one cell), a range over the oversized bound costs the stored cells and what is used of it, and INDIRECT and OFFSET are costed as a whole column', () => {
    const column = sum(range(abs(0, 0), abs(1_048_575, 0), 'column'));
    expect(cost(column, 3000)).toBe(CF_FORMULA_BASE_COST + 2 + 3000 * CF_RANGE_CELL_COST);
    expect(cost(column, 0)).toBe(CF_FORMULA_BASE_COST + 2 + CF_RANGE_CELL_COST);
    const big = sum(range(abs(0, 0), abs(CF_OVERSIZED_RANGE_CELLS, 0)));
    expect(cost(big, 50)).toBe(CF_FORMULA_BASE_COST + 2 + (50 + 50) * CF_RANGE_CELL_COST);
    // (a range over the bound on a sheet that stores more than it holds: the stored cells, and the range)
    expect(cost(big, 10 * CF_OVERSIZED_RANGE_CELLS)).toBe(CF_FORMULA_BASE_COST + 2 + (10 * CF_OVERSIZED_RANGE_CELLS + CF_OVERSIZED_RANGE_CELLS + 1) * CF_RANGE_CELL_COST);
    expect(cost({ type: 'function', functionName: 'INDIRECT', args: [] }, 40)).toBe(CF_FORMULA_BASE_COST + 1 + 40 * CF_RANGE_CELL_COST);
  });

  it('is the limit of a rule at about a thousand cells of a range for each cell it formats: a column of a sheet with 3,000 cells is over it, a range of 100 is not', () => {
    expect(cost(sum(range(abs(0, 0), abs(1_048_575, 0), 'column')), 3000)).toBeGreaterThan(MAX_CF_FORMULA_COST);
    expect(cost(sum(range(abs(0, 0), abs(99, 0))), 200_000)).toBeLessThan(MAX_CF_FORMULA_COST);
  });
});
