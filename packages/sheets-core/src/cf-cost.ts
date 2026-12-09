// What a conditional format rule's formula COSTS (S17): an estimate made from its tree, before the formula is run, so that a formula that reads a hundred thousand cells for each cell it formats is not run (it would take a
// tenth of a second for each cell, and the grid would be painted again for every one of them), and so that the cheaper ones are charged to the frame in proportion to what they read. No DOM, no workbook: the numbers of a
// sheet (how many cells it stores) are given.
//
// The unit is a UNIT OF WORK, not a time: `CF_RANGE_CELL_COST` units for a cell of a range that a formula reads, one for each node of its tree and `CF_FORMULA_BASE_COST` for each run. The figures were chosen by measuring the
// engine on the machine this was written on (a simple comparison about 4 microseconds, a cell of a range read about half a microsecond, a whole column of a sheet that stores 200,000 cells about a tenth of a second), so a unit
// is about a third of a microsecond there; they are the editor's own estimate (a slower machine takes longer for the same units), and a single call of the engine cannot be interrupted: the estimate is what keeps it short.
// The engine reads the cells of an ordinary range one by one (what it costs is the area), and a whole column or row, or a range of more than `CF_OVERSIZED_RANGE_CELLS` cells, with one pass over the cells the sheet stores
// (what it costs is the stored cells, `Workbook.getRangeValues`). `INDIRECT` and `OFFSET` read a range that is only known when they run, so each is costed as a whole column.

/** Units of work for a cell of a range that a formula reads. */
export const CF_RANGE_CELL_COST = 2;
/** Units of work for each run of a formula, before what it contains. */
export const CF_FORMULA_BASE_COST = 10;
/** A range of more cells than this is read by the engine with one pass over the cells the sheet stores, not cell by cell (the engine's own bound, `MAX_RANGE_EVAL_CELLS`). */
export const CF_OVERSIZED_RANGE_CELLS = 100_000;
/** The most units of work one run of a formula may cost for the rule to be applied: a formula that costs more is not run (`status.tooExpensive`). About a thousand cells of a range for each cell it formats. */
export const MAX_CF_FORMULA_COST = 5000;
/** How many times a reference over several sheets (`Sheet1:Sheet5!A1`) is costed (the number of sheets it spans is not known here). */
export const CF_SPAN_FACTOR = 4;
/** The functions that read a range only known when they run (costed as a whole column). */
const UNBOUNDED_FUNCTIONS: ReadonlySet<string> = new Set(['INDIRECT', 'OFFSET']);
/** A tree deeper than this (names replaced by what they refer to can make one deeper than the 32 levels a rule may have) is not costed: it is as expensive as can be. */
const MAX_COST_DEPTH = 256;

/** What a formula reads, as the numbers its cost is worked out from (a sheet's number of stored cells changes, so the cost is made again from these). */
export interface FormulaShape {
  /** Nodes of the tree. */
  nodes: number;
  /** The ranges it reads: the cells of each (the largest of the cell it is run for being the first or the last of its rule), and whether it is a whole column or row or a range of the whole sheet's size. */
  ranges: Array<{ area: number; whole: boolean; factor: number }>;
  /** Reads of a range that is only known when the formula runs (`INDIRECT`, `OFFSET`). */
  unbounded: number;
  /** The tree is too deep to cost. */
  tooDeep: boolean;
}

interface Corner {
  row?: number;
  col?: number;
  rowAbsolute?: boolean;
  colAbsolute?: boolean;
}

/** The number of lines between two corners of a range along one axis, for a formula run at the line `at` (a relative corner is an offset from it). */
const span = (a: number, aAbsolute: boolean, b: number, bAbsolute: boolean, at: number): number => Math.abs((bAbsolute ? b : at + b) - (aAbsolute ? a : at + a)) + 1;

/**
 * What the formula tree `node` (the engine's own, with the names replaced) reads, for a rule whose cells are in the box `first` to `last` (the first and the last cell a formula is run for: a range with one corner
 * relative and one absolute has a different size for each, and the larger counts). Anything that is not a tree (a stub of a test) reads nothing.
 */
export function shapeOf(node: unknown, first: { row: number; col: number }, last: { row: number; col: number }): FormulaShape {
  const shape: FormulaShape = { nodes: 0, ranges: [], unbounded: 0, tooDeep: false };
  const visit = (n: unknown, depth: number, factor: number): void => {
    if (typeof n !== 'object' || n === null) return;
    if (depth > MAX_COST_DEPTH) {
      shape.tooDeep = true;
      return;
    }
    const t = n as { type?: string; functionName?: string; args?: unknown[]; left?: unknown; right?: unknown; cellRef?: Corner; rangeRef?: { start?: Corner; end?: Corner; whole?: string } };
    shape.nodes++;
    const inner = t.type === 'ref3d' ? factor * CF_SPAN_FACTOR : factor;
    const range = t.rangeRef;
    if (range?.start !== undefined && range.end !== undefined) {
      const [s, e] = [range.start, range.end];
      const rows = (at: number): number => span(s.row ?? 0, s.rowAbsolute === true, e.row ?? 0, e.rowAbsolute === true, at);
      const cols = (at: number): number => span(s.col ?? 0, s.colAbsolute === true, e.col ?? 0, e.colAbsolute === true, at);
      const area = Math.max(rows(first.row) * cols(first.col), rows(last.row) * cols(last.col));
      shape.ranges.push({ area, whole: range.whole !== undefined, factor: inner });
    }
    if (typeof t.functionName === 'string' && UNBOUNDED_FUNCTIONS.has(t.functionName.toUpperCase())) shape.unbounded++;
    if (Array.isArray(t.args)) for (const a of t.args) visit(a, depth + 1, inner);
    visit(t.left, depth + 1, inner);
    visit(t.right, depth + 1, inner);
  };
  visit(node, 1, 1);
  return shape;
}

/** The units of work one run of a formula of this shape costs on a sheet that stores `stored` cells. */
export function costOf(shape: FormulaShape, stored: number): number {
  if (shape.tooDeep) return Infinity;
  const whole = Math.max(1, stored);
  let cells = shape.unbounded * whole;
  for (const r of shape.ranges) {
    // (a whole column, or a range over the oversized bound: one pass over the stored cells, then the grid of what is used)
    const read = r.whole ? whole : r.area > CF_OVERSIZED_RANGE_CELLS ? whole + Math.min(r.area, whole) : r.area;
    cells += read * r.factor;
  }
  return CF_FORMULA_BASE_COST + shape.nodes + cells * CF_RANGE_CELL_COST;
}
