// What a conditional format rule's formula COSTS (S17): an estimate made from its tree, before the formula is run, so that a formula that reads a hundred thousand cells for each cell it formats is not run (it would take a
// tenth of a second for each cell, and the grid would be painted again for every one of them), and so that the cheaper ones are charged to the frame in proportion to what they read. No DOM, no workbook: the numbers of a
// sheet (how many cells it stores) are given.
//
// The unit is a UNIT OF WORK, not a time: `CF_RANGE_CELL_COST` units for a cell of a range that a formula reads, one for each node of its tree and `CF_FORMULA_BASE_COST` for each run. The figures were chosen by measuring the
// engine on the machine this was written on (a simple comparison about 4 microseconds, a cell of a range read about half a microsecond, a whole column of a sheet that stores 200,000 cells about a tenth of a second), so a unit
// is about a third of a microsecond there; they are the editor's own estimate (a slower machine takes longer for the same units), and a single call of the engine cannot be interrupted: the estimate is what keeps it short.
// The engine reads the cells of an ordinary range one by one (what it costs is the area), and a whole column or row, or a range of more than `CF_OVERSIZED_RANGE_CELLS` cells, with one pass over the cells the sheet stores
// and then a grid of the sheet's USED EXTENT (what it costs is the stored cells and the grid: a sheet that stores a hundred cells and one of them in row 1,000,000 costs a million cells for a whole column,
// `Workbook.getRangeValues`). `INDIRECT` and `OFFSET` read a range that is only known when they run, so each is costed as a whole column. The functions that make an array of a size they are given (`SEQUENCE`, `RANDARRAY`,
// `REPT`) or work on every element of one (`UNIQUE`, `SORT`, `TEXTJOIN`...) are costed by the size of what they make or are given when it is a number in the formula, and by `CF_UNKNOWN_SIZE` when it is not.

/** Units of work for a cell of a range that a formula reads. */
export const CF_RANGE_CELL_COST = 2;
/** Units of work for each run of a formula, before what it contains. */
export const CF_FORMULA_BASE_COST = 10;
/** A range of more cells than this is read by the engine with one pass over the cells the sheet stores, not cell by cell (the engine's own bound, `MAX_RANGE_EVAL_CELLS`). */
export const CF_OVERSIZED_RANGE_CELLS = 100_000;
/** The most units of work one run of a formula may cost for the rule to be applied: a formula that costs more is not run (`status.tooExpensive`). About two thousand five hundred cells of a range for each cell it formats (a cell of a range costs `CF_RANGE_CELL_COST`). */
export const MAX_CF_FORMULA_COST = 5000;
/** The size of an array or a text that a function works on when the formula does not say it (an argument that is not a number written in it). */
export const CF_UNKNOWN_SIZE = 1000;
/** Units of work for each element a function that makes an array makes (`SEQUENCE`, `RANDARRAY`), for each character `REPT` makes, and for each element of what the functions that work on all of an array are given. */
const ARRAY_MAKERS: ReadonlyMap<string, number> = new Map([['SEQUENCE', 0.15], ['RANDARRAY', 0.15], ['REPT', 0.0004]]);
const ARRAY_WORKERS: ReadonlyMap<string, number> = new Map(
  [['UNIQUE', 0.35], ['SORT', 0.35], ['SORTBY', 0.35], ['FILTER', 0.35], ['TEXTJOIN', 0.12], ['CONCAT', 0.12], ['TRANSPOSE', 0.12], ['MMULT', 0.35], ['MAKEARRAY', 0.35], ['SCAN', 0.35], ['REDUCE', 0.35], ['MAP', 0.35], ['BYROW', 0.35], ['BYCOL', 0.35]].map(([k, v]) => [k as string, v as number])
);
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
  ranges: Array<{ area: number; whole: boolean; factor: number; axis?: 'column' | 'row' }>;
  /** Units of work of the functions that make or work on arrays (not a range read: `extra` is added to the cost as it is). */
  extra: number;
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
  const shape: FormulaShape = { nodes: 0, ranges: [], extra: 0, unbounded: 0, tooDeep: false };
  const visit = (n: unknown, depth: number, factor: number): void => {
    if (typeof n !== 'object' || n === null) return;
    if (depth > MAX_COST_DEPTH) {
      shape.tooDeep = true;
      return;
    }
    const t = n as { type?: string; functionName?: string; args?: unknown[]; left?: unknown; right?: unknown; cellRef?: Corner; rangeRef?: { start?: Corner; end?: Corner; whole?: string }; value?: unknown };
    shape.nodes++;
    const inner = t.type === 'ref3d' ? factor * CF_SPAN_FACTOR : factor;
    const range = t.rangeRef;
    if (range?.start !== undefined && range.end !== undefined) {
      const [s, e] = [range.start, range.end];
      const rows = (at: number): number => span(s.row ?? 0, s.rowAbsolute === true, e.row ?? 0, e.rowAbsolute === true, at);
      const cols = (at: number): number => span(s.col ?? 0, s.colAbsolute === true, e.col ?? 0, e.colAbsolute === true, at);
      const area = Math.max(rows(first.row) * cols(first.col), rows(last.row) * cols(last.col));
      shape.ranges.push({ area, whole: range.whole !== undefined, factor: inner, ...(range.whole === 'column' || range.whole === 'row' ? { axis: range.whole } : {}) });
    }
    if (typeof t.functionName === 'string') {
      const name = t.functionName.toUpperCase();
      if (UNBOUNDED_FUNCTIONS.has(name)) shape.unbounded++;
      const maker = ARRAY_MAKERS.get(name);
      const worker = ARRAY_WORKERS.get(name);
      if (maker !== undefined) shape.extra += maker * inner * (name === 'REPT' ? numberAt(t.args, 1) : numberAt(t.args, 0) * numberAt(t.args, 1));
      if (worker !== undefined) shape.extra += worker * inner * Math.max(1, ...(t.args ?? []).map((a) => sizeOf(a, 0)));
    }
    if (Array.isArray(t.args)) for (const a of t.args) visit(a, depth + 1, inner);
    visit(t.left, depth + 1, inner);
    visit(t.right, depth + 1, inner);
  };
  visit(node, 1, 1);
  return shape;
}

/** The number an argument of a function is when the formula writes it as one (a whole number of 1 or more, bounded), else `CF_UNKNOWN_SIZE`; one is the default of an argument that is not given. */
function numberAt(args: unknown[] | undefined, i: number): number {
  if (args === undefined || i >= args.length) return 1;
  const n = (args[i] as { type?: string; value?: unknown } | undefined)?.value;
  return typeof n === 'number' && Number.isFinite(n) ? Math.min(1e9, Math.max(1, Math.floor(n))) : CF_UNKNOWN_SIZE;
}

/** How many elements the value of a node has, as far as the formula says: the cells of a range, the size of what `SEQUENCE` makes, the largest of what an operator or another function has; one for the rest. */
function sizeOf(node: unknown, depth: number): number {
  if (typeof node !== 'object' || node === null || depth > 32) return 1;
  const t = node as { functionName?: string; args?: unknown[]; left?: unknown; right?: unknown; rangeRef?: { start?: Corner; end?: Corner } };
  if (t.rangeRef?.start !== undefined && t.rangeRef.end !== undefined) {
    const [s, e] = [t.rangeRef.start, t.rangeRef.end];
    return (Math.abs((e.row ?? 0) - (s.row ?? 0)) + 1) * (Math.abs((e.col ?? 0) - (s.col ?? 0)) + 1);
  }
  const name = t.functionName?.toUpperCase();
  if (name === 'SEQUENCE' || name === 'RANDARRAY') return numberAt(t.args, 0) * numberAt(t.args, 1);
  let largest = 1;
  for (const a of [...(t.args ?? []), t.left, t.right]) largest = Math.max(largest, sizeOf(a, depth + 1));
  return largest;
}

/** The numbers of a sheet that the cost of a formula depends on: the cells it stores, and the rows and columns of its used extent (where the last stored cell is). */
export interface SheetSize {
  stored: number;
  rows: number;
  cols: number;
}

/** The units of work one run of a formula of this shape costs on a sheet of this size. */
export function costOf(shape: FormulaShape, size: SheetSize): number {
  if (shape.tooDeep) return Infinity;
  const stored = Math.max(1, size.stored);
  // (a whole column or row: one pass over the stored cells, then the grid of the used extent along it)
  const wholeColumn = stored + Math.max(1, size.rows);
  let cells = shape.unbounded * wholeColumn;
  for (const r of shape.ranges) {
    let read = r.area;
    if (r.whole) read = r.axis === 'row' ? stored + Math.max(1, size.cols) : wholeColumn;
    // (a range over the oversized bound: one pass over the stored cells, then the grid of what is used of it)
    else if (r.area > CF_OVERSIZED_RANGE_CELLS) read = stored + Math.min(r.area, Math.max(1, size.rows) * Math.max(1, size.cols));
    cells += read * r.factor;
  }
  return CF_FORMULA_BASE_COST + shape.nodes + shape.extra + cells * CF_RANGE_CELL_COST;
}
